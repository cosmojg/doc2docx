import json
import shutil
import subprocess
import sys
import tempfile
from importlib.metadata import version
from pathlib import Path

from tqdm.auto import tqdm

__version__ = version(__package__)

WD_FORMAT_DOCUMENT_DEFAULT = 16


def convert_one(word_app, input_path, output_path):
    """
    Convert a single .doc file to .docx using the Word application.

    Args:
        word_app: COM object of Word.Application (already started).
        input_path (Path): Path to the source .doc file (must exist).
        output_path (Path): Path to the target .docx file (parent directory must exist).

    Raises whatever Word raises. The original document is closed either way.
    """
    doc = word_app.Documents.Open(str(input_path))
    try:
        doc.SaveAs(str(output_path), FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)
    finally:
        doc.Close(0)  # wdDoNotSaveChanges


def windows(paths, keep_active):
    """
    Args:
        paths (dict): Must contain keys:
            - 'batch' (bool): Whether batch mode
            - 'input' (str): Input directory for batch mode, full file path for single file mode
            - 'output' (str): Output directory for batch mode, output file path for single file mode
        keep_active (bool): If False, quit the Word process after conversion.
    """
    import win32com.client  # only installed on Windows

    word = win32com.client.Dispatch("Word.Application")
    try:
        if paths["batch"]:
            failed = []
            # Only .doc files, so that converting a folder twice leaves the .docx files alone.
            for doc_path in tqdm(sorted(Path(paths["input"]).glob("[!~]*.doc"))):
                try:
                    convert_one(word, doc_path, Path(paths["output"]) / f"{doc_path.stem}.docx")
                except Exception as error:  # one bad file shouldn't stop the rest
                    failed.append(f"{doc_path.name} ({error})")
            if failed:
                raise RuntimeError("Could not convert: " + ", ".join(failed))
        else:
            with tqdm(total=1) as pbar:
                convert_one(word, Path(paths["input"]), Path(paths["output"]))
                pbar.update(1)
    finally:
        # Close Word even if something went wrong, unless asked to keep it open.
        if not keep_active:
            word.Quit()


def libreoffice(paths):
    """Convert with LibreOffice, for systems where Word doesn't run."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError(
            "Microsoft Word doesn't run on this system, so doc2docx uses LibreOffice"
            " instead. Install it (for example, apt install libreoffice-writer) and"
            " try again."
        )

    if paths["batch"]:
        docs = sorted(Path(paths["input"]).glob("[!~]*.[dD][oO][cC]"))
        targets = [Path(paths["output"]) / f"{doc.stem}.docx" for doc in docs]
    else:
        docs, targets = [Path(paths["input"])], [Path(paths["output"])]

    failed = []
    with tempfile.TemporaryDirectory() as temp:
        for doc, target in tqdm(list(zip(docs, targets))):
            # Its own profile folder, so this works while LibreOffice is already open.
            result = subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={(Path(temp) / 'profile').as_uri()}",
                    "--headless",
                    "--convert-to",
                    "docx",
                    "--outdir",
                    temp,
                    str(doc),
                ],
                capture_output=True,
                text=True,
            )
            # LibreOffice reports success even when it couldn't read the file.
            made = Path(temp) / f"{doc.stem}.docx"
            if made.exists():
                shutil.move(str(made), str(target))
            else:
                failed.append(f"{doc.name} ({(result.stderr or result.stdout).strip()})")
    if failed:
        raise RuntimeError("Could not convert: " + ", ".join(failed))


def macos(paths, keep_active):
    script = (Path(__file__).parent / "convert.jxa").resolve()
    cmd = [
        "/usr/bin/osascript",
        "-l",
        "JavaScript",
        str(script),
        str(paths["input"]),
        str(paths["output"]),
        str(keep_active).lower(),
    ]

    def run(cmd):
        process = subprocess.Popen(cmd, stderr=subprocess.PIPE)
        while True:
            line = process.stderr.readline().rstrip()
            if not line:
                break
            yield line.decode("utf-8")

    total = len(list(Path(paths["input"]).glob("*.doc*"))) if paths["batch"] else 1
    pbar = tqdm(total=total)
    for line in run(cmd):
        try:
            msg = json.loads(line)
        except ValueError:
            continue
        if msg["result"] == "success":
            pbar.update(1)
        elif msg["result"] == "error":
            print(msg)
            sys.exit(1)


def resolve_paths(input_path, output_path):
    input_path = Path(input_path).resolve()
    output_path = Path(output_path).resolve() if output_path else None
    output = {}
    if input_path.is_dir():
        output["batch"] = True
        output["input"] = str(input_path)
        if output_path:
            assert output_path.is_dir()
        else:
            output_path = str(input_path)
    else:
        output["batch"] = False
        assert str(input_path).endswith((".doc", ".DOC"))
        output["input"] = str(input_path)
        if output_path and output_path.is_dir():
            output_path = str(output_path / f"{str(input_path.stem)}.docx")
        elif output_path:
            assert str(output_path).endswith(".docx")
        else:
            output_path = str(input_path.parent / f"{str(input_path.stem)}.docx")
    output["output"] = output_path
    return output


def convert(input_path, output_path=None, keep_active=False):
    """
    Convert a .doc file, or every .doc file in a folder, to .docx.

    Args:
        input_path: The .doc file or the folder to convert.
        output_path: A .docx file name, or a folder that already exists. If you leave it
            out, the new files go next to the originals.
        keep_active: Leave Word open afterwards.
    """
    paths = resolve_paths(input_path, output_path)
    if sys.platform == "darwin":
        return macos(paths, keep_active)
    elif sys.platform == "win32":
        return windows(paths, keep_active)
    else:
        return libreoffice(paths)


def cli():
    import argparse
    import textwrap

    if "--version" in sys.argv:
        print(__version__)
        sys.exit(0)

    description = textwrap.dedent(
        """
    Example Usage:

    Convert single doc file in-place from myfile.doc to myfile.docx:
        doc2docx myfile.doc

    Batch convert doc folder in-place. Output docx files will go in the same folder:
        doc2docx myfolder/

    Convert single doc file with explicit output filepath:
        doc2docx input.doc output.docx

    Convert single doc file and output to a different explicit folder:
        doc2docx input.doc output_dir/

    Batch convert doc folder. Output docx files will go to a different explicit folder:
        doc2docx input_dir/ output_dir/
    """,
    )

    def formatter_class(prog):
        return argparse.RawDescriptionHelpFormatter(prog, max_help_position=32)

    parser = argparse.ArgumentParser(
        description=description,
        formatter_class=formatter_class,
    )
    parser.add_argument(
        "input",
        help=(
            "input file or folder. batch converts entire folder or convert single file"
        ),
    )
    parser.add_argument("output", nargs="?", help="output file or folder")
    parser.add_argument(
        "--keep-active",
        action="store_true",
        default=False,
        help="prevent closing word after conversion",
    )
    parser.add_argument(
        "--version",
        action="store_true",
        default=False,
        help="display version and exit",
    )

    if len(sys.argv) == 1:
        parser.print_help()
        sys.exit(0)
    else:
        args = parser.parse_args()

    convert(args.input, args.output, args.keep_active)
