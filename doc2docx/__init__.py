import json
import subprocess
import sys
from importlib.metadata import version
from pathlib import Path
import win32com.client

from tqdm.auto import tqdm

__version__ = version(__package__)

def convert_one(word_app, input_path, output_path, timeout=30):
    """
    Convert a single .doc file to .docx using the Word application.

    Args:
        word_app: COM object of Word.Application (already started).
        input_path (Path): Path to the source .doc file (must exist).
        output_path (Path): Path to the target .docx file (parent directory must exist).
        timeout (int): Optional, timeout for opening the document (seconds), default 30 seconds

    Returns:
        bool: Returns True if conversion succeeds, False if it fails.
    """
    doc = None
    try:
        # Open the document
        doc = word_app.Documents.Open(str(input_path))
        # Save as .docx (wdFormatDocumentDefault = 16)
        doc.SaveAs(str(output_path), FileFormat=16)
        return True
    except Exception as e:
        # Can log here, e.g. logging.error(f"Conversion failed {input_path} -> {output_path}: {e}")
        return False
    finally:
        # Ensure the document is closed (if opened)
        if doc is not None:
            try:
                doc.Close(0)  # wdDoNotSaveChanges
            except Exception:
                pass  # Ignore close failure to avoid masking the original exception

def windows(paths, keep_active):
    """
    Args:
        paths (dict): Must contain keys:
            - 'batch' (bool): Whether batch mode
            - 'input' (str): Input directory for batch mode, full file path for single file mode
            - 'output' (str): Output directory for batch mode, output file path for single file mode (if directory, filename is auto-appended)
        keep_active (bool): If False, quit the Word process after conversion.
    """
    # Start the Word application
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False   # Recommended to run in background

    try:
        if paths["batch"]:
            # ---- Batch mode ----
            input_dir = Path(paths["input"])
            output_dir = Path(paths["output"])
            output_dir.mkdir(parents=True, exist_ok=True)  # Ensure the output directory exists

            # Collect all eligible .doc files (excluding temporary files)
            doc_files = list(input_dir.glob("[!~]*.doc"))
            # Progress bar
            for doc_path in tqdm(doc_files, desc="Batch conversion"):
                out_path = output_dir / f"{doc_path.stem}.docx"
                success = convert_one(word, doc_path, out_path)
                if not success:
                    # Can log failure info here, or print a warning
                    print(f"Warning: conversion failed {doc_path.name}")
        else:
            # ---- Single file mode ----
            in_path = Path(paths["input"]).resolve()
            out_path = Path(paths["output"]).resolve()

            # If the output path is a directory, auto-complete the filename
            if out_path.is_dir():
                out_path = out_path / f"{in_path.stem}.docx"

            # Single file mode progress bar (displayed only once)
            with tqdm(total=1, desc="Converting single file") as pbar:
                success = convert_one(word, in_path, out_path)
                if success:
                    pbar.update(1)
                else:
                    print("Conversion failed, please check the log or file validity.")

    finally:
        # Regardless of whether an exception occurs, quit Word if not needed to keep active
        if not keep_active:
            word.Quit()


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
    paths = resolve_paths(input_path, output_path)
    if sys.platform == "darwin":
        return macos(paths, keep_active)
    elif sys.platform == "win32":
        return windows(paths, keep_active)
    else:
        raise NotImplementedError(
            (
                "doc2docx is not implemented for linux as it requires Microsoft Word to"
                " be installed"
            ),
        )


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
        doc2docx input.doc output.doc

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
