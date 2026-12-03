"""Shared entry point after uv has prepared the isolated Python environment."""
from pathlib import Path
import importlib.metadata
import json
import runpy
import subprocess
import sys

from convert import find_pandoc, main


def report_environment() -> None:
    pandoc = find_pandoc(None)
    version = subprocess.check_output([str(pandoc), '--version'], text=True).splitlines()[0]
    print(json.dumps({
        'python': sys.version.split()[0],
        'python_docx': importlib.metadata.version('python-docx'),
        'pypandoc_binary': importlib.metadata.version('pypandoc-binary'),
        'pandoc': version,
        'pandoc_path': str(pandoc),
        'ready': True,
    }, ensure_ascii=False, indent=2))


def launch() -> None:
    if sys.argv[1:] == ['--setup']:
        report_environment()
    elif sys.argv[1:] == ['--test']:
        sys.argv = [sys.argv[0]]
        runpy.run_path(str(Path(__file__).parent / 'tests/test_conversion.py'), run_name='__main__')
    else:
        main()


if __name__ == '__main__':
    try:
        launch()
    except Exception as error:
        print('ERROR: ' + str(error), file=sys.stderr)
        sys.exit(1)
