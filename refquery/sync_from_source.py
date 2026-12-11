"""Refresh DEA's embedded RefQuery copy from the RefQuery project.

Looks for a sibling folder named 'Project - refquery*' next to the DEA
project. If none is found (e.g. on a PC without the RefQuery source) the
committed copy is kept, so the build still works. Run by build.bat.
"""
import glob
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from __init__ import MODULES  # noqa: E402


def find_source():
    parent = os.path.dirname(os.path.dirname(HERE))
    for folder in sorted(glob.glob(os.path.join(parent, "Project - refquery*"))):
        if all(os.path.isfile(os.path.join(folder, m + ".py")) for m in MODULES):
            return folder
    return None


def main():
    src = find_source()
    if not src:
        print("RefQuery source not found next to DEA - keeping the committed copy.")
        return 0
    changed = 0
    for m in MODULES:
        a, b = os.path.join(src, m + ".py"), os.path.join(HERE, m + ".py")
        with open(a, "rb") as f:
            new = f.read()
        old = open(b, "rb").read() if os.path.isfile(b) else None
        if new != old:
            with open(b, "wb") as f:
                f.write(new)
            changed += 1
    print(f"RefQuery copy synced from {os.path.basename(src)}: {changed} file(s) updated.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
