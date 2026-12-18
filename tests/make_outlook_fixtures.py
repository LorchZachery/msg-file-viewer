#!/usr/bin/env python3
"""Write small synthetic Outlook sample files into tests/fixtures/ (for demos, the MCP server tests and
directory test cases): budget.msg, winmail.dat, backup.pst, Archive.olm. Same builders as test_outlook.py."""
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import test_outlook as t  # noqa: E402

FILES = ["budget.msg", "winmail.dat", "backup.pst", "Archive.olm"]


def main():
    t.setUpModule()
    out = os.path.join(HERE, "fixtures")
    for name in FILES:
        shutil.copyfile(t.path(name), os.path.join(out, name))
        print(os.path.join("tests", "fixtures", name))


if __name__ == "__main__":
    main()
