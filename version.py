"""App version number, MAJOR.MINOR.PATCH, with odometer-style rollover.

Each digit goes 0-9, then wraps to 0 and carries one place to the left:
    1.0.8 -> 1.0.9 -> 1.1.0 -> ... -> 1.9.9 -> 2.0.0

Check the current version (does not change anything):
    python version.py

Bump it for each change:
    python version.py bump     (or: python version.py --bump)
"""
import os
import re
import sys

APP_VERSION = "1.5.5"

_VERSION_LINE = re.compile(r'^APP_VERSION = "[^"]*"', re.MULTILINE)


def parse(version: str) -> list[int]:
    match = re.fullmatch(r"(\d+)\.(\d+)\.(\d+)", version.strip())
    if not match:
        raise ValueError(f"version must look like 1.0.0, got {version!r}")
    return [int(part) for part in match.groups()]


def bump(version: str) -> str:
    digits = parse(version)
    digits[2] += 1
    # Carry from the right. The major number has no limit, so it is not wrapped.
    for i in (2, 1):
        if digits[i] == 10:
            digits[i] = 0
            digits[i - 1] += 1
    return ".".join(str(d) for d in digits)


def write_bump() -> str:
    """Bump APP_VERSION in this file and return the new version."""
    new = bump(APP_VERSION)
    path = os.path.abspath(__file__)
    with open(path, encoding="utf-8") as fh:
        source = fh.read()
    updated, count = _VERSION_LINE.subn(f'APP_VERSION = "{new}"', source, count=1)
    if count != 1:
        raise RuntimeError("could not find the APP_VERSION line to update")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(updated)
    return new


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] in ("bump", "--bump"):
        print(write_bump())
    else:
        print(APP_VERSION)
