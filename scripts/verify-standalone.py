import re
import subprocess
import sys
import tempfile
import tomllib

from pathlib import Path
from PyInstaller.archive.readers import CArchiveReader


ROOT = Path(__file__).resolve().parents[1]


def verify_version(executable):
    metadata = tomllib.loads(
        (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    )

    expected = metadata["project"]["version"]

    with tempfile.TemporaryDirectory() as workdir:
        subprocess.run(
            [str(executable), "--help"],
            cwd=workdir,
            check=True,
        )

        output = subprocess.check_output(
            [str(executable), "--version"],
            cwd=workdir,
            text=True,
        )

    print(output)

    match = re.search(r"py2saber\s+v(\S+)", output)

    assert match, "Could not extract executable version"

    actual = match.group(1)

    assert actual == expected, (
        f"Expected version {expected}, got {actual}"
    )

    print(f"Executable version verified: {actual}")


def verify_resources(executable):
    archive = CArchiveReader(str(executable))

    source = ROOT / "py2saber" / "OpenCore_OEM"

    expected = {
        f.name: f.read_bytes()
        for f in source.glob("*.RAW")
    }

    embedded = {}

    for name in archive.toc:
        normalized = name.replace("\\", "/")

        if (
            normalized.startswith("OpenCore_OEM/")
            and normalized.endswith(".RAW")
        ):
            filename = normalized.split("/")[-1]
            embedded[filename] = archive.extract(name)

    assert expected, "No OEM resources found in repository"

    assert expected.keys() == embedded.keys(), (
        f"Missing: {expected.keys() - embedded.keys()}, "
        f"Unexpected: {embedded.keys() - expected.keys()}"
    )

    for filename in sorted(expected):
        assert expected[filename] == embedded[filename], (
            f"Resource content mismatch: {filename}"
        )

        print(f"OK: {filename} ({len(embedded[filename])} bytes)")

    print(f"All {len(expected)} embedded OEM resources verified.")


def main():
    if len(sys.argv) != 2:
        raise SystemExit(
            "Usage: verify-standalone.py <executable>"
        )

    executable = Path(sys.argv[1]).resolve()

    if not executable.is_file():
        raise SystemExit(f"Executable not found: {executable}")

    verify_version(executable)
    verify_resources(executable)

    print("All standalone executable checks passed.")


if __name__ == "__main__":
    main()