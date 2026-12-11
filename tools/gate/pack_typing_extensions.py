"""Pack the tools interpreter's typing_extensions for offline pip resolution."""

import base64
import csv
import hashlib
from importlib.metadata import distribution
import io
from pathlib import Path
import sys
import zipfile


def pack(destination: Path) -> None:
    dependency = distribution("typing-extensions")
    site = Path(dependency.locate_file(""))
    name = f"typing_extensions-{dependency.version}"
    info = site / f"{name}.dist-info"
    files = [site / "typing_extensions.py", info / "METADATA", info / "WHEEL"]
    files.extend(path for path in info.rglob("LICENSE*") if path.is_file())

    record = io.StringIO()
    rows = csv.writer(record)
    with zipfile.ZipFile(destination / f"{name}-py3-none-any.whl", "w", zipfile.ZIP_DEFLATED) as wheel:
        for path in files:
            member = path.relative_to(site).as_posix()
            data = path.read_bytes()
            wheel.writestr(member, data)
            digest = base64.urlsafe_b64encode(hashlib.sha256(data).digest()).decode().rstrip("=")
            rows.writerow((member, f"sha256={digest}", len(data)))
        member = f"{info.name}/RECORD"
        rows.writerow((member, "", ""))
        wheel.writestr(member, record.getvalue())


if __name__ == "__main__":
    pack(Path(sys.argv[1]))
