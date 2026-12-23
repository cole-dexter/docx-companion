"""Normalize container metadata only. Wheel content comes from the sdist build."""

import gzip
import os
import sys
import tarfile
from pathlib import Path

source = Path(sys.argv[1])
tmp = source.with_suffix(".tmp")
stamp = int(os.environ["SOURCE_DATE_EPOCH"])
with tarfile.open(source) as src, tmp.open("wb") as out:
    with gzip.GzipFile(filename="", fileobj=out, mode="wb", mtime=stamp) as zipped:
        with tarfile.open(fileobj=zipped, mode="w") as dst:
            for item in sorted(src, key=lambda entry: entry.name):
                item.mtime = stamp
                item.uid = item.gid = 0
                item.uname = item.gname = ""
                item.mode = 0o755 if item.isdir() else 0o644
                item.pax_headers = {}
                dst.addfile(item, src.extractfile(item) if item.isfile() else None)
tmp.replace(source)
