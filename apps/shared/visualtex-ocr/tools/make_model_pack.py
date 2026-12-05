#!/usr/bin/env python3
"""Build the VisualTeX OCR model pack (see src/service/pack.rs).

    python3 tools/make_model_pack.py MATHCRAFT_HOME OUT_DIR

MATHCRAFT_HOME holds the four upstream model folders (the MathCraft-Models v2.0.0 release zips
unpacked). Every file is checked against the crate's manifest (parsed from src/models.rs), so
the pack always matches what `install_pack` accepts. The zip is deterministic: pack.json first,
then the files in sorted order, fixed timestamps (1980-01-01), fixed permissions, deflate level 9
(the bytes can only change with the zlib version). Prints the zip's sha256 and size.
"""

import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

PACK_FORMAT = 1
PACK_NAME = "VisualTeX-OCR-MathCraft-int8"
PACK_VERSION = 1
FIXED_TIME = (1980, 1, 1, 0, 0, 0)


def crate_manifest():
    src = (Path(__file__).resolve().parent.parent / "src" / "models.rs").read_text(encoding="utf-8")
    consts = dict(re.findall(r'pub const (\w+): &str = "([^"]*)";', src))
    models = []
    for block in re.findall(r"ModelSpec \{(.*?)\n    \},", src, re.S):
        id_expr = re.search(r"id: (\w+),", block).group(1)
        version = re.search(r'version: "([^"]+)"', block).group(1)
        files = re.findall(r'\("([^"]+)", "([0-9a-f]{64})"\)', block)
        models.append((consts[id_expr], version, files))
    if len(models) != 4:
        sys.exit(f"could not parse the 4 models from src/models.rs (got {len(models)})")
    return consts, models


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    home, out_dir = Path(sys.argv[1]), Path(sys.argv[2])
    consts, models = crate_manifest()
    license_name, license_sha = consts["MODEL_LICENSE_FILE"], consts["MODEL_LICENSE_SHA256"]

    entries = []  # (arcname, path)
    manifest_models = []
    for model_id, version, files in models:
        folder = home / model_id
        expected = dict(files)
        expected[license_name] = license_sha
        present = sorted(p.name for p in folder.iterdir()) if folder.is_dir() else []
        extra = sorted(set(present) - set(expected))
        missing = sorted(set(expected) - set(present))
        if extra or missing:
            sys.exit(f"{folder}: missing {missing}, unexpected {extra}")
        listed = []
        for name in sorted(expected):
            path = folder / name
            if path.is_symlink() or not path.is_file():
                sys.exit(f"{path}: not a regular file")
            digest = sha256(path)
            if digest != expected[name]:
                sys.exit(f"{path}: sha256 {digest}, the crate expects {expected[name]}")
            listed.append({"path": name, "sha256": digest, "size": path.stat().st_size})
            entries.append((f"{model_id}/{name}", path))
        manifest_models.append({"id": model_id, "version": version, "files": listed})

    manifest = {
        "format": PACK_FORMAT,
        "name": PACK_NAME,
        "version": PACK_VERSION,
        "upstream": {
            "repository": "https://github.com/SakuraMathcraft/MathCraft-Models",
            "release": consts["UPSTREAM_RELEASE"],
            "manifest": "mathcraft_ocr/manifests/models.v2.json",
            "package": consts["UPSTREAM_PACKAGE"],
            "commit": consts["UPSTREAM_COMMIT"],
        },
        "models": manifest_models,
    }
    manifest_bytes = (json.dumps(manifest, indent=2, ensure_ascii=False) + "\n").encode("utf-8")

    out_dir.mkdir(parents=True, exist_ok=True)
    zip_path = out_dir / f"{PACK_NAME}-v{PACK_VERSION}.zip"
    tmp = zip_path.with_suffix(".zip.tmp")

    def info(name):
        zi = zipfile.ZipInfo(name, date_time=FIXED_TIME)
        zi.compress_type = zipfile.ZIP_DEFLATED
        zi.create_system = 3
        zi.external_attr = 0o100644 << 16
        return zi

    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        z.writestr(info("pack.json"), manifest_bytes, compresslevel=9)
        for arcname, path in sorted(entries):
            z.writestr(info(arcname), path.read_bytes(), compresslevel=9)
    tmp.replace(zip_path)
    (out_dir / "pack.json").write_bytes(manifest_bytes)
    digest = sha256(zip_path)
    size = zip_path.stat().st_size
    (out_dir / f"{zip_path.name}.sha256").write_text(f"{digest}  {zip_path.name}\n")
    print(f"{zip_path}\nsha256 {digest}\nsize   {size}")


if __name__ == "__main__":
    main()
