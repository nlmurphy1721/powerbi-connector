"""Build one renamed copy of the Blackbaud connector (.mez) per Blackbaud environment.

Power BI keeps one sign-in per connector "kind", so reaching several Blackbaud environments
(databases) at once needs one connector per environment, each with its own name. Power BI also
loads only one of several connectors that share any public ("shared") function name, so every
shared name gets the copy's code as well. This script does all of that from the repo's
Blackbaud/ folder, so nothing has to be renamed by hand after each change.

Secrets never come from the repo. Each copy reads client_id.txt, client_secret.txt and
subscription_key.txt from its own local secrets folder (see connector_copies.json).

Usage (from the repo root, or anywhere):
    python tools/build_connectors.py --secrets-root "<folder holding the secrets folders>" --out "<folder for .mez files>"
    python tools/build_connectors.py ... --only SNFTest      # build one copy
    python tools/build_connectors.py ... --check            # rename and verify only, write nothing
"""

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
DEFAULT_SOURCE = HERE.parent / "Blackbaud"
DEFAULT_CONFIG = HERE / "connector_copies.json"
SECRET_FILES = ["client_id.txt", "client_secret.txt", "subscription_key.txt"]

CONTENT_TYPES = (
    '<?xml version="1.0" encoding="utf-8"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="pq" ContentType="application/x-ms-m" />'
    '<Default Extension="pqm" ContentType="application/x-ms-m" />'
    '<Default Extension="png" ContentType="application/octet-stream" />'
    '<Default Extension="txt" ContentType="application/octet-stream" />'
    '<Default Extension="resx" ContentType="application/octet-stream" />'
    "</Types>"
)

SHARED_RE = re.compile(r"^[ \t]*shared[ \t]+([A-Za-z_][A-Za-z0-9_.]*)[ \t]*=", re.M)


def suffixed(name, code):
    """X.Contents -> X<code>.Contents (keeps the familiar .Contents ending); anything else -> X_<code>."""
    if name.endswith(".Contents"):
        return name[: -len(".Contents")] + code + ".Contents"
    return name + "_" + code


def word(name):
    """Regex for a whole M identifier (identifiers may contain dots, so a dot or word char must not touch it)."""
    return re.compile(r"(?<![\w.])" + re.escape(name) + r"(?![\w])")


def rename_pq(text, code):
    kind = "Blackbaud" + code
    # the data source kind, its record, publish record and icons
    text = text.replace("section Blackbaud;", f"section {kind};", 1)
    text = text.replace('[DataSource.Kind="Blackbaud", Publish="Blackbaud.Publish"]',
                        f'[DataSource.Kind="{kind}", Publish="{kind}.Publish"]', 1)
    text = re.sub(r"(?m)^Blackbaud = \[", f"{kind} = [", text, count=1)
    for member in ("Contents", "Publish", "Icons"):
        text = word("Blackbaud." + member).sub(f"{kind}.{member}", text)
    # every other shared name
    for name in sorted(set(SHARED_RE.findall(text)), key=len, reverse=True):
        if name.startswith(kind + "."):
            continue
        text = word(name).sub(suffixed(name, code), text)
    return text


def check_pq(text, code):
    kind = "Blackbaud" + code
    problems = []
    if f"section {kind};" not in text:
        problems.append("section name not renamed")
    if f'DataSource.Kind="{kind}"' not in text:
        problems.append("data source kind not renamed")
    for name in SHARED_RE.findall(text):
        if code not in name:
            problems.append(f"shared name without the copy code: {name}")
    return problems


def rename_resx(text, label):
    values = {
        "ConnectorName": f"Blackbaud - {label}",
        "ConnectorTooltip": f"Connect to Blackbaud: {label}",
        "DataSourceLabel": f"Blackbaud {label}",
    }
    for key, value in values.items():
        pattern = re.compile(r'(<data name="' + key + r'"[^>]*>\s*<value>)[^<]*(</value>)')
        text, n = pattern.subn(lambda m: m.group(1) + value + m.group(2), text, count=1)
        if n != 1:
            raise SystemExit(f"resources.resx: couldn't find {key}")
    return text


def compile_items(source):
    mproj = (source / "Blackbaud.mproj").read_text(encoding="utf-8-sig")
    return re.findall(r'<Compile Include="([^"]+)"', mproj)


def build(copy, source, secrets_root, out, check_only):
    code, label = copy["code"], copy["label"]
    kind = "Blackbaud" + code
    pq = rename_pq((source / "Blackbaud.pq").read_text(encoding="utf-8-sig"), code)
    problems = check_pq(pq, code)
    if problems:
        raise SystemExit(f"{code}: " + "; ".join(problems))
    resx = rename_resx((source / "resources.resx").read_text(encoding="utf-8-sig"), label)
    if check_only:
        print(f"{code}: OK ({len(SHARED_RE.findall(pq))} shared names carry {code})")
        return

    secrets_dir = Path(secrets_root) / copy["secrets_folder"]
    secrets = {}
    for name in SECRET_FILES:
        path = secrets_dir / name
        data = path.read_bytes() if path.exists() else b""
        if not data.lstrip(b"\xef\xbb\xbf").strip():
            raise SystemExit(f"{code}: {path} is missing or empty")
        secrets[name] = data

    out.mkdir(parents=True, exist_ok=True)
    target = out / f"{kind}.mez"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        for item in compile_items(source):
            if item == "Blackbaud.pq":
                z.writestr(f"{kind}.pq", pq.encode("utf-8"))
            elif item == "resources.resx":
                z.writestr("resources.resx", resx.encode("utf-8"))
            elif item in secrets:
                z.writestr(item, secrets[item])
            else:
                z.write(source / item, item)
    print(f"{code}: built {target}")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--source", type=Path, default=DEFAULT_SOURCE, help="the repo's Blackbaud folder")
    p.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    p.add_argument("--secrets-root", type=Path, help="folder that holds each copy's secrets folder")
    p.add_argument("--out", type=Path, help="where to write the .mez files")
    p.add_argument("--only", nargs="*", help="codes to build (default: all)")
    p.add_argument("--check", action="store_true", help="rename and verify only; write nothing")
    a = p.parse_args()
    if not a.check and (a.secrets_root is None or a.out is None):
        p.error("--secrets-root and --out are required unless --check is given")
    copies = json.loads(a.config.read_text(encoding="utf-8"))
    if a.only:
        copies = [c for c in copies if c["code"] in a.only]
    for copy in copies:
        build(copy, a.source, a.secrets_root, a.out, a.check)


if __name__ == "__main__":
    sys.exit(main())
