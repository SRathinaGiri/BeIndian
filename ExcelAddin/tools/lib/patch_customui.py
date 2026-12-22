"""Replace the ribbon parts inside built .xlsm/.xlam packages with the repo's src/customUI.

Excel's SaveAs keeps whatever customUI the base workbook had, so ribbon edits in the repo
are written into the packages here. Only images referenced by the .rels file are added.

Usage: python -I patch_customui.py <repo_root> <package> [<package> ...]
"""
from __future__ import annotations

import re
import shutil
import sys
import xml.dom.minidom
import zipfile
from pathlib import Path


def main() -> None:
    repo = Path(sys.argv[1])
    cu = repo / "src" / "customUI"
    ui_xml = (cu / "customUI14.xml").read_bytes()
    rels = (cu / "_rels" / "customUI14.xml.rels").read_bytes()
    xml.dom.minidom.parseString(ui_xml)   # fail before touching packages if the XML is broken
    xml.dom.minidom.parseString(rels)

    parts = {"customUI/customUI14.xml": ui_xml, "customUI/_rels/customUI14.xml.rels": rels}
    for target in re.findall(r'Target="images/([^"]+)"', rels.decode("utf-8")):
        img = cu / "images" / target
        if not img.exists():
            raise SystemExit(f"Ribbon image referenced but missing: {img}")
        parts[f"customUI/images/{target}"] = img.read_bytes()

    for pkg in map(Path, sys.argv[2:]):
        tmp = pkg.with_name(pkg.name + ".tmp")
        with zipfile.ZipFile(pkg) as zin:
            names = zin.namelist()
            if "customUI/customUI14.xml" not in names:
                raise SystemExit(f"{pkg.name}: base workbook has no customUI14.xml; expected an existing BeIndian build")
            changed = zin.read("customUI/customUI14.xml").replace(b"\r\n", b"\n").strip() != ui_xml.replace(b"\r\n", b"\n").strip()
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for n in names:
                    zout.writestr(zin.getinfo(n), parts[n] if n in parts else zin.read(n))
                added = [n for n in parts if n not in names]
                for n in added:
                    zout.writestr(n, parts[n])
        shutil.move(tmp, pkg)
        print(f"{pkg.name}: ribbon {'updated' if changed else 'unchanged'}; images added: {len(added)}")


if __name__ == "__main__":
    main()
