#!/usr/bin/env python3
"""Build a temporary Fontconfig file for a headless macOS preview missing CJK text."""
import argparse
from pathlib import Path
import sys
from xml.etree import ElementTree as ET


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("folder", type=Path, help="new, temporary folder, e.g. ./qa/fonts")
    cli.add_argument("--dir", action="append", default=[], type=Path, help="additional local font directory")
    args = cli.parse_args()
    if sys.platform != "darwin":
        sys.exit("This fallback is specific to macOS.")
    where = args.folder.resolve()
    where.mkdir(parents=True, exist_ok=False)
    root = ET.Element("fontconfig")
    # The renderer may set HOME to a new profile. Resolve the actual paths first.
    dirs = args.dir + [Path.home() / "Library/Fonts", Path("/Library/Fonts"),
                       Path("/System/Library/Fonts/Supplemental")]
    assets = Path("/System/Library/AssetsV2")
    dirs += sorted(assets.glob("com_apple_MobileAsset_Font*/*.asset/AssetData"))
    dirs += [Path("/Applications/wpsoffice.app/Contents/Resources/office6/fonts")]
    for folder in dirs:
        if folder.is_dir():
            ET.SubElement(root, "dir").text = str(folder.resolve())
    ET.SubElement(root, "cachedir").text = str(where / "cache")
    for names, fallbacks in [
        (("SimSun", "宋体"), ("SimSong", "Songti SC")),
        (("SimHei", "黑体"), ("Hei", "STHeiti")),
        (("KaiTi", "楷体"), ("Kaiti SC", "Kai")),
        (("FangSong", "仿宋"), ("FangS-SC", "STFangsong", "Songti SC")),
        (("STZhongsong", "华文中宋"), ("Songti SC", "SimSong")),
        (("YouYuan", "幼圆"), ("Yuanti SC", "PingFang SC")),
        (("serif",), ("Times New Roman", "SimSong")),
        (("sans-serif",), ("Arial", "PingFang SC")),
    ]:
        for name in names:
            alias = ET.SubElement(root, "alias", binding="strong")
            ET.SubElement(alias, "family").text = name
            choices = ET.SubElement(alias, "accept")
            for family in fallbacks:
                ET.SubElement(choices, "family").text = family
    config = where / "fonts.conf"
    ET.ElementTree(root).write(config, encoding="utf-8", xml_declaration=True)
    print(config)


if __name__ == "__main__":
    main()
