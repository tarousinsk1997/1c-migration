"""Build the offline names used before 1C creates predefined data."""
import argparse
import json
from pathlib import Path
import xml.etree.ElementTree as ET

KINDS = {"Catalogs":"Справочники", "ChartsOfCharacteristicTypes":"ПланыВидовХарактеристик",
         "ChartsOfAccounts":"ПланыСчетов", "ChartsOfCalculationTypes":"ПланыВидовРасчета"}

def definitions(roots):
    classes = {name: {} for name in KINDS.values()}
    for root in roots:
        if not (root / "Configuration.xml").is_file():
            raise ValueError(f"Configuration.xml missing in {root}")
        for folder, name in KINDS.items():
            for path in sorted((root / folder).glob("*/Ext/Predefined.xml")):
                obj = path.parents[1].name
                items = classes[name].setdefault(obj, {})
                for item in ET.parse(path).findall(".//{*}Item"):
                    key = item.findtext("{*}Name")
                    if not key:
                        continue
                    value = dict(title=item.findtext("{*}Description", ""), folder=item.findtext("{*}IsFolder")=="true", id=item.attrib["id"])
                    if key in items and items[key] != value:
                        raise ValueError(f"Conflicting definitions for {name}.{obj}.{key}: {path}")
                    items[key] = value
    return classes

if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("provider", type=Path)
    p.add_argument("extensions", type=Path, nargs="*")
    p.add_argument("--out", type=Path, default=Path(__file__).resolve().parents[1] / "src/COMМиграторДанных/Templates/ОписаниеПредопределенных/Ext/Template.txt")
    args = p.parse_args()
    version = ET.parse(args.provider/"Configuration.xml").findtext(".//{*}Properties/{*}Version")
    if not version:
        raise ValueError("Missing provider version")
    payload = dict(version=version, classes=definitions([args.provider, *args.extensions]))
    args.out.write_text(json.dumps(payload, ensure_ascii=False, separators=(",", ":"),sort_keys=True), encoding="utf-8-sig")
