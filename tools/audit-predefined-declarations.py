"""Audit source predefined objects against typical + native extension declarations."""
from pathlib import Path
import csv
import io
import json
import xml.etree.ElementTree as E

BASE = Path("C:/gitlab-repos/buh_migration")
ROOT = Path(__file__).resolve().parents[1]
NS = "{http://v8.1c.ru/8.3/xcf/predef}"

def items(path):
    if not path.exists():
        return {}
    return {n.findtext(NS + "Name"): n for n in E.parse(path).iter(NS + "Item")}

rows = []
for path in sorted((BASE / "sources/custom-all").rglob("Predefined.xml")):
    rel = path.relative_to(BASE / "sources/custom-all")
    source = items(path)
    typical = items(BASE / "sources/typical-all" / rel)
    extension = items(BASE / "Extention" / rel)
    native = {k for k, v in extension.items() if v.findtext(NS + "ExtensionState") in (None, "Native")}
    for name in sorted(source):
        declaration = "typical" if name in typical else "extension-native" if name in native else "MISSING"
        rows.append(dict(metadataType=".".join(rel.parts[:2]), predefinedName=name, declaration=declaration))

archive_only = []
archive_differences = []
archive = BASE / "sources/all-sources-01092026"
for path in sorted(archive.rglob("Predefined.xml")):
    if "custom" not in path.parts:
        continue
    rel = Path(*path.parts[path.parts.index("custom") + 1:])
    source = items(path)
    current = BASE / "sources/custom-all" / rel
    if current.exists():
        if set(source) != set(items(current)):
            archive_differences.append(str(rel))
    else:
        typical = items(archive / "typical/typical" / rel)
        archive_only.append(dict(type=".".join(rel.parts[:2]), sourceCount=len(source),
                                 matchesArchivedTypical=set(source) == set(typical)))

output = io.StringIO(newline="")
writer = csv.DictWriter(output, fieldnames=["metadataType", "predefinedName", "declaration"])
writer.writeheader()
writer.writerows(rows)
(ROOT / "docs/PREDEFINED-DECLARATIONS-20261009.csv").write_bytes(b"\xef\xbb\xbf" + output.getvalue().encode("utf-8"))
summary = dict(types=len({r["metadataType"] for r in rows}), objects=len(rows),
               extensionNative=sum(r["declaration"] == "extension-native" for r in rows),
               missing=[r for r in rows if r["declaration"] == "MISSING"],
               archiveOnly=archive_only, archiveDifferences=archive_differences,
               calculationCharts=len(list((BASE / "sources/custom-all/ChartsOfCalculationTypes").glob("*.xml"))))
print(json.dumps(summary, ensure_ascii=False, indent=2))
if summary["missing"] or archive_differences or any(not r["matchesArchivedTypical"] for r in archive_only):
    raise SystemExit(1)
