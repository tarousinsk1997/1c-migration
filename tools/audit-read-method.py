import sys,re
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8")
root=Path("C:/gitlab-repos/1c-bsl-indexer/profiles/buh/dump")
for spec in sys.argv[1:]:
 rel,name=spec.rsplit(":",1); t=(root/rel).read_text(encoding="utf-8-sig")
 m=re.search(r"^\s*(?:Процедура|Функция)\s+"+re.escape(name)+r"\s*\(",t,re.M|re.I)
 if not m: print("NOT FOUND",spec);continue
 e=re.search(r"^\s*(?:КонецПроцедуры|КонецФункции)",t[m.end():],re.M|re.I)
 b=t[m.start():m.end()+e.end()]
 print("\n",spec,"line",t[:m.start()].count("\n")+1,"\n",b)
