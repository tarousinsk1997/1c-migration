"""Read-only static inventory. Conservative call graph; not a BSL interpreter."""
from pathlib import Path
import re, json, csv, collections, sys, xml.etree.ElementTree as ET

BASE = Path('C:/gitlab-repos/1c-bsl-indexer/profiles/buh/dump')
EXT = Path('C:/gitlab-repos/buh_migration/Extention')
OUT = Path(__file__).resolve().parents[1] / 'reports/loading-handlers-20260921'
OUT.mkdir(parents=True, exist_ok=True)
classes = ['Catalogs','Documents','ChartsOfAccounts','ChartsOfCharacteristicTypes',
           'ChartsOfCalculationTypes','ExchangePlans','BusinessProcesses','Tasks',
           'InformationRegisters','AccumulationRegisters','AccountingRegisters',
           'CalculationRegisters','Constants','Sequences','CommonModules']
events = {'передзаписью','призаписи','передудалением','приудалении','обработкапроведения',
          'обработкаудаленияпроведения','приустановкеновогокода','приустановкеновогономера',
          'обработкапроверкизаполнения','обработказаполнения','прикопировании',
          'beforewrite','onwrite','beforedelete','ondelete','posting','undoposting',
          'onsetnewcode','onsetnewnumber','fillcheckprocessing','filling','oncopy'}
rxdef = re.compile(r'^\s*(?:Процедура|Функция|Procedure|Function)\s+(\w+)\s*\(', re.M|re.I)
rxend = re.compile(r'^\s*(?:КонецПроцедуры|КонецФункции|EndProcedure|EndFunction)\b', re.M|re.I)
rxcall = re.compile(r'(?<![\w.])([\w]+(?:\s*\.\s*\w+)*)\s*\(',re.I)
rxcreate = re.compile(r'(?<!\w)(СоздатьЭлемент|СоздатьГруппу|СоздатьДокумент|СоздатьУзел|СоздатьЗадачу|СоздатьБизнесПроцесс|СоздатьСчет|CreateItem|CreateFolder|CreateDocument|CreateNode|CreateAccount|CreateTask|CreateBusinessProcess)\s*\(',re.I)
def strip_code(s):
    # Retain newlines and positions, remove strings/comments before call scanning.
    return re.sub(r'"(?:""|[^"\n]|\n\s*\|)*"|//[^\n]*', lambda m:'\n'*m[0].count('\n'),s)
def guard(s):
    code=strip_code(s)
    m=re.search(r'(?:Если|If)\s+(?:\w+\.)?(?:ОбменДанными\.Загрузка|DataExchange.Load)\s+(?:Тогда|Then)\s*(?:Возврат|Return)\s*;',code,re.I)
    if not m:return False
    # Flag only a direct unconditional guard near the beginning, before calls.
    prefix=code[:m.start()]
    return not rxcall.search(prefix) and not re.search(r'\b(?:Если|If|Для|For|Попытка|Try)\b',prefix,re.I)
methods={}; modules={}; lookup=collections.defaultdict(list); module_names=collections.defaultdict(list)
for layer,root in [('base',BASE),('extension',EXT)]:
    for cls in classes:
        for p in (root/cls).glob('*/Ext/*.bsl'):
            rel=p.relative_to(root).as_posix(); text=p.read_text(encoding='utf-8-sig')
            modules[(layer,rel)]=text
            module_names[(cls,p.parent.parent.name)].append((layer,rel))
            starts=list(rxdef.finditer(text))
            for ix,m in enumerate(starts):
                e=rxend.search(text,m.end())
                if not e:continue
                body=text[m.end():e.start()]
                # Drop parameters through end of signature.
                body=body[body.find(')')+1:]
                ann=text[(starts[ix-1].end() if ix else 0):m.start()].splitlines()[-8:]
                annotation='\n'.join(x for x in ann if x.lstrip().startswith('&'))
                ident=f'{layer}:{rel}:{m[1]}'
                methods[ident]={'layer':layer,'path':str(p),'relative':rel,'name':m[1],
                    'line':text.count('\n',0,m.start())+1,'body':body,'code':strip_code(body),
                    'annotation':annotation,'guard':guard(body),'class':cls,
                    'object':p.parent.parent.name,'module':p.name}
                lookup[(layer,rel,m[1].lower())].append(ident)

# Include interceptors with a different procedure name in conservative dispatch.
# Keep the base implementation as a candidate: Around may call ContinueCall.
for ident,d in methods.items():
    target=re.search(r'&(?:Перед|После|Вместо|ИзменениеИКонтроль|Before|After|Around)\s*\(\s*"([^"]+)"',d['annotation'],re.I)
    if target:
        key=(d['layer'],d['relative'],target[1].lower())
        if ident not in lookup[key]: lookup[key].append(ident)

def resolve_module(cls,obj,name,module='Module.bsl'):
    out=[]
    for layer,rel in module_names.get((cls,obj),[]):
        if rel.endswith('/'+module):out+=lookup.get((layer,rel,name.lower()),[])
    return out
manager_classes={'Справочники':'Catalogs','Документы':'Documents','ПланыОбмена':'ExchangePlans',
 'РегистрыСведений':'InformationRegisters','РегистрыНакопления':'AccumulationRegisters',
 'ПланыСчетов':'ChartsOfAccounts','ПланыВидовХарактеристик':'ChartsOfCharacteristicTypes',
 'РегистрыБухгалтерии':'AccountingRegisters','ПланыВидовРасчета':'ChartsOfCalculationTypes'}
edges=collections.defaultdict(set); unresolved=collections.defaultdict(set)
for ident,d in methods.items():
    for m in rxcall.finditer(d['code']):
        parts=[x.strip() for x in m[1].split('.')]; found=[]
        if len(parts)==1:
            for layer in ('base','extension'): found+=lookup.get((layer,d['relative'],parts[0].lower()),[])
        elif len(parts)==2:found=resolve_module('CommonModules',parts[0],parts[1])
        elif len(parts)==3 and parts[0] in manager_classes:
            found=resolve_module(manager_classes[parts[0]],parts[1],parts[2],'ManagerModule.bsl')
        edges[ident].update(found)
        if not found and (len(parts)>1 or parts[0].lower() in ('выполнить','execute','вычислить','eval')):
            unresolved[ident].add(m[1])

roots={}; subscriptions=[]
for ident,d in methods.items():
    target=re.search(r'&(?:Перед|После|Вместо|Before|After|Around)\s*\(\s*"([^"]+)"',d['annotation'],re.I)
    ev=target[1].lower() if target else d['name'].lower()
    if d['module'] in ('ObjectModule.bsl','RecordSetModule.bsl','ValueManagerModule.bsl') and ev in events:
        roots[ident]=ev
for layer,root in [('base',BASE),('extension',EXT)]:
    for p in (root/'EventSubscriptions').glob('*.xml'):
        x=ET.parse(p).getroot(); fields={e.tag.split('}')[-1]:(e.text or '') for e in x.iter() if e.tag.split('}')[-1] in ('Event','Handler','ObjectBelonging')}
        handler=fields.get('Handler',''); ev=fields.get('Event','')
        subscriptions.append({'layer':layer,'file':str(p),'event':ev,'handler':handler,'belonging':fields.get('ObjectBelonging','')})
        parts=handler.split('.')
        if len(parts)==3 and ev.lower() in events:
            for ident in resolve_module('CommonModules',parts[1],parts[2]): roots[ident]=ev

rows=[]; sinkrows=[]
for ident,event in roots.items():
    d=methods[ident]; visited=set(); queue=collections.deque([(ident,[ident])]); found=[]
    # A top-level load guard ends the root; other callee guards are not propagated,
    # since a newly created object need not inherit Load from the source.
    if not d['guard']:
        while queue:
            node,chain=queue.popleft()
            if node in visited:continue
            visited.add(node); v=methods[node]
            hits=list(rxcreate.finditer(v['code']))
            if hits:
                found.append(node)
                sinkrows.append({'root':ident,'sink':node,'sink_line':v['line'],
                    'chain':' -> '.join(chain),'creation_calls':','.join(sorted(set(m[1] for m in hits))),
                    'sink_has_guard':v['guard']})
            for n in edges[node]-visited:queue.append((n,chain+[n]))
    rows.append({'id':ident,'layer':d['layer'],'path':d['path'],'line':d['line'],'event':event,
                 'annotation':d['annotation'],'early_load_return':d['guard'],
                 'mentions_load':bool(re.search(r'ОбменДанными\.Загрузка|DataExchange.Load',d['code'],re.I)),
                 'reachable_methods':len(visited),'creation_sinks':len(found),
                 'unresolved_calls':'; '.join(sorted(unresolved[ident]))})

def save_csv(name,rows):
    with (OUT/name).open('w',encoding='utf-8-sig',newline='') as f:
        if rows:
            w=csv.DictWriter(f,fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
save_csv('handlers.csv',rows); save_csv('creation-paths.csv',sinkrows); save_csv('subscriptions.csv',subscriptions)
save_csv('write-handlers.csv',[r for r in rows if r['event'].lower() in ('передзаписью','призаписи','beforewrite','onwrite')])
summary={'modules':len(modules),'methods':len(methods),'handlers':len(rows),'subscriptions':len(subscriptions),
         'guarded_roots':sum(r['early_load_return'] for r in rows),'roots_with_creation':sum(r['creation_sinks']>0 for r in rows),
         'creation_paths':len(sinkrows),'extension_handlers':sum(r['layer']=='extension' for r in rows)}
(OUT/'summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
# Full source snippets for manual review of candidate roots/sinks only.
interesting={r['id'] for r in rows if not r['early_load_return']}
interesting.update(r['sink'] for r in sinkrows)
if '--include-source' in sys.argv:
    (OUT/'review.json').write_text(json.dumps({k:methods[k] for k in interesting},ensure_ascii=False),encoding='utf-8')
print(json.dumps(summary,ensure_ascii=False))
