"""Compare predefined account analytics in the source and delivered metadata.

Generates the reviewed, version-bound exceptions used by the migrator. No database
data is read. Native extension accounts retain their own predefined analytics.
"""
from pathlib import Path
import argparse
import csv
import io
import json
import xml.etree.ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--extension-repo', type=Path, default=Path('C:/gitlab-repos/buh_migration'))
parser.add_argument('--generate', action='store_true')
parser.add_argument('--verify-typical', type=Path, help='Additional native XML dump whose account analytics must match the reviewed baseline')
args = parser.parse_args()
BASE = args.extension_repo
NS = {'p': 'http://v8.1c.ru/8.3/xcf/predef'}

def items(path):
    if not path.exists():
        return {}
    return {n.findtext('p:Name', namespaces=NS): n for n in E.parse(path).iter()
            if n.tag.rsplit('}', 1)[-1] == 'Item'}

def kinds(node):
    return [n.attrib['name'] for n in node.findall('p:ExtDimensionTypes/p:ExtDimensionType', NS)]

rows, summaries = [], []
for chart in sorted((BASE / 'Extention/ChartsOfAccounts').glob('*.xml')):
    name = chart.stem
    rel = Path('ChartsOfAccounts') / name / 'Ext/Predefined.xml'
    source = items(BASE / 'sources/custom-all' / rel)
    typical = items(BASE / 'sources/typical-all' / rel)
    extension = items(BASE / 'Extention' / rel)
    target = dict(typical)
    for key, item in extension.items():
        if item.findtext('p:ExtensionState', namespaces=NS) in (None, 'Native'):
            target[key] = item
    count = 0
    order_changes = []
    for account, item in source.items():
        if account not in target:
            raise ValueError(f'Unmapped source account: {name}.{account}')
        expected = kinds(target[account])
        actual = kinds(item)
        if actual != expected and set(actual) == set(expected):
            order_changes.append(item.findtext('p:Code', namespaces=NS))
        for index, kind in enumerate(actual, 1):
            if kind not in expected:
                rows.append(dict(chart=name, account=account,
                                 code=item.findtext('p:Code', namespaces=NS),
                                 position=index, kind=kind.rsplit('.', 1)[-1],
                                 kindType='.'.join(kind.split('.')[:2]),
                                 sourcePredefined=True, targetPredefined=False))
                count += 1
    summaries.append(dict(chart=name, sourceAccounts=len(source), targetAccounts=len(target),
                          changedRows=count, orderOnly=order_changes))

output = ROOT / 'docs/ACCOUNT-PREDEFINED-ANALYTICS-20261009.csv'
text = io.StringIO(newline='')
writer = csv.DictWriter(text, fieldnames=list(rows[0]))
writer.writeheader()
writer.writerows(rows)
generated = ['// BEGIN GENERATED ACCOUNT ANALYTICS EXCEPTIONS',
             '// tools/audit-account-predefined.py; БП 3.0.203.24 + поставляемые расширения.']
for row in rows:
    key = '|'.join([row['chart'], row['account'], row['kind']])
    generated.append(f'\tКарта.Вставить("{key}", Истина);')
generated += ['// END GENERATED ACCOUNT ANALYTICS EXCEPTIONS']
block = '\n'.join(generated)
module = ROOT / 'src/COMМиграторДанных/Ext/ObjectModule.bsl'
content = module.read_text(encoding='utf-8-sig')
start = content.index('// BEGIN GENERATED ACCOUNT ANALYTICS EXCEPTIONS')
end = content.index('// END GENERATED ACCOUNT ANALYTICS EXCEPTIONS', start) + len('// END GENERATED ACCOUNT ANALYTICS EXCEPTIONS')
if args.generate:
    output.write_bytes(text.getvalue().encode('utf-8-sig'))
    module.write_bytes(('\ufeff' + (content[:start] + block + content[end:]).replace('\n', '\r\n')).encode('utf-8'))
elif not args.verify_typical:
    assert content[start:end] == block, 'Generated BSL policy is stale'
    assert output.read_bytes() == text.getvalue().encode('utf-8-sig'), 'Audit CSV is stale'
if args.verify_typical:
    rel = Path('ChartsOfAccounts/Хозрасчетный/Ext/Predefined.xml')
    verified_path = args.verify_typical / rel
    assert verified_path.is_file(), f'Missing native account definitions: {verified_path}'
    baseline = items(BASE / 'sources/typical-all' / rel)
    verified = items(verified_path)
    assert baseline and verified, 'Empty native account profile'
    assert {k: kinds(v) for k, v in baseline.items()} == {k: kinds(v) for k, v in verified.items()}, 'Native account analytics differ; manual review required'
    reviewed_rows = list(csv.DictReader(io.StringIO(output.read_text(encoding='utf-8-sig'))))
    reviewed_block = '\n'.join(generated[:2] + [f'\tКарта.Вставить("{r["chart"]}|{r["account"]}|{r["kind"]}", Истина);' for r in reviewed_rows] + [generated[-1]])
    assert content[start:end] == reviewed_block, 'Reviewed CSV differs from runtime map'
    chart_rows = [r for r in reviewed_rows if r['chart'] == 'Хозрасчетный']
    for row in chart_rows:
        assert row['account'] in verified, row
        assert row['kind'] not in [x.rsplit('.', 1)[-1] for x in kinds(verified[row['account']])], row
    print(json.dumps(dict(verifiedTargetAccounts=len(verified), verifiedExceptionRows=len(chart_rows), nativeAnalyticsUnchanged=True, currentSourceDifferences=len(rows))))

print(json.dumps(dict(charts=summaries, accounts=len({(r['chart'], r['account']) for r in rows}),
                      rows=len(rows)), ensure_ascii=False))
