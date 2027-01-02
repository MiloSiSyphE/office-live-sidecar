"""Run after dotnet build bridge-win. Only file parsing and mocked Office are used."""
import io, json, os, subprocess as sp, sys, tempfile, zipfile
from pathlib import Path

root = Path(__file__).resolve().parents[1]
bridge = ['dotnet', str(root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll')]
sample = root/'examples/Practice.pptx'

def inspect(path, slide=256, shape=4, ok=True):
    p = sp.run([*bridge, '--inspect-chart', str(path), str(slide), str(shape)], capture_output=True)
    assert p.returncode == (0 if ok else 1), p.stderr
    result = json.loads(p.stdout)
    assert ('error' not in result) == ok, result
    return result

def replace(data, name, func):
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as dest:
        assert name in src.namelist()
        for key in src.namelist():
            val = src.read(key)
            dest.writestr(key, func(val) if name == key else val)
    return out.getvalue()

with tempfile.TemporaryDirectory() as td:
    work = Path(td)
    env = dict(os.environ, PPTLIVE_QA_DATA_ROOT=str(work/'host-profile'))
    qa_env = dict(env, PPTLIVE_QA_DATA_ROOT=str(work/'qa-profile'))
    sp.run([*bridge, '--test-qa', str(sample)], env=qa_env, check=True)
    for path in [sample, *map(Path,sys.argv[1:])]:
        data = inspect(path)
        assert data['reader']=='pptx-xlsx' and data['embedded'] and data['range']=='A1:C5'
        assert data['rows'][4] == ['4月',142,130], data
        print('PASS',path.name,data['sheet'],data['range'],data['rows'][4])
    inspect(sample,slide=999,ok=False)
    inspect(sample,shape=999,ok=False)
    original = sample.read_bytes()
    with zipfile.ZipFile(sample) as ppt:
        workbook = next(k for k in ppt.namelist() if k.endswith('.xlsx'))
        rel = next(k for k in ppt.namelist() if k.endswith('/chart1.xml.rels'))
        chart = next(k for k in ppt.namelist() if k.endswith('/chart1.xml'))
    patch = work/'patch.pptx'
    patch.write_bytes(replace(original,workbook,lambda data: replace(data,'xl/worksheets/sheet1.xml',
                          lambda xml: xml.replace(b'>142<',b'>160<'))))
    with zipfile.ZipFile(patch) as ppt, zipfile.ZipFile(sample) as src:
        assert ppt.read(chart)==src.read(chart)
    assert inspect(patch)['rows'][4]==['4月',160,130]
    patch.write_bytes(replace(original,rel,lambda xml:xml.replace(b' Target=',b' TargetMode="External" Target=')))
    inspect(patch,ok=False)
    print('PASS workbook-only edit, unrelated IDs and external link refusal')
    log = work/'log.zip'
    ops=[('open',dict(path='private-user-file-does-not-exist.pptx')),('status',{}),('logs',dict(path=str(log)))]
    # Keep the host isolated from the real preference store on Windows.
    if sys.platform!='win32':
        ops += [('preferences',dict(profile=dict(allow=False,step=1.25,source='excel_pair',templatePath='blocked'))),
                ('preferences_read',{})]
    def run(ops):
        s=''.join(json.dumps(dict(id=str(i),op=k,args=v))+'\n' for i,(k,v) in enumerate(ops))
        run=sp.run([*bridge,'--host'],input=s.encode(),capture_output=True,timeout=20,env=env,check=True)
        return [json.loads(line) for line in run.stdout.splitlines()]
    replies=run(ops)
    assert not replies[0]['ok'] and not replies[1]['result']['bound'] and replies[2]['ok'], replies
    with zipfile.ZipFile(log) as z:
        assert json.loads(z.read('info.json'))['bound']==False
        lines=z.read('operations.jsonl')
        assert b'private-user' not in lines
        row=json.loads(lines)
        assert row['op']=='open' and row['state']=='error' and row['extra']['code'].startswith('0x')
    if sys.platform!='win32':
        profile=run([('preferences_read',{})])[0]['result']
        assert profile==replies[-1]['result']==dict(allow=False,step=1.25,source='excel_pair',templateName='')
    print('PASS unbound logging, status and diagnostic redaction')
