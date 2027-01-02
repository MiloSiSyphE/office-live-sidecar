"""Smoke test real dotnet/MCP processes without opening Office or sending any data to a model."""
from pathlib import Path
import io, os, sys, json, subprocess, tempfile, zipfile, xml.etree.ElementTree as ET, posixpath
root=Path(__file__).resolve().parents[1]
app=Path(sys.argv[1]) if len(sys.argv)>1 else root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll'
cmd=['dotnet',str(app)] if app.suffix=='.dll' else [str(app)]
def run(mode,msgs):
    with tempfile.TemporaryDirectory() as tmp:
        p=subprocess.run(cmd+[mode],text=True,input=''.join((json.dumps(r,ensure_ascii=False) if isinstance(r,dict) else r)+'\n' for r in msgs),encoding='utf8',capture_output=True,check=True,timeout=20,env={**os.environ,'XDG_DATA_HOME':tmp})
        assert not p.stderr,p.stderr
        return [json.loads(line) for line in p.stdout.splitlines()]
def msg(i,method,params={}):return dict(jsonrpc='2.0',id=i,method=method,params=params)
items=run('--mcp',['{',msg(1,'initialize',dict(protocolVersion='2025-06-18')),dict(jsonrpc="2.0",method="notifications/initialized"),msg('cli','tools/list'),msg(3,'tools/call',dict(name='chart_create',arguments={})),msg(4,'tools/call',dict(name='missing')),msg(5,'ping')])
assert len(items)==6
assert items[0]['error']['code']==-32700
assert items[1]['result']['protocolVersion']=='2025-06-18'
assert items[1]['result']['serverInfo']=={'name':'ppt-live','version':'2.1.0'}
tools={o['name']:o for o in items[2]['result']['tools']}
assert len(tools)==59
assert tools["powershell_com"]["inputSchema"]["required"]==["script"]
assert tools["layout_align"]["inputSchema"]["properties"]["refNo"]["type"]=="integer"
assert run("--mcp",[msg(8,"tools/call",dict(name="powershell_com",arguments=dict(script="1+1")))])[0]["result"]["isError"]
for name in ['excel_pair','chart_sync','chart_create','excel_blank','layout_align','layout_preview','chart_detail','template_read','template_add','template_reuse','preferences_read','style_saved_apply','excel_open','style_profile_read','style_fast_apply','optical_align']:
    assert name in tools
for name in ('style_fast_apply','optical_align'):
    props=tools[name]['inputSchema']['properties']
    assert props['selectedIds']['items']['type']=='integer' and props['scope']['enum']==['slide','selection']
assert tools['optical_align']['inputSchema']['properties']['previewOnly']['type']=='boolean'
assert 'optical_resolve_plan' not in tools
assert tools['excel_pair']['inputSchema']['required']==['rows']
assert 'seriesName' in tools['chart_detail']['inputSchema']['properties']
assert run('--mcp',[msg(9,'tools/call',dict(name='slide_read',arguments={}))])[0]['result']['content'][0]['text'].startswith('当前 MCP 未连接')
assert 'rows' not in tools['chart_detail']['inputSchema']['properties']
assert items[3]['result']['isError'] and items[4]['error']['code']==-32602 and items[5]['result']=={}
def request(i,op,**args):return dict(id=str(i),op=op,args=args)
items=run('--host',[request(1,'status'),request(2,'tools'),request(3,'chart_create'),request(4,'cancel'),request(5,'permission_decide',id='none',decision='allow_once'),request(6,'permission_full_tools',enable=True,confirm='yes'),request(7,'permission_revoke')])
assert items[0]['result']['bound']==False and len(items[1]['result'])==len(tools)==59
assert items[0]['result']['version']=='2.1.0'
assert not items[2]['ok'] and '文稿' in items[2]['error']
assert items[3]['result']['cancelled']
assert items[0]['result']['permission']=={'mode':'controlled','copyAllow':False,'fullTools':False}
assert not items[4]['ok'] and not items[5]['ok'] and items[6]['result']['copyAllow']==False
print('MCP and host protocol verified:',len(tools),'tools')
def workbook(deck):
    slide=ET.fromstring(deck.read('ppt/slides/slide1.xml'))
    crid=slide.find('.//{*}chart').attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
    ref=next(x for x in ET.fromstring(deck.read('ppt/slides/_rels/slide1.xml.rels')) if x.get('Id')==crid)
    cpath=posixpath.normpath(posixpath.join('ppt/slides',ref.get('Target'))).lstrip('/')
    base=posixpath.dirname(cpath)
    chart=ET.fromstring(deck.read(cpath))
    ext=chart.find('.//{*}externalData')
    rid=ext.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
    link=next(x for x in ET.fromstring(deck.read(base+'/_rels/'+posixpath.basename(cpath)+'.rels')) if x.attrib['Id']==rid)
    assert link.attrib.get('TargetMode')!='External'
    path=posixpath.normpath(posixpath.join(base,link.attrib['Target'])).lstrip('/')
    assert path.startswith('ppt/embeddings/') and path.endswith('.xlsx')
    cells={}
    with zipfile.ZipFile(io.BytesIO(deck.read(path))) as book:
        assert not book.testzip()
        strings=[]
        if 'xl/sharedStrings.xml' in book.namelist():
            strings=[''.join(si.itertext()) for si in ET.fromstring(book.read('xl/sharedStrings.xml'))]
        for c in ET.fromstring(book.read('xl/worksheets/sheet1.xml')).iterfind('.//{*}c'):
            value=c.findtext('{*}v')
            if c.get('t')=='inlineStr':value=c.findtext('{*}is/{*}t')
            if c.get('t')=='s':value=strings[int(value)]
            cells[c.get('r')]=value
    for i,line in enumerate((root/'examples/Orders.tsv').read_text(encoding='utf-8-sig').splitlines(),1):
        for j,x in enumerate(line.split('\t')):
            assert cells[chr(65+j)+str(i)]==x
    formulas=[x.text.replace('$','').replace("'","") for x in chart.iterfind('.//{*}f')]
    for f in ['Data!A2:A5','Data!B2:B5','Data!C2:C5']:assert f in formulas,formulas
    print('PPTX internal relationship, 15 source cells and native chart references verified:',path)
with zipfile.ZipFile(root/'examples/Practice.pptx') as deck:
    assert not deck.testzip()
    workbook(deck)
