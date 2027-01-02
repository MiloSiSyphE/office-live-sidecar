"""End-to-end scripted CLI and Office test doubles. All MCP/host calls go through real processes."""
import subprocess as sp, pathlib,json,os,tempfile,sys
root=pathlib.Path(__file__).resolve().parents[1]
if os.name=='nt':raise SystemExit('Linux only')
with tempfile.TemporaryDirectory() as tmp:
    d=pathlib.Path(tmp)
    exe=d/'claude'
    exe.write_text('''#!/usr/bin/env python3
import json,sys,subprocess as sp
assert '-p' in sys.argv
req=json.load(sys.stdin)
ctx=req['context']
cfg=json.load(open(sys.argv[sys.argv.index('--mcp-config')+1]))['mcpServers']['ppt_live']
p=sp.Popen([cfg['command'],*cfg['args']],stdin=sp.PIPE,stdout=sp.PIPE,text=True)
def call(name,deny=False,**a):
    print(json.dumps(dict(jsonrpc="2.0",id=9,method='tools/call',params=dict(name=name,arguments=a))),file=p.stdin,flush=True)
    result=json.loads(p.stdout.readline())['result']
    assert bool(result.get('isError'))==deny,result
    if not deny:return json.loads(result['content'][0]['text'])
assert ctx["pinned"]["slideId"]==256
assert ctx["references"][0]["shapes"][0]["id"]==4
if req['task']=='cancel':
    call('powershell_com',script="Start-Sleep -Seconds 35")
elif req['task']=='delete':
    assert call('delete_selected',refNo=7)['count']==1
    assert len(call('slide_read',slideId=256)['shapes'])==1
elif req['task']=='只预览光学左对齐':
    assert req['access']=='read only'
    allowed=sys.argv[sys.argv.index('--allowedTools')+1].split(',')
    assert 'mcp__ppt_live__layout_preview' in allowed and 'mcp__ppt_live__layout_align' not in allowed and all('*' not in t for t in allowed)
    assert sys.argv[sys.argv.index('--permission-mode')+1]=='dontAsk'
    assert '--strict-mcp-config' in sys.argv and sys.argv[sys.argv.index('--tools')+1]==''
    call('powershell_com',True,script='throw 1')
    assert len(ctx['attachment']['preview'])==8 and ctx['attachment']['truncated']
    assert call('data_read',row=11,count=1)['rows']==[['Q10',10,20]]
    res=call('layout_preview',mode='left',reference='first',optical=True)
    assert not res['applied'] and res['moves'][1]['dx']==-35
    call('layout_align',True,mode='left')
    call('data_insert',True,mode='excel_pair')
    call('delete_selected',True,ids=[4],slideId=256)
else:
    assert req['access']=='edit working copy'
    assert sys.argv[sys.argv.index('--permission-mode')+1]=='bypassPermissions'
    assert '--allowedTools' not in sys.argv
    assert '--strict-mcp-config' not in sys.argv and '--tools' not in sys.argv
    assert ctx['references'][1]['refNo']==7 and ctx['references'][1]['shapes'][0]['name']=='Chart 6'
    target=ctx['history'][-1]['actions'][-1]['target']
    assert target['ids']==[4,6] and target['slideId']==256
    call('delete_selected',True,slideId=256)
    call('slide_read',True,refNo=3)
    call('slide_read',True,refNo=7,slideId=999)
    call('layout_transform',True,refNo=7,ids=[4],dx=100)
    assert call('slide_read',refNo=7)['slide']['slideId']==256
    code='$shapes[0].Left=$refs[1].Shapes[0].Left+19; [pscustomobject]@{x=$refs[7].Shapes[0].Left; id=$shapes[0].Id; page=$slide.SlideID; title=$rows[1][0]}'
    output=call('powershell_com',script=code,refNo=7)['output']
    assert output==[dict(x=69,id=6,page=256,title="一月")],output
    call('powershell_com',True,script="throw 'intentional test failure'")
    res=call('layout_align',**target)
    assert res['applied'] and res['moves'][1]['x']==55
    assert call('slide_read',slideId=256)['shapes'][1]['x']==55
    assert call('chart_read',slideId=256,ids=[4])['rows'][4][1]==142
    call('picture_insert',True,path='not-attached.png')
p.stdin.close()
assert p.wait(timeout=10)==0
print(json.dumps({'type':'result','result':'done'}))
''')
    exe.chmod(0o700)
    env=dict(os.environ,PATH=tmp+os.pathsep+os.environ['PATH'],TMPDIR=tmp,XDG_DATA_HOME=tmp)
    proc=sp.Popen(['dotnet',str(root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll'),'--test-dialog',str(root/'examples/Practice.pptx'),'--host'],env=env,text=True,stdin=sp.PIPE,stdout=sp.PIPE)
    events=[]
    def write(i,op,**args):
        print(json.dumps(dict(id=i,op=op,args=args)),file=proc.stdin,flush=True)
    def run(i,op,**args):
        write(i,op,**args)
        while True:
            r=json.loads(proc.stdout.readline())
            if r.get('event')=='confirm':
                events.append(r)
                raise AssertionError(r)
            if r.get('id')==i:
                assert r['ok'],r
                return r['result']
    ref=dict(slideId=256,shapes=[dict(id=i) for i in [4,6]])
    a=run('a','chat',prompt='只预览光学左对齐',allow=False,pinned=ref,references=[ref],source='excel_pair',rows=[['title','Y','Z']]+[['Q'+str(i),i,i*2] for i in range(1,11)])
    assert a['undo']==1 and a['tools']==['data_read','layout_preview'] and not events
    assert run('p','permission_full_tools',enable=True,confirm='ENABLE-FULL-TOOLS')['fullTools']
    b=run('b','chat',prompt='按刚才的应用',mode='full_tools',fullToolsConfirmed=True,pinned=ref,references=[ref,dict(slideId=256,refNo=7,shapes=[dict(id=6)])],rows=[['Month','Units'],['一月',42]])
    assert b['undo']==2 and not events and 'powershell_com' in b['tools'] and 'layout_align' in b['tools']
    assert len(list(d.rglob('Before-*.pptx')))==1
    status=run('c','status')
    assert len(status['history'])==2 and b['answer']=='done'
    assert not list(d.rglob('ppt-live-*.json'))
    assert b['references'][1]['shapes'][0]['x']==55
    assert 'intentional test failure' not in next(d.rglob('operations.jsonl')).read_text()
    write('bad','chat',prompt='stale',mode='full_tools',fullToolsConfirmed=True,references=[dict(refNo=10,slideId=256,shapes=[dict(id=999)])])
    while True:
        r=json.loads(proc.stdout.readline())
        if r.get('id')=='bad':
            assert not r['ok'] and '@10' in r['error']
            break
    assert len(list(d.rglob('Before-*.pptx')))==1
    import time
    write('slow','chat',prompt='cancel',mode='full_tools',fullToolsConfirmed=True,pinned=ref,references=[ref])
    while True:
        r=json.loads(proc.stdout.readline())
        if r.get('event')=='progress' and r['data'].get('op')=='powershell_com':break
        assert r.get('id')!='slow',r
    time.sleep(.65)
    start=time.monotonic();write('cancel','cancel')
    while True:
        r=json.loads(proc.stdout.readline())
        if r.get('id')=='slow':
            assert not r['ok'] and '停止' in r['error'] and time.monotonic()-start<5,r
            break
    deleted=run('del','chat',prompt='delete',mode='full_tools',fullToolsConfirmed=True,pinned=ref,references=[ref,dict(slideId=256,refNo=7,shapes=[dict(id=6)])])
    assert deleted['tools']==['delete_selected','slide_read'] and deleted['references'][1]['missing']
    assert not list(d.rglob('ppt-live-*.json'))
    proc.stdin.close();assert proc.wait(timeout=5)==0
    print('PASS 4 chat turns via MCP, preview, historical object IDs, write, readback, permissions, dynamic PowerShell, stable refs, stale targets, checkpoints, stop, delete without dialogs')
