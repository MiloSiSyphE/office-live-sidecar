"""Build and verify sibling ZIPs from compiled artifacts and the tracked source tree."""
from pathlib import Path
import zipfile, subprocess, struct, hashlib, sys
root=Path(__file__).resolve().parent
dest=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else root/'dist'
dest.mkdir(parents=True, exist_ok=True)
release=root/'src-tauri/target/x86_64-pc-windows-gnu/release'
def pe_check(f):
    b=f.read_bytes()
    assert b[:2]==b'MZ' and len(b)>100000
    pe=struct.unpack_from('<I',b,0x3c)[0]
    assert b[pe:pe+6]==b'PE\0\0\x64\x86',f
files=[release/'PowerPointLive.exe',release/'WebView2Loader.dll',root/'bridge-win/publish/PowerPointComBridge.exe']
for f in files:pe_check(f)
common=['QA-v2.1.md','OFFICE-SIDECAR-ALIGNMENT.md','AGENT_WORKFLOW_SPEC.md','README.md','Tutorial.html','tests/windows-smoke.ps1','tests/window-sampler.ps1','examples/Orders.tsv','examples/Practice.pptx','examples/W27.xlsx','examples/W28.xlsx','SPEC.md']
common.extend('notices/'+p.name for p in sorted((root/'notices').glob('*.txt')))
portable={file.name:file for file in files}
portable.update({name:root/name for name in common})
try:
    tracked=subprocess.check_output(['git','ls-files','-z','--','.'],cwd=root,stderr=subprocess.DEVNULL)
    names=tracked.decode().strip('\0').split('\0') if tracked else []
except (FileNotFoundError,subprocess.CalledProcessError):
    names=[]
if not names:
    names=[p.relative_to(root).as_posix() for p in root.rglob('*') if p.is_file() and not {'bin','obj','dist','publish','target','gen','.git','node_modules','__pycache__'}.intersection(p.relative_to(root).parts) and p.suffix.lower() not in {'.zip','.exe','.dll'}]
source={name:root/name for name in names}
assert all(n in source for n in common+['build.ps1','src-tauri/Cargo.lock','bridge-win/Charts.cs','src/app.js','package.py'])
assert not any(n.lower().endswith(('.exe','.dll','.env')) for n in source)
sums=[]
for label,manifest in [('Windows-x64',portable),('source',source)]:
    file=dest/f'PowerPoint-Live-v2.1.0-{label}.zip'
    with zipfile.ZipFile(file,'w',zipfile.ZIP_DEFLATED,compresslevel=7) as z:
        for name,path in sorted(manifest.items()):
            z.write(path,name)
    with zipfile.ZipFile(file) as z:
        assert not z.testzip()
        assert set(z.namelist())==set(manifest)
        for name,path in manifest.items():
            assert z.read(name)==path.read_bytes()
    sums.append(hashlib.sha256(file.read_bytes()).hexdigest()+'  '+file.name)
    print(file,len(manifest),'entries',file.stat().st_size,'bytes')
(dest/'SHA256SUMS.txt').write_text('\n'.join(sums)+'\n')
