"""Rebuild the offline MSI on a Windows x64 development machine.
Requires Python 3, the VS 2022 Roslyn compiler and Office PIAs. See BUILD.md.
"""
import json,hashlib,zipfile,urllib.request,os,sys,subprocess
from pathlib import Path
root=Path(__file__).resolve().parent
os.chdir(root)
tools=root/'tools'
runtime=root/'runtime'
def unpack(url,sha,where,pred):
    f=root/'upstream'/url.split('/')[-1]
    f.parent.mkdir(exist_ok=True)
    if not f.exists():
        f.write_bytes(urllib.request.urlopen(url,timeout=90).read())
    if hashlib.sha256(f.read_bytes()).hexdigest()!=sha:
        raise ValueError('SHA256 does not match '+f.name)
    with zipfile.ZipFile(f) as z:
        for item in z.namelist():
            if not pred(item) or item.endswith('/'):continue
            target=where/item
            if where.resolve() not in target.resolve().parents:raise ValueError(item)
            target.parent.mkdir(parents=True,exist_ok=True)
            target.write_bytes(z.read(item))
wix_url='https://api.nuget.org/v3-flatcontainer/wix/3.14.1/wix.3.14.1.nupkg'
unpack(wix_url,'15d50463c73dce31fbea5440ac33af47e92d54d4188166d207e9e39577b8fe0f',root,lambda n:n.startswith('tools/'))
for url,checksum in json.loads(Path('packages.json').read_text(encoding='utf8')):
    unpack(url,checksum,runtime,lambda name:True)
vs=Path(os.environ.get('VSROOT',r'C:\Program Files\Microsoft Visual Studio\2022\Community'))
mso=Path(os.environ.get('MSO_PIA',r'C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll'))
ext=Path(os.environ.get('EXT_PIA',vs/'Common7/IDE/PublicAssemblies/extensibility.dll'))
cc=vs/'MSBuild/Current/Bin/Roslyn/csc.exe'
refs=['System','System.Core','System.Xml','System.Xml.Linq','System.Drawing','System.Windows.Forms','System.IO.Compression','System.IO.Compression.FileSystem','Microsoft.CSharp','System.Web.Extensions']
subprocess.run([str(cc),'/nologo','/codepage:65001','/optimize+','/langversion:latest','/t:library','/out:FullResWord.dll','/link:'+str(ext),'/link:'+str(mso)]+['/r:'+r+'.dll' for r in refs]+['FullRes.cs','Language.cs'],check=True)
subprocess.run([sys.executable,'setupbuild.py'],check=True)
subprocess.run([str(cc),'/nologo','/codepage:65001','/optimize+','/langversion:latest','/t:winexe','/out:FullResUninstall.exe']+['/r:'+r+'.dll' for r in refs]+['Remove.cs','ProductCode.cs','Language.cs'],check=True)
subprocess.run([str(tools/'candle.exe'),'-nologo','-arch','x64','Setup.wxs'],check=True)
subprocess.run([str(tools/'light.exe'),'-nologo','-sice:ICE91','-out','FullResPDF-Plugin-for-Word-x64.msi','Setup.wixobj'],check=True)
