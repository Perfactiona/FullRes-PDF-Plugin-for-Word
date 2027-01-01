from pathlib import Path
from xml.sax.saxutils import escape
from uuid import UUID, uuid5
import sys
version=sys.argv[1] if len(sys.argv)>1 else '1.1.1'
cls='{3720B617-AC91-48AC-AAD4-97DF120D03CE}'
upgrade='FD535732-381C-4F88-9C6D-664F83827CB1'
prog='WordFullRes.Connect'
product=str(uuid5(UUID(upgrade),'FullResPDF-Word-x64-'+version)).upper()
Path('ProductCode.cs').write_text('namespace FullResMaintenance { internal static class Product { internal const string Code = "{'+product+'}"; } }',encoding='utf-8')
def token(s):
 return uuid5(UUID(upgrade),s.lower()).hex.upper()
def x(s):return escape(s, {'"':'&quot;'})
def component(folder,files):
 code='Runtime' if folder else 'Base'
 text=[]
 for path in sorted(files):
    name=Path(path).name
    node=token(str(path))
    text.append(f'<File Id="F{node}" Source="{x(str(path))}" Name="{x(name)}" />')
 return ''.join(text)
dirs=[]
def tree(root):
 files=[];subs=[];path=Path(root)
 for f in sorted(path.iterdir()):
    if f.is_dir():
        if f.name=='__pycache__':continue
        subs.append(tree(f));continue
    if f.name.endswith(('.pyc','.pyo')):continue
    files.append(str(f))
 node=token(str(root))
 c=f'<Component Id="C{node}" Guid="{node[:8]}-{node[8:12]}-{node[12:16]}-{node[16:20]}-{node[20:]}" Win64="yes"><RegistryValue Root="HKCU" Key="Software\\FullResWord\\Installation" Name="D{node}" Value="1" Type="integer" KeyPath="yes"/><RemoveFolder Id="R{node}" On="uninstall"/>{component(root,files)}</Component>'
 dirs.append('C'+node)
 return f'<Directory Id="D{node}" Name="{x(path.name)}">{c}'+''.join(subs)+'</Directory>'
runtime=tree('runtime')
root=r'Software\Classes'
clpath=root+'\\CLSID\\'+cls
addin=r'Software\Microsoft\Office\Word\Addins'+'\\'+prog
registry=[]
def reg(key,name,val):
 n=f' Name="{name}"' if name else ''
 kind='integer' if isinstance(val,int) else 'string'
 k=' KeyPath="yes"' if key==addin and name=='LoadBehavior' else ''
 registry.append(f'<RegistryValue Root="HKCU" Key="{key}"{n} Value="{x(str(val))}" Type="{kind}"{k}/>')
reg(root+'\\'+prog,'','FullRes PDF Plugin for Word')
reg(root+'\\'+prog+'\\CLSID','',cls)
reg(clpath,'','FullRes PDF Plugin for Word')
reg(clpath+'\\ProgId','',prog)
server=clpath+'\\InprocServer32'
reg(server,'','mscoree.dll')
reg(server,'ThreadingModel','Both')
for path in (server,server+'\\1.0.0.0'):
 reg(path,'Class','FullResWord.Connect')
 reg(path,'Assembly','FullResWord, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null')
 reg(path,'RuntimeVersion','v4.0.30319')
 reg(path,'CodeBase','file:///[#FullResDll]')
reg(addin,'FriendlyName','FullRes PDF Plugin for Word')
reg(addin,'Description','Export PDF with verified full-resolution images')
reg(addin,'LoadBehavior',3)
reg(addin,'CommandLineSafe',0)
script=f'''<?xml version="1.0" encoding="UTF-8"?>
<Wix xmlns="http://schemas.microsoft.com/wix/2006/wi">
<Product Id="{product}" Name="FullRes PDF Plugin for Word" Language="1033" Version="{version}" Manufacturer="FullRes Word" UpgradeCode="{upgrade}">
  <Package InstallerVersion="500" Compressed="yes" InstallScope="perUser" InstallPrivileges="limited" Platform="x64" Description="FullRes PDF Plugin for 64-bit Microsoft Word" />
  <MajorUpgrade DowngradeErrorMessage="A newer version is already installed." Schedule="afterInstallInitialize" />
  <MediaTemplate EmbedCab="yes" CompressionLevel="medium"/>
  <Property Id="ARPNOMODIFY" Value="1"/>
  <Property Id="MSIRESTARTMANAGERCONTROL" Value="Disable"/>
  <Condition Message="64-bit Windows is required.">VersionNT64</Condition>
  <Directory Id="TARGETDIR" Name="SourceDir">
    <Directory Id="LocalAppDataFolder">
      <Directory Id="APPDIR" Name="WordFullRes">
        <Component Id="Addin" Guid="4B446409-D5E8-4A46-8B46-134F97F9DE0F" Win64="yes">
          <File Id="FullResDll" Source="FullResWord.dll"/>
          <File Id="Removal" Source="FullResUninstall.exe"/>
          <File Id="Processor" Source="engine.py"/>
          <File Id="Readme" Source="Readme.txt"/>
          <File Id="License" Source="LICENSE" Name="FullRes-PDF-MIT.txt"/>
          <RemoveFolder Id="RemoveApp" On="uninstall"/>
          {''.join(registry)}
        </Component>
        {runtime}
      </Directory>
    </Directory>
  </Directory>
  <Feature Id="Product" Title="FullRes PDF Plugin for Word" Level="1">
    <ComponentRef Id="Addin" />
    {''.join(f'<ComponentRef Id="{s}" />' for s in dirs)}
  </Feature>
</Product>
</Wix>'''
Path('Setup.wxs').write_text(script,encoding='utf-8')
print('file entries',script.count('<File '),'runtime folders',len(dirs))
