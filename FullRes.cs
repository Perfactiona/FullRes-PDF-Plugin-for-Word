using static FullResLocale.Preferences;
using FullResLocale;
using System;
using System.Diagnostics;
using System.Windows.Forms;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.IO;
using System.Xml;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Web.Script.Serialization;
using Extensibility;
using Microsoft.Office.Core;

[assembly: AssemblyTitle("FullRes PDF Plugin for Word")]
[assembly: AssemblyDescription("Export a Word document with verified full-resolution figures")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyProduct("FullRes PDF Plugin for Word")]
[assembly: AssemblyInformationalVersion("1.1.1")]
[assembly: AssemblyFileVersion("1.1.1.0")]
[assembly: ComVisible(false)]
namespace FullResWord {
    [ComVisible(true),Guid("e18878e6-3592-46f1-8e31-318a18920866"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICommand {
        [DispId(1)] void ExportCurrent(IRibbonControl control);
        [DispId(2)] void ChooseFile(IRibbonControl control);
        [DispId(3)] void HowTo(IRibbonControl control);
        [DispId(5)] void Uninstall(IRibbonControl control);
        [DispId(6)] void RibbonLoaded(IRibbonUI ui);
        [DispId(7)] string LabelFor(IRibbonControl control);
        [DispId(8)] string TipFor(IRibbonControl control);
        [DispId(9)] string DetailFor(IRibbonControl control);
        [DispId(10)] void SwitchLanguage(IRibbonControl control);
        [DispId(4)] [return:MarshalAs(UnmanagedType.IDispatch)] object IconFor(IRibbonControl control);
    }

    internal sealed class ParentWindow : IWin32Window {
        public IntPtr Handle { get; private set; }
        public ParentWindow(object a) { try { Handle=new IntPtr((int)((dynamic)a).ActiveWindow.Hwnd); }catch { Handle=IntPtr.Zero; } }
    }

    internal sealed class Pictures : AxHost {
        private Pictures() : base("") {}
        public static object ToOffice(Image img) {return GetIPictureDispFromPicture(img);}
        public static object Languages() {
            using(var b=new Bitmap(64,64))
            using(var g=Graphics.FromImage(b))
            using(var blue=new SolidBrush(Color.FromArgb(30,79,151)))
            using(var green=new SolidBrush(Color.FromArgb(0,108,89)))
            using(var en=new Font("Arial",26,FontStyle.Bold,GraphicsUnit.Pixel))
            using(var zh=new Font("Microsoft YaHei UI",24,FontStyle.Bold,GraphicsUnit.Pixel))
            using(var align=new StringFormat{Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center}){
                g.SmoothingMode=SmoothingMode.AntiAlias;
                g.TextRenderingHint=System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                g.FillRectangle(blue,3,4,36,36);
                g.DrawString("A",en,Brushes.White,new RectangleF(3,4,36,36),align);
                g.FillRectangle(Brushes.White,23,23,40,40);
                g.FillRectangle(green,25,25,36,36);
                g.DrawString("文",zh,Brushes.White,new RectangleF(25,25,36,36),align);
                return ToOffice(b);
            }
        }
        public static object Trash() {
            using(var b=new Bitmap(64,64))
            using(var g=Graphics.FromImage(b))
            using(var edge=new Pen(Color.FromArgb(64,76,91),3.4f))
            using(var red=new Pen(Color.FromArgb(190,43,43),3.5f)) {
                g.SmoothingMode=SmoothingMode.AntiAlias;
                edge.LineJoin=LineJoin.Round;red.StartCap=red.EndCap=LineCap.Round;
                g.FillPolygon(Brushes.White,new Point[]{new Point(14,17),new Point(50,17),new Point(46,57),new Point(18,57)});
                g.DrawLines(edge,new Point[]{new Point(14,17),new Point(18,57),new Point(46,57),new Point(50,17)});
                g.DrawLines(edge,new Point[]{new Point(24,15),new Point(24,7),new Point(40,7),new Point(40,15)});
                g.DrawLine(edge,8,16,56,16);
                g.DrawLine(red,25,29,39,43);g.DrawLine(red,39,29,25,43);
                return ToOffice(b);
            }
        }
        public static object Make(string text,Color c) {
            using (var b=new Bitmap(64,64)) using (var g=Graphics.FromImage(b)) {
                g.SmoothingMode=SmoothingMode.AntiAlias;
                using(var pen=new Pen(Color.FromArgb(65,73,84),3f))
                using(var brush=new SolidBrush(c))
                using(var font=new Font("Arial",21,FontStyle.Bold,GraphicsUnit.Pixel)){
                    Point[] pts={new Point(12,4),new Point(40,4),new Point(54,18),new Point(54,60),new Point(12,60)};
                    g.FillPolygon(Brushes.White,pts);g.DrawPolygon(pen,pts);
                    g.DrawLines(pen,new Point[]{new Point(40,5),new Point(40,18),new Point(53,18)});
                    g.FillRectangle(brush,3,25,57,28);
                    var fmt=new StringFormat{Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center};
                    g.DrawString(text,font,Brushes.White,new RectangleF(3,25,57,28),fmt);fmt.Dispose();
                }
                return ToOffice(b);
            }
        }
    }

    [ComVisible(true),Guid("3720b617-ac91-48ac-aad4-97df120d03ce"),ProgId("WordFullRes.Connect"),
     ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICommand))]
    public sealed class Connect : ICommand, IDTExtensibility2, IRibbonExtensibility {
        object word, pdfIcon, removeIcon, languageIcon;
        IRibbonUI ribbon;
        bool busy;
        public void OnConnection(object application, ext_ConnectMode mode, object instance,ref Array custom) {
            word=application;
        }
        public void OnDisconnection(ext_DisconnectMode reason,ref Array custom) {word=null;ribbon=null;pdfIcon=removeIcon=languageIcon=null;}
        public void OnAddInsUpdate(ref Array custom){}
        public void OnStartupComplete(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){}
        public string GetCustomUI(string ribbonID){
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""RibbonLoaded"">
<ribbon><tabs>
<tab id=""FullResWordTab"" getLabel=""LabelFor"" insertAfterMso=""TabHome"" keytip=""YP"">
<group id=""FullResExportGroup"" getLabel=""LabelFor"">
<button id=""FullResExport"" getLabel=""LabelFor"" size=""large"" onAction=""ExportCurrent"" getImage=""IconFor"" keytip=""E"" getScreentip=""TipFor"" getSupertip=""DetailFor""/>
<button id=""FullResSaveAs"" getLabel=""LabelFor"" size=""large"" imageMso=""FileSaveAs"" onAction=""ChooseFile"" keytip=""S"" getScreentip=""TipFor"" getSupertip=""DetailFor""/>
</group>
<group id=""FullResLanguageGroup"" getLabel=""LabelFor"">
<button id=""FullResLanguage"" getLabel=""LabelFor"" size=""large"" getImage=""IconFor"" onAction=""SwitchLanguage"" keytip=""L"" getScreentip=""TipFor"" getSupertip=""DetailFor""/>
</group>
<group id=""FullResInfo"" getLabel=""LabelFor"">
<button id=""FullResHelp"" getLabel=""LabelFor"" size=""large"" imageMso=""Help"" onAction=""HowTo"" keytip=""H"" getScreentip=""TipFor"" getSupertip=""DetailFor""/>
</group>
<group id=""FullResManage"" getLabel=""LabelFor"">
<button id=""FullResUninstall"" getLabel=""LabelFor"" size=""large"" getImage=""IconFor"" onAction=""Uninstall"" keytip=""U"" getScreentip=""TipFor"" getSupertip=""DetailFor""/>
</group>
</tab></tabs></ribbon></customUI>";
        }
        public void RibbonLoaded(IRibbonUI ui){ribbon=ui;}
        public string LabelFor(IRibbonControl c) {
            switch(c.Id){
                case "FullResWordTab": return T("FullRes PDF","原图 PDF");
                case "FullResExportGroup": return T("Export","原图导出");
                case "FullResExport": return T("Export PDF","导出 PDF");
                case "FullResSaveAs": return T("Save As…","另存为…");
                case "FullResLanguageGroup": return T("Language","语言");
                case "FullResLanguage": return T("简体中文","English");
                case "FullResInfo": return T("Help","帮助");
                case "FullResHelp": return T("User guide","使用说明");
                case "FullResManage": return T("Manage","插件管理");
                case "FullResUninstall": return T("Uninstall add-in","卸载插件");
                default: return String.Empty;
            }
        }
        public string TipFor(IRibbonControl c){
            switch(c.Id){
                case "FullResExport": return T("Export a full-resolution PDF","导出原图 PDF");
                case "FullResSaveAs": return T("Choose where to save the PDF","指定保存位置");
                case "FullResLanguage": return T("Switch to Simplified Chinese","切换为英文");
                case "FullResUninstall": return T("Uninstall FullRes PDF Plugin for Word","卸载原图 PDF");
                default: return LabelFor(c);
            }
        }
        public string DetailFor(IRibbonControl c){
            switch(c.Id){
                case "FullResExport": return T("Use Word’s page layout and restore matching images at their original resolution. Existing PDFs are kept.","按当前 Word 分页导出，保留匹配的原图。已有 PDF 不会被覆盖。");
                case "FullResSaveAs": return T("Choose the PDF file name and folder.","选择 PDF 的文件名和文件夹。");
                case "FullResLanguage": return T("Change the language of this add-in only. Your choice is saved for next time.","仅切换本插件的语言。下次打开 Word 时将沿用你的选择。");
                case "FullResHelp": return T("Learn how to export a PDF and change settings.","了解如何导出 PDF 和切换语言。");
                case "FullResUninstall": return T("After confirmation, the add-in will be removed when you exit Word. Your documents and PDFs are kept.","确认后，插件将在 Word 退出时卸载。不会删除文档和 PDF。");
                default: return String.Empty;
            }
        }
        public void SwitchLanguage(IRibbonControl c){
            if(busy || ribbon==null)return;
            try{
                Preferences.Switch();
                ribbon.Invalidate();
            }catch(Exception e){
                MessageBox.Show(new ParentWindow(word),T("Could not change the language.","无法切换语言。")+"\n\n"+e.Message,
                    T("FullRes PDF","原图 PDF"),MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
        public object IconFor(IRibbonControl c){
            try{
                if(c.Id=="FullResLanguage")return languageIcon??(languageIcon=Pictures.Languages());
                if(c.Id=="FullResUninstall")return removeIcon??(removeIcon=Pictures.Trash());
                return pdfIcon??(pdfIcon=Pictures.Make("PDF",Color.FromArgb(190,43,43)));
            }catch{return null;}
        }
        public void Uninstall(IRibbonControl control){
            if(busy)return;
            try{
                string root=Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                var p=new ProcessStartInfo(Path.Combine(root,"FullResUninstall.exe")){
                    UseShellExecute=false,WorkingDirectory=Environment.SystemDirectory,WindowStyle=ProcessWindowStyle.Normal};
                using(var helper=Process.Start(p)){
                    if(helper==null)throw new IOException(T("Could not start the uninstaller.","无法启动卸载窗口。"));
                }
            }catch(Exception e){
                MessageBox.Show(new ParentWindow(word),T("Could not open the uninstaller. You can remove FullRes PDF Plugin for Word in Windows Settings under Installed apps.\n\n","无法打开卸载窗口。可在 Windows 设置的“已安装的应用”中卸载 FullRes PDF Plugin for Word。\n\n")+e.Message,T("FullRes PDF","原图 PDF"),MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
        public void ExportCurrent(IRibbonControl control){Run(false);}
        public void ChooseFile(IRibbonControl control){Run(true);}
        public void HowTo(IRibbonControl control){
            MessageBox.Show(new ParentWindow(word),
                T("Export PDF saves a copy beside your document as Name_FullRes.pdf. If the file exists, a number is added. For unsaved or online documents, choose a folder when prompted.",
                  "导出 PDF 会在文档旁生成“文件名_FullRes.pdf”。若文件同名，自动添加序号。未保存的新文档或云端路径会提示选择保存位置。")+"\n\n"+
                T("Save As… lets you choose a file name and folder.",
                  "另存为… 可自行指定 PDF 的文件名和保存位置。")+"\n\n"+
                T("Word sets the page layout. Revision marks are omitted. Transparent, cropped or unmatched images keep their Word rendering.",
                  "使用 Word 当前排版，默认不打印修订标记。透明图、裁剪图或无法可靠匹配的图片保留 Word 导出效果。")+"\n\n"+
                T("Click 简体中文 to use this add-in in Chinese. Your choice is saved.",
                  "点击 English 可将插件切换为英文。下次打开 Word 时将沿用你的选择。")+"\n\n"+
                T("To uninstall, click Uninstall add-in and confirm. Save your work and exit Word. You can cancel before removal starts.",
                  "卸载插件并确认后，请保存工作并退出 Word。卸载前随时可以取消。")+"\n\n"+
                T("All processing is local. Your document stays unchanged.",
                  "全程在本机处理，不改动原文档。")+"\nFullRes PDF Plugin for Word   v1.1.1",
                T("FullRes PDF  ·  User guide","原图 PDF  ·  使用说明"),MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        static string Fresh(string name){
            if (!File.Exists(name) && !Directory.Exists(name)) return name;
            string dir=Path.GetDirectoryName(name), stem=Path.GetFileNameWithoutExtension(name);
            for (int i=2;i<10000;i++) {
                string path=Path.Combine(dir,stem+"_"+i+".pdf");
                if (!File.Exists(path)&&!Directory.Exists(path)) return path;
            }
            throw new IOException(T("Too many files have this name. Choose a new name.","文件夹中同名文件过多。请选择新的文件名。"));
        }
        static string Pick(IWin32Window owner,string stem,string directory){
            using(var picker=new SaveFileDialog()) {
                picker.Filter=T("PDF document (*.pdf)|*.pdf","PDF 文档 (*.pdf)|*.pdf");picker.DefaultExt="pdf";picker.AddExtension=true;
                picker.Title=T("Save full-resolution PDF","保存原图 PDF"); picker.RestoreDirectory=true;picker.OverwritePrompt=false;
                picker.InitialDirectory=Directory.Exists(directory)?directory:Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                picker.FileName=stem;
                while (picker.ShowDialog(owner)==DialogResult.OK) {
                    var value=picker.FileName;
                    if (!Path.GetExtension(value).Equals(".pdf",StringComparison.OrdinalIgnoreCase)) {
                        MessageBox.Show(owner,T("Choose a file name ending in .pdf.","请选择以 .pdf 结尾的文件名。"),T("FullRes PDF","原图 PDF")); continue;
                    }
                    if (!File.Exists(value)) return value;
                    picker.FileName=Path.GetFileName(Fresh(value));
                    MessageBox.Show(owner,T("A new file name was suggested to keep the existing PDF. Confirm the file name and folder.","为保护已有文件，已建议一个新的文件名。请确认保存位置。"),T("FullRes PDF","原图 PDF"));
                }
                return null;
            }
        }
        private void Run(bool choose){
            if(busy || word==null) return;
            busy=true;
            var owner=new ParentWindow(word);
            try {
                dynamic app=word;
                if (app.ActiveProtectedViewWindow!=null || (int)app.Documents.Count==0)
                    throw new InvalidOperationException(T("Open a Word document that you can view and export.","请先打开一份可正常查看和导出的 Word 文档。"));
                dynamic doc=app.ActiveDocument;
                if((bool)doc.Permission.Enabled || (bool)doc.HasPassword)
                    throw new InvalidOperationException(T("This document has access restrictions or a password. Use Word’s built-in PDF export.","当前文档受权限或密码保护，请使用 Word 自带的导出功能。"));
                string folder=(string)doc.Path;
                bool local=!String.IsNullOrEmpty(folder) && Path.IsPathRooted(folder) && Directory.Exists(folder);
                string stem=Path.GetFileNameWithoutExtension((string)doc.Name);
                foreach(char ch in Path.GetInvalidFileNameChars())stem=stem.Replace(ch,'_');
                if(stem.Length>140)stem=stem.Substring(0,140);
                string leaf=stem+"_FullRes.pdf";
                string target=choose||!local?Pick(owner,leaf,local?folder:null):Fresh(Path.Combine(folder,leaf));
                if(String.IsNullOrEmpty(target))return;
                using(var dialog=new ExportWindow((object)doc,target,local)) dialog.ShowDialog(owner);
            }catch(Exception ex){
                MessageBox.Show(owner,T("Could not export the active document.\n\n","无法导出当前文档。\n\n")+ex.Message,T("FullRes PDF","原图 PDF"),MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }finally{busy=false;}
        }
    }
    internal sealed class Report {
        public string Error {get;set;}
        public long Bytes {get;set;}
    }
    internal sealed class ExportWindow : Form {
        readonly Label title=new Label(),detail=new Label(),note=new Label(),filename=new Label();
        readonly ProgressBar progress=new ProgressBar();
        readonly Button open=new Button(),close=new Button(),folder=new Button();
        readonly Panel bar=new Panel();
        readonly string target,temp;
        readonly bool local;
        object document;
        readonly float scale;
        bool working=true, cancel=false;
        static Color Ink=Color.FromArgb(24,34,48),Muted=Color.FromArgb(67,76,88),Blue=Color.FromArgb(17,84,151),Green=Color.FromArgb(0,105,74);
        int U(int v){return (int)Math.Round(scale*v);}
        void Place(Control c,int x,int y,int w,int h) {c.SetBounds(U(x),U(y),U(w),U(h));Controls.Add(c);}
        void AddButton(Button b,string text,int x,bool primary=false) {
            Place(b,x,414,107,34);
            b.Text=text;b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderSize=1;
            b.FlatAppearance.BorderColor=primary?Blue:Color.FromArgb(200,208,218);
            b.ForeColor=primary?Color.White:Ink;b.BackColor=primary?Blue:Color.White;
            b.UseVisualStyleBackColor=false;b.Cursor=Cursors.Hand;
        }
        void ActivateFile(string name){
            try {Process.Start(new ProcessStartInfo(name){UseShellExecute=true});}
            catch (Exception e){MessageBox.Show(this,e.Message,Text);}
        }
        public ExportWindow(object doc,string path,bool onDisk){
            document=doc;target=path;local=onDisk;
            temp=Path.Combine(Path.GetTempPath(),"FullResWord-"+Guid.NewGuid().ToString("N"));
            Text=T("FullRes PDF","原图 PDF");ShowIcon=false;ShowInTaskbar=false;MinimizeBox=false;MaximizeBox=false;StartPosition=FormStartPosition.CenterParent;
            FormBorderStyle=FormBorderStyle.FixedDialog; AutoScaleMode=AutoScaleMode.None;
            using(var g=Graphics.FromHwnd(IntPtr.Zero)){scale=Math.Min(2.5f,Math.Max(1f,g.DpiX/96f));}
            Font=new Font(T("Segoe UI","Microsoft YaHei UI"),IsChinese?9f:9.5f,FontStyle.Regular,GraphicsUnit.Point);BackColor=Color.White;
            ClientSize=new Size(U(620),U(232));
            Place(bar,0,0,620,4);bar.BackColor=Blue;
            Place(title,23,19,575,34);title.Font=new Font(Font.FontFamily,15f,FontStyle.Bold);title.ForeColor=Ink;title.Text=T("Exporting PDF","正在导出 PDF");
            Place(detail,25,62,565,24);detail.Text=T("Reading the Word document…","正在读取当前 Word 文档…");detail.ForeColor=Muted;
            Place(progress,25,100,568,10);progress.Maximum=100;progress.Value=2;
            Place(filename,24,125,570,24);filename.UseMnemonic=false;filename.AutoEllipsis=true;filename.Text=Path.GetFileName(target);filename.ForeColor=Muted;
            Place(note,24,152,570,46);note.ForeColor=Muted;note.UseMnemonic=false;note.Visible=false;
            AddButton(folder,T("Open folder","打开文件夹"),25);AddButton(open,T("Open PDF","打开 PDF"),377,true);AddButton(close,T("Cancel","取消"),488);
            open.Visible=folder.Visible=false;close.Top=U(174);
            close.Click+=(sender,args)=>{if(working){CancelExport();}else Close();};
            open.Click+=(sender,args)=>ActivateFile(target);
            folder.Click+=(sender,args)=>ActivateFile(Path.GetDirectoryName(target));
            CancelButton=close;
            FormClosing+=(sender,args)=>{if(working && args.CloseReason==CloseReason.UserClosing){args.Cancel=true;CancelExport();}};
            Shown+=(sender,args)=>BeginInvoke(new Action(ExportFromWord));
        }
        void CancelExport(){cancel=true;detail.Text=T("Cancelling export. Your document will stay unchanged.","正在取消，原文档将保持不变。");close.Enabled=false;}
        void Advance(int pct,string line){
            if(!working||cancel||IsDisposed)return;
            progress.Value=Math.Min(100,Math.Max(0,pct));detail.Text=line;
        }
        void CleanFiles(){
            try{
                if(!Directory.Exists(temp))return;
                foreach (string name in new[]{"snapshot.docx","active.xml","word.pdf","output.pdf","result.json"}){
                    try{File.Delete(Path.Combine(temp,name));}catch{}
                }
                Directory.Delete(temp,false);
            }catch{}
        }
        void ExportFromWord(){
            try {
                if(cancel){Finish(null,null);return;}
                Directory.CreateDirectory(temp);
                dynamic doc=document;
                bool copied=false;
                string dest=Path.Combine(temp,"snapshot.docx");
                if(local && (bool)doc.Saved) {
                    string source=(string)doc.FullName;
                    if(Path.GetExtension(source).Equals(".docx",StringComparison.OrdinalIgnoreCase) && File.Exists(source)) {
                        try {
                            using(var file=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
                            using(var snapshot=new FileStream(dest,FileMode.CreateNew,FileAccess.Write))
                                file.CopyTo(snapshot);
                            copied=true;
                        }catch(IOException){File.Delete(dest);}
                    }
                }
                if(!copied) {
                    string xml=(string)doc.WordOpenXML;
                    File.WriteAllText(Path.Combine(temp,"active.xml"),xml,new UTF8Encoding(false));
                }
                Advance(5,T("Word is laying out and exporting pages…","Word 正在排版并导出页面…"));detail.Refresh();
                doc.ExportAsFixedFormat(Path.Combine(temp,"word.pdf"),17,false,0,0,1,1,0,true,true,1,true,true,false);
                document=null;
                Advance(7,T("Creating PDF…","正在生成 PDF…"));
                Task.Run(new Action(Worker));
            }catch(Exception e){Finish(null,e.Message);}
        }
        void Worker(){
            Report report=null;string error=null;
            try{
                string root=Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                var pi=new ProcessStartInfo(Path.Combine(root,"runtime","python.exe"),
                    "-I -B -X utf8 \""+Path.Combine(root,"engine.py")+"\""){
                    WorkingDirectory=temp,UseShellExecute=false,CreateNoWindow=true,WindowStyle=ProcessWindowStyle.Hidden,
                    RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
                pi.EnvironmentVariables["FULLRES_LANG"]=T("en","zh-CN");
                using(var p=Process.Start(pi)){
                    var errors=p.StandardError.ReadToEndAsync();
                    string line;
                    while((line=p.StandardOutput.ReadLine())!=null) {
                        int ix=line.IndexOf('|'),percent;
                        if(ix>0 && int.TryParse(line.Substring(0,ix),out percent)) {
                            string msg=percent<78?T("Creating PDF…","正在生成 PDF…"):T("Saving PDF…","正在保存 PDF…");
                            BeginInvoke(new Action(()=>Advance(percent,msg)));
                        }
                    }
                    p.WaitForExit();
                    string resultPath=Path.Combine(temp,"result.json");
                    if (!File.Exists(resultPath))throw new IOException(T("The export component did not respond. Try repairing the installation.","导出组件未响应。请尝试修复安装。"));
                    report=new JavaScriptSerializer{MaxJsonLength=16777216}.Deserialize<Report>(File.ReadAllText(resultPath,Encoding.UTF8));
                    if(!String.IsNullOrEmpty(report.Error))throw new IOException(report.Error);
                    if(p.ExitCode!=0)throw new IOException(T("Could not create the PDF.","未能生成 PDF。"));
                    errors.GetAwaiter().GetResult();
                }
            }catch(Exception e){error=e.Message;}
            try {BeginInvoke(new Action(()=>Finish(report,error)));}catch{CleanFiles();}
        }
        void Finish(Report r,string problem){
            try{
                working=false;
                if(cancel){Close();return;}
                if(problem==null && r!=null){
                    string saved=Path.Combine(temp,"output.pdf");
                    string stage=Path.Combine(Path.GetDirectoryName(target),".FullRes-"+Guid.NewGuid().ToString("N")+".part");
                    bool made=false;
                    try{
                        using(var f=new FileStream(stage,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                            made=true;
                            using(var input=File.OpenRead(saved))input.CopyTo(f);
                            f.Flush(true);
                            if(f.Length!=r.Bytes)throw new IOException(T("The file size changed while saving.","保存时文件大小不一致。"));
                        }
                        File.Move(stage,target);
                        made=false;
                    }finally{ if(made && File.Exists(stage))File.Delete(stage); }
                    Success(r);
                }else Failed(problem ?? T("No PDF was created.","未生成 PDF。"));
            }catch(Exception ex){Failed(ex.Message);}
            finally{document=null;CleanFiles();}
        }
        void Failed(string message){
            working=false;bar.BackColor=Color.Firebrick;title.Text=T("Export incomplete","导出未完成");
            detail.Text=T("Check the document or choose another folder. Your document is unchanged.","请检查文档或选择其他保存位置。原文档没有被修改。");
            progress.Visible=false;filename.Visible=false;note.Visible=true;note.Top=U(96);note.Height=U(74);note.Text=message;note.AutoEllipsis=true;
            close.Text=T("Close","关闭");close.Enabled=true;AcceptButton=close;
        }
        static string FileSize(long b) {
            if(b>=1000000000L)return (b/1000000000d).ToString("0.00")+" GB";
            if(b>=1000000L)return (b/1000000d).ToString("0.00")+" MB";
            if(b>=1000L)return (b/1000d).ToString("0.0")+" KB";
            return b+" B";
        }
        int Field(string label,string value,int y,int width) {
            var caption=new Label{ForeColor=Muted,Text=label,AutoSize=false,UseMnemonic=false,TextAlign=ContentAlignment.TopLeft};
            var box=new TextBox {
                AccessibleName=label,Multiline=true,ReadOnly=true,TabStop=false,AutoSize=false,
                WordWrap=true, BorderStyle=BorderStyle.None,BackColor=Color.White,ForeColor=Ink,
                ShortcutsEnabled=true,Text=value,ScrollBars=ScrollBars.None};
            int dy=Math.Max(U(20),Font.Height+U(3));
            caption.SetBounds(U(24),y-U(1),U(75),dy);
            Controls.Add(caption);
            box.SetBounds(U(100),y,width-U(126),dy);
            Controls.Add(box);
            box.CreateControl();
            int lines=1+box.GetLineFromCharIndex(Math.Max(0,value.Length-1));
            if(lines>5){box.ScrollBars=ScrollBars.Vertical;lines=5;}
            box.Height=Math.Max(dy,lines*Font.Height+U(4));
            box.Select(0,0);
            return y+box.Height+U(10);
        }
        void Success(Report r) {
            var mid=new Point(Left+Width/2,Top+Height/2);
            var rect=Screen.FromPoint(mid).WorkingArea;
            SuspendLayout();
            try{
                title.Text=T("PDF exported","PDF 已导出");
                bar.BackColor=Green;
                progress.Visible=detail.Visible=filename.Visible=note.Visible=false;
                int w=U(594);
                bar.Width=w;
                int y=Field(T("File name","文件名"),Path.GetFileName(target),U(68),w);
                y=Field(T("Size","大小"),FileSize(r.Bytes),y,w);
                y=Field(T("Folder","保存位置"),Path.GetDirectoryName(target),y,w);
                y+=U(8);
                var rule=new Panel{BackColor=Color.FromArgb(225,230,236)};
                rule.SetBounds(U(24),y,w-U(48),1);Controls.Add(rule);
                y+=U(17);
                ClientSize=new Size(w,y+U(54));
                Location=new Point(Math.Max(rect.Left,Math.Min(rect.Right-Width,mid.X-Width/2)),Math.Max(rect.Top,Math.Min(rect.Bottom-Height,mid.Y-Height/2)));
                folder.SetBounds(U(24),y,U(112),U(34));
                open.SetBounds(w-U(235),y,U(105),U(34));
                close.SetBounds(w-U(120),y,U(96),U(34));
                close.Enabled=true;close.Text=T("Done","完成");open.Visible=folder.Visible=true;
                folder.TabIndex=1;open.TabIndex=2;close.TabIndex=0;
                AcceptButton=close;
            }finally{ResumeLayout(true);}
            close.Focus();
        }
    }
}
