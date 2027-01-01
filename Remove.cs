using static FullResLocale.Preferences;
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("FullRes PDF Plugin for Word - Uninstall")]
[assembly: AssemblyProduct("FullRes PDF Plugin for Word")]
[assembly: AssemblyInformationalVersion("1.1.1")]
[assembly: AssemblyFileVersion("1.1.1.0")]
[assembly: AssemblyVersion("1.1.1.0")]
[assembly: ComVisible(false)]

namespace FullResMaintenance {
    internal sealed class RemoveWindow : Form {
        [DllImport("msi.dll", EntryPoint="MsiQueryProductStateW", CharSet=CharSet.Unicode)]
        static extern int MsiQueryProductState(string code);
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        readonly Label title=new Label(), info=new Label();
        readonly Button dismiss=new Button(), confirm=new Button();
        readonly System.Windows.Forms.Timer timer=new System.Windows.Forms.Timer{Interval=850};
        readonly int mySession=Process.GetCurrentProcess().SessionId;
        readonly float scale;
        readonly Color accent=Color.FromArgb(178,42,43);
        readonly Panel strip=new Panel();
        int noWord=0;
        int U(int d){return (int)Math.Round(d*scale);}
        void Place(Control c,int x,int y,int w,int h){
            c.SetBounds(U(x),U(y),U(w),U(h));Controls.Add(c);
        }
        public RemoveWindow(){
            AutoScaleMode=AutoScaleMode.None;
            using(var g=Graphics.FromHwnd(IntPtr.Zero)){scale=Math.Min(2.5f,Math.Max(1f,g.DpiX/96f));}
            Text=T("Uninstall add-in","卸载插件");StartPosition=FormStartPosition.CenterScreen;
            ShowIcon=false; MinimizeBox=false; MaximizeBox=false; FormBorderStyle=FormBorderStyle.FixedDialog;
            ClientSize=new Size(U(456),U(217));BackColor=Color.White;ForeColor=Color.FromArgb(23,34,53);
            Font=new Font(T("Segoe UI","Microsoft YaHei UI"),9.5f,FontStyle.Regular,GraphicsUnit.Point);
            Place(strip,0,0,456,4);strip.BackColor=accent;
            Place(title,22,20,420,34);title.Font=new Font(Font.FontFamily,13f,FontStyle.Bold);
            title.Text=T("Uninstall FullRes PDF?","要卸载“原图 PDF”吗？");
            Place(info,24,64,408,90);info.ForeColor=Color.FromArgb(61,74,89);
            info.Text=T("After confirming, save your work and close all Word windows. The add-in will then be removed.\n\nYour Word documents and PDFs will be kept.","确认后，请保存文档并退出 Word。插件将在所有 Word 窗口关闭后卸载。\n\nWord 文档和已导出的 PDF 都会保留。");
            Place(dismiss,214,163,100,34);dismiss.Text=T("Cancel","取消");dismiss.TabIndex=0;
            dismiss.BackColor=Color.White;dismiss.FlatStyle=FlatStyle.Flat;
            dismiss.FlatAppearance.BorderColor=Color.FromArgb(183,193,205);
            Place(confirm,324,163,108,34);confirm.Text=T("Uninstall","确认卸载");confirm.TabIndex=1;
            confirm.BackColor=accent;confirm.ForeColor=Color.White;confirm.FlatStyle=FlatStyle.Flat;
            confirm.FlatAppearance.BorderColor=accent;
            dismiss.Click+=(s,e)=>Close();
            CancelButton=dismiss;AcceptButton=dismiss;
            confirm.Click+=(s,e)=>BeginWait();
            timer.Tick+=(s,e)=>TryRemove();
            FormClosed+=(s,e)=>{timer.Stop();timer.Dispose();};
            Shown+=(s,e)=>{Activate();dismiss.Focus();};
        }
        void BeginWait(){
            confirm.Enabled=false;confirm.Visible=false;
            title.Text=T("Waiting for Word to close","正在等待 Word 退出");
            info.Text=T("Save your work and close all Word windows. Removal will start automatically.\n\nYou can cancel before removal starts.","请保存工作并关闭所有 Word 窗口，卸载将自动开始。\n\n你可以在卸载开始前取消。");
            dismiss.Left=U(292);dismiss.Width=U(140);dismiss.Text=T("Cancel uninstall","取消卸载");
            dismiss.Focus();timer.Start();
        }
        bool WordRunning(){
            var all=Process.GetProcessesByName("WINWORD");
            try{
                foreach(var p in all) {
                    try{if(p.SessionId==mySession && !p.HasExited)return true;}
                    catch(InvalidOperationException){}
                }
                return false;
            }finally{foreach(var p in all)p.Dispose();}
        }
        void TryRemove(){
            try{
                if(WordRunning()){noWord=0;return;}
                if(++noWord<2)return;
                timer.Stop();
                if(MsiQueryProductState(Product.Code)!=5) {
                    title.Text=T("This version is no longer installed","此版本已不在安装列表中");
                    info.Text=T("If you updated the add-in, use Uninstall add-in in the new version.","若已更新插件，请在新版本中选择“卸载插件”。");
                    dismiss.Text=T("Close","关闭");return;
                }
                var msi=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,"msiexec.exe"),
                    "/x "+Product.Code+" /passive /norestart"){
                    UseShellExecute=false, WorkingDirectory=Environment.SystemDirectory };
                using (var child=Process.Start(msi)){
                    if(child==null)throw new InvalidOperationException(T("Could not start Windows Installer.","无法启动 Windows Installer。"));
                }
                Close();
            }catch(Exception e){
                timer.Stop();title.Text=T("Could not start the uninstall","未能开始卸载");
                info.Text=T("You can remove FullRes PDF Plugin for Word in Windows Settings under Installed apps.\n","可在 Windows 设置的“已安装的应用”中卸载 FullRes PDF Plugin for Word。\n")+e.Message;
                dismiss.Text=T("Close","关闭");
            }
        }
        [STAThread] static void Main(){
            try{
                bool created;
                using (var single=new Mutex(true,@"Local\FullResWord-Remove-"+Product.Code,out created)){
                    if(!created){
                        MessageBox.Show(T("The uninstall window is already open. Select it on the taskbar.","卸载窗口已打开，请在任务栏中切换到该窗口。"),T("FullRes PDF","原图 PDF"));
                        return;
                    }
                    SetProcessDPIAware();
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    using(var window=new RemoveWindow())Application.Run(window);
                }
            }catch(Exception ex){MessageBox.Show(ex.Message,T("FullRes PDF","原图 PDF"),MessageBoxButtons.OK,MessageBoxIcon.Warning);}
        }
    }
}
