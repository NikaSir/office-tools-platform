using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OfficeTools {
    internal static class SettingsBackupUi {
        sealed class PreviewWindow:NikaSWindow {internal void Prepare(){InitializeNikaSChrome();ApplyLauncherAppearance();}}
        const string RunKey=@"Software\Microsoft\Windows\CurrentVersion\Run",RunValue="OfficeLauncher";
        const string PaneKey=@"Software\NikaS\OutlookMailTicker\ConversationPane",PaneValue="Layout";
        static string Local=>Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        static string Backups=>Path.Combine(Store.Root,"Backups");
        static string Marker=>Path.Combine(Backups,"pending-settings-restore.in-progress");
        static string Pending=>Path.Combine(Backups,"pending-settings-restore.zip");
        static string Unique(string suffix)=>Path.Combine(Backups,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,8)+"-"+suffix+".zip");
        static string Pane(){
            using(var k=Registry.CurrentUser.OpenSubKey(PaneKey)){
                var value=k?.GetValue(PaneValue,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                if(value!=null&&!(value is string))throw new IOException("Неизвестный формат настройки положения дерева.");
                return value as string;
            }
        }
        static void SetPane(string value){
            using(var k=Registry.CurrentUser.CreateSubKey(PaneKey)){
                if(value==null)k.DeleteValue(PaneValue,false);else k.SetValue(PaneValue,value,RegistryValueKind.String);
            }
        }
        static bool ClientsRunning(){
            int session=Process.GetCurrentProcess().SessionId;
            foreach(string name in new[]{"OUTLOOK","WINWORD","OfficeAgenda","OfficeMailTicker","OfficeToolsAddinSettings","OfficeToolsAddinSetup"}){
                foreach(var p in Process.GetProcessesByName(name))using(p){try{if(p.SessionId==session&&!p.HasExited)return true;}catch(InvalidOperationException){}}
            }
            return false;
        }
        internal static void Save(IWin32Window owner){
            try{
                Directory.CreateDirectory(Backups);
                using(var dialog=new SaveFileDialog{Title="Сохранить настройки Office Tools",Filter="Архив настроек (*.zip)|*.zip",DefaultExt="zip",AddExtension=true,OverwritePrompt=false,InitialDirectory=Backups,FileName="OfficeTools-settings-"+DateTime.Now.ToString("yyyyMMdd-HHmmss")+".zip"}){
                    if(dialog.ShowDialog(owner)!=DialogResult.OK)return;
                    bool waves=MessageBox.Show(owner,"Включить WAV-файлы из папки Sound?\nНастройки могут содержать адреса, имена и пути. Храните архив в личной защищённой папке.","Резервное копирование",MessageBoxButtons.YesNo,MessageBoxIcon.Question)==DialogResult.Yes;
                    SettingsBackup.Export(dialog.FileName,Store.Root,Local,Store.StartupEnabled(),Pane(),waves);
                    MessageBox.Show(owner,"Архив настроек сохранён. Внешние WAV-файлы вне Sound, приложения и регистрация расширений не копируются.","Резервное копирование",MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
            }catch(Exception e){MessageBox.Show(owner,e.Message,"Резервное копирование",MessageBoxButtons.OK,MessageBoxIcon.Error);}
        }
        static bool Confirm(IWin32Window owner,SettingsSnapshot snapshot,string caption){
            using(var form=new PreviewWindow{Text=caption,Size=new System.Drawing.Size(660,500),MinimumSize=new System.Drawing.Size(480,380),StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,MaximizeBox=false}){
                Brand.FormStyle(form);
                var content=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(20)};
                content.RowStyles.Add(new RowStyle(SizeType.AutoSize));content.RowStyles.Add(new RowStyle(SizeType.Percent,100));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                content.Controls.Add(new Label{Text="Проверьте содержимое. COM-регистрация не переносится. Несовпадающие WAV не заменяются.",AutoSize=true,MaximumSize=new System.Drawing.Size(560,0)},0,0);
                content.Controls.Add(new TextBox{Text=SettingsBackup.Preview(snapshot),Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,WordWrap=false,Dock=DockStyle.Fill,Margin=new Padding(0,12,0,12)},0,1);
                var row=new FlowLayoutPanel{FlowDirection=FlowDirection.RightToLeft,Dock=DockStyle.Fill,AutoSize=true};
                var yes=new NikaSSettingsButton{Text="Восстановить",AutoSize=true,DialogResult=DialogResult.OK};var no=new NikaSSettingsButton{Text="Отмена",AutoSize=true,DialogResult=DialogResult.Cancel};
                row.Controls.Add(yes);row.Controls.Add(no);content.Controls.Add(row,0,2);form.Controls.Add(content);form.CancelButton=no;Brand.Apply(form);Brand.ButtonStyle(yes,true);form.Prepare();
                return form.ShowDialog(owner)==DialogResult.OK;
            }
        }
        internal static void Stage(IWin32Window owner){
            try {
                Directory.CreateDirectory(Backups);
                if(File.Exists(Pending))throw new IOException("Есть ожидающее восстановление. Завершите Launcher и запустите его вновь для проверки или отмены.");
                using(var dialog=new OpenFileDialog{Title="Выберите архив настроек",Filter="Архив настроек (*.zip)|*.zip",CheckFileExists=true,InitialDirectory=Backups}){
                    if(dialog.ShowDialog(owner)!=DialogResult.OK)return;
                    var snap=SettingsBackup.Read(dialog.FileName);
                    if(!Confirm(owner,snap,"Восстановление настроек"))return;
                    // Store the verified source separately. It is checked and previewed again before any application.
                    string temp=Unique("pending");
                    try{File.Copy(dialog.FileName,temp,false);SettingsBackup.Read(temp);File.Move(temp,Pending);}finally{if(File.Exists(temp))File.Delete(temp);}
                    MessageBox.Show(owner,"Архив подготовлен. Закройте Outlook, Word, Agenda, Mail Ticker и завершите Launcher через «Выход». При следующем запуске подтвердите восстановление. До этого настройки не меняются.","Восстановление настроек",MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
            }catch(Exception e){MessageBox.Show(owner,e.Message,"Восстановление настроек",MessageBoxButtons.OK,MessageBoxIcon.Error);}
        }
        internal static bool ApplyPending(){
            if(File.Exists(Marker)){MessageBox.Show("Незавершённое восстановление. Не запускайте Office Tools. Проверьте резервную копию в Backups и журнал pending-settings-restore.in-progress. Автоматический повтор заблокирован.","Восстановление настроек");return false;}
            if(!File.Exists(Pending))return true;
            try{
                var snapshot=SettingsBackup.Read(Pending);
                if(!Confirm(null,snapshot,"Восстановить настройки перед запуском?")){
                    File.Move(Pending,Unique("cancelled-restore"));
                    return true;
                }
                if(ClientsRunning()){MessageBox.Show("Закройте Outlook, Word и компоненты Office Tools. Launcher не запущен, ожидающий архив сохранён.","Восстановление настроек");return false;}
                object run;RegistryValueKind kind=RegistryValueKind.String;
                using(var key=Registry.CurrentUser.OpenSubKey(RunKey)){
                    run=key?.GetValue(RunValue,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                    if(run!=null)kind=key.GetValueKind(RunValue);
                }
                string backup=Unique("before-restore");
                SettingsBackup.Restore(snapshot,Store.Root,Local,backup,()=>run!=null,Pane,enable=>{
                    using(var key=Registry.CurrentUser.CreateSubKey(RunKey)){
                        if(enable&&run!=null)key.SetValue(RunValue,run,kind);else key.DeleteValue(RunValue,false);
                    }
                },SetPane,()=>{using(var journal=new FileStream(Marker,FileMode.CreateNew,FileAccess.Write,FileShare.None)){byte[] bytes=System.Text.Encoding.UTF8.GetBytes(backup);journal.Write(bytes,0,bytes.Length);journal.Flush(true);}},()=>File.Delete(Marker));
                File.Move(Pending,Unique("applied-restore"));
                File.Delete(Marker);
                MessageBox.Show("Настройки восстановлены. Резервная копия: "+backup+"\nПроверьте пути приложений, ВКС, мониторы и сигналы; затем при необходимости включите автозапуск и управление Outlook.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);
                return true;
            }catch(Exception e){MessageBox.Show("Восстановление не завершено. Launcher не запущен. "+e.Message,"Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Error);return false;}
        }
    }
}
