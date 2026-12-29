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
        static string Marker=>Path.Combine(Backups,SettingsBackup.LegacyMarkerName);
        static string Pending=>Path.Combine(Backups,SettingsBackup.PendingName);
        static string Unique(string suffix)=>Path.Combine(Backups,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,8)+"-"+suffix+".zip");
        static string Pane(){
            using(var k=Registry.CurrentUser.OpenSubKey(PaneKey)){
                var value=k?.GetValue(PaneValue,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                if(value!=null&&!(value is string))throw new IOException("Неизвестный формат настройки положения дерева.");
                return value as string;
            }
        }
        static RestoreRegistryValue RegistryRead(string path,string name){
            using(var key=Registry.CurrentUser.OpenSubKey(path)){
                var value=key?.GetValue(name,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                if(value==null)return RestoreRegistryValue.Absent();
                if(!(value is string))throw new IOException("Неизвестный формат настройки реестра: "+name);
                var result=new RestoreRegistryValue{Value=(string)value,Kind=(int)key.GetValueKind(name)};
                result.Validate();return result;
            }
        }
        static void RegistryWrite(string path,string name,RestoreRegistryValue value){
            value.Validate();
            if(value.Value==null){
                using(var key=Registry.CurrentUser.OpenSubKey(path,true)){if(key!=null){key.DeleteValue(name,false);key.Flush();}}
            }else{
                using(var key=Registry.CurrentUser.CreateSubKey(path)){key.SetValue(name,value.Value,(RegistryValueKind)value.Kind);key.Flush();}
            }
        }
        static RestoreRegistryValue ReadStartup()=>RegistryRead(RunKey,RunValue);
        static RestoreRegistryValue ReadPane()=>RegistryRead(PaneKey,PaneValue);
        static void WriteStartup(RestoreRegistryValue value)=>RegistryWrite(RunKey,RunValue,value);
        static void WritePane(RestoreRegistryValue value)=>RegistryWrite(PaneKey,PaneValue,value);
        internal static void OpenHistory(IWin32Window owner){
            try{
                Directory.CreateDirectory(Backups);
                Process.Start(new ProcessStartInfo{FileName=Backups,UseShellExecute=true});
            }catch(Exception e){MessageBox.Show(owner,e.Message,"Журнал восстановления",MessageBoxButtons.OK,MessageBoxIcon.Error);}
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
                if(SettingsBackup.HasJournal(Backups)||SettingsBackup.HasLegacyMarker(Backups)||SettingsBackup.HasPending(Backups))throw new IOException("Есть ожидающее восстановление. Завершите Launcher и запустите его вновь для проверки или отмены.");
                using(var dialog=new OpenFileDialog{Title="Выберите архив настроек",Filter="Архив настроек (*.zip)|*.zip",CheckFileExists=true,InitialDirectory=Backups}){
                    if(dialog.ShowDialog(owner)!=DialogResult.OK)return;
                    var snap=SettingsBackup.Read(dialog.FileName);
                    if(snap.Missing!=null)throw new InvalidDataException("Выберите переносимый архив настроек, а не локальный архив отката.");
                    if(!Confirm(owner,snap,"Восстановление настроек"))return;
                    // Store the verified source separately. It is checked and previewed again before any application.
                    string temp=Unique("pending");
                    try{File.Copy(dialog.FileName,temp,false);SettingsBackup.Read(temp);File.Move(temp,Pending);}finally{if(File.Exists(temp))File.Delete(temp);}
                    MessageBox.Show(owner,"Архив подготовлен. Закройте Outlook, Word, Agenda, Mail Ticker и завершите Launcher через «Выход». При следующем запуске подтвердите восстановление. До этого настройки не меняются.","Восстановление настроек",MessageBoxButtons.OK,MessageBoxIcon.Information);
                }
            }catch(Exception e){MessageBox.Show(owner,e.Message,"Восстановление настроек",MessageBoxButtons.OK,MessageBoxIcon.Error);}
        }
        // A recovery dialog is usable before constructing Launcher or reading its catalog.
        internal static Form RecoveryDialog(string heading,string detail,string action,bool enabled,Action openHistory){
            var form=new PreviewWindow{Text="Восстановление Office Tools",Size=new System.Drawing.Size(660,500),MinimumSize=new System.Drawing.Size(480,380),StartPosition=FormStartPosition.CenterScreen,MinimizeBox=false,MaximizeBox=false};
            Brand.FormStyle(form);
            var content=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(20)};
            content.RowStyles.Add(new RowStyle(SizeType.AutoSize));content.RowStyles.Add(new RowStyle(SizeType.Percent,100));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var label=new Label{Text=heading,AutoSize=true,MaximumSize=new System.Drawing.Size(560,0),Margin=new Padding(0,0,0,8)};
            content.Controls.Add(label,0,0);
            content.SizeChanged+=(sender,e)=>label.MaximumSize=new System.Drawing.Size(Math.Max(100,content.ClientSize.Width-content.Padding.Horizontal),0);
            content.Controls.Add(new TextBox{Name="RecoveryDetails",Text=detail,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,WordWrap=false,Dock=DockStyle.Fill,Margin=new Padding(0,0,0,12)},0,1);
            var row=new FlowLayoutPanel{FlowDirection=FlowDirection.RightToLeft,Dock=DockStyle.Fill,AutoSize=true,WrapContents=true};
            var yes=new NikaSSettingsButton{Name="RecoverSettings",Text=action,AutoSize=true,Enabled=enabled,DialogResult=DialogResult.OK};
            var no=new NikaSSettingsButton{Name="ExitRecovery",Text="Закрыть",AutoSize=true,DialogResult=DialogResult.Cancel};
            var history=new NikaSSettingsButton{Name="RecoveryHistory",Text="Архив и журнал…",AutoSize=true};
            history.Click+=(s,e)=>openHistory();
            row.Controls.Add(yes);row.Controls.Add(no);row.Controls.Add(history);content.Controls.Add(row,0,2);
            form.Controls.Add(content);form.CancelButton=no;Brand.Apply(form);Brand.ButtonStyle(yes,true);form.Prepare();
            return form;
        }
        static bool AskRecovery(string heading,string detail,string action,bool enabled){
            using(var form=RecoveryDialog(heading,detail,action,enabled,()=>OpenHistory(null)))return form.ShowDialog()==DialogResult.OK;
        }
        static SettingsSnapshot ReadLegacy(){
            // 0.1.3 stored an absolute before-restore ZIP path, not a transaction. Never accept arbitrary paths.
            var info=new FileInfo(Marker);
            if(info.Length>4096||(info.Attributes&FileAttributes.ReparsePoint)!=0)throw new InvalidDataException("Повреждён прежний маркер.");
            var path=Path.GetFullPath(File.ReadAllText(Marker));
            if(!String.Equals(Path.GetDirectoryName(path),Path.GetFullPath(Backups),StringComparison.OrdinalIgnoreCase)||
               !Path.GetFileName(path).EndsWith("-before-restore.zip",StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Прежний маркер не указывает на локальную резервную копию.");
            return SettingsBackup.Read(path);
        }
        internal static bool ApplyPending(){
            try{
                if(SettingsBackup.HasJournal(Backups)){
                    var j=SettingsBackup.ReadJournal(Backups);
                    bool prepared=j.State=="prepared";
                    string detail=SettingsBackup.DescribeRecovery(Backups,j);
                    if(!AskRecovery(prepared?"Обнаружен прерванный импорт. Сначала верните исходные настройки.":"Операция завершена. Требуется завершить обработку журнала.",
                        detail,prepared?"Откатить изменения":"Завершить",true))return false;
                    if(ClientsRunning())throw new IOException("Закройте Outlook, Word и компоненты Office Tools; затем повторно запустите Launcher.");
                    SettingsBackup.Recover(Backups,Store.Root,Local,ReadStartup,ReadPane,WriteStartup,WritePane);
                    MessageBox.Show(prepared?"Исходные настройки восстановлены. Launcher закрывается; при следующем запуске действуют прежние настройки.":"Операция завершена. Запустите Launcher вручную.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return false; // no background startup in the recovery invocation
                }
                if(SettingsBackup.HasLegacyMarker(Backups)){
                    var old=ReadLegacy();
                    if(!AskRecovery("Незавершённый импорт версии 0.1.3. Точный откат невозможен: прежний архив не содержит списка отсутствовавших файлов и исходного значения автозапуска.",
                        "Можно восстановить только известные данные из прежнего архива. Новые файлы не будут удалены по догадке. Автозапуск и управление Outlook будут выключены.\r\n\r\n"+SettingsBackup.Preview(old),
                        "Восстановить известные данные",true))return false;
                    if(ClientsRunning())throw new IOException("Закройте Outlook, Word и компоненты Office Tools; затем повторно запустите Launcher.");
                    SettingsBackup.Restore(old,Store.Root,Local,Backups,ReadStartup,ReadPane,WriteStartup,WritePane,true);
                    MessageBox.Show("Известные настройки восстановлены; проверьте оставшиеся файлы и пути. Launcher закрывается.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    return false;
                }
                if(!SettingsBackup.HasPending(Backups))return true;
                var snapshot=SettingsBackup.Read(Pending);
                if(snapshot.Missing!=null)throw new InvalidDataException("Для импорта нужен переносимый архив настроек.");
                if(!Confirm(null,snapshot,"Восстановить настройки перед запуском?")){
                    File.Move(Pending,Unique("cancelled-restore"));
                    return true;
                }
                if(ClientsRunning())throw new IOException("Закройте Outlook, Word и компоненты Office Tools. Ожидающий архив сохранён.");
                SettingsBackup.Restore(snapshot,Store.Root,Local,Backups,ReadStartup,ReadPane,WriteStartup,WritePane);
                MessageBox.Show("Настройки восстановлены. Архив отката и журнал сохранены в Backups.\nПроверьте пути приложений, ВКС, мониторы и сигналы; затем при необходимости включите автозапуск и управление Outlook.","Office Tools",MessageBoxButtons.OK,MessageBoxIcon.Information);
                return true;
            }catch(Exception e){
                AskRecovery("Восстановление не завершено. Launcher и его автозапуск не продолжаются.",
                    e.Message+"\r\n\r\nАрхив и журнал сохранены. Устраните причину и повторите запуск. Не удаляйте журнал вручную.","Откатить изменения",false);
                return false;
            }
        }
    }
}
