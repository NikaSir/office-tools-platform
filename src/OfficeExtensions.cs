using System;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace OfficeTools {
    internal enum ExtensionState { NotRegistered, Current, OtherOwned, Unknown, NeedsRecovery }
    internal enum ExtensionAction { Install, Update, Remove, Recover }
    internal sealed class ExtensionSpec {
        internal readonly string App, ProcessName, Clsid;
        internal ExtensionSpec(string app,string process,string clsid) {App=app;ProcessName=process;Clsid=clsid;}
        internal string InstallerPath(string root)=>Path.Combine(root,"Extensions","Office Tools Add-in","OfficeToolsAddinSetup.exe");
        internal string Journal=>@"Software\OfficeTools\Addin\Transaction\"+App;
    }
    internal sealed class ExtensionInfo {
        internal ExtensionState State;
        internal bool PackageReady, AppRunning, TreeConflict;
        internal string Detail;
        internal bool Can(ExtensionAction action) {
            if(!PackageReady||AppRunning||State==ExtensionState.Unknown)return false;
            if(action==ExtensionAction.Recover)return State==ExtensionState.NeedsRecovery;
            if(TreeConflict&&(action==ExtensionAction.Install||action==ExtensionAction.Update))return false;
            if(State==ExtensionState.NeedsRecovery)return false;
            if(action==ExtensionAction.Install)return State==ExtensionState.NotRegistered;
            if(action==ExtensionAction.Update)return State==ExtensionState.OtherOwned||State==ExtensionState.Current;
            return action==ExtensionAction.Remove&&(State==ExtensionState.OtherOwned||State==ExtensionState.Current);
        }
    }
    internal static class OfficeExtensions {
        internal const string Version="1.0.0-beta010";
        // Pinned exact installer emitted by the reviewed office-link candidate CI.
        internal const string InstallerHash="33d5d5f6891ab479f588a959421f55fbd7e5a20bb0ed89d40f470e2825392e71";
        internal static readonly ExtensionSpec[] Specs={
            new ExtensionSpec("Word","WINWORD","{9432D97B-45C0-49CA-8772-5B5E4F6F8137}"),
            new ExtensionSpec("Outlook","OUTLOOK","{6C1AE129-55C6-46DA-95D2-41DC4AED5360}")
        };
        internal static string Hash(Stream stream){using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-","");}
        internal static bool MatchesHash(Stream stream,string expected)=>String.Equals(Hash(stream),expected,StringComparison.OrdinalIgnoreCase);
        internal static bool Ordinary(string path) {
            if(!Path.IsPathRooted(path)||path.StartsWith(@"\\",StringComparison.Ordinal)||new DriveInfo(Path.GetPathRoot(path)).DriveType!=DriveType.Fixed)return false;
            var full=Path.GetFullPath(path);
            for(string p=full;!String.IsNullOrEmpty(p);p=Path.GetDirectoryName(p))
                if((File.GetAttributes(p)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)return false;
            return File.Exists(full);
        }
        static FileStream OpenVerified(string root,ExtensionSpec spec) {
            var path=spec.InstallerPath(root);
            if(!Ordinary(path))throw new IOException("Нет локального установщика Office Tools Add-in "+Version+".");
            var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
            try{if(!MatchesHash(stream,InstallerHash))throw new IOException("OfficeToolsAddinSetup.exe: контрольная сумма не совпадает. Запуск запрещён.");return stream;}
            catch{stream.Dispose();throw;}
        }
        // Read-only gate uses the very same verifier as registration.
        internal static void VerifyPackageAt(string root) { using(var stream=OpenVerified(root,Specs[1])){} }
        internal static bool Running(ExtensionSpec spec) {
            var processes=Process.GetProcessesByName(spec.ProcessName);
            try{return processes.Length!=0;}
            finally{foreach(var p in processes)p.Dispose();}
        }
        internal static ExtensionState Classify(int present,bool owned,bool exact) {
            if(present==0)return ExtensionState.NotRegistered;
            if(!owned||present!=3)return ExtensionState.Unknown;
            return exact?ExtensionState.Current:ExtensionState.OtherOwned;
        }
        internal static ExtensionState ParseStatus(int code,string output) {
            if(code!=0)return ExtensionState.Unknown;
            switch((output??"").Split('\n')[0].Trim()){
                case "current":return ExtensionState.Current;
                case "other-owned":return ExtensionState.OtherOwned;
                case "not-registered":return ExtensionState.NotRegistered;
                default:return ExtensionState.Unknown;
            }
        }
        static bool RecoveryNeeded(ExtensionSpec spec) {
            using(var user=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64))
            using(var j=user.OpenSubKey(spec.Journal))
                return j!=null&&String.Equals(j.GetValue("OfficeToolsAddinOwner") as string,spec.Clsid,StringComparison.Ordinal);
        }
        static string Invoke(string root,ExtensionSpec spec,string verb,out int code) {
            var start=new ProcessStartInfo(spec.InstallerPath(root),verb+" "+spec.App){UseShellExecute=false,WorkingDirectory=Path.GetDirectoryName(spec.InstallerPath(root)),CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
            using(var p=Process.Start(start)){
                var stdout=p.StandardOutput.ReadToEndAsync();var stderr=p.StandardError.ReadToEndAsync();
                if((verb=="status"||verb=="tree-status")&&!p.WaitForExit(5000)){p.Kill();p.WaitForExit();throw new TimeoutException("Проверка состояния не завершилась.");}
                p.WaitForExit();Task.WaitAll(stdout,stderr);code=p.ExitCode;
                return (stdout.Result+"\n"+stderr.Result).Trim();
            }
        }
        internal static ExtensionInfo Inspect(string root,ExtensionSpec spec) {
            var info=new ExtensionInfo{State=ExtensionState.Unknown,Detail=""};
            try{info.AppRunning=Running(spec);using(OpenVerified(root,spec)){
                info.PackageReady=true;
                int code;string output=Invoke(root,spec,"status",out code);
                info.State=ParseStatus(code,output);
                if(info.State==ExtensionState.Unknown&&RecoveryNeeded(spec))info.State=ExtensionState.NeedsRecovery;
                if(info.State==ExtensionState.Unknown||info.State==ExtensionState.NeedsRecovery)info.Detail=output;
                if(output.Contains("load-disabled"))info.Detail="Загрузка в Office ограничена; проверьте параметры надстроек.";
            }}catch(Exception ex){info.Detail=ex.Message;}
            if(spec.App=="Outlook"&&ConversationExtension.RegistrationExists()){
                info.TreeConflict=true;info.Detail+=" Отдельное дерево зарегистрировано: сначала отключите и удалите его в «Расширениях».";
            }
            if(info.AppRunning)info.Detail=(info.Detail+" Закройте "+spec.App+" перед выполнением команды.").Trim();
            return info;
        }
        internal static ConversationState TreeStatus(string root) {
            var spec=Specs[1];
            using(OpenVerified(root,spec)){
                int code;string output=Invoke(root,spec,"tree-status",out code);
                if(code!=0)return ConversationState.Error;
                switch(output.Split('\n')[0].Trim()){
                    case "tree-enabled":return ConversationState.Current;
                    case "tree-disabled":return ConversationState.Absent;
                    default:return ConversationState.Error;
                }
            }
        }
        internal static string RunTree(string root,bool enable) {
            var spec=Specs[1];
            using(OpenVerified(root,spec)){
                if(ConversationExtension.Running()||ConversationExtension.RegistrationExists())throw new InvalidOperationException("Закройте Outlook и Mail Ticker; исключите отдельное дерево.");
                int code;string output=Invoke(root,spec,enable?"tree-enable":"tree-disable",out code);
                if(code!=0)return "Ошибка управления встроенным деревом (код "+code+"). "+output;
                var after=TreeStatus(root);
                if(after!=(enable?ConversationState.Current:ConversationState.Absent))return "Ошибка контрольной проверки дерева.";
                return enable?"Встроенное дерево включено. Запустите Outlook для испытаний.":"Эксперимент отключён; единая надстройка сохранена.";
            }
        }
        internal static string StateText(ExtensionState state) {
            switch(state){case ExtensionState.Current:return "Зарегистрирована · "+Version;case ExtensionState.OtherOwned:return "Зарегистрирована · другая версия";case ExtensionState.NotRegistered:return "Единая надстройка не зарегистрирована";case ExtensionState.NeedsRecovery:return "Нужно восстановление";default:return "Требуется проверка";}
        }
        internal static string ResultText(int code) {
            switch(code){case 0:return "Установщик завершил операцию.";case 2:return "Операция отменена.";case 3:return "Операция завершена с замечаниями.";default:return "Ошибка установщика (код "+code+").";}
        }
        internal static string Run(string root,ExtensionSpec spec,ExtensionAction action) {
            var state=Inspect(root,spec);if(!state.Can(action))throw new InvalidOperationException("Команда недоступна. "+state.Detail);
            using(OpenVerified(root,spec)){
                if(Running(spec))throw new InvalidOperationException("Сохраните работу и закройте "+spec.App+".");
                if(spec.App=="Outlook"&&(action==ExtensionAction.Install||action==ExtensionAction.Update)&&ConversationExtension.RegistrationExists())
                    throw new InvalidOperationException("Сначала отключите и удалите отдельное дерево переписки.");
                string verb=action==ExtensionAction.Remove?"remove":action==ExtensionAction.Recover?"recover":"install";
                int code;string details=Invoke(root,spec,verb,out code);
                if(details.Length>2500)details=details.Substring(0,2500)+"…";
                return ResultText(code)+"\n\n"+details;
            }
        }
    }
}
