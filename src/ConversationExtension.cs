using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;

namespace OfficeTools {
    internal enum ConversationState { Unverified, Absent, Current, OtherOwned, Conflict, Error }
    internal sealed class ConversationInfo {
        internal ConversationState State;
        internal bool PackageReady, AppRunning;
        internal string Detail;
        internal bool Can(ExtensionAction action) {
            if(!PackageReady||AppRunning)return false;
            if(action==ExtensionAction.Install)return State==ConversationState.Absent;
            if(action==ExtensionAction.Update||action==ExtensionAction.Remove)
                return State==ConversationState.Current||State==ConversationState.OtherOwned;
            return false;
        }
    }

    // Only the exact Ticker candidate implements protocol 1. No discovery, download,
    // shell execution, COM registration or registry writes in Launcher.
    internal static class ConversationExtension {
        internal const string Version="0.4.56-beta003 / 0.4.56-beta004 / 0.4.56-beta005 / 0.4.56-beta006";
        internal const string ManifestName="OfficeMailTicker.integrity";
        internal static readonly string[] Names={"OfficeMailTicker.exe","OfficeMailTicker.Addin.dll","OfficeMailTicker.exe.config",ManifestName};
        static readonly string[] TreeKeys={
            @"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin",
            @"Software\Classes\CLSID\{18BB805B-78F9-46FB-81B9-B52BF73BDA16}",
            @"Software\Classes\CLSID\{7A3AB40E-9844-4D0A-AB88-EEC48ECB3685}",
            @"Software\Classes\NikaS.OutlookMailTicker.Addin",
            @"Software\Classes\NikaS.OutlookMailTicker.TreePane",
            @"Software\NikaS\OutlookMailTicker\OutlookAddin"
        };
        internal static string DirectoryPath(string root)=>Path.Combine(root,"Apps","Office Mail Ticker");
        internal static bool ValidDigest(string value)=>value!=null&&value.Length==64&&value.All(Uri.IsHexDigit);

        // Independent expected digest is explicitly supplied from the reviewed CI summary,
        // never read from the package or automatically accepted from locally computed data.
        internal static bool MatchManifest(Stream manifest,Stream exe,Stream dll,Stream config,string expected) {
            if(!ValidDigest(expected)||manifest.Length!=488)return false;
            manifest.Position=0;
            if(!OfficeExtensions.MatchesHash(manifest,expected))return false;
            manifest.Position=0;
            using(var reader=new BinaryReader(manifest,Encoding.ASCII,true)) {
                if(Encoding.ASCII.GetString(reader.ReadBytes(8))!="OMTSEC01")return false;
                foreach(var stream in new[]{exe,dll,config}) {
                    string hash=BitConverter.ToString(reader.ReadBytes(32)).Replace("-","");
                    stream.Position=0;
                    if(!OfficeExtensions.MatchesHash(stream,hash))return false;
                }
            }
            return true;
        }

        static FileStream OpenLocal(string path) {
            if(!OfficeExtensions.Ordinary(path))throw new IOException("Требуется обычный файл на локальном диске: "+Path.GetFileName(path));
            var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
            try {
                var final=new StringBuilder(32768);
                uint size=GetFinalPathNameByHandle(stream.SafeFileHandle,final,(uint)final.Capacity,0);
                if(size==0||size>=final.Capacity||!String.Equals(final.ToString(),@"\\?\"+Path.GetFullPath(path),StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Не удалось подтвердить локальный путь комплекта.");
                return stream;
            }catch{stream.Dispose();throw;}
        }
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        static extern uint GetFinalPathNameByHandle(SafeFileHandle file,StringBuilder path,uint capacity,uint flags);

        sealed class Verified : IDisposable {
            readonly FileStream[] files=new FileStream[4];
            internal readonly string Exe;
            internal Verified(string root,string pin) {
                Exe=Path.Combine(DirectoryPath(root),Names[0]);
                try {
                    if(!ValidDigest(pin))throw new IOException("Введите SHA-256 манифеста из проверенного отчёта CI.");
                    for(int i=0;i<Names.Length;i++)files[i]=OpenLocal(Path.Combine(DirectoryPath(root),Names[i]));
                    if(!MatchManifest(files[3],files[0],files[1],files[2],pin))
                        throw new IOException("Контрольная сумма манифеста или файла комплекта не совпадает. Запуск запрещён.");
                    var exe=AssemblyName.GetAssemblyName(Exe);
                    var dll=AssemblyName.GetAssemblyName(files[1].Name);
                    if(exe.Name!="OfficeMailTicker"||exe.Version!=new System.Version(0,4,56,0)||
                       !OutlookManager.CompatibleTickerVersion(FileVersionInfo.GetVersionInfo(Exe).ProductVersion)||
                       dll.Name!="OfficeMailTicker.Addin"||dll.Version!=new System.Version(1,0,11,0))
                        throw new IOException("Нужен точный комплект Mail Ticker "+Version+" и надстройка 1.0.11.0.");
                }catch{Dispose();throw;}
            }
            public void Dispose(){foreach(var stream in files)if(stream!=null)stream.Dispose();}
        }

        // Passive inspection also prevents migration to the unified Outlook add-in
        // while any separate tree registration (even partial/foreign) exists.
        internal static bool RegistrationExists(RegistryKey root) {
            foreach(var path in TreeKeys)using(var key=root.OpenSubKey(path))if(key!=null)return true;
            return false;
        }
        internal static bool RegistrationExists() {
            try {
                foreach(var hive in new[]{RegistryHive.CurrentUser,RegistryHive.LocalMachine})
                    foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})
                        using(var root=RegistryKey.OpenBaseKey(hive,view))if(RegistrationExists(root))return true;
                return false;
            }catch{return true;} // inability to inspect must not permit destructive migration
        }
        internal static bool Running() {
            foreach(var name in new[]{"OUTLOOK","OfficeMailTicker","NikaS.OutlookMailTicker"}) {
                var processes=Process.GetProcessesByName(name);
                try{if(processes.Length!=0)return true;}finally{foreach(var p in processes)p.Dispose();}
            }
            return false;
        }
        internal static ConversationState Parse(int code) {
            switch(code){case 20:return ConversationState.Absent;case 21:return ConversationState.Current;
                case 22:return ConversationState.OtherOwned;case 23:return ConversationState.Conflict;default:return ConversationState.Error;}
        }
        static int Invoke(Verified package,string verb) {
            var start=new ProcessStartInfo(package.Exe,"--conversation-extension "+verb) {
                UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=Path.GetDirectoryName(package.Exe)
            };
            start.EnvironmentVariables.Remove("OFFICE_MAIL_TICKER_TEST_CONVERSATION");
            start.EnvironmentVariables.Remove("OFFICE_MAIL_TICKER_EXPERIMENTAL_CONVERSATION");
            using(var p=Process.Start(start)) {
                // A read-only probe may be timed out. Never kill a registration transaction.
                if(verb=="status"&&!p.WaitForExit(5000)){p.Kill();p.WaitForExit();throw new TimeoutException("Проверка дерева переписки не завершилась.");}
                p.WaitForExit();return p.ExitCode;
            }
        }
        internal static string Caption(ConversationState state) {
            switch(state){case ConversationState.Absent:return "Выключено · не зарегистрировано";
                case ConversationState.Current:return "Включено · эксперимент";
                case ConversationState.OtherOwned:return "Прежняя/отключённая регистрация";
                case ConversationState.Conflict:return "Конфликт регистрации";
                case ConversationState.Error:return "Требуется проверка";
                default:return "Комплект не подтверждён";}
        }
        internal static ConversationInfo Inspect(string root,string pin) {
            var info=new ConversationInfo{State=ConversationState.Unverified};
            try {
                info.AppRunning=Running();
                if(!ValidDigest(pin)){
                    info.Detail=(RegistrationExists()?"Регистрация обнаружена. ":"Нет обнаруженной регистрации. ")+
                        "Для проверки и управления подтвердите SHA-256 манифеста из CI; "+Version+".";
                }else using(var candidate=new Verified(root,pin)){
                    info.PackageReady=true;
                    info.State=Parse(Invoke(candidate,"status"));
                    info.Detail=info.State==ConversationState.Conflict
                        ?"Обнаружена чужая/системная регистрация или единая надстройка Outlook. Изменения заблокированы."
                        :info.State==ConversationState.Error?"Ticker не подтвердил состояние или подпись комплекта."
                        :"Явный эксперимент, отдельный от Office Link. Регистрация не подтверждает фактическую загрузку в Outlook.";
                }
            }catch(Exception ex){info.PackageReady=false;info.State=ConversationState.Error;info.Detail=ex.Message;}
            if(info.AppRunning)info.Detail+=" Закройте Outlook и Mail Ticker.";
            return info;
        }
        internal static string Run(string root,string pin,ExtensionAction action) {
            // Reverify everything after confirmation; hold the verified files through the operation.
            using(var verified=new Verified(root,pin)){
                var state=new ConversationInfo{PackageReady=true,State=Parse(Invoke(verified,"status")),AppRunning=Running()};
                if(!state.Can(action))throw new InvalidOperationException("Команда недоступна: "+Caption(state.State)+". Закройте Outlook и Mail Ticker.");
                if(Running())throw new InvalidOperationException("Сохраните работу и закройте Outlook и Mail Ticker.");
                int code=Invoke(verified,action==ExtensionAction.Remove?"remove":"enable");
                if(code!=0)return "Ошибка управления деревом (код "+code+"). Проверьте состояние; настройки Outlook и Office Link вручную не меняйте.";
                var after=Parse(Invoke(verified,"status"));
                var expected=action==ExtensionAction.Remove?ConversationState.Absent:ConversationState.Current;
                if(after!=expected)return "Ошибка контрольной проверки: "+Caption(after)+".";
                return action==ExtensionAction.Remove?"Эксперимент отключён; регистрация снята.":"Эксперимент включён; комплект зарегистрирован. Запустите Ticker и Outlook вручную.";
            }
        }
    }
}

