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
        internal bool PackageReady, AppRunning, UnifiedReady, Legacy;
        internal string Detail;
        internal bool Can(ExtensionAction action) {
            if(AppRunning)return false;
            if(Legacy)return PackageReady&&action==ExtensionAction.Remove&&(State==ConversationState.Current||State==ConversationState.OtherOwned);
            if(!UnifiedReady)return false;
            if(action==ExtensionAction.Remove)return State==ConversationState.Current;
            if(!PackageReady)return false;
            if(action==ExtensionAction.Install)return State==ConversationState.Absent;
            if(action==ExtensionAction.Update)return State==ConversationState.Current;
            return false;
        }
    }

    // Only the exact Ticker candidate implements protocol 1. No discovery, download,
    // shell execution, COM registration or registry writes in Launcher.
    internal static class ConversationExtension {
        internal const string Version="0.4.56-beta012";
        internal const string ApprovedManifest="0147dbcc2bb9d68e3bcf9def3272dca51bcff4cfdff11036f63af82155a94f20";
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
            return ManifestFailure(manifest,exe,dll,config,expected)==null;
        }
        static string ManifestFailure(Stream manifest,Stream exe,Stream dll,Stream config,string expected) {
            if(!ValidDigest(expected)||manifest.Length!=488)return ManifestName+": неверный размер или контрольная сумма.";
            manifest.Position=0;
            if(!OfficeExtensions.MatchesHash(manifest,expected))return ManifestName+": контрольная сумма не совпадает.";
            manifest.Position=0;
            using(var reader=new BinaryReader(manifest,Encoding.ASCII,true)) {
                if(Encoding.ASCII.GetString(reader.ReadBytes(8))!="OMTSEC01")return ManifestName+": неверный формат.";
                int index=0;
                foreach(var stream in new[]{exe,dll,config}) {
                    string hash=BitConverter.ToString(reader.ReadBytes(32)).Replace("-","");
                    stream.Position=0;
                    if(!OfficeExtensions.MatchesHash(stream,hash))return Names[index]+": контрольная сумма не совпадает.";
                    index++;
                }
            }
            return null;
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
                    if(pin!=null&&!String.Equals(pin,ApprovedManifest,StringComparison.OrdinalIgnoreCase))throw new IOException("SHA-256 не соответствует согласованному комплекту beta032.");
                    pin=ApprovedManifest;
                    for(int i=0;i<Names.Length;i++)files[i]=OpenLocal(Path.Combine(DirectoryPath(root),Names[i]));
                    string failure=ManifestFailure(files[3],files[0],files[1],files[2],pin);
                    if(failure!=null)throw new IOException(failure+" Запуск запрещён.");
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

        internal static void VerifyPackageAt(string root) { using(var package=new Verified(root,null)){} }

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
            switch(state){case ConversationState.Absent:return "Выключено · эксперимент";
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
                info.Legacy=RegistrationExists();
                if(info.Legacy){
                    using(var candidate=new Verified(root,pin)){
                        info.PackageReady=true;
                        info.State=Parse(Invoke(candidate,"status"));
                        info.Detail=info.State==ConversationState.Conflict
                            ?"Обнаружена чужая регистрация или единая надстройка. Сначала снимите конфликтующую регистрацию штатным способом."
                            :"Прежнее отдельное дерево: доступно только отключение и удаление.";
                    }
                }else{
                    info.State=OfficeExtensions.TreeStatus(root);
                    info.UnifiedReady=info.State==ConversationState.Current||info.State==ConversationState.Absent;
                    if(!info.UnifiedReady){info.Detail="Сначала установите или обновите единую надстройку Office Tools — Outlook.";return info;}
                    info.Detail="Встроенная панель единой надстройки Outlook. Явное включение эксперимента.";
                    using(var candidate=new Verified(root,pin))info.PackageReady=true;
                }
            }catch(Exception ex){info.PackageReady=false;if(!info.UnifiedReady)info.State=ConversationState.Error;info.Detail=ex.Message;}
            if(info.AppRunning)info.Detail+=" Закройте Outlook и Mail Ticker.";
            return info;
        }
        internal static string Run(string root,string pin,ExtensionAction action) {
            var state=Inspect(root,pin);
            if(!state.Can(action)||Running())throw new InvalidOperationException("Команда недоступна: "+state.Detail);
            if(state.Legacy){
                using(var verified=new Verified(root,pin)){
                    if(action!=ExtensionAction.Remove||Running()||!RegistrationExists())throw new InvalidOperationException("Прежнее дерево можно только удалить.");
                    int code=Invoke(verified,"remove");
                    if(code!=0)return "Ошибка удаления отдельного дерева (код "+code+").";
                    return !RegistrationExists()?"Прежнее дерево удалено. Установите единую надстройку Outlook.":"Ошибка контрольной проверки прежней регистрации.";
                }
            }
            if(action==ExtensionAction.Remove)return OfficeExtensions.RunTree(root,false);
            using(var verified=new Verified(root,pin)){
                if(Running()||RegistrationExists())throw new InvalidOperationException("Закройте Outlook и Mail Ticker; исключите конфликт регистрации.");
                return OfficeExtensions.RunTree(root,true);
            }
        }
    }
}
