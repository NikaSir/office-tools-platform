using System;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace OfficeTools {
    internal enum ExtensionState { NotRegistered, Current, OtherOwned, Unknown }
    internal enum ExtensionAction { Install, Update, Remove }
    internal sealed class ExtensionSpec {
        internal readonly string App, ProcessName, Prog, Clsid, Owner, InstallerHash, PayloadHash, PayloadName;
        internal ExtensionSpec(string app,string process,string prog,string clsid,string owner,string setupHash,string payloadHash,string dll) {
            App=app;ProcessName=process;Prog=prog;Clsid=clsid;Owner=owner;InstallerHash=setupHash;PayloadHash=payloadHash;PayloadName=dll;
        }
        internal string InstallerPath(string root)=>Path.Combine(root,"Apps","Office Link","Support",App,"OfficeLink_"+App+"_Setup.exe");
        internal string ComKey=>@"Software\Classes\CLSID\"+Clsid;
        internal string ProgKey=>@"Software\Classes\"+Prog;
        internal string AddinKey=>@"Software\Microsoft\Office\"+App+@"\Addins\"+Prog;
        internal string CurrentPayload(string local) {
            return App=="Word"?Path.Combine(local,"NikaS","WordLinks","Assemblies",PayloadHash.ToUpperInvariant(),PayloadName):
                Path.Combine(local,"NikaS","OfficeLinks","Outlook",PayloadHash.ToUpperInvariant(),PayloadName);
        }
    }
    internal sealed class ExtensionInfo {
        internal ExtensionState State;
        internal bool PackageReady, AppRunning;
        internal string Detail;
        internal bool Can(ExtensionAction action) {
            if(!PackageReady||AppRunning||State==ExtensionState.Unknown)return false;
            if(action==ExtensionAction.Install)return State==ExtensionState.NotRegistered;
            if(action==ExtensionAction.Update)return State==ExtensionState.OtherOwned||State==ExtensionState.Current;
            return action==ExtensionAction.Remove&&(State==ExtensionState.OtherOwned||State==ExtensionState.Current);
        }
    }
    internal static class OfficeExtensions {
        internal const string Version="1.4.2";
        internal static readonly ExtensionSpec[] Specs={
            new ExtensionSpec("Word","WINWORD","NikaS.WordLinks","{813F6C4B-5B01-4393-A103-6DDA480A945C}","NikaSWordLinksOwner",
                "d4eb09c522acd6a8b649c038ea9e7b66f0d60ca2bccae173a348375b8ae70864","189d73b2ae7cdc836c85eeaf88a89fa2a0b53b5c16d8c83e5330069405b5a143","NikaS.WordLinks.dll"),
            new ExtensionSpec("Outlook","OUTLOOK","NikaS.OfficeLinks","{72C76ACA-46D4-48D3-B894-896BA7C21B77}","NikaSOfficeLinksOwner",
                "ce2d4c131ec7490a9fc0fca2a1083b4d2c4a8599fd714a536694b2d7580e4a46","aca45600d3bcb22bd71a1117bba4355f349ee449f69e1b3c24c0cdec139d0a0e","NikaS.OfficeLinks.dll")
        };
        internal static string Hash(Stream stream){using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-","");}
        internal static bool MatchesHash(Stream stream,string expected)=>String.Equals(Hash(stream),expected,StringComparison.OrdinalIgnoreCase);
        static bool Ordinary(string path) {
            if(!Path.IsPathRooted(path)||path.StartsWith(@"\\",StringComparison.Ordinal)||new DriveInfo(Path.GetPathRoot(path)).DriveType!=DriveType.Fixed)return false;
            var full=Path.GetFullPath(path);
            for(string p=full;!String.IsNullOrEmpty(p);p=Path.GetDirectoryName(p))
                if((File.GetAttributes(p)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)return false;
            return File.Exists(full);
        }
        static FileStream OpenVerified(string root,ExtensionSpec spec) {
            var path=spec.InstallerPath(root);
            if(!Ordinary(path))throw new IOException("Нет локального установщика Office Link "+Version+". Распакуйте проверенный комплект.");
            var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
            try{if(!MatchesHash(stream,spec.InstallerHash))throw new IOException("Контрольная сумма установщика не совпадает. Запуск запрещён.");return stream;}
            catch{stream.Dispose();throw;}
        }
        internal static bool Running(ExtensionSpec spec) {
            int session=Process.GetCurrentProcess().SessionId;
            var processes=Process.GetProcessesByName(spec.ProcessName);
            try{return processes.Any(p=>p.SessionId==session);}
            finally{foreach(var p in processes)p.Dispose();}
        }
        internal static ExtensionState Classify(int present,bool owned,bool exact) {
            if(present==0)return ExtensionState.NotRegistered;
            if(!owned||present!=3)return ExtensionState.Unknown;
            return exact?ExtensionState.Current:ExtensionState.OtherOwned;
        }
        static ExtensionState Registered(ExtensionSpec spec,out string detail) {
            detail="";
            using(var user=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64))
            using(var com=user.OpenSubKey(spec.ComKey))
            using(var prog=user.OpenSubKey(spec.ProgKey))
            using(var addin=user.OpenSubKey(spec.AddinKey)) {
                var keys=new[]{com,prog,addin};
                int count=keys.Count(k=>k!=null);
                bool owned=keys.Where(k=>k!=null).All(k=>String.Equals(k.GetValue(spec.Owner) as string,spec.Clsid,StringComparison.Ordinal));
                if(count!=3||!owned)return Classify(count,owned,false);
                using(var inproc=com.OpenSubKey("InprocServer32"))
                using(var cls=prog.OpenSubKey("CLSID")) {
                    string payload=spec.CurrentPayload(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));
                    bool exact=String.Equals(inproc?.GetValue("CodeBase") as string,new Uri(payload).AbsoluteUri,StringComparison.OrdinalIgnoreCase)
                        &&String.Equals(cls?.GetValue(null) as string,spec.Clsid,StringComparison.OrdinalIgnoreCase);
                    if(exact) {
                        if(File.Exists(payload)&&Ordinary(payload))using(var stream=File.OpenRead(payload))exact=MatchesHash(stream,spec.PayloadHash);
                        else exact=false;
                    }
                    if(!Equals(addin.GetValue("LoadBehavior"),3))detail="Загрузка в Office ограничена; проверьте параметры надстроек.";
                    return Classify(count,owned,exact);
                }
            }
        }
        internal static ExtensionInfo Inspect(string root,ExtensionSpec spec) {
            var info=new ExtensionInfo();
            try{info.State=Registered(spec,out info.Detail);info.AppRunning=Running(spec);}
            catch(Exception){info.State=ExtensionState.Unknown;info.Detail="Не удалось проверить регистрацию или процессы Office.";}
            try{using(OpenVerified(root,spec))info.PackageReady=true;}
            catch(Exception){info.PackageReady=false;info.Detail=(info.Detail+" Установщик 1.4.2 отсутствует или не прошёл проверку SHA-256.").Trim();}
            if(info.AppRunning)info.Detail=(info.Detail+" Закройте "+spec.App+" перед выполнением команды.").Trim();
            if(info.State==ExtensionState.Unknown)info.Detail=(info.Detail+" Регистрация неполная или не принадлежит Office Tools; команды заблокированы.").Trim();
            return info;
        }
        internal static string StateText(ExtensionState state) {
            switch(state){case ExtensionState.Current:return "Зарегистрирована · 1.4.2";case ExtensionState.OtherOwned:return "Зарегистрирована · версия не подтверждена";case ExtensionState.NotRegistered:return "COM-надстройка не зарегистрирована";default:return "Требуется проверка";}
        }
        internal static string ResultText(int code) {
            switch(code){case 0:return "Установщик завершил операцию.";case 2:return "Операция отменена.";case 3:return "Операция завершена с замечаниями.";default:return "Ошибка установщика (код "+code+").";}
        }
        internal static string Run(string root,ExtensionSpec spec,ExtensionAction action) {
            if(!Inspect(root,spec).Can(action))throw new InvalidOperationException("Команда недоступна. Обновите состояние, проверьте установщик и закройте Office.");
            // Execute only the reviewed, pinned installer, never a CMD or arbitrary catalog target.
            using(OpenVerified(root,spec)) {
                if(Running(spec))throw new InvalidOperationException("Сохраните работу и закройте "+spec.App+".");
                bool remove=action==ExtensionAction.Remove;
                string report=null;
                try {
                    string args;
                    if(spec.App=="Word"){
                        report=Path.Combine(Path.GetTempPath(),"OfficeTools-Link-"+Guid.NewGuid().ToString("N")+".txt");
                        using(new FileStream(report,FileMode.CreateNew,FileAccess.Write,FileShare.None)){}
                        args=(remove?"/uninstall ":"")+"/report \""+report+"\"";
                    }else args=remove?"remove":"install";
                    var start=new ProcessStartInfo(spec.InstallerPath(root),args){UseShellExecute=false,WorkingDirectory=Path.GetDirectoryName(spec.InstallerPath(root)),CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
                    using(var process=Process.Start(start)){
                        var stdout=process.StandardOutput.ReadToEndAsync();var stderr=process.StandardError.ReadToEndAsync();
                        process.WaitForExit();Task.WaitAll(stdout,stderr);
                        string details=report==null?stdout.Result+"\n"+stderr.Result:File.ReadAllText(report);
                        if(details.Length>2500)details=details.Substring(0,2500)+"…";
                        return ResultText(process.ExitCode)+"\n\n"+details.Trim();
                    }
                }finally{if(report!=null)try{File.Delete(report);}catch(IOException){}catch(UnauthorizedAccessException){}}
            }
        }
    }
}
