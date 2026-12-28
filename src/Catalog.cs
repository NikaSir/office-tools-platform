using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using Microsoft.Win32;
using System.Threading;
using System.Security.AccessControl;
using System.Security.Principal;

namespace OfficeTools {
    [DataContract] public sealed class Entry {
        [DataMember(Name="id")] public string Id = Guid.NewGuid().ToString("N");
        [DataMember(Name="name")] public string Name = "";
        [DataMember(Name="kind")] public string Kind = "external-exe";
        [DataMember(Name="target")] public string Target = "";
        [DataMember(Name="category")] public string Category = "Общие";
        [DataMember(Name="args")] public string[] Args = new string[0];
        [DataMember(Name="workingDirectory")] public string WorkingDirectory = "";
        [DataMember(Name="runtime")] public string Runtime = "";
        [DataMember(Name="profile")] public bool Profile;
    }
    [DataContract] public sealed class LaunchProfile {
        [DataMember(Name="id")] public string Id=Guid.NewGuid().ToString("N");
        [DataMember(Name="name")] public string Name="Рабочий";
        [DataMember(Name="entryIds")] public List<string> EntryIds=new List<string>();
        public LaunchProfile Copy(){return new LaunchProfile{Id=Id,Name=Name,EntryIds=new List<string>(EntryIds)};}
        public override string ToString(){return Name;}
    }
    [DataContract] public sealed class Catalog {
        [DataMember(Name="schemaVersion")] public int Version = 2;
        [DataMember(Name="entries")] public List<Entry> Entries = new List<Entry>();
        // Legacy v1 fields are read for a lossless, explicit migration. Never used to launch v2.
        [DataMember(Name="profileName",EmitDefaultValue=false)] public string ProfileName;
        [DataMember(Name="startProfile",EmitDefaultValue=false)] public bool StartProfile;
        [DataMember(Name="profiles",EmitDefaultValue=false)] public List<LaunchProfile> Profiles=new List<LaunchProfile>{new LaunchProfile()};
        [DataMember(Name="autoStartProfileId",EmitDefaultValue=false)] public string AutoStartProfileId;
        [DataMember(Name="launchProfileId",EmitDefaultValue=false)] public string LaunchProfileId;
        [DataMember(Name="closeToolsOnExit",EmitDefaultValue=false)] public bool CloseToolsOnExit;
        [DataMember(Name="animateWindows",EmitDefaultValue=false)] public bool AnimateWindows;
        [DataMember(Name="appearance",EmitDefaultValue=false)] public string Appearance="OfficeTools";
        [DataMember(Name="colorMode",EmitDefaultValue=false)] public string ColorMode="System";
        [DataMember(Name="manageOutlook",EmitDefaultValue=false)] public bool ManageOutlook;
        [DataMember(Name="startOutlook",EmitDefaultValue=false)] public bool StartOutlook;
        [DataMember(Name="minimizeOutlook",EmitDefaultValue=false)] public bool MinimizeOutlook;
        [DataMember(Name="maximizeOutlookOnOpen")] public bool MaximizeOutlookOnOpen=true;
        [DataMember(Name="holdOutlook",EmitDefaultValue=false)] public bool HoldOutlook;
        [DataMember(Name="recoverOutlook",EmitDefaultValue=false)] public bool RecoverOutlook;
        [DataMember(Name="closeOutlook",EmitDefaultValue=false)] public bool CloseOutlook;
        public const int DefaultAnimationDurationMs=300, MinAnimationDurationMs=100, MaxAnimationDurationMs=1000;
        [DataMember(Name="animationDurationMs",EmitDefaultValue=false)] public int AnimationDurationMs=DefaultAnimationDurationMs;
        [DataMember(Name="seededPresets",EmitDefaultValue=false)] public List<string> SeededPresets=new List<string>();
        [OnDeserializing] void InitializeOptional(StreamingContext context){SeededPresets=new List<string>();AnimationDurationMs=DefaultAnimationDurationMs;Appearance="OfficeTools";ColorMode="Light";MaximizeOutlookOnOpen=true;}
        public Catalog Copy(){return new Catalog{Version=Version,Entries=new List<Entry>(Entries),Profiles=Profiles.Select(p=>p.Copy()).ToList(),AutoStartProfileId=AutoStartProfileId,LaunchProfileId=LaunchProfileId,CloseToolsOnExit=CloseToolsOnExit,AnimateWindows=AnimateWindows,Appearance=Appearance,ColorMode=ColorMode,AnimationDurationMs=AnimationDurationMs,ManageOutlook=ManageOutlook,StartOutlook=StartOutlook,MinimizeOutlook=MinimizeOutlook,MaximizeOutlookOnOpen=MaximizeOutlookOnOpen,HoldOutlook=HoldOutlook,RecoverOutlook=RecoverOutlook,CloseOutlook=CloseOutlook,SeededPresets=new List<string>(SeededPresets)};}
        public Entry[] LaunchEntries(string profileId){
            var p=Profiles.FirstOrDefault(x=>x.Id==profileId);
            if(p==null)return new Entry[0];
            var ids=new HashSet<string>(p.EntryIds,StringComparer.Ordinal);
            return Entries.Where(e=>e.Kind!="shortcut"&&ids.Contains(e.Id)).ToArray();
        }
        public string StartupProfile(bool startupInvocation,bool startupEnabled){
            string id=startupInvocation?(startupEnabled?AutoStartProfileId:null):LaunchProfileId;
            return LaunchEntries(id).Length>0?id:null;
        }
        public void SetMembership(string entryId,IEnumerable<string> profileIds){
            var selected=new HashSet<string>(profileIds,StringComparer.Ordinal);
            foreach(var p in Profiles){p.EntryIds.RemoveAll(x=>x==entryId);if(selected.Contains(p.Id))p.EntryIds.Add(entryId);}
        }
    }
    public static class Store {
        public static string Root { get { return Layout.Root; } }
        public static string CatalogPath { get { return Path.Combine(Root,"Config","Launcher","catalog.json"); } }
        static Catalog ReadRaw(string path){
            using (var stream = File.OpenRead(path)) {
                if(stream.Length>4*1024*1024)throw new InvalidDataException("Каталог превышает 4 МБ.");
                return (Catalog)new DataContractJsonSerializer(typeof(Catalog)).ReadObject(stream);
            }
        }
        public static Catalog Load(string path) {
            if(!File.Exists(path))return new Catalog();
            var data=ReadRaw(path);
            if(data==null||(data.Version!=1&&data.Version!=2)||data.Entries==null||data.Entries.Count>2000)throw new InvalidDataException("Неподдерживаемый каталог.");
            if(data.Version==1){
                var p=new LaunchProfile{Name=String.IsNullOrWhiteSpace(data.ProfileName)?"Рабочий":data.ProfileName.Trim(),EntryIds=data.Entries.Where(e=>e!=null&&e.Profile&&e.Kind!="shortcut").Select(e=>e.Id).ToList()};
                // v1 accepted arbitrary names. Preserve ordinary names, trim whitespace, cap to the new UI limit.
                p.Name=new String(p.Name.Select(c=>Char.IsControl(c)?' ':c).ToArray()).Trim();
                if(p.Name.Length>150)p.Name=p.Name.Substring(0,150).Trim();
                if(p.Name.Length==0)p.Name="Рабочий";
                data.Profiles=new List<LaunchProfile>{p};data.AutoStartProfileId=data.StartProfile?p.Id:null;data.Version=2;
                data.ProfileName=null;data.StartProfile=false;
                foreach(var e in data.Entries)if(e!=null)e.Profile=false;
            }
            // Preserve the formerly fixed light appearance for old catalogs.
            if(data.Appearance!="OfficeTools"&&data.Appearance!="Classic")data.Appearance="OfficeTools";
            if(data.ColorMode!="System"&&data.ColorMode!="Light"&&data.ColorMode!="Dark")data.ColorMode="Light";
            ValidateCatalog(data);return data;
        }
        public static void ValidateCatalog(Catalog data){
            if(data==null||data.Version!=2||data.Entries==null||data.Entries.Count>2000||data.Profiles==null||data.Profiles.Count>32)throw new InvalidDataException("Неподдерживаемый каталог или превышен лимит (32 профиля, 2000 записей).");
            if((data.Appearance!="OfficeTools"&&data.Appearance!="Classic")||(data.ColorMode!="System"&&data.ColorMode!="Light"&&data.ColorMode!="Dark"))throw new InvalidDataException("Некорректное оформление.");
            if(data.AnimationDurationMs<Catalog.MinAnimationDurationMs||data.AnimationDurationMs>Catalog.MaxAnimationDurationMs)throw new InvalidDataException("Длительность анимации вне допустимого диапазона.");
            if(data.SeededPresets==null||data.SeededPresets.Count>128||data.SeededPresets.Any(x=>String.IsNullOrWhiteSpace(x)||x.Length>100)||data.SeededPresets.Distinct(StringComparer.Ordinal).Count()!=data.SeededPresets.Count)throw new InvalidDataException("Некорректный список предустановленных профилей.");
            var ids=new Dictionary<string,Entry>(StringComparer.Ordinal);
            foreach(var e in data.Entries){Validate(e);if(ids.ContainsKey(e.Id))throw new InvalidDataException("Повтор ID.");ids.Add(e.Id,e);}
            var profileIds=new HashSet<string>(StringComparer.Ordinal);
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var p in data.Profiles){
                Guid id;
                if(p==null||!Guid.TryParseExact(p.Id,"N",out id)||!profileIds.Add(p.Id)||String.IsNullOrWhiteSpace(p.Name)||p.Name.Length>150||p.Name!=p.Name.Trim()||p.Name.Any(Char.IsControl)||!names.Add(p.Name)||p.EntryIds==null||p.EntryIds.Count>2000||p.EntryIds.Any(x=>x==null||!ids.ContainsKey(x)||ids[x].Kind=="shortcut")||p.EntryIds.Distinct(StringComparer.Ordinal).Count()!=p.EntryIds.Count)
                    throw new InvalidDataException("Некорректный профиль: проверьте уникальность имени и состав приложений.");
            }
            if(!String.IsNullOrEmpty(data.AutoStartProfileId)&&!profileIds.Contains(data.AutoStartProfileId))throw new InvalidDataException("Профиль автозапуска не найден.");
            if(!String.IsNullOrEmpty(data.LaunchProfileId)&&!profileIds.Contains(data.LaunchProfileId))throw new InvalidDataException("Профиль запуска Launcher не найден.");
        }
        public static void Save(string path,Catalog data) {
            ValidateCatalog(data);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                    new DataContractJsonSerializer(typeof(Catalog)).WriteObject(stream,data); stream.Flush(true);
                    if(stream.Length>4*1024*1024)throw new InvalidDataException("Каталог превышает 4 МБ.");
                }
                if(File.Exists(path)) {
                    // Preserve the exact old file once, before replacing it. The rolling .bak remains independent.
                    if(!File.Exists(path+".v1.bak")&&ReadRaw(path).Version==1)File.Copy(path,path+".v1.bak",false);
                    File.Replace(temp,path,path+".bak");
                }else File.Move(temp,path);
            } finally { if(File.Exists(temp)) File.Delete(temp); }
        }
        public static bool IsWeb(string value) {
            Uri u; return Uri.TryCreate(value,UriKind.Absolute,out u) && (u.Scheme=="http"||u.Scheme=="https") && !String.IsNullOrEmpty(u.Host) && String.IsNullOrEmpty(u.UserInfo);
        }
        public static bool AbsolutePath(string value) {
            if(String.IsNullOrWhiteSpace(value)) return false;
            if(value.StartsWith(@"\\?\",StringComparison.Ordinal) || value.StartsWith(@"\\.\",StringComparison.Ordinal)) return false;
            return (value.Length>=3 && Char.IsLetter(value[0]) && value[1]==':' && (value[2]=='\\'||value[2]=='/')) || value.StartsWith(@"\\",StringComparison.Ordinal);
        }
        public static void Validate(Entry e) {
            Guid id;
            if(e==null || !Guid.TryParseExact(e.Id,"N",out id) || String.IsNullOrWhiteSpace(e.Name) || e.Name.Length>150 || e.Target==null || e.Target.Length>4096 || e.Category==null || e.Category.Length>100 || e.Args==null || e.Args.Length>100 || e.Args.Any(a=>a==null||a.Length>4000||a.IndexOf('\0')>=0)) throw new InvalidDataException("Некорректная запись.");
            if(e.Kind=="web") { if(!IsWeb(e.Target)) throw new InvalidDataException("Только HTTP/HTTPS."); }
            else {
                if(!new[]{"external-exe","portable","shortcut","file","folder"}.Contains(e.Kind)  ) throw new InvalidDataException("Неизвестный тип записи.");
                string resolved=Layout.Resolve(Root,e.Target);
                if((e.Kind=="external-exe"||e.Kind=="portable") && !String.Equals(Path.GetExtension(e.Target),".exe",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Выберите EXE.");
                if(e.Kind=="shortcut" && !String.Equals(Path.GetExtension(e.Target),".lnk",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Выберите LNK.");
                if(e.Kind=="portable") {
                    string root=Path.GetFullPath(Path.Combine(Root,"Portable",e.Id))+Path.DirectorySeparatorChar;
                    if(!Path.GetFullPath(resolved).StartsWith(root,StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Portable должен находиться в собственном каталоге.");
                }
            }
            if(e.Kind!="external-exe"&&e.Kind!="portable"&&e.Args.Length!=0) throw new InvalidDataException("Аргументы допустимы только для EXE.");
            if(!String.IsNullOrEmpty(e.WorkingDirectory)) Layout.Resolve(Root,e.WorkingDirectory);
            if(e.Runtime!=""&&e.Runtime!="desktop10-x64") throw new InvalidDataException("Недопустимая среда.");
            if(e.Runtime!=""&&e.Kind!="external-exe"&&e.Kind!="portable")throw new InvalidDataException("Среда выполнения применяется только к EXE.");
        }
        public static bool Equivalent(Entry a,Entry b) {
            string x=a.Kind=="web"?a.Target:Path.GetFullPath(Layout.Resolve(Root,a.Target)).TrimEnd('\\','/');
            string y=b.Kind=="web"?b.Target:Path.GetFullPath(Layout.Resolve(Root,b.Target)).TrimEnd('\\','/');
            return a.Kind==b.Kind && String.Equals(x,y,a.Kind=="web"?StringComparison.Ordinal:StringComparison.OrdinalIgnoreCase) && a.Args.SequenceEqual(b.Args);
        }
        public static string Quote(string arg) {
            if(arg.Length>0 && arg.IndexOfAny(new[]{' ','\t','\n','\v','"'})<0) return arg;
            var b=new StringBuilder("\""); int slashes=0;
            foreach(char c in arg) {
                if(c=='\\') { slashes++; continue; }
                if(c=='"') b.Append('\\',slashes*2+1); else b.Append('\\',slashes);
                b.Append(c); slashes=0;
            }
            b.Append('\\',slashes*2).Append('"'); return b.ToString();
        }
        public static bool RuntimeReady() {return RuntimeLocator.Current()!=null;}
        public static string Status(Entry e) {
            if(e.Runtime=="desktop10-x64"&&!RuntimeReady()) return "Требуется Desktop Runtime 10 x64";
            if(e.Kind=="web")return "Ссылка";
            string target=Layout.Resolve(Root,e.Target);
            if(target.StartsWith(@"\\",StringComparison.Ordinal))return "Сетевой путь — проверка при запуске";
            return (e.Kind=="folder"?Directory.Exists(target):File.Exists(target))?"Готово":"Недоступно";
        }
        internal static OwnedTool LaunchTracked(Entry e) {
            Validate(e);
            string target=e.Kind=="web"?e.Target:Layout.Resolve(Root,e.Target);
            if(e.Kind!="web"&&!(e.Kind=="folder"?Directory.Exists(target):File.Exists(target)))throw new FileNotFoundException("Цель недоступна.");
            bool tracked=OwnedTool.Eligible(Root,e,target);
            if(!tracked&&e.Kind!="web"&&OwnedTool.ManagedName(Path.GetFileName(target)))
                throw new InvalidDataException("Agenda и Mail Ticker запускаются только из проверенной папки Apps.");

            var p=new ProcessStartInfo(target){UseShellExecute=!tracked};
            if(e.Kind=="external-exe"||e.Kind=="portable"){
                p.Arguments=String.Join(" ",e.Args.Select(Quote));
                p.WorkingDirectory=String.IsNullOrEmpty(e.WorkingDirectory)?Path.GetDirectoryName(target):Layout.Resolve(Root,e.WorkingDirectory);
            }
            if(e.Runtime=="desktop10-x64")RuntimeLocator.Apply(p,RuntimeLocator.Current());
            if(!tracked){using(var process=Process.Start(p)){}return null;}
            var channel=new ToolLifecycle();
            try{
                p.EnvironmentVariables[ToolLifecycle.EnvironmentName]=channel.Token;
                using(var owner=Process.GetCurrentProcess()){
                    p.EnvironmentVariables["OFFICE_TOOLS_LAUNCHER_PID"]=owner.Id.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    p.EnvironmentVariables["OFFICE_TOOLS_LAUNCHER_START"]=owner.StartTime.ToUniversalTime().Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
                var process=Process.Start(p);
                var owned=OwnedTool.Capture(process,target,e.Name,channel);
                if(owned!=null)channel=null;
                return owned;
            }finally{channel?.Dispose();}
        }
        public static void SetStartup(bool enabled,string exe) {
            using(var key=Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run")) {
                if(enabled) key.SetValue("OfficeLauncher",Quote(exe)+" --minimized"); else key.DeleteValue("OfficeLauncher",false);
            }
        }
        // A failed catalog write must not leave the Windows startup setting changed.
        public static void SaveProfiles(string path,Catalog data,bool enabled,string exe){
            ValidateCatalog(data);
            const string subkey=@"Software\Microsoft\Windows\CurrentVersion\Run",value="OfficeLauncher";
            string desired=enabled?Quote(exe)+" --minimized":null;
            // Editing profiles when autostart is unchanged must not require registry write permission.
            using(var readable=Registry.CurrentUser.OpenSubKey(subkey)){
                var actual=readable?.GetValue(value,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                if((actual==null&&desired==null)||(actual is string&&String.Equals((string)actual,desired,StringComparison.Ordinal))){
                    Save(path,data);return;
                }
            }
            using(var key=Registry.CurrentUser.CreateSubKey(subkey)){
                object previous=key.GetValue(value,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                var kind=previous==null?RegistryValueKind.String:key.GetValueKind(value);
                if(enabled)key.SetValue(value,Quote(exe)+" --minimized",RegistryValueKind.String);else key.DeleteValue(value,false);
                try{Save(path,data);}
                catch(Exception saveError){
                    try{if(previous==null)key.DeleteValue(value,false);else key.SetValue(value,previous,kind);}
                    catch(Exception rollbackError){throw new IOException("Не удалось сохранить каталог и восстановить настройку автозапуска.",new AggregateException(saveError,rollbackError));}
                    throw;
                }
            }
        }
        public static bool StartupEnabled() {
            using(var key=Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run")) return key!=null&&key.GetValue("OfficeLauncher")!=null;
        }
    }
    // Track only the process returned by direct creation of a known local Office Tools executable.
    // Never adopt an existing process, a child, Outlook, an arbitrary catalog entry or a PID alone.
    // A private, per-launch capability. No global process lookup or window message is used.
    internal sealed class ToolLifecycle:IDisposable {
        internal const string EnvironmentName="OFFICE_TOOLS_LIFECYCLE_TOKEN";
        internal const string Prefix=@"Local\OfficeTools.Lifecycle.v2.";
        internal readonly string Token=Guid.NewGuid().ToString("N");
        internal readonly EventWaitHandle Ready, Stop;
        internal ToolLifecycle(){
            var security=new EventWaitHandleSecurity();
            security.SetAccessRuleProtection(true,false);
            using(var identity=WindowsIdentity.GetCurrent())
                security.AddAccessRule(new EventWaitHandleAccessRule(identity.User,EventWaitHandleRights.FullControl,AccessControlType.Allow));
            bool created;
            Ready=new EventWaitHandle(false,EventResetMode.ManualReset,Prefix+Token+".Ready",out created,security);
            if(!created){Ready.Dispose();throw new InvalidOperationException("Служебный канал уже существует.");}
            try{Stop=new EventWaitHandle(false,EventResetMode.ManualReset,Prefix+Token+".Stop",out created,security);
                if(!created){Stop.Dispose();throw new InvalidOperationException("Служебный канал уже существует.");}}
            catch{Ready.Dispose();throw;}
        }
        public void Dispose(){Ready.Dispose();Stop.Dispose();}
    }
    internal sealed class OwnedTool:IDisposable {
        readonly Process process; readonly DateTime started; readonly string image; readonly int session; readonly ToolLifecycle channel;
        internal readonly string Name;
        OwnedTool(Process p,DateTime time,string path,int session,string name,ToolLifecycle channel){process=p;started=time;image=path;this.session=session;Name=name;this.channel=channel;}
        internal static bool ManagedName(string file){return String.Equals(file,"OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase)||String.Equals(file,"OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase);}
        internal static bool Eligible(string root,Entry entry,string target){
            if(entry==null||entry.Args==null||entry.Kind!="external-exe"||
                !String.Equals(entry.Category,"Office Tools",StringComparison.OrdinalIgnoreCase))return false;
            try{
                string file=Path.GetFileName(target),module=file.Equals("OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase)?"Office Agenda":
                    file.Equals("OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase)?"Office Mail Ticker":null;
                if(module==null)return false;
                if(entry.Args.Length!=0&&!(module=="Office Mail Ticker"&&entry.Args.Length==3&&entry.Args[0]=="--outlook-conversation"&&ManagedCommands.IsMapiId(entry.Args[1])&&ManagedCommands.IsMapiId(entry.Args[2])))return false;
                string folder=Path.GetFullPath(Path.Combine(root,"Apps",module)),full=Path.GetFullPath(target);
                string parent=Path.GetDirectoryName(full);
                if(!String.Equals(parent,folder,StringComparison.OrdinalIgnoreCase)&&
                    !String.Equals(Path.GetDirectoryName(parent),folder,StringComparison.OrdinalIgnoreCase))return false;
                if(full.StartsWith(@"\\",StringComparison.Ordinal)||new DriveInfo(Path.GetPathRoot(full)).DriveType!=DriveType.Fixed)return false;
                // Refuse reparse points along the complete path; a copied/symlinked external target is not managed.
                for(string path=full;!String.IsNullOrEmpty(path);path=Path.GetDirectoryName(path))
                    if((File.GetAttributes(path)&(FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)return false;
                return true;
            }catch{return false;}
        }
        internal static OwnedTool Capture(Process p,string expected,string name,ToolLifecycle channel){
            if(p==null)return null;
            try{
                using(var current=Process.GetCurrentProcess()){
                    if(p.HasExited||p.SessionId!=current.SessionId||
                        !String.Equals(Path.GetFullPath(p.MainModule.FileName),Path.GetFullPath(expected),StringComparison.OrdinalIgnoreCase)){p.Dispose();return null;}
                    return new OwnedTool(p,p.StartTime,Path.GetFullPath(expected),current.SessionId,name,channel);
                }
            }catch{p.Dispose();return null;}
        }
        internal bool ReadyForPath(string path){try{return String.Equals(Path.GetFullPath(path),image,StringComparison.OrdinalIgnoreCase)&&OwnsReadyProcess(process.Id);}catch{return false;}}
        internal bool OwnsReadyProcess(int pid){try{return channel.Ready.WaitOne(0)&&!process.HasExited&&process.Id==pid&&process.StartTime==started&&process.SessionId==session;}catch{return false;}}
        internal bool RequestClose(){
            try{
                if(process.HasExited)return true;
                if(process.StartTime!=started||process.SessionId!=session||
                    !String.Equals(Path.GetFullPath(process.MainModule.FileName),image,StringComparison.OrdinalIgnoreCase))return false;
                var deadline=Stopwatch.StartNew();
                while(!channel.Ready.WaitOne(100)){
                    if(process.HasExited)return true;
                    if(deadline.ElapsedMilliseconds>=5000)return false; // legacy or independent instance
                }
                if(process.HasExited)return true;
                channel.Stop.Set();
                return process.WaitForExit(10000);
            }catch{return false;}
        }
        public void Dispose(){process.Dispose();channel.Dispose();}
    }

}
