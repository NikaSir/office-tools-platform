using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace OfficeTools {
    [DataContract] internal sealed class BackupIndex {
        [DataMember(Name="schema",IsRequired=true)] public int Schema=1;
        [DataMember(Name="startup",IsRequired=true)] public bool Startup;
        [DataMember(Name="paneLayout")] public string PaneLayout;
        [DataMember(Name="missing",EmitDefaultValue=false)] public string[] Missing;
        [DataMember(Name="files",IsRequired=true)] public Dictionary<string,string> Hashes=new Dictionary<string,string>(StringComparer.Ordinal);
    }
    internal sealed class SettingsSnapshot {
        internal readonly bool Startup;
        internal readonly string PaneLayout;
        internal readonly Dictionary<string,byte[]> Files;
        internal readonly string[] Missing;
        internal SettingsSnapshot(bool startup,string pane,Dictionary<string,byte[]> files,string[] missing=null){Startup=startup;PaneLayout=pane;Files=files;Missing=missing;}
    }
    // Exact local-only rollback metadata. Never include these registry values in a portable export.
    [DataContract] internal sealed class RestoreRegistryValue {
        [DataMember(IsRequired=true)] public string Value;
        [DataMember(IsRequired=true)] public int Kind;
        internal static RestoreRegistryValue Absent()=>new RestoreRegistryValue{Value=null,Kind=0};
        internal bool Same(RestoreRegistryValue other)=>other!=null&&Value==other.Value&&Kind==other.Kind;
        internal void Validate(){
            if(Value==null?Kind!=0:(Kind!=1&&Kind!=2)||Value.Length>32768)throw new InvalidDataException("Недопустимый формат локального значения реестра.");
        }
    }
    [DataContract] internal sealed class RestoreJournal {
        [DataMember(IsRequired=true)] public int Schema=1;
        [DataMember(IsRequired=true)] public string Id;
        [DataMember(IsRequired=true)] public string State="prepared";
        [DataMember(IsRequired=true)] public string BackupHash;
        [DataMember(IsRequired=true)] public Dictionary<string,string> NewHashes;
        [DataMember(IsRequired=true)] public RestoreRegistryValue OldStartup, NewStartup, OldPane, NewPane;
        [DataMember(IsRequired=true)] public bool Legacy;
    }
    internal static class SettingsBackup {
        internal const string IndexName="settings-manifest.json";
        const string CatalogName="Launcher/catalog.json";
        const int MaxFile=16*1024*1024, MaxTotal=64*1024*1024, MaxEntries=128;
        static readonly string[] LauncherNames={"catalog.json","view-mode.txt","launcher-window.txt","profiles-window.txt","entry-window.txt","extensions-window.txt"};
        static readonly string[] TickerNames={"options.txt","layout.txt","settings-window.txt","unread-window.txt","conversation-window.txt"};
        static readonly string[] AddinNames={"settings.v1.txt","settings.v2.txt","conversation-fields.v1.txt","outlook-ribbon.v1.txt","settings-window.txt"};
        internal static bool SafeWaveName(string name) {
            if(String.IsNullOrEmpty(name)||name.Length>120||!name.EndsWith(".wav",StringComparison.OrdinalIgnoreCase)||name.EndsWith(" ",StringComparison.Ordinal)||name.IndexOfAny(Path.GetInvalidFileNameChars())>=0||name.Contains("/")||name.Contains("\\")||name.Contains(":")||name.Any(Char.IsControl))return false;
            string stem=name.Split('.')[0].TrimEnd(' ');
            return stem.Length>0&&!new[]{"CON","PRN","AUX","NUL","COM1","COM2","COM3","COM4","COM5","COM6","COM7","COM8","COM9","LPT1","LPT2","LPT3","LPT4","LPT5","LPT6","LPT7","LPT8","LPT9"}.Contains(stem,StringComparer.OrdinalIgnoreCase);
        }
        static string Map(string key,string root,string local) {
            if(key=="Agenda/settings.json")return Path.Combine(local,"Office Tools","OfficeAgenda","settings.json");
            var p=key.Split('/');
            if(p.Length!=2)throw new InvalidDataException("Недопустимый путь настроек.");
            if(p[0]=="Launcher"&&LauncherNames.Contains(p[1],StringComparer.Ordinal))return Path.Combine(root,"Config","Launcher",p[1]);
            if(p[0]=="Ticker"&&TickerNames.Contains(p[1],StringComparer.Ordinal))return Path.Combine(local,"OutlookMailTicker",p[1]);
            if(p[0]=="Add-in"&&AddinNames.Contains(p[1],StringComparer.Ordinal))return Path.Combine(root,"Config","Add-in",p[1]);
            if(p[0]=="Sound"&&SafeWaveName(p[1]))return Path.Combine(root,"Sound",p[1]);
            throw new InvalidDataException("Неизвестный файл настроек: "+key);
        }
        static void CheckPath(string path) {
            for(string p=Path.GetFullPath(path);!String.IsNullOrEmpty(p);p=Path.GetDirectoryName(p)) {
                try {
                    if((File.GetAttributes(p)&FileAttributes.ReparsePoint)!=0)throw new IOException("Ссылка или точка перенаправления: "+p);
                }catch(FileNotFoundException){}catch(DirectoryNotFoundException){}
            }
        }
        static byte[] ReadFile(string path) {
            CheckPath(path);
            FileStream f;
            try{f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);}
            catch(FileNotFoundException){return null;}catch(DirectoryNotFoundException){return null;}
            using(f){
                if(f.Length>MaxFile)throw new InvalidDataException("Файл настроек слишком велик.");
                using(var m=new MemoryStream()){CopyBounded(f,m,MaxFile);return m.ToArray();}
            }
        }
        static void CopyBounded(Stream from,Stream to,int max){
            byte[] buf=new byte[32768];int n,total=0;
            while((n=from.Read(buf,0,buf.Length))>0){total+=n;if(total>max)throw new InvalidDataException("Превышен размер файла.");to.Write(buf,0,n);}
        }
        static string Hash(byte[] bytes){using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","").ToLowerInvariant();}
        static void Bounds(Dictionary<string,byte[]> files){
            if(files.Count>MaxEntries||files.Values.Any(x=>x==null||x.Length>MaxFile)||files.Values.Sum(x=>(long)x.Length)>MaxTotal)throw new InvalidDataException("Превышен размер архива настроек.");
        }
        static void ValidatePane(string pane){
            if(pane==null)return;
            var a=pane.Split(',');int p,w,h;
            if(a.Length!=3||!int.TryParse(a[0],NumberStyles.None,CultureInfo.InvariantCulture,out p)||!int.TryParse(a[1],NumberStyles.None,CultureInfo.InvariantCulture,out w)||!int.TryParse(a[2],NumberStyles.None,CultureInfo.InvariantCulture,out h)||p<0||p>4||
                ((p==0||p==2||p==4)?w<1||w>8192:w!=0)||((p==1||p==3||p==4)?h<1||h>8192:h!=0))throw new InvalidDataException("Некорректное положение дерева.");
        }
        static void SaveBytes(string path,byte[] bytes,string operation=null){
            CheckPath(path);Directory.CreateDirectory(Path.GetDirectoryName(path));CheckPath(path);
            string tmp=path+"."+(operation??Guid.NewGuid().ToString("N"))+".tmp";
            CheckPath(tmp);
            try {
                using(var f=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){f.Write(bytes,0,bytes.Length);f.Flush(true);}
                if(File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
            }finally{if(File.Exists(tmp))File.Delete(tmp);}
        }
        static void WriteZip(string path,SettingsSnapshot snapshot){
            Bounds(snapshot.Files);ValidatePane(snapshot.PaneLayout);CheckPath(path);
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path)));
            string tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                var idx=new BackupIndex{Schema=snapshot.Missing==null?1:2,Startup=snapshot.Startup,PaneLayout=snapshot.PaneLayout,Missing=snapshot.Missing};
                foreach(var f in snapshot.Files)idx.Hashes.Add(f.Key,Hash(f.Value));
                using(var stream=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                {
                    using(var z=new ZipArchive(stream,ZipArchiveMode.Create,true)){
                        foreach(var f in snapshot.Files.OrderBy(f=>f.Key,StringComparer.Ordinal))using(var entry=z.CreateEntry(f.Key,CompressionLevel.Optimal).Open())entry.Write(f.Value,0,f.Value.Length);
                        using(var entry=z.CreateEntry(IndexName,CompressionLevel.Optimal).Open())new DataContractJsonSerializer(typeof(BackupIndex)).WriteObject(entry,idx);
                    }
                    stream.Flush(true);
                }
                Read(tmp);
                // User chooses a new file, rather than silently replacing a previous backup.
                File.Move(tmp,path);
            }finally{if(File.Exists(tmp))File.Delete(tmp);}
        }
        internal static void Export(string path,string root,string local,bool startup,string pane,bool includeWaves){
            if(String.IsNullOrEmpty(root)||String.IsNullOrEmpty(local))throw new IOException("Папка настроек недоступна.");
            var files=new Dictionary<string,byte[]>(StringComparer.Ordinal);
            var keys=LauncherNames.Select(n=>"Launcher/"+n).Concat(TickerNames.Select(n=>"Ticker/"+n)).Concat(AddinNames.Select(n=>"Add-in/"+n)).Concat(new[]{"Agenda/settings.json"}).ToList();
            var sound=Path.Combine(root,"Sound");
            if(includeWaves&&Directory.Exists(sound)){CheckPath(sound);keys.AddRange(Directory.EnumerateFiles(sound,"*.wav",SearchOption.TopDirectoryOnly).Where(x=>SafeWaveName(Path.GetFileName(x))).Select(x=>"Sound/"+Path.GetFileName(x)));}
            foreach(string k in keys){
                byte[] b=ReadFile(Map(k,root,local));
                if(b==null&&k=="Agenda/settings.json")b=ReadFile(Path.Combine(local,"NikaS","OutlookAgenda","settings.json"));
                if(b!=null)files.Add(k,b);
            }
            WriteZip(path,new SettingsSnapshot(startup,pane,files));
        }
        internal static SettingsSnapshot Read(string path){
            CheckPath(path);
            try {
                using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
                using(var z=new ZipArchive(stream,ZipArchiveMode.Read)){
                    if(stream.Length>MaxTotal+MaxFile||z.Entries.Count>MaxEntries+1)throw new InvalidDataException("Слишком большой архив.");
                    var files=new Dictionary<string,byte[]>(StringComparer.Ordinal);
                    var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    byte[] manifest=null;long total=0;
                    foreach(var e in z.Entries){
                        if(!names.Add(e.FullName)||e.Length>MaxFile||(total+=e.Length)>MaxTotal+MaxFile)throw new InvalidDataException("Повтор или превышен лимит архива.");
                        if(e.FullName!=IndexName)Map(e.FullName,"root","local");
                        using(var m=new MemoryStream())using(var entry=e.Open()){
                            CopyBounded(entry,m,MaxFile);if(m.Length!=e.Length)throw new InvalidDataException("Неверная длина файла.");
                            if(e.FullName==IndexName)manifest=m.ToArray();else files.Add(e.FullName,m.ToArray());
                        }
                    }
                    if(manifest==null||manifest.Length>32768)throw new InvalidDataException("Нет корректного манифеста.");
                    BackupIndex idx;using(var m=new MemoryStream(manifest))idx=(BackupIndex)new DataContractJsonSerializer(typeof(BackupIndex)).ReadObject(m);
                    if(idx==null||(idx.Schema!=1&&idx.Schema!=2)||idx.Hashes==null||idx.Hashes.Count!=files.Count||files.Any(f=>!idx.Hashes.ContainsKey(f.Key)||idx.Hashes[f.Key]!=Hash(f.Value)))throw new InvalidDataException("Версия или контрольные суммы архива не совпали.");
                    if(idx.Schema==1&&idx.Missing!=null||idx.Schema==2&&idx.Missing==null)throw new InvalidDataException("Неверный список отсутствующих файлов.");
                    if(idx.Missing!=null){
                        if(files.Count+idx.Missing.Length>MaxEntries)throw new InvalidDataException("Превышен размер списка восстановления.");
                        foreach(string key in idx.Missing){if(key==null||!names.Add(key))throw new InvalidDataException("Повтор в списке отсутствующих файлов.");Map(key,"root","local");}
                    }
                    Bounds(files);ValidatePane(idx.PaneLayout);
                    if(files.ContainsKey(CatalogName))ReadCatalog(files[CatalogName]);
                    return new SettingsSnapshot(idx.Startup,idx.PaneLayout,files,idx.Missing);
                }
            }catch(SerializationException ex){throw new InvalidDataException("Повреждён манифест настроек.",ex);}
            catch(System.Xml.XmlException ex){throw new InvalidDataException("Повреждён манифест настроек.",ex);}
        }
        static Catalog ReadCatalog(byte[] bytes){
            string temp=Path.Combine(Path.GetTempPath(),"OfficeToolsCatalog-"+Guid.NewGuid().ToString("N")+".json");
            try{File.WriteAllBytes(temp,bytes);return Store.Load(temp);}finally{if(File.Exists(temp))File.Delete(temp);}
        }
        internal static string Preview(SettingsSnapshot snapshot){
            var lines=snapshot.Files.Keys.OrderBy(x=>x,StringComparer.Ordinal).ToList();
            lines.Add("Автозапуск Windows в архиве: "+(snapshot.Startup?"включён":"выключен"));
            lines.Add("Автозапуск, профили запуска и управление Outlook после восстановления выключены.");
            if(snapshot.PaneLayout!=null)lines.Add("Положение дерева Outlook");
            if(snapshot.Files.ContainsKey(CatalogName)){
                var c=ReadCatalog(snapshot.Files[CatalogName]);
                lines.Add("Профили: "+String.Join(", ",c.Profiles.Select(p=>p.Name)));
                lines.Add("Проверьте пути приложений, аргументы и звуки перед запуском:"); 
                foreach(var e in c.Entries.Take(30))lines.Add(e.Name+": "+e.Target+" "+String.Join(" ",e.Args??new string[0]));
                if(c.Entries.Count>30)lines.Add("… и ещё "+(c.Entries.Count-30)+" записей.");
            }
            return String.Join(Environment.NewLine,lines);
        }
        internal const string JournalName="settings-restore.transaction.json";
        internal const string PendingName="pending-settings-restore.zip";
        internal const string LegacyMarkerName="pending-settings-restore.in-progress";
        static string JournalPath(string folder)=>Path.Combine(folder,JournalName);
        static string Related(string folder,RestoreJournal j,string suffix)=>Path.Combine(folder,"restore-"+j.Id+"-"+suffix);
        static void ValidateJournal(RestoreJournal j){
            Guid id;
            if(j==null||j.Schema!=1||!Guid.TryParseExact(j.Id,"N",out id)||!new[]{"prepared","committed","rolled-back"}.Contains(j.State)||!ValidHash(j.BackupHash)||j.NewHashes==null||j.NewHashes.Count==0||j.NewHashes.Count>MaxEntries||!j.NewHashes.ContainsKey(CatalogName))
                throw new InvalidDataException("Повреждён журнал восстановления.");
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var pair in j.NewHashes){
                if(pair.Key==null||!names.Add(pair.Key)||!ValidHash(pair.Value))throw new InvalidDataException("Повреждён список файлов журнала.");
                Map(pair.Key,"root","local");
            }
            foreach(var value in new[]{j.OldStartup,j.NewStartup,j.OldPane,j.NewPane}){
                if(value==null)throw new InvalidDataException("Нет исходного значения реестра.");
                value.Validate();
            }
            if(j.NewStartup.Value!=null)throw new InvalidDataException("Журнал содержит запрещённый автозапуск.");
            ValidatePane(j.OldPane.Value);ValidatePane(j.NewPane.Value);
        }
        static bool ValidHash(string s)=>s!=null&&s.Length==64&&s.All(c=>c>='0'&&c<='9'||c>='a'&&c<='f');
        static string FileHash(string path){
            CheckPath(path);
            using(var f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read))
            using(var sha=SHA256.Create()){
                if(f.Length>MaxTotal+MaxFile)throw new InvalidDataException("Слишком большой архив отката.");
                return BitConverter.ToString(sha.ComputeHash(f)).Replace("-","").ToLowerInvariant();
            }
        }
        static void WriteJournal(string folder,RestoreJournal j){
            ValidateJournal(j);
            using(var m=new MemoryStream()){
                new DataContractJsonSerializer(typeof(RestoreJournal)).WriteObject(m,j);
                SaveBytes(JournalPath(folder),m.ToArray());
            }
        }
        static bool ExistsChecked(string path){
            CheckPath(path);
            try{
                if((File.GetAttributes(path)&FileAttributes.Directory)!=0)throw new IOException("Ожидался файл восстановления: "+path);
                return true;
            }catch(FileNotFoundException){return false;}catch(DirectoryNotFoundException){return false;}
        }
        internal static bool HasJournal(string folder)=>ExistsChecked(JournalPath(folder));
        internal static bool HasLegacyMarker(string folder)=>ExistsChecked(Path.Combine(folder,LegacyMarkerName));
        internal static bool HasPending(string folder)=>ExistsChecked(Path.Combine(folder,PendingName));
        internal static RestoreJournal ReadJournal(string folder){
            var bytes=ReadFile(JournalPath(folder));
            if(bytes==null||bytes.Length>262144)throw new InvalidDataException("Нет корректного журнала восстановления.");
            RestoreJournal j;
            using(var m=new MemoryStream(bytes))j=(RestoreJournal)new DataContractJsonSerializer(typeof(RestoreJournal)).ReadObject(m);
            ValidateJournal(j);
            return j;
        }
        static void Log(string folder,RestoreJournal j,string action,string key){
            var path=Related(folder,j,"changes.log");CheckPath(path);
            using(var f=new FileStream(path,FileMode.Append,FileAccess.Write,FileShare.Read)){
                // Do not log file contents, registry values or catalog paths/arguments.
                var bytes=Encoding.UTF8.GetBytes(DateTime.UtcNow.ToString("o",CultureInfo.InvariantCulture)+" "+action+" "+key+Environment.NewLine);
                f.Write(bytes,0,bytes.Length);f.Flush(true);
            }
        }
        static void Changed(string folder,RestoreJournal j,string action,string key,Action mutation,Action<string> checkpoint){
            Log(folder,j,action+"-begin",key);
            mutation();
            checkpoint?.Invoke(action+":"+key);
            Log(folder,j,action+"-done",key);
        }
        static string HashOrMissing(byte[] bytes)=>bytes==null?null:Hash(bytes);
        static void WriteOriginal(string path,byte[] old,string operation){
            if(old==null){CheckPath(path);File.Delete(path);}else SaveBytes(path,old,operation);
        }
        static SettingsSnapshot ReadOriginal(string folder,RestoreJournal j){
            var path=Related(folder,j,"before.zip");
            if(FileHash(path)!=j.BackupHash)throw new InvalidDataException("Контрольная сумма архива отката не совпала.");
            var old=Read(path);
            if(old.Missing==null||!new HashSet<string>(old.Files.Keys.Concat(old.Missing),StringComparer.Ordinal).SetEquals(j.NewHashes.Keys))
                throw new InvalidDataException("Архив не описывает исходное состояние всех изменяемых файлов.");
            if(old.Startup!=(j.OldStartup.Value!=null)||old.PaneLayout!=j.OldPane.Value)throw new InvalidDataException("Архив и журнал не совпали.");
            return old;
        }
        static byte[] Original(SettingsSnapshot old,string key)=>old.Files.ContainsKey(key)?old.Files[key]:null;
        static void CheckRegistry(RestoreRegistryValue current,RestoreRegistryValue old,RestoreRegistryValue next,string name){
            if(!current.Same(old)&&!current.Same(next))throw new IOException("После сбоя изменено значение "+name+". Автоматический откат остановлен.");
        }
        // Terminal journal is retained until the pending source has been moved out of the replay path.
        internal static void Finish(string folder,RestoreJournal j,Action<string> checkpoint=null){
            if(j.State=="prepared")throw new InvalidOperationException("Операция ещё не завершена.");
            string pending=Path.Combine(folder,PendingName),legacy=Path.Combine(folder,LegacyMarkerName);
            CheckPath(pending);CheckPath(legacy);
            if(ExistsChecked(pending))File.Move(pending,Related(folder,j,j.State+"-source.zip"));
            checkpoint?.Invoke("source-archived");
            if(j.Legacy&&j.State=="committed"&&ExistsChecked(legacy))File.Move(legacy,Related(folder,j,"legacy-marker.txt"));
            File.Move(JournalPath(folder),Related(folder,j,j.State+".json"));
        }
        internal static string DescribeRecovery(string folder,RestoreJournal j){
            var old=ReadOriginal(folder,j);
            var lines=new List<string>{"Операция: "+j.Id,"Состояние: "+j.State,"Архив отката: "+Related(folder,j,"before.zip"),"Журнал: "+Related(folder,j,"changes.log"),""};
            foreach(string k in j.NewHashes.Keys.OrderBy(x=>x,StringComparer.Ordinal))
                lines.Add((old.Files.ContainsKey(k)?"Вернуть исходный файл: ":"Удалить только созданный импортом файл: ")+k);
            lines.Add("Автозапуск Windows и положение дерева: вернуть исходные значения.");
            return String.Join(Environment.NewLine,lines);
        }
        // Repeatable after process termination at any checkpoint, including during rollback.
        internal static void Recover(string folder,string root,string local,Func<RestoreRegistryValue> getStartup,Func<RestoreRegistryValue> getPane,
            Action<RestoreRegistryValue> setStartup,Action<RestoreRegistryValue> setPane,Action<string> checkpoint=null){
            var j=ReadJournal(folder);
            if(j.State!="prepared"){Finish(folder,j,checkpoint);return;}
            var old=ReadOriginal(folder,j);
            // Validate every target before changing anything. Refuse to overwrite subsequent external edits.
            foreach(var pair in j.NewHashes){
                var current=HashOrMissing(ReadFile(Map(pair.Key,root,local)));
                if(current!=HashOrMissing(Original(old,pair.Key))&&current!=pair.Value)throw new IOException("Файл изменён после сбоя: "+pair.Key+". Автоматический откат остановлен.");
            }
            CheckRegistry(getStartup(),j.OldStartup,j.NewStartup,"автозапуска");
            CheckRegistry(getPane(),j.OldPane,j.NewPane,"положения дерева");
            Log(folder,j,"rollback-start","");
            foreach(var pair in j.NewHashes.OrderBy(x=>x.Key,StringComparer.Ordinal)){
                var path=Map(pair.Key,root,local);var previous=Original(old,pair.Key);
                // Only a transaction-specific staging file can be removed, never a generic .tmp.
                string temp=path+"."+j.Id+".tmp";CheckPath(temp);if(File.Exists(temp))File.Delete(temp);
                var current=HashOrMissing(ReadFile(path));
                if(current==HashOrMissing(previous))continue;
                if(current!=pair.Value)throw new IOException("Файл изменён во время отката: "+pair.Key);
                Changed(folder,j,"rollback",pair.Key,()=>WriteOriginal(path,previous,j.Id),checkpoint);
            }
            var pane=getPane();CheckRegistry(pane,j.OldPane,j.NewPane,"положения дерева");
            if(!pane.Same(j.OldPane))Changed(folder,j,"rollback","registry-pane",()=>setPane(j.OldPane),checkpoint);
            var startup=getStartup();CheckRegistry(startup,j.OldStartup,j.NewStartup,"автозапуска");
            if(!startup.Same(j.OldStartup))Changed(folder,j,"rollback","registry-startup",()=>setStartup(j.OldStartup),checkpoint);
            foreach(string key in j.NewHashes.Keys)if(HashOrMissing(ReadFile(Map(key,root,local)))!=HashOrMissing(Original(old,key)))throw new IOException("Не подтверждён откат файла: "+key);
            if(!getStartup().Same(j.OldStartup)||!getPane().Same(j.OldPane))throw new IOException("Не подтверждён откат реестра.");
            Log(folder,j,"rollback-complete","");
            j.State="rolled-back";WriteJournal(folder,j);checkpoint?.Invoke("rolled-back");
            Finish(folder,j,checkpoint);
        }
        internal static void Restore(SettingsSnapshot snapshot,string root,string local,string folder,
            Func<RestoreRegistryValue> getStartup,Func<RestoreRegistryValue> getPane,Action<RestoreRegistryValue> setStartup,Action<RestoreRegistryValue> setPane,
            bool legacy=false,Action<string> checkpoint=null){
            if(String.IsNullOrEmpty(root)||String.IsNullOrEmpty(local))throw new IOException("Папка настроек недоступна.");
            if(snapshot.Missing!=null)throw new InvalidDataException("Локальный архив отката нельзя импортировать как переносимые настройки.");
            if(HasJournal(folder))throw new IOException("Сначала завершите предыдущую операцию восстановления.");
            var files=new Dictionary<string,byte[]>(snapshot.Files,StringComparer.Ordinal);
            Bounds(files);ValidatePane(snapshot.PaneLayout);
            if(files.ContainsKey("Add-in/settings.v1.txt")&&!files.ContainsKey("Add-in/settings.v2.txt")&&File.Exists(Map("Add-in/settings.v2.txt",root,local)))throw new InvalidDataException("Архив содержит только прежние настройки Add-in; действующая версия v2 сохранена.");
            var catalog=files.ContainsKey(CatalogName)?ReadCatalog(files[CatalogName]):Store.Load(Map(CatalogName,root,local));
            catalog.LaunchProfileId=null;catalog.AutoStartProfileId=null;catalog.ManageOutlook=false;
            catalog.StartOutlook=false;catalog.HoldOutlook=false;catalog.RecoverOutlook=false;catalog.CloseOutlook=false;
            Store.ValidateCatalog(catalog);
            using(var m=new MemoryStream()){new DataContractJsonSerializer(typeof(Catalog)).WriteObject(m,catalog);files[CatalogName]=m.ToArray();}
            Bounds(files);
            var startup=getStartup();var pane=getPane();
            startup.Validate();pane.Validate();ValidatePane(pane.Value);
            var j=new RestoreJournal{Id=Guid.NewGuid().ToString("N"),OldStartup=startup,NewStartup=RestoreRegistryValue.Absent(),OldPane=pane,
                NewPane=snapshot.PaneLayout==null?pane:new RestoreRegistryValue{Value=snapshot.PaneLayout,Kind=1},Legacy=legacy,
                NewHashes=files.ToDictionary(x=>x.Key,x=>Hash(x.Value),StringComparer.Ordinal)};
            var old=new Dictionary<string,byte[]>(StringComparer.Ordinal);var missing=new List<string>();
            foreach(var f in files){
                var previous=ReadFile(Map(f.Key,root,local));
                if(f.Key.StartsWith("Sound/",StringComparison.Ordinal)&&previous!=null&&!previous.SequenceEqual(f.Value))throw new InvalidDataException("Существующий WAV отличается, файл сохранён: "+f.Key);
                if(previous==null)missing.Add(f.Key);else old.Add(f.Key,previous);
            }
            var backup=Related(folder,j,"before.zip");
            WriteZip(backup,new SettingsSnapshot(startup.Value!=null,pane.Value,old,missing.ToArray()));
            j.BackupHash=FileHash(backup);ReadOriginal(folder,j);
            WriteJournal(folder,j); // durable write-ahead record before any target mutation
            try{
                Log(folder,j,"prepared","");checkpoint?.Invoke("prepared");
                // Disable startup first; rollback restores the exact local value and type, never imported from ZIP.
                if(!startup.Same(j.NewStartup))Changed(folder,j,"apply","registry-startup",()=>setStartup(j.NewStartup),checkpoint);
                foreach(var f in files.OrderBy(x=>x.Key,StringComparer.Ordinal)){
                    var path=Map(f.Key,root,local);
                    var current=HashOrMissing(ReadFile(path));
                    if(current!=HashOrMissing(old.ContainsKey(f.Key)?old[f.Key]:null))throw new IOException("Файл изменён перед восстановлением: "+f.Key);
                    if(current==j.NewHashes[f.Key])continue;
                    Changed(folder,j,"apply",f.Key,()=>SaveBytes(path,f.Value,j.Id),checkpoint);
                }
                if(!getPane().Same(pane))throw new IOException("Положение дерева изменено перед восстановлением.");
                if(!pane.Same(j.NewPane))Changed(folder,j,"apply","registry-pane",()=>setPane(j.NewPane),checkpoint);
                foreach(var f in j.NewHashes)if(HashOrMissing(ReadFile(Map(f.Key,root,local)))!=f.Value)throw new IOException("Не подтверждена запись: "+f.Key);
                if(!getStartup().Same(j.NewStartup)||!getPane().Same(j.NewPane))throw new IOException("Не подтверждена запись реестра.");
                Log(folder,j,"apply-complete","");
                j.State="committed";WriteJournal(folder,j);checkpoint?.Invoke("committed");
            }catch(Exception error){
                try{Recover(folder,root,local,getStartup,getPane,setStartup,setPane);}
                catch(Exception recoveryError){throw new IOException("Нужен повторный откат; исходный архив и журнал сохранены.",new AggregateException(error,recoveryError));}
                throw;
            }
            Finish(folder,j,checkpoint);
        }
    }
}
