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
        [DataMember(Name="files",IsRequired=true)] public Dictionary<string,string> Hashes=new Dictionary<string,string>(StringComparer.Ordinal);
    }
    internal sealed class SettingsSnapshot {
        internal readonly bool Startup;
        internal readonly string PaneLayout;
        internal readonly Dictionary<string,byte[]> Files;
        internal SettingsSnapshot(bool startup,string pane,Dictionary<string,byte[]> files){Startup=startup;PaneLayout=pane;Files=files;}
    }
    internal static class SettingsBackup {
        internal const string IndexName="settings-manifest.json";
        const string CatalogName="Launcher/catalog.json";
        const int MaxFile=16*1024*1024, MaxTotal=64*1024*1024, MaxEntries=128;
        static readonly string[] LauncherNames={"catalog.json","view-mode.txt","launcher-window.txt","profiles-window.txt","entry-window.txt","extensions-window.txt"};
        static readonly string[] TickerNames={"options.txt","layout.txt","settings-window.txt","unread-window.txt","conversation-window.txt"};
        static readonly string[] AddinNames={"settings.v1.txt","settings.v2.txt","conversation-fields.v1.txt","outlook-ribbon.v1.txt","settings-window.txt"};
        static bool SafeWaveName(string name) {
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
                if(File.Exists(p)||Directory.Exists(p)){
                    if((File.GetAttributes(p)&FileAttributes.ReparsePoint)!=0)throw new IOException("Ссылка или точка перенаправления: "+p);
                }
            }
        }
        static byte[] ReadFile(string path) {
            CheckPath(path);
            if(!File.Exists(path))return null;
            using(var f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read)){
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
        static void SaveBytes(string path,byte[] bytes){
            CheckPath(path);Directory.CreateDirectory(Path.GetDirectoryName(path));CheckPath(path);
            string tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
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
                var idx=new BackupIndex{Startup=snapshot.Startup,PaneLayout=snapshot.PaneLayout};
                foreach(var f in snapshot.Files)idx.Hashes.Add(f.Key,Hash(f.Value));
                using(var stream=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                using(var z=new ZipArchive(stream,ZipArchiveMode.Create)){
                    foreach(var f in snapshot.Files.OrderBy(f=>f.Key,StringComparer.Ordinal))using(var entry=z.CreateEntry(f.Key,CompressionLevel.Optimal).Open())entry.Write(f.Value,0,f.Value.Length);
                    using(var entry=z.CreateEntry(IndexName,CompressionLevel.Optimal).Open())new DataContractJsonSerializer(typeof(BackupIndex)).WriteObject(entry,idx);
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
                    if(idx==null||idx.Schema!=1||idx.Hashes==null||idx.Hashes.Count!=files.Count||files.Any(f=>!idx.Hashes.ContainsKey(f.Key)||idx.Hashes[f.Key]!=Hash(f.Value)))throw new InvalidDataException("Версия или контрольные суммы архива не совпали.");
                    Bounds(files);ValidatePane(idx.PaneLayout);
                    if(files.ContainsKey(CatalogName))ReadCatalog(files[CatalogName]);
                    return new SettingsSnapshot(idx.Startup,idx.PaneLayout,files);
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
        internal static void Restore(SettingsSnapshot snapshot,string root,string local,string backup,Func<bool> getStartup,Func<string> getPane,Action<bool> setStartup,Action<string> setPane,Action beforeMutation=null,Action rollbackComplete=null){
            if(String.IsNullOrEmpty(root)||String.IsNullOrEmpty(local))throw new IOException("Папка настроек недоступна.");
            var files=new Dictionary<string,byte[]>(snapshot.Files,StringComparer.Ordinal);
            Bounds(files);ValidatePane(snapshot.PaneLayout);
            if(files.ContainsKey("Add-in/settings.v1.txt")&&!files.ContainsKey("Add-in/settings.v2.txt")&&File.Exists(Map("Add-in/settings.v2.txt",root,local)))throw new InvalidDataException("Архив содержит только прежние настройки Add-in; действующая версия v2 сохранена.");
            // Every restore starts with a non-executing catalog, even if the source had no catalog.
            var catalog=files.ContainsKey(CatalogName)?ReadCatalog(files[CatalogName]):Store.Load(Map(CatalogName,root,local));
            catalog.LaunchProfileId=null;catalog.AutoStartProfileId=null;catalog.ManageOutlook=false;
            catalog.StartOutlook=false;catalog.HoldOutlook=false;catalog.RecoverOutlook=false;catalog.CloseOutlook=false;
            Store.ValidateCatalog(catalog);
            using(var m=new MemoryStream()){new DataContractJsonSerializer(typeof(Catalog)).WriteObject(m,catalog);files[CatalogName]=m.ToArray();}
            Bounds(files);
            var old=new Dictionary<string,byte[]>(StringComparer.Ordinal);
            foreach(var f in files){
                var previous=ReadFile(Map(f.Key,root,local));
                if(f.Key.StartsWith("Sound/",StringComparison.Ordinal)&&previous!=null&&!previous.SequenceEqual(f.Value))throw new InvalidDataException("Существующий WAV отличается, файл сохранён: "+f.Key);
                old.Add(f.Key,previous);
            }
            bool startup=getStartup();string pane=getPane();
            // Always retain old bytes, including ordinary preferences outside the imported set.
            Export(backup,root,local,startup,pane,true);
            var changed=new List<string>();bool startupTouched=false,paneTouched=false;
            beforeMutation?.Invoke();
            try{
                foreach(var f in files){
                    if(old[f.Key]!=null&&old[f.Key].SequenceEqual(f.Value))continue;
                    SaveBytes(Map(f.Key,root,local),f.Value);changed.Add(f.Key);
                }
                if(snapshot.PaneLayout!=null&&snapshot.PaneLayout!=pane){paneTouched=true;setPane(snapshot.PaneLayout);}
                if(startup){startupTouched=true;setStartup(false);}
            }catch(Exception error){
                var failures=new List<Exception>();
                if(startupTouched)try{setStartup(startup);}catch(Exception e){failures.Add(e);}
                if(paneTouched)try{setPane(pane);}catch(Exception e){failures.Add(e);}
                foreach(string k in changed.AsEnumerable().Reverse())try{string p=Map(k,root,local);if(old[k]==null){CheckPath(p);File.Delete(p);}else SaveBytes(p,old[k]);}catch(Exception e){failures.Add(e);}
                if(failures.Count>0){failures.Insert(0,error);throw new IOException("Не удалось полностью отменить восстановление. Сохранён архив: "+backup,new AggregateException(failures));}
                rollbackComplete?.Invoke();
                throw;
            }
        }
    }
}
