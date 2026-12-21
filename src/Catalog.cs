using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using Microsoft.Win32;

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
    [DataContract] public sealed class Catalog {
        [DataMember(Name="schemaVersion")] public int Version = 1;
        [DataMember(Name="entries")] public List<Entry> Entries = new List<Entry>();
        [DataMember(Name="profileName")] public string ProfileName = "Рабочий";
        [DataMember(Name="startProfile")] public bool StartProfile;
    }
    public static class Store {
        public static string Root { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeTools"); } }
        public static string CatalogPath { get { return Path.Combine(Root,"Catalog","catalog.json"); } }
        public static Catalog Load(string path) {
            if (!File.Exists(path)) return new Catalog();
            using (var stream = File.OpenRead(path)) {
                if (stream.Length > 4*1024*1024) throw new InvalidDataException("Каталог превышает 4 МБ.");
                var data=(Catalog)new DataContractJsonSerializer(typeof(Catalog)).ReadObject(stream);
                if(data==null || data.Version!=1 || data.Entries==null || data.Entries.Count>2000) throw new InvalidDataException("Неподдерживаемый каталог.");
                var ids=new HashSet<string>(StringComparer.Ordinal);
                foreach(var e in data.Entries) { Validate(e); if(!ids.Add(e.Id)) throw new InvalidDataException("Повтор ID."); }
                return data;
            }
        }
        public static void Save(string path,Catalog data) {
            if(data.Entries.Count>2000) throw new InvalidDataException("Не более 2000 записей.");
            var ids=new HashSet<string>(StringComparer.Ordinal);
            foreach(var e in data.Entries) { Validate(e); if(!ids.Add(e.Id)) throw new InvalidDataException("Повтор ID."); }
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                    new DataContractJsonSerializer(typeof(Catalog)).WriteObject(stream,data); stream.Flush(true);
                }
                if(File.Exists(path)) File.Replace(temp,path,path+".bak"); else File.Move(temp,path);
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
                if(!new[]{"external-exe","portable","shortcut","file","folder"}.Contains(e.Kind) || !AbsolutePath(e.Target)) throw new InvalidDataException("Нужен полный путь к файлу или папке.");
                if((e.Kind=="external-exe"||e.Kind=="portable") && !String.Equals(Path.GetExtension(e.Target),".exe",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Выберите EXE.");
                if(e.Kind=="shortcut" && !String.Equals(Path.GetExtension(e.Target),".lnk",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Выберите LNK.");
                if(e.Kind=="portable") {
                    string root=Path.GetFullPath(Path.Combine(Root,"Portable",e.Id))+Path.DirectorySeparatorChar;
                    if(!Path.GetFullPath(e.Target).StartsWith(root,StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Portable должен находиться в собственном каталоге.");
                }
            }
            if(e.Kind!="external-exe"&&e.Kind!="portable"&&e.Args.Length!=0) throw new InvalidDataException("Аргументы допустимы только для EXE.");
            if(!String.IsNullOrEmpty(e.WorkingDirectory)&&!AbsolutePath(e.WorkingDirectory)) throw new InvalidDataException("Рабочий каталог должен быть абсолютным.");
            if(e.Runtime!=""&&e.Runtime!="desktop10-x64") throw new InvalidDataException("Недопустимая среда.");
        }
        public static bool Equivalent(Entry a,Entry b) {
            string x=a.Kind=="web"?a.Target:Path.GetFullPath(a.Target).TrimEnd('\\','/');
            string y=b.Kind=="web"?b.Target:Path.GetFullPath(b.Target).TrimEnd('\\','/');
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
        public static bool RuntimeReady() {
            string basePath=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),"dotnet","shared");
            return new[]{"Microsoft.NETCore.App","Microsoft.WindowsDesktop.App"}.All(name=>{
                string dir=Path.Combine(basePath,name); if(!Directory.Exists(dir)) return false;
                return Directory.GetDirectories(dir).Any(d=>{Version v;return Version.TryParse(Path.GetFileName(d),out v)&&v.Major==10&&v.Minor==0&&v.Build>=15;});
            });
        }
        public static string Status(Entry e) {
            if(e.Runtime=="desktop10-x64"&&!RuntimeReady()) return "Требуется Desktop Runtime 10 x64";
            if(e.Kind=="web") return "Ссылка";
            if(e.Target.StartsWith(@"\\",StringComparison.Ordinal)) return "Сетевой путь — проверка при запуске";
            return (e.Kind=="folder"?Directory.Exists(e.Target):File.Exists(e.Target))?"Готово":"Недоступно";
        }
        public static void Launch(Entry e) {
            Validate(e);
            if(e.Runtime=="desktop10-x64"&&!RuntimeReady()) throw new InvalidOperationException("Установите .NET Desktop Runtime 10 x64 (10.0.15+), либо выберите автономную Agenda.");
            if(e.Kind!="web" && !(e.Kind=="folder"?Directory.Exists(e.Target):File.Exists(e.Target))) throw new FileNotFoundException("Цель недоступна.");
            var p=new ProcessStartInfo(e.Target) { UseShellExecute=true };
            if(e.Kind=="external-exe"||e.Kind=="portable") {
                p.Arguments=String.Join(" ",e.Args.Select(Quote));
                p.WorkingDirectory=String.IsNullOrEmpty(e.WorkingDirectory)?Path.GetDirectoryName(e.Target):e.WorkingDirectory;
            }
            using(var process=Process.Start(p)) { } // no child ownership or kill
        }
        public static void SetStartup(bool enabled,string exe) {
            using(var key=Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run")) {
                if(enabled) key.SetValue("OfficeLauncher",Quote(exe)+" --minimized"); else key.DeleteValue("OfficeLauncher",false);
            }
        }
        public static bool StartupEnabled() {
            using(var key=Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run")) return key!=null&&key.GetValue("OfficeLauncher")!=null;
        }
    }
}
