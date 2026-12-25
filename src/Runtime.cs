using System;
using System.IO;
using System.Linq;
using System.Diagnostics;
using System.Collections.Generic;

namespace OfficeTools {
    public static class Layout {
        public static string Root {
            get {
                var documents=Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                if(String.IsNullOrWhiteSpace(documents)||!Directory.Exists(documents))
                    throw new DirectoryNotFoundException("Системная папка «Документы» недоступна.");
                return Path.Combine(documents,"Office Tools");
            }
        }
        public static readonly string[] Directories = {
            "Apps", "Apps/Office Agenda","Apps/Office Mail Ticker","Apps/Office Link",
            "Runtime","Runtime/dotnet","Libraries","Extensions","Extensions/Outlook","Extensions/Word","Extensions/Explorer","Extensions/Office Tools Add-in","Extensions/Settings",
            "Portable","Config","Config/Launcher","Config/Agenda","Config/MailTicker","Config/Link","Config/Profiles",
            "Updates","Backups","Logs","Sound"
        };
        public static void Ensure(string root) {
            if(!Path.IsPathRooted(root)) throw new IOException("Путь к комплексу должен быть абсолютным.");
            Directory.CreateDirectory(root);
            foreach(var dir in Directories) Directory.CreateDirectory(Path.Combine(root,dir));
        }
        public static string Resolve(string root,string value) {
            if(value==null) throw new InvalidDataException("Пустой путь.");
            if(!value.StartsWith("./",StringComparison.Ordinal)) {
                if(!Store.AbsolutePath(value)) throw new InvalidDataException("Нужен абсолютный путь или внутренний ./…");
                return value;
            }
            var part=value.Substring(2);
            if(String.IsNullOrWhiteSpace(part) || part.Contains(":") || part.StartsWith("/") || part.StartsWith("\\") ||
               part.Split('/','\\').Any(s=>s==".."||s=="."||s.Length==0)) throw new InvalidDataException("Недопустимый внутренний путь.");
            var prefix=Path.GetFullPath(root).TrimEnd('\\','/')+Path.DirectorySeparatorChar;
            var full=Path.GetFullPath(Path.Combine(prefix,part));
            if(!full.StartsWith(prefix,StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Путь выходит за пределы комплекса.");
            return full;
        }
        public static string Encode(string root,string path) {
            if(String.IsNullOrWhiteSpace(path)) return "";
            var full=Resolve(root,path);
            var prefix=Path.GetFullPath(root).TrimEnd('\\','/')+Path.DirectorySeparatorChar;
            if(full.StartsWith(prefix,StringComparison.OrdinalIgnoreCase)) return "./"+full.Substring(prefix.Length).Replace('\\','/');
            return full;
        }
    }
    public sealed class RuntimeChoice {
        public string Root;
        public Version Version;
        public bool Local;
        public string Caption {get{return (Local?"Локальная":"Системная")+" .NET Desktop "+Version+" x64";}}
    }
    public static class RuntimeLocator {
        static readonly Version Minimum=new Version(10,0,15);
        static bool X64(string path) {
            try {using(var s=File.OpenRead(path))using(var b=new BinaryReader(s)) {
                if(s.Length<64||b.ReadUInt16()!=0x5a4d)return false;
                s.Position=60;var offset=b.ReadInt32();
                if(offset<0||offset>s.Length-6)return false;
                s.Position=offset;return b.ReadUInt32()==0x4550&&b.ReadUInt16()==0x8664;
            }}catch{return false;}
        }
        public static RuntimeChoice Inspect(string root,bool local) {
            try {
                if(!X64(Path.Combine(root,"dotnet.exe"))) return null;
                var shared=Path.Combine(root,"shared","Microsoft.WindowsDesktop.App");
                if(!Directory.Exists(shared))return null;
                var matches=new List<Version>();
                foreach(var d in Directory.GetDirectories(shared)){
                    Version v;
                    if(!Version.TryParse(Path.GetFileName(d),out v)||v.Major!=10||v.Minor!=0||v<Minimum||v.Revision!=-1)continue;
                    var core=Path.Combine(root,"shared","Microsoft.NETCore.App",v.ToString());
                    var fxr=Path.Combine(root,"host","fxr",v.ToString(),"hostfxr.dll");
                    if(File.Exists(Path.Combine(d,"System.Windows.Forms.dll"))&&X64(Path.Combine(core,"coreclr.dll"))&&X64(fxr))matches.Add(v);
                }
                var version=matches.OrderByDescending(x=>x).FirstOrDefault();
                return version==null?null:new RuntimeChoice{Root=root,Version=version,Local=local};
            }catch(IOException){return null;}catch(UnauthorizedAccessException){return null;}
        }
        public static RuntimeChoice Find(string platformRoot,string systemRoot) {
            var dir=Path.Combine(platformRoot,"Runtime","dotnet");
            var list=new List<RuntimeChoice>();
            try {
                if(Directory.Exists(dir))foreach(var d in Directory.GetDirectories(dir)){
                    var name=Path.GetFileName(d);
                    if(!name.EndsWith("-x64",StringComparison.OrdinalIgnoreCase)||(File.GetAttributes(d)&FileAttributes.ReparsePoint)!=0)continue;
                    var candidate=Inspect(d,true);
                    if(candidate!=null&&String.Equals(name,candidate.Version+"-x64",StringComparison.OrdinalIgnoreCase))list.Add(candidate);
                }
            }catch(IOException){}catch(UnauthorizedAccessException){}
            return list.OrderByDescending(x=>x.Version).FirstOrDefault()??(String.IsNullOrEmpty(systemRoot)?null:Inspect(systemRoot,false));
        }
        public static RuntimeChoice Current() {
            return Find(Layout.Root,Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),"dotnet"));
        }
        public static void Apply(ProcessStartInfo info,RuntimeChoice choice) {
            if(choice==null)throw new InvalidOperationException("Требуется .NET Desktop Runtime 10 x64 (10.0.15+). Разверните Office Tools Runtime или используйте автономный вариант.");
            info.UseShellExecute=false;
            foreach(var key in info.EnvironmentVariables.Keys.Cast<string>().Where(k=>k.StartsWith("DOTNET_ROOT",StringComparison.OrdinalIgnoreCase)).ToArray())info.EnvironmentVariables.Remove(key);
            info.EnvironmentVariables["DOTNET_ROOT"]=choice.Root;
        }
    }
}
