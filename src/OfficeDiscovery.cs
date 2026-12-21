using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace OfficeTools {
    internal static class OfficeDiscovery {
        static readonly string[][] Apps={
            new[]{"Microsoft Word","WINWORD.EXE"},new[]{"Microsoft Excel","EXCEL.EXE"},
            new[]{"Microsoft PowerPoint","POWERPNT.EXE"},new[]{"Microsoft Outlook","OUTLOOK.EXE"},
            new[]{"Microsoft OneNote","ONENOTE.EXE"},new[]{"Microsoft Access","MSACCESS.EXE"},
            new[]{"Microsoft Publisher","MSPUB.EXE"},new[]{"Microsoft Visio","VISIO.EXE"},new[]{"Microsoft Project","WINPROJ.EXE"}
        };
        static IEnumerable<string> Candidates(string exe){
            var paths=new List<string>();
            foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32}){
                try{
                    using(var hive=RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,view))
                    using(var key=hive.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\"+exe)){
                        var raw=key?.GetValue(null) as string;
                        if(!String.IsNullOrWhiteSpace(raw))paths.Add(raw.Trim().Trim('"'));
                    }
                }catch(System.Security.SecurityException){}catch(UnauthorizedAccessException){}catch(IOException){}
            }
            foreach(var folder in new[]{Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)}.Where(x=>!String.IsNullOrEmpty(x)).Distinct(StringComparer.OrdinalIgnoreCase)){
                foreach(var version in new[]{"Office16","Office15","Office14","Office12"}){
                    paths.Add(Path.Combine(folder,"Microsoft Office","root",version,exe));
                    paths.Add(Path.Combine(folder,"Microsoft Office",version,exe));
                }
            }
            return paths;
        }
        static string Valid(string path,string exe){
            try{
                if(!Store.AbsolutePath(path)||path.StartsWith(@"\\",StringComparison.Ordinal)||!String.Equals(Path.GetFileName(path),exe,StringComparison.OrdinalIgnoreCase))return null;
                path=Path.GetFullPath(path);
                if(new DriveInfo(Path.GetPathRoot(path)).DriveType!=DriveType.Fixed||!File.Exists(path))return null;
                return path;
            }catch(ArgumentException){return null;}catch(IOException){return null;}catch(UnauthorizedAccessException){return null;}catch(NotSupportedException){return null;}catch(System.Security.SecurityException){return null;}
        }
        internal static string FindClassicOutlook(){return Candidates("OUTLOOK.EXE").Select(p=>Valid(p,"OUTLOOK.EXE")).FirstOrDefault(p=>p!=null);}
        internal static List<Entry> FindNew(string root,IEnumerable<Entry> existing,Func<string,IEnumerable<string>> candidates=null){
            var result=new List<Entry>();
            foreach(var app in Apps){
                var path=(candidates??Candidates)(app[1]).Select(p=>Valid(p,app[1])).FirstOrDefault(p=>p!=null);
                if(path==null)continue;
                if(existing.Any(e=>(e.Kind=="external-exe"||e.Kind=="portable")&&e.Args.Length==0&&String.Equals(Layout.Resolve(root,e.Target),path,StringComparison.OrdinalIgnoreCase)))continue;
                result.Add(new Entry{Name=app[0],Target=Layout.Encode(root,path),Category="MSOffice",WorkingDirectory=Layout.Encode(root,Path.GetDirectoryName(path))});
            }
            return result;
        }
    }
}
