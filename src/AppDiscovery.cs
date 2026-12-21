using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
namespace OfficeTools {
    internal static class AppDiscovery {
        // Only approved filenames under their designated Apps directory. No recursive generic EXE scan.
        static readonly string[][] Modules={
            new[]{"Office Agenda","OfficeAgenda.exe","desktop10-x64"},
            new[]{"Office Mail Ticker","OfficeMailTicker.exe",""},
            new[]{"Office Link","OfficeLink.exe",""}
        };
        static bool Local(string path,bool directory){
            try{var a=File.GetAttributes(path);return (a&(FileAttributes.ReparsePoint|FileAttributes.Offline))==0&&((a&FileAttributes.Directory)!=0)==directory;}
            catch(IOException){return false;}catch(UnauthorizedAccessException){return false;}catch(System.Security.SecurityException){return false;}
        }
        static string Find(string folder,string exe){
            if(!Local(folder,true))return null;
            var direct=Path.Combine(folder,exe);if(Local(direct,false))return direct;
            // Accept one unpacked/version subdirectory, never guess between several versions.
            try{
                var folders=Directory.EnumerateDirectories(folder).Take(101).ToArray();if(folders.Length>100)return null;
                var candidates=folders.Where(p=>Local(p,true)).Select(p=>Path.Combine(p,exe)).Where(p=>Local(p,false)).Take(2).ToArray();
                return candidates.Length==1?candidates[0]:null;
            }catch(IOException){return null;}catch(UnauthorizedAccessException){return null;}
        }
        internal static List<Entry> FindNew(string root,IEnumerable<Entry> existing){
            var result=new List<Entry>();string apps=Path.Combine(root,"Apps");
            if(!Local(apps,true))return result;
            foreach(var module in Modules){
                var path=Find(Path.Combine(apps,module[0]),module[1]);if(path==null)continue;
                bool found=existing.Any(e=>(e.Kind=="external-exe"||e.Kind=="portable")&&e.Args.Length==0&&String.Equals(Layout.Resolve(root,e.Target),path,StringComparison.OrdinalIgnoreCase));
                if(found)continue;
                var entry=new Entry{Name=module[0],Target=Layout.Encode(root,path),Category="Office Tools",WorkingDirectory=Layout.Encode(root,Path.GetDirectoryName(path)),Runtime=module[2],Profile=false};
                result.Add(entry);
            }
            return result;
        }
    }
}
