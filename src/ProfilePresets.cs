using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OfficeTools {
    internal static class ProfilePresets {
        sealed class Preset {
            internal string Key,Name;
            internal string[] Modules;
        }
        // Stable keys are recorded separately from names and profile IDs so deletions and renames are respected.
        static readonly Preset[] Presets={
            new Preset{Key="startup",Name="Автозагрузка",Modules=new[]{"OfficeAgenda.exe","OfficeMailTicker.exe"}},
            new Preset{Key="mail-calendar",Name="Почта и календарь",Modules=new[]{"OfficeAgenda.exe","OfficeMailTicker.exe","OUTLOOK.EXE"}},
            new Preset{Key="documents",Name="Документы",Modules=new[]{"WINWORD.EXE","EXCEL.EXE","POWERPNT.EXE"}},
            new Preset{Key="meetings",Name="Совещания",Modules=new[]{"OfficeAgenda.exe","OUTLOOK.EXE","POWERPNT.EXE"}}
        };
        static bool IsOwn(string file)=>file.Equals("OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase)||file.Equals("OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase);
        static bool Eligible(string root,Entry entry,string exe){
            if(entry.Kind!="external-exe"&&entry.Kind!="portable")return false;
            if(entry.Args.Length!=0||!String.Equals(entry.Category,IsOwn(exe)?"Office Tools":"MSOffice",StringComparison.OrdinalIgnoreCase))return false;
            try{
                var path=Layout.Resolve(root,entry.Target);
                return Store.AbsolutePath(path)&&!path.StartsWith(@"\\",StringComparison.Ordinal)&&
                    String.Equals(Path.GetFileName(path),exe,StringComparison.OrdinalIgnoreCase)&&
                    new DriveInfo(Path.GetPathRoot(path)).DriveType==DriveType.Fixed&&File.Exists(path);
            }catch(ArgumentException){return false;}catch(IOException){return false;}catch(UnauthorizedAccessException){return false;}catch(NotSupportedException){return false;}catch(System.Security.SecurityException){return false;}
        }
        // Call after normal discovery. Never touch an existing profile or its startup setting.
        // Only templates with at least one available, unambiguous entry are created.
        internal static bool Ensure(string root,Catalog catalog){
            bool changed=false;
            foreach(var preset in Presets){
                if(catalog.SeededPresets.Contains(preset.Key))continue;
                if(catalog.Profiles.Any(p=>String.Equals(p.Name,preset.Name,StringComparison.OrdinalIgnoreCase))){
                    catalog.SeededPresets.Add(preset.Key);changed=true;continue;
                }
                if(catalog.Profiles.Count>=32)continue;
                var entryIds=new HashSet<string>(StringComparer.Ordinal);
                foreach(var exe in preset.Modules){
                    var candidates=catalog.Entries.Where(e=>Eligible(root,e,exe)).Take(2).ToArray();
                    if(candidates.Length==1)entryIds.Add(candidates[0].Id);
                }
                if(entryIds.Count==0)continue;
                catalog.Profiles.Add(new LaunchProfile{Name=preset.Name,EntryIds=catalog.Entries.Where(e=>entryIds.Contains(e.Id)).Select(e=>e.Id).ToList()});
                catalog.SeededPresets.Add(preset.Key);changed=true;
            }
            return changed;
        }
    }
}
