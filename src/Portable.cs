using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OfficeTools {
    public static class Portable {
        static void Check(string path) {
            if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) throw new IOException("Ссылки и точки повторной обработки не копируются.");
        }
        public static Entry Import(string exe,bool folder,string name,string category) {
            if(!Store.AbsolutePath(exe)||exe.StartsWith(@"\\",StringComparison.Ordinal)||!File.Exists(exe)||!String.Equals(Path.GetExtension(exe),".exe",StringComparison.OrdinalIgnoreCase)) throw new IOException("Для импорта выберите локальный EXE.");
            exe=Path.GetFullPath(exe); string src=Path.GetDirectoryName(exe);
            for(var parent=new DirectoryInfo(src); parent!=null; parent=parent.Parent) Check(parent.FullName);
            var e=new Entry {Name=name,Category=category,Kind="portable"};
            string dest=Path.Combine(Store.Root,"Portable",e.Id);
            if(dest.StartsWith(src.TrimEnd('\\')+"\\",StringComparison.OrdinalIgnoreCase)) throw new IOException("Нельзя импортировать родительский каталог хранилища.");
            var files=new List<string>(); var dirs=new Queue<string>(); dirs.Enqueue(src);
            if(folder) {
                while(dirs.Count>0) {
                    var d=dirs.Dequeue(); Check(d);
                    foreach(var f in Directory.GetFiles(d)) { Check(f); files.Add(f); if(files.Count>10000) throw new IOException("Слишком много файлов."); }
                    foreach(var sub in Directory.GetDirectories(d)) { Check(sub); dirs.Enqueue(sub); if(dirs.Count>10000) throw new IOException("Слишком много каталогов."); }
                }
            } else {Check(exe);files.Add(exe);}
            long size=files.Sum(f=>new FileInfo(f).Length);
            if(size>1024L*1024*1024) throw new IOException("Лимит импорта 1 ГБ.");
            var drive=new DriveInfo(Path.GetPathRoot(dest));
            if(drive.AvailableFreeSpace<size+10*1024*1024) throw new IOException("Недостаточно места.");
            try {
                foreach(var f in files) {
                    Check(f);
                    var final=Path.Combine(dest,f.Substring(src.Length).TrimStart('\\','/'));
                    Directory.CreateDirectory(Path.GetDirectoryName(final));
                    File.Copy(f,final,false); // Windows CopyFile preserves NTFS alternate streams (including Zone.Identifier).
                    // Conservative: mark the copied file as Internet-zone when source provenance cannot be proved.
                    // Do not remove any existing Mark of the Web.
                    string zone=final+":Zone.Identifier";
                    try { using(var stream=new FileStream(zone,FileMode.CreateNew,FileAccess.Write)) using(var writer=new StreamWriter(stream)) writer.Write("[ZoneTransfer]\r\nZoneId=3\r\n"); }
                    catch(IOException) { using(var stream=new FileStream(zone,FileMode.Open,FileAccess.Read)) { if(stream.Length==0) throw new IOException("Пустая метка безопасности."); } }
                }
                e.Target=Layout.Encode(Store.Root,Path.Combine(dest,Path.GetFileName(exe))); Store.Validate(e); return e;
            } catch { if(Directory.Exists(dest)) Directory.Delete(dest,true); throw; }
        }
    }
}
