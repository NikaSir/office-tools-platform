using System;
using System.IO;
using System.Linq;
using System.IO.Compression;
using System.Collections.Generic;
using System.Text;

namespace OfficeTools {
    internal static class SettingsBackupChecks {
        static void Check(bool test,string message){if(!test)throw new Exception(message);}
        static void Reject(Action a){try{a();}catch(InvalidDataException){return;}throw new Exception("Expected rejection");}
        static void Put(string p,string s){Directory.CreateDirectory(Path.GetDirectoryName(p));File.WriteAllText(p,s);}
        static int Main(){
            string work=Path.Combine(Path.GetTempPath(),"OfficeToolsBackupTests-"+Guid.NewGuid().ToString("N"));
            try {
                string source=Path.Combine(work,"source"), local=Path.Combine(work,"local"), target=Path.Combine(work,"target"), local2=Path.Combine(work,"local2");
                var original=new Catalog();var profile=original.Profiles[0];original.LaunchProfileId=profile.Id;original.AutoStartProfileId=profile.Id;original.ManageOutlook=true;original.StartOutlook=true;original.HoldOutlook=true;
                Store.Save(Path.Combine(source,"Config","Launcher","catalog.json"),original);
                Put(Path.Combine(local,"OutlookMailTicker","options.txt"),"Theme=Classic\n");
                Put(Path.Combine(local,"Office Tools","OfficeAgenda","settings.json"),"{\"Rows\":2}");
                Put(Path.Combine(source,"Config","Add-in","settings.v2.txt"),"version=2\n");
                Put(Path.Combine(source,"Config","Add-in","unknown-secret.txt"),"private");
                Put(Path.Combine(source,"Runtime","do-not-copy.txt"),"runtime");
                var archive=Path.Combine(work,"backup.zip");
                SettingsBackup.Export(archive,source,local,true,"0,315,0",false);
                var snapshot=SettingsBackup.Read(archive);
                Check(snapshot.Startup && snapshot.PaneLayout=="0,315,0","registry preferences round trip");
                Check(snapshot.Files.Count==4 && !snapshot.Files.Keys.Any(k=>k.Contains("secret")||k.Contains("Runtime")),"allowlist only");
                Put(Path.Combine(target,"Config","Other","my-file.txt"),"preserve");
                Put(Path.Combine(local2,"OutlookMailTicker","options.txt"),"old");
                var prior=Path.Combine(work,"before.zip");
                string pane="1,0,315";bool startup=true;
                SettingsBackup.Restore(snapshot,target,local2,prior,()=>startup,()=>pane,x=>startup=x,x=>pane=x);
                var restored=Store.Load(Path.Combine(target,"Config","Launcher","catalog.json"));
                Check(restored.LaunchProfileId==null && restored.AutoStartProfileId==null && !restored.ManageOutlook && !startup,"no imported startup or outlook management");
                Check(pane=="0,315,0" && File.ReadAllText(Path.Combine(local2,"OutlookMailTicker","options.txt")).Contains("Classic"),"known stores restored");
                Check(File.ReadAllText(Path.Combine(target,"Config","Other","my-file.txt"))=="preserve","unrelated file preserved");
                Check(SettingsBackup.Read(prior).Files.ContainsKey("Ticker/options.txt"),"pre-restore backup exists");
                var bad=Path.Combine(work,"bad.zip");File.Copy(archive,bad);
                using(var z=ZipFile.Open(bad,ZipArchiveMode.Update)){var e=z.CreateEntry("../bad");using(var w=new StreamWriter(e.Open()))w.Write("bad");}
                Reject(()=>SettingsBackup.Read(bad));
                var corrupt=Path.Combine(work,"corrupt.zip");File.Copy(archive,corrupt);
                using(var z=ZipFile.Open(corrupt,ZipArchiveMode.Update)){var e=z.GetEntry("Ticker/options.txt");e.Delete();e=z.CreateEntry("Ticker/options.txt");using(var w=new StreamWriter(e.Open()))w.Write("not verified");}
                Reject(()=>SettingsBackup.Read(corrupt));
                Put(Path.Combine(local2,"OutlookMailTicker","options.txt"),"target-before-failure");
                var before=File.ReadAllText(Path.Combine(local2,"OutlookMailTicker","options.txt"));
                try{SettingsBackup.Restore(snapshot,target,local2,Path.Combine(work,"before2.zip"),()=>true,()=>pane,x=>{if(!x)throw new IOException("blocked");},x=>pane=x);throw new Exception("failure expected");}catch(IOException){}
                Check(File.ReadAllText(Path.Combine(local2,"OutlookMailTicker","options.txt"))==before,"rollback preserves old settings");
                Console.WriteLine("Settings backup checks passed");return 0;
            } finally { if(Directory.Exists(work))Directory.Delete(work,true); }
        }
    }
}
