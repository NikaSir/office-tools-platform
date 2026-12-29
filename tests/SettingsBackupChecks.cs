using System;
using System.IO;
using System.Linq;
using System.IO.Compression;
using System.Collections.Generic;
using System.Diagnostics;
using System.Reflection;
using System.Text;

namespace OfficeTools {
    internal static class SettingsBackupChecks {
        static void Check(bool test,string message){if(!test)throw new Exception(message);}
        static void Reject(Action a){try{a();}catch(InvalidDataException){return;}throw new Exception("Expected rejection");}
        static void RejectIo(Action a){try{a();}catch(IOException){return;}throw new Exception("Expected I/O rejection");}
        static void Put(string p,string s){Directory.CreateDirectory(Path.GetDirectoryName(p));File.WriteAllText(p,s);}
        static string P(string root,params string[] parts)=>Path.Combine(new[]{root}.Concat(parts).ToArray());
        static RestoreRegistryValue Value(string v,int kind=1)=>new RestoreRegistryValue{Value=v,Kind=kind};
        // Fake persistent registry, isolated from the real Windows registry; subprocesses see the same state.
        sealed class Fixture {
            internal readonly string Work,Root,Local,Folder,Archive;
            internal Fixture(string work){
                Work=work;Root=P(work,"target");Local=P(work,"local2");Folder=P(work,"backups");Archive=P(work,"backup.zip");
            }
            internal string Ticker=>P(Local,"OutlookMailTicker","options.txt");
            internal string Catalog=>P(Root,"Config","Launcher","catalog.json");
            internal string Agenda=>P(Local,"Office Tools","OfficeAgenda","settings.json");
            internal string Addin=>P(Root,"Config","Add-in","settings.v2.txt");
            internal string Wave=>P(Root,"Sound","ding.wav");
            internal string Pending=>P(Folder,SettingsBackup.PendingName);
            internal RestoreRegistryValue Read(string name){
                string path=P(Work,name);if(!File.Exists(path))return RestoreRegistryValue.Absent();
                string[] lines=File.ReadAllLines(path);return Value(lines[1],Int32.Parse(lines[0]));
            }
            internal void Write(string name,RestoreRegistryValue v){
                string path=P(Work,name);if(v.Value==null){File.Delete(path);return;}
                Put(path,v.Kind+"\n"+v.Value);
            }
            internal void Seed(){
                string source=P(Work,"source"),local=P(Work,"local");
                var original=new OfficeTools.Catalog();var profile=original.Profiles[0];original.LaunchProfileId=profile.Id;original.AutoStartProfileId=profile.Id;
                original.ManageOutlook=true;original.StartOutlook=true;original.HoldOutlook=true;original.RecoverOutlook=true;original.CloseOutlook=true;
                Store.Save(P(source,"Config","Launcher","catalog.json"),original);
                Put(P(local,"OutlookMailTicker","options.txt"),"Theme=Classic\n");
                Put(P(local,"Office Tools","OfficeAgenda","settings.json"),"{\"Rows\":2}");
                Put(P(source,"Config","Add-in","settings.v2.txt"),"version=2\n");
                Put(P(source,"Config","Add-in","unknown-secret.txt"),"private");
                Put(P(source,"Runtime","do-not-copy.txt"),"runtime");
                Put(P(source,"Sound","ding.wav"),"WAV bytes");
                SettingsBackup.Export(Archive,source,local,true,"0,315,0",true);
                Put(P(Root,"Config","Other","my-file.txt"),"preserve");
                Put(Ticker,"old");
                // Actual new path absent, even when the legacy Agenda fallback exists.
                Put(P(Local,"NikaS","OutlookAgenda","settings.json"),"{\"legacy\":true}");
                Write("startup",Value("%USERPROFILE%\\OfficeLauncher.exe --minimized",2));Write("pane",Value("1,0,315",2));
                Directory.CreateDirectory(Folder);File.Copy(Archive,Pending);
            }
            internal void Apply(Action<string> point=null,bool legacy=false){
                SettingsBackup.Restore(SettingsBackup.Read(Archive),Root,Local,Folder,()=>Read("startup"),()=>Read("pane"),v=>Write("startup",v),v=>Write("pane",v),legacy,point);
            }
            internal void Recover(Action<string> point=null){
                SettingsBackup.Recover(Folder,Root,Local,()=>Read("startup"),()=>Read("pane"),v=>Write("startup",v),v=>Write("pane",v),point);
            }
            internal void AssertOriginal(){
                Check(File.ReadAllText(Ticker)=="old","old ticker bytes");
                foreach(var path in new[]{Catalog,Agenda,Addin,Wave})Check(!File.Exists(path),"initially absent file recreated: "+path);
                Check(File.ReadAllText(P(Local,"NikaS","OutlookAgenda","settings.json"))=="{\"legacy\":true}","legacy fallback untouched");
                Check(File.ReadAllText(P(Root,"Config","Other","my-file.txt"))=="preserve","unrelated data");
                Check(Read("startup").Same(Value("%USERPROFILE%\\OfficeLauncher.exe --minimized",2))&&Read("pane").Same(Value("1,0,315",2)),"exact registry values and kinds");
            }
            internal void AssertImported(){
                var restored=Store.Load(Catalog);
                Check(restored.LaunchProfileId==null&&restored.AutoStartProfileId==null&&!restored.ManageOutlook&&!restored.StartOutlook&&!restored.HoldOutlook&&!restored.RecoverOutlook&&!restored.CloseOutlook,"no imported startup or outlook management");
                Check(Read("startup").Value==null&&Read("pane").Same(Value("0,315,0")),"import registry");
                Check(File.ReadAllText(Ticker).Contains("Classic")&&File.Exists(Agenda)&&File.Exists(Addin)&&File.Exists(Wave),"known files restored");
                Check(File.ReadAllText(P(Root,"Config","Other","my-file.txt"))=="preserve","unrelated file preserved");
            }
            internal void AssertFinished(string state){
                Check(!SettingsBackup.HasJournal(Folder)&&!File.Exists(Pending),"no replay after terminal outcome");
                Check(Directory.GetFiles(Folder,"*-"+state+".json").Length==1,"terminal journal retained");
                var zip=Directory.GetFiles(Folder,"*-before.zip").Single();
                var before=SettingsBackup.Read(zip);
                Check(before.Files.ContainsKey("Ticker/options.txt")&&before.Missing.Contains("Launcher/catalog.json")&&before.Missing.Contains("Agenda/settings.json")&&before.Missing.Contains("Sound/ding.wav"),"exact before archive and absent list");
                Check(File.ReadAllText(Directory.GetFiles(Folder,"*-changes.log").Single()).Contains(state=="committed"?"apply-complete":"rollback-complete"),"durable journal");
            }
        }
        static void KillAt(Fixture fixture,string expected,string point){
            if(point==expected){Put(P(fixture.Work,"checkpoint"),point);Process.GetCurrentProcess().Kill();}
        }
        static void Crash(Fixture f,string operation,string point){
            string exe=Assembly.GetExecutingAssembly().Location;File.Delete(P(f.Work,"checkpoint"));
            using(var child=Process.Start(new ProcessStartInfo(exe,"\""+operation+"\" \""+f.Work+"\" \""+point+"\""){UseShellExecute=false,CreateNoWindow=true})){
                if(!child.WaitForExit(30000)){child.Kill();throw new Exception("Crash child timed out");}
                Check(child.ExitCode!=0&&child.ExitCode!=97,"child must be terminated at requested checkpoint: "+point+" exit="+child.ExitCode);
            }
            Check(File.Exists(P(f.Work,"checkpoint"))&&File.ReadAllText(P(f.Work,"checkpoint"))==point,"requested checkpoint reached: "+point);
            Check(SettingsBackup.HasJournal(f.Folder),"durable active journal after process termination");
        }
        static int Main(string[] args){
            if(args.Length==3){
                var child=new Fixture(args[1]);
                if(args[0]=="apply")child.Apply(point=>KillAt(child,args[2],point));
                else if(args[0]=="recover")child.Recover(point=>KillAt(child,args[2],point));
                else return 97;
                return 97;
            }
            string work=P(Path.GetTempPath(),"OfficeToolsBackupTests-"+Guid.NewGuid().ToString("N"));
            try {
                var f=new Fixture(P(work,"success"));f.Seed();
                var snapshot=SettingsBackup.Read(f.Archive);
                Check(snapshot.Startup&&snapshot.PaneLayout=="0,315,0"&&snapshot.Missing==null,"portable schema 1");
                Check(snapshot.Files.Count==5&&!snapshot.Files.Keys.Any(k=>k.Contains("secret")||k.Contains("Runtime")),"allowlist only");
                f.Apply();f.AssertImported();f.AssertFinished("committed");
                var bad=P(work,"bad.zip");File.Copy(f.Archive,bad);
                using(var z=ZipFile.Open(bad,ZipArchiveMode.Update)){var e=z.CreateEntry("../bad");using(var w=new StreamWriter(e.Open()))w.Write("bad");}
                Reject(()=>SettingsBackup.Read(bad));
                var corrupt=P(work,"corrupt.zip");File.Copy(f.Archive,corrupt);
                using(var z=ZipFile.Open(corrupt,ZipArchiveMode.Update)){var e=z.GetEntry("Ticker/options.txt");e.Delete();e=z.CreateEntry("Ticker/options.txt");using(var w=new StreamWriter(e.Open()))w.Write("not verified");}
                Reject(()=>SettingsBackup.Read(corrupt));
                // Ordinary exception and immediate rollback.
                f=new Fixture(P(work,"exception"));f.Seed();
                RejectIo(()=>f.Apply(point=>{if(point=="apply:Ticker/options.txt")throw new IOException("injected");}));
                f.AssertOriginal();f.AssertFinished("rolled-back");
                // Abrupt termination of a separate process at every durable or mutating boundary.
                string[] points={"prepared","apply:registry-startup","apply:Add-in/settings.v2.txt","apply:Agenda/settings.json","apply:Launcher/catalog.json","apply:Sound/ding.wav","apply:Ticker/options.txt","apply:registry-pane","committed","source-archived"};
                for(int i=0;i<points.Length;i++){
                    f=new Fixture(P(work,"crash-"+i));f.Seed();Crash(f,"apply",points[i]);
                    f.Recover();
                    if(points[i]=="committed"||points[i]=="source-archived"){f.AssertImported();f.AssertFinished("committed");}
                    else{f.AssertOriginal();f.AssertFinished("rolled-back");}
                }
                // Crash during rollback, including after marking it completed, must be idempotent.
                foreach(var point in new[]{"rollback:Add-in/settings.v2.txt","rollback:Ticker/options.txt","rollback:registry-pane","rollback:registry-startup","rolled-back","source-archived"}){
                    f=new Fixture(P(work,Guid.NewGuid().ToString("N")));f.Seed();Crash(f,"apply","apply:registry-pane");
                    Crash(f,"recover",point);f.Recover();f.AssertOriginal();f.AssertFinished("rolled-back");
                }
                f=new Fixture(P(work,"absent-registry"));f.Seed();f.Write("startup",RestoreRegistryValue.Absent());f.Write("pane",RestoreRegistryValue.Absent());
                Crash(f,"apply","apply:registry-pane");f.Recover();Check(f.Read("startup").Value==null&&f.Read("pane").Value==null&&!File.Exists(f.Catalog),"initially absent registry values restored");
                f=new Fixture(P(work,"existing-catalog"));f.Seed();Store.Save(f.Catalog,new OfficeTools.Catalog());
                byte[] originalCatalog=File.ReadAllBytes(f.Catalog);
                // Use a file change independent of whether catalog serialized identically.
                Crash(f,"apply","apply:Ticker/options.txt");f.Recover();
                Check(originalCatalog.SequenceEqual(File.ReadAllBytes(f.Catalog)),"original existing catalog bytes restored");
                f=new Fixture(P(work,"conflict"));f.Seed();Crash(f,"apply","apply:Ticker/options.txt");
                Put(f.Ticker,"external edit");
                RejectIo(()=>f.Recover());Check(File.ReadAllText(f.Ticker)=="external edit"&&SettingsBackup.HasJournal(f.Folder),"external edit and journal preserved");
                f=new Fixture(P(work,"corrupt-before"));f.Seed();Crash(f,"apply","apply:Ticker/options.txt");
                Put(Directory.GetFiles(f.Folder,"*-before.zip").Single(),"corrupt");
                Reject(()=>f.Recover());Check(File.ReadAllText(f.Ticker).Contains("Classic")&&SettingsBackup.HasJournal(f.Folder),"corrupt rollback refuses any mutation");
                f=new Fixture(P(work,"wave-collision"));f.Seed();Put(f.Wave,"user wave");
                Reject(()=>f.Apply());Check(File.ReadAllText(f.Wave)=="user wave"&&!SettingsBackup.HasJournal(f.Folder),"WAV collision refuses import");
                // Legacy marker: keep the original evidence on rollback and archive it only on successful known-data import.
                f=new Fixture(P(work,"legacy"));f.Seed();Put(P(f.Folder,SettingsBackup.LegacyMarkerName),"old absolute path");
                f.Apply(legacy:true);f.AssertImported();f.AssertFinished("committed");
                Check(!File.Exists(P(f.Folder,SettingsBackup.LegacyMarkerName))&&Directory.GetFiles(f.Folder,"*-legacy-marker.txt").Length==1,"legacy evidence retained");
                Console.WriteLine("Settings backup and subprocess crash recovery checks passed");return 0;
            } finally { if(Directory.Exists(work))Directory.Delete(work,true); }
        }
    }
}
