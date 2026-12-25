using OfficeTools;
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;

class CatalogChecks {
 static void Check(bool condition,string message){if(!condition)throw new Exception(message);}
 static void Reject(Action action){try{action();}catch(InvalidDataException){return;}throw new Exception("Expected rejection.");}
 static int Main(string[] args){
  if(args.Length==1&&args[0]=="--lifecycle-test"){
   string token=Environment.GetEnvironmentVariable(ToolLifecycle.EnvironmentName);
   using(var ready=EventWaitHandle.OpenExisting(ToolLifecycle.Prefix+token+".Ready"))
   using(var stop=EventWaitHandle.OpenExisting(ToolLifecycle.Prefix+token+".Stop")){
    Thread.Sleep(400);ready.Set();return stop.WaitOne(15000)?0:2;
   }
  }
  var path=Path.Combine(Path.GetTempPath(),"OfficeLauncher-"+Guid.NewGuid().ToString("N"),"catalog.json");
  try{
   string lifecycleExe=System.Reflection.Assembly.GetExecutingAssembly().Location;
   var channel=new ToolLifecycle();
   var childStart=new ProcessStartInfo(lifecycleExe,"--lifecycle-test"){UseShellExecute=false,CreateNoWindow=true};
   childStart.EnvironmentVariables[ToolLifecycle.EnvironmentName]=channel.Token;
   using(var child=OwnedTool.Capture(Process.Start(childStart),lifecycleExe,"Lifecycle test",channel)){
     var wait=typeof(OutlookManager).GetMethod("WaitForClients",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Static);
     Check(wait!=null,"Outlook profile must wait for service readiness");
     Check(child!=null&&(bool)wait.Invoke(null,new object[]{new[]{child},new[]{lifecycleExe},3000}),"Delayed client readiness must be awaited");
     Check(!(bool)wait.Invoke(null,new object[]{new[]{child},new[]{lifecycleExe+".missing"},100}),"Unknown client must not confirm readiness");
     Check(child.RequestClose(),"Hidden process must confirm lifecycle shutdown");
   }
   var arrange=typeof(OutlookManager).GetMethod("OrderProfile",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Static);
   Check(arrange!=null,"Managed profile must arrange Outlook after required clients");
   var entryOutlook=new Entry{Kind="external-exe",Target=@"C:\Office\OUTLOOK.EXE"};
   var orderAgenda=new Entry{Kind="external-exe",Target=@"C:\Tools\OfficeAgenda.exe"};
   var orderTicker=new Entry{Kind="external-exe",Target=@"C:\Tools\OfficeMailTicker.exe"};
   var arranged=(Entry[])arrange.Invoke(null,new object[]{new[]{entryOutlook,orderAgenda,orderTicker,entryOutlook}});
   Check(arranged.SequenceEqual(new[]{orderAgenda,orderTicker,entryOutlook}),"Outlook must be last while preserving client order");
   using(var gate=OutlookAccess.Enter("test",100)){
     bool busy=false;var thread=new System.Threading.Thread(()=>{try{using(OutlookAccess.Enter("test other",100)){} }catch(TimeoutException){busy=true;}});
     thread.Start();thread.Join();Check(busy,"Outlook access gate excludes other threads");
   }
   using(OutlookAccess.Enter("test released",100)){}
   var crashLoop=new OutlookRetryPolicy(true);var crashTime=DateTime.UtcNow;
   Check(crashLoop.ShouldLaunch(false,true,false,false,crashTime),"First attempt");
   crashLoop.ShouldLaunch(true,true,false,false,crashTime.AddSeconds(1));
   Check(crashLoop.ShouldLaunch(false,true,true,false,crashTime.AddSeconds(15)),"Second attempt");
   crashLoop.ShouldLaunch(true,true,false,false,crashTime.AddSeconds(16));
   Check(crashLoop.ShouldLaunch(false,true,true,false,crashTime.AddSeconds(45)),"Third attempt");
   crashLoop.ShouldLaunch(true,true,false,false,crashTime.AddSeconds(46));
   Check(!crashLoop.ShouldLaunch(false,true,true,false,crashTime.AddMinutes(3)),"Rapid crashes exhaust retries");
   var policy=new OutlookRetryPolicy(true);var now=DateTime.UtcNow;
   Check(policy.ShouldLaunch(false,false,false,false,now)&&!policy.ShouldLaunch(false,false,false,false,now.AddSeconds(1)),"Outlook startup and backoff");
   Check(!policy.ShouldLaunch(true,true,false,false,now.AddSeconds(2))&&!policy.ShouldLaunch(false,true,false,false,now.AddSeconds(3)),"Brief start must not reset retry limit");
   Check(policy.ShouldLaunch(false,true,false,false,now.AddSeconds(15)),"Hold after backoff");
   Check(!policy.ShouldLaunch(false,true,false,true,now.AddMinutes(2)),"Outlook pause");
   Check(policy.WaitingStatus(now.AddSeconds(16)).Contains("повтор"),"Retry diagnostic must show countdown");
   Check(OutlookRetryPolicy.ConfirmedCrash(unchecked((int)0xc0000005))&&!OutlookRetryPolicy.ConfirmedCrash(1)&&!OutlookRetryPolicy.ConfirmedCrash(0),"Crash must be confirmed");
   var layout=Path.Combine(Path.GetDirectoryName(path),"Office Tools");
   Layout.Ensure(layout);
   Check(OfficeExtensions.Classify(0,true,false)==ExtensionState.NotRegistered,"Absent extension");
   Check(OfficeExtensions.Classify(3,true,true)==ExtensionState.Current,"Verified registration");
   Check(OfficeExtensions.Classify(3,true,false)==ExtensionState.OtherOwned,"Owned older/unknown registration");
   Check(OfficeExtensions.Classify(2,true,true)==ExtensionState.Unknown&&OfficeExtensions.Classify(3,false,true)==ExtensionState.Unknown,"Partial or foreign registration must be blocked");
   Check(OfficeExtensions.ParseStatus(0,"current\nload-disabled")==ExtensionState.Current&&OfficeExtensions.ParseStatus(1,"current")==ExtensionState.Unknown,"Setup status parsing");
   var recovery=new ExtensionInfo{State=ExtensionState.NeedsRecovery,PackageReady=true};
   Check(recovery.Can(ExtensionAction.Recover)&&!recovery.Can(ExtensionAction.Install)&&!recovery.Can(ExtensionAction.Remove),"Only explicit recovery is allowed");
   var info=new ExtensionInfo{State=ExtensionState.NotRegistered,PackageReady=true};
   Check(info.Can(ExtensionAction.Install)&&!info.Can(ExtensionAction.Update)&&!info.Can(ExtensionAction.Remove),"Install policy");
   info.State=ExtensionState.Current;Check(!info.Can(ExtensionAction.Install)&&info.Can(ExtensionAction.Update)&&info.Can(ExtensionAction.Remove),"Current policy");
   info.AppRunning=true;Check(!info.Can(ExtensionAction.Update)&&!info.Can(ExtensionAction.Remove),"Running Office blocks changes");
   info.AppRunning=false;info.PackageReady=false;Check(!info.Can(ExtensionAction.Update),"Missing package blocks changes");
   info.PackageReady=true;info.State=ExtensionState.Unknown;Check(!info.Can(ExtensionAction.Remove),"Foreign registration blocked");
   foreach(var spec in OfficeExtensions.Specs){
     var installer=spec.InstallerPath(layout);Directory.CreateDirectory(Path.GetDirectoryName(installer));File.WriteAllText(installer,"untrusted installer");
     Check(!OfficeExtensions.Inspect(layout,spec).PackageReady,"Modified package must be rejected");
     File.Delete(installer);
   }
   Check(OfficeExtensions.ResultText(2).Contains("отменена")&&OfficeExtensions.ResultText(3).Contains("замечаниями"),"Outcome codes");
   info.TreeConflict=true;info.State=ExtensionState.NotRegistered;
   Check(!info.Can(ExtensionAction.Install),"Unified Outlook migration blocked by separate tree");
   info.State=ExtensionState.Current;Check(!info.Can(ExtensionAction.Update)&&info.Can(ExtensionAction.Remove),
       "Conflict permits removing the unified add-in, not replacing the separate tree");
   var tree=new ConversationInfo{PackageReady=true,State=ConversationState.Absent};
   Check(!tree.Can(ExtensionAction.Install)&&!tree.Can(ExtensionAction.Remove),"Tree cannot enable a separate add-in when unified host is not verified");
   tree.State=ConversationState.Current;
   Check(!tree.Can(ExtensionAction.Remove)&&!tree.Can(ExtensionAction.Update)&&!tree.Can(ExtensionAction.Install),"No normal tree actions in Launcher");
   tree.AppRunning=true;Check(!tree.Can(ExtensionAction.Remove)&&!tree.Can(ExtensionAction.Update),"Running app gate");
   tree.AppRunning=false;tree.State=ConversationState.Conflict;
   Check(!tree.Can(ExtensionAction.Install)&&!tree.Can(ExtensionAction.Remove),"Conflict denies changes");
   tree.Legacy=true;tree.State=ConversationState.OtherOwned;
   Check(!tree.Can(ExtensionAction.Update)&&tree.Can(ExtensionAction.Remove)&&!tree.Can(ExtensionAction.Install),"Old standalone tree can only be removed");
   tree.PackageReady=false;
   Check(!tree.Can(ExtensionAction.Update)&&!tree.Can(ExtensionAction.Remove),"Unverified package denies every mutation");
   Check(OutlookManager.CompatibleAgendaVersion("0.1.1")&&OutlookManager.CompatibleAgendaVersion("0.1.1+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta015")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta015+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta015-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta014")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta014+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta014-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta003")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta003+"+new string('b',40))&&
       OutlookManager.CompatibleAgendaVersion("0.1.1-beta005")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta005+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta005-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta006")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta006+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta006-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta007")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta008")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta008+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta008-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta009")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta009+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta009-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta010")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta010+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta010-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta011")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta011+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta011-custom")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta012")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta012+"+new string('a',40))&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta012-custom")&&!OutlookManager.CompatibleAgendaVersion("0.1.1-beta013")&&
       OutlookManager.CompatibleAgendaVersion("0.1.1-beta004")&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta004+"+new string('a',40))&&OutlookManager.CompatibleAgendaVersion("0.1.1-beta002")&&
       OutlookManager.CompatibleAgendaVersion("0.1.1-beta002+013d072bd2397445d5ebfac2de7e75571dc6edd5")&&
       OutlookManager.CompatibleAgendaVersion("0.1.1-beta002+"+new string('a',64))&&
       !OutlookManager.CompatibleAgendaVersion("0.1.1-beta001+"+new string('a',40))&&
       !OutlookManager.CompatibleAgendaVersion("0.1.1-beta002-custom")&&
       !OutlookManager.CompatibleAgendaVersion("0.1.1-beta002+custom")&&
       !OutlookManager.CompatibleAgendaVersion("0.1.1-beta002+"+new string('z',40))&&
       !OutlookManager.CompatibleAgendaVersion(null),"Agenda compact SDK ProductVersion accepts only supported beta and optional full Git revision");
   Check(OutlookManager.CompatibleTickerVersion("0.4.57-beta007")&&!OutlookManager.CompatibleTickerVersion("0.4.56")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta018")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta016")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta014")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta013")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta012")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta011")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta010")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta009")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta008")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta007")&&
       !OutlookManager.CompatibleTickerVersion("0.4.56-beta018-custom")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta017")&&!OutlookManager.CompatibleTickerVersion("0.4.56-beta015")&&!OutlookManager.CompatibleTickerVersion(null),"Only coordinated Ticker candidate is compatible");
   Check(ConversationExtension.Parse(20)==ConversationState.Absent&&ConversationExtension.Parse(21)==ConversationState.Current&&
       ConversationExtension.Parse(22)==ConversationState.OtherOwned&&ConversationExtension.Parse(23)==ConversationState.Conflict&&
       ConversationExtension.Parse(24)==ConversationState.Error&&ConversationExtension.Parse(0)==ConversationState.Error,
       "Versioned status exit-code contract");
   using(var exe=new MemoryStream(new byte[]{1,2,3}))
   using(var dll=new MemoryStream(new byte[]{4,5,6}))
   using(var config=new MemoryStream(new byte[]{7,8,9}))
   using(var manifest=new MemoryStream()){
       manifest.Write(System.Text.Encoding.ASCII.GetBytes("OMTSEC01"),0,8);
       using(var sha=System.Security.Cryptography.SHA256.Create()){
           foreach(var stream in new[]{exe,dll,config}){var hash=sha.ComputeHash(stream);manifest.Write(hash,0,hash.Length);}
       }
       manifest.Write(new byte[384],0,384);manifest.Position=0;
       string pin=OfficeExtensions.Hash(manifest);
       Check(ConversationExtension.MatchManifest(manifest,exe,dll,config,pin),"Pinned manifest and three exact file hashes");
       Check(!ConversationExtension.MatchManifest(manifest,exe,dll,config,new string('0',64))&&
           !ConversationExtension.MatchManifest(manifest,exe,dll,config,""),"Missing or wrong trusted digest rejected");
       exe.Position=0;exe.WriteByte(9);
       Check(!ConversationExtension.MatchManifest(manifest,exe,dll,config,pin),"Payload tampering rejected");
       exe.Position=0;exe.WriteByte(1);manifest.Position=487;manifest.WriteByte(1);
       Check(!ConversationExtension.MatchManifest(manifest,exe,dll,config,pin),"Manifest tampering rejected");
   }
   Check(!ConversationExtension.Inspect(layout).PackageReady,"Missing verified package, no subprocess");
   var explorer=new ExplorerInfo{Known=true,Supported=true,SignedCandidate=false};
   Check(!explorer.Can(ExtensionAction.Install),"Unsigned MSIX blocked");
   explorer.SignedCandidate=true;Check(explorer.Can(ExtensionAction.Install),"Verified candidate install policy");
   explorer.Installed=true;explorer.CanRemove=true;explorer.InstalledVersion=ExplorerExtension.PackageVersion;
   Check(explorer.Can(ExtensionAction.Remove)&&!explorer.Can(ExtensionAction.Update),"Same MSIX version not offered as update");
   explorer.SignedCandidate=false;Check(explorer.Can(ExtensionAction.Remove),"Removal independent of installer");
   explorer.CanRemove=false;Check(!explorer.Can(ExtensionAction.Remove),"Foreign publisher blocked");
   var marker=Path.Combine(layout,"Config","Launcher","keep.txt");File.WriteAllText(marker,"keep");
   Layout.Ensure(layout);
   Check(Layout.Directories.All(d=>Directory.Exists(Path.Combine(layout,d)))&&File.ReadAllText(marker)=="keep","Idempotent layout");
   var internalPath=Path.Combine(layout,"Apps","Office Agenda","OfficeAgenda.exe");
   var encoded=Layout.Encode(layout,internalPath);
   Check(encoded=="./Apps/Office Agenda/OfficeAgenda.exe"&&Layout.Resolve(layout,encoded)==internalPath,"Relative path");
   File.WriteAllText(internalPath,"test");
   var ticker=Path.Combine(layout,"Apps","Office Mail Ticker","OfficeMailTicker.exe");File.WriteAllText(ticker,"test");
   File.WriteAllText(Path.Combine(layout,"Apps","Office Link","Setup.exe"),"ignored");
   var found=AppDiscovery.FindNew(layout,new Entry[0]);Check(found.Count==2,"Automatic discovery failed");
   Check(found.All(x=>x.Category=="Office Tools"&&!x.Profile)&&found.Single(x=>x.Name=="Office Agenda").Runtime=="desktop10-x64"&&found.Single(x=>x.Name=="Office Mail Ticker").Runtime=="","Discovery runtime/profile contract");
   Check(AppDiscovery.FindNew(layout,found).Count==0,"Repeated discovery duplicates");
   var manual=new Entry{Name="My ticker",Target=ticker,Category="My category",Profile=true};
   Check(AppDiscovery.FindNew(layout,new[]{manual}).Count==1&&manual.Name=="My ticker"&&manual.Profile,"Manual entry preserved");
   File.Delete(ticker);var version=Path.Combine(layout,"Apps","Office Mail Ticker","0.4.56");Directory.CreateDirectory(version);File.WriteAllText(Path.Combine(version,"OfficeMailTicker.exe"),"test");
   Check(AppDiscovery.FindNew(layout,new Entry[0]).Count==2,"One-level archive folder discovery");
   var other=Path.Combine(layout,"Apps","Office Mail Ticker","0.4.57");Directory.CreateDirectory(other);File.WriteAllText(Path.Combine(other,"OfficeMailTicker.exe"),"test");
   Check(AppDiscovery.FindNew(layout,new Entry[0]).Count==1,"Ambiguous candidates must not be selected");
   var moved=Path.Combine(Path.GetDirectoryName(path),"Moved");
   Check(Layout.Resolve(moved,encoded)==Path.Combine(moved,"Apps","Office Agenda","OfficeAgenda.exe"),"Moved root");
   Reject(()=>Layout.Resolve(layout,"./Apps/../../escape.exe"));
   Check(RuntimeLocator.Find(layout,null)==null,"Missing runtime");
   var data=new Catalog();
   for(int i=0;i<125;i++)data.Entries.Add(new Entry{Name="Программа "+i,Category="Инженерия",Target=@"C:\Program Files\Тест\app.exe",Args=new[]{"параметр "+i,"quote\"value","C:\\path with spaces\\"},Profile=i%2==0});
   data.Entries.Add(new Entry{Name="UNC",Kind="folder",Target=@"\\server\share\Папка"});
   data.Entries.Add(new Entry{Name="Web",Kind="web",Target="https://example.org"});
   Store.Save(path,data);var loaded=Store.Load(path);
   Check(loaded.Entries.Count==127,"Roundtrip count");
   Check(loaded.Entries[0].Name=="Программа 0"&&loaded.Entries[0].Args.SequenceEqual(data.Entries[0].Args),"Unicode and arguments");
   Check(loaded.Entries[125].Target==@"\\server\share\Папка","UNC");
   Check(!Store.Equivalent(loaded.Entries[0],loaded.Entries[1]),"Different arguments distinct");
   Check(Store.Equivalent(loaded.Entries[0],data.Entries[0]),"Same command duplicate");
   Check(Store.Quote("a b")=="\"a b\"","Space quoting");
   Check(Store.Quote("x\"y")=="\"x\\\"y\"","Quote escaping");
   Check(Store.Quote("C:\\x y\\")=="\"C:\\x y\\\\\"","Trailing backslash quoting");
   Reject(()=>Store.Validate(new Entry{Name="Bad",Kind="web",Target="file:///C:/test"}));
   Reject(()=>Store.Validate(new Entry{Name="Bad",Target="relative.exe"}));
   Reject(()=>Store.Validate(new Entry{Name="Bad",Kind="portable",Target=@"C:\Windows\notepad.exe"}));
   Reject(()=>Store.Validate(new Entry{Name="Bad",Target=@"\\?\C:\app.exe"}));
   Check(Store.Status(new Entry{Name="Missing",Target=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString()+".exe")})=="Недоступно","Missing target");
   loaded.Entries.RemoveAt(0);Store.Save(path,loaded);
   Check(File.Exists(path+".bak")&&Store.Load(path+".bak").Entries.Count==127&&Store.Load(path).Entries.Count==126,"Atomic backup");
   var v1=Path.Combine(Path.GetDirectoryName(path),"legacy.json");
   var a=new Entry{Name="Legacy",Target=@"C:\Windows\notepad.exe",Profile=true};
   var legacy=new Catalog{Version=1,ProfileName="Рабочий",StartProfile=true,Profiles=null,Entries=new List<Entry>{a,new Entry{Name="Shortcut",Kind="shortcut",Target=@"C:\test.lnk",Profile=true}}};
   using(var stream=File.Create(v1))new System.Runtime.Serialization.Json.DataContractJsonSerializer(typeof(Catalog)).WriteObject(stream,legacy);
   var original=File.ReadAllBytes(v1);var migrated=Store.Load(v1);
   Check(migrated.Version==2&&migrated.Profiles.Count==1&&migrated.AutoStartProfileId==migrated.Profiles[0].Id&&migrated.LaunchEntries(migrated.AutoStartProfileId).Single().Id==a.Id,"v1 migration");
   Check(File.ReadAllBytes(v1).SequenceEqual(original),"Load never overwrites legacy");
   var next=new LaunchProfile{Name="Документы"};migrated.Profiles.Add(next);migrated.SetMembership(a.Id,migrated.Profiles.Select(p=>p.Id));migrated.AutoStartProfileId=next.Id;
   Store.Save(v1,migrated);var saved=Store.Load(v1);
   Check(saved.Profiles.Count==2&&saved.LaunchEntries(next.Id).Single().Id==a.Id&&saved.AutoStartProfileId==next.Id,"Multiple profiles roundtrip");
   Check(saved.StartupProfile(true,true)==next.Id&&saved.StartupProfile(false,true)==null&&saved.StartupProfile(true,false)==null,"Startup launches only selected profile when enabled");
   Check(!saved.CloseToolsOnExit&&!saved.AnimateWindows&&saved.LaunchProfileId==null&&saved.AnimationDurationMs==300,"Legacy settings must be opt-in");
   saved.LaunchProfileId=next.Id;saved.CloseToolsOnExit=true;saved.AnimateWindows=true;saved.AnimationDurationMs=650;saved.ManageOutlook=true;saved.StartOutlook=true;saved.HoldOutlook=true;Store.Save(v1,saved);saved=Store.Load(v1);
   Check(saved.CloseToolsOnExit&&saved.StartupProfile(false,false)==next.Id&&saved.StartupProfile(true,false)==null,"Independent manual startup and close opt-in roundtrip");
   Check(saved.Copy().LaunchProfileId==next.Id&&saved.Copy().CloseToolsOnExit&&saved.Copy().AnimateWindows&&saved.AnimateWindows&&saved.AnimationDurationMs==650&&saved.Copy().AnimationDurationMs==650&&saved.ManageOutlook&&saved.StartOutlook&&saved.HoldOutlook&&saved.Copy().ManageOutlook&&!saved.CloseOutlook,"Copied catalog lost lifecycle or animation settings");
   saved.AnimationDurationMs=1001;Reject(()=>Store.ValidateCatalog(saved));saved.AnimationDurationMs=650;
    Check(!OwnedTool.Eligible(Store.Root,new Entry{Category="MSOffice",Target="C:/OUTLOOK.EXE"},"C:/OUTLOOK.EXE"),"Outlook must not be managed");
   saved.Profiles[1].EntryIds.Clear();Check(saved.StartupProfile(true,true)==null,"Empty startup profile is ignored");saved.Profiles[1].EntryIds.Add(a.Id);
   Check(File.ReadAllBytes(v1+".v1.bak").SequenceEqual(original),"Original migration backup");
   saved.Profiles[1].Name="рабочий";Reject(()=>Store.ValidateCatalog(saved));saved.Profiles[1].Name="Документы";
   saved.Profiles[1].EntryIds.Add(Guid.NewGuid().ToString("N"));Reject(()=>Store.ValidateCatalog(saved));saved.Profiles[1].EntryIds.RemoveAt(1);
   saved.Profiles.RemoveAt(1);Reject(()=>Store.ValidateCatalog(saved));saved.AutoStartProfileId=null;saved.LaunchProfileId=null;Store.Save(v1,saved);
   Check(File.ReadAllBytes(v1+".v1.bak").SequenceEqual(original),"Migration backup survives later saves");
   var install=Path.Combine(Path.GetDirectoryName(path),"Office16");Directory.CreateDirectory(install);
   File.WriteAllText(Path.Combine(install,"WINWORD.EXE"),"fixture");File.WriteAllText(Path.Combine(install,"EXCEL.EXE"),"fixture");
   Func<string,IEnumerable<string>> fake=exe=>new[]{Path.Combine(install,"wrong.exe"),Path.Combine(install,exe)};
   var office=OfficeDiscovery.FindNew(layout,new Entry[0],fake);
   Check(office.Count==2&&office.All(e=>e.Category=="MSOffice"&&!e.Profile&&e.Runtime==""),"MSOffice discovery");
   Check(OfficeDiscovery.FindNew(layout,office,fake).Count==0,"MSOffice deduplication");
   Check(OfficeDiscovery.FindNew(layout,new[]{office[0]},fake).Count==1,"MSOffice retains manually added targets");
   // Simulate an existing beta010 catalog without the optional preset marker.
   Check(new Catalog().ColorMode=="System","New catalog follows system");
   Check(new Catalog().MaximizeOutlookOnOpen,"Manual Outlook defaults to maximized");
   Check(OutlookLifecycle.StartupWindowStyle(false,true,true)==System.Diagnostics.ProcessWindowStyle.Minimized&&
       OutlookLifecycle.StartupWindowStyle(true,true,true)==System.Diagnostics.ProcessWindowStyle.Maximized&&
       OutlookLifecycle.StartupWindowStyle(true,true,false)==System.Diagnostics.ProcessWindowStyle.Normal,
       "Automatic minimized startup overrides no manual policy; manually requested state is independent");
   Check(OutlookLifecycle.RequestedExplorerState(2,true,false)==0&&OutlookLifecycle.RequestedExplorerState(0,false,false)==0&&
       OutlookLifecycle.RequestedExplorerState(2,false,false)==2&&OutlookLifecycle.RequestedExplorerState(1,false,true)==0&&
       OutlookLifecycle.RequestedExplorerState(1,false,false)==2,"Manual Explorer restore/maximize policy");
   var oldCatalog=new Catalog{SeededPresets=null,Appearance=null,ColorMode=null};
   var oldPath=Path.Combine(Path.GetDirectoryName(path),"beta010.json");
   using(var stream=File.Create(oldPath))new System.Runtime.Serialization.Json.DataContractJsonSerializer(typeof(Catalog)).WriteObject(stream,oldCatalog);
   System.IO.File.WriteAllText(oldPath,System.IO.File.ReadAllText(oldPath).Replace("\"maximizeOutlookOnOpen\":true,","").Replace(",\"maximizeOutlookOnOpen\":true",""));
   var seeded=Store.Load(oldPath);Check(seeded.MaximizeOutlookOnOpen,"Missing window preference migrates to maximized");
   Check(seeded.SeededPresets.Count==0,"Older v2 catalog is compatible");
   Check(seeded.Appearance=="OfficeTools"&&seeded.ColorMode=="Light","Older catalog preserves light Office Tools");
   var appearancePath=Path.Combine(Path.GetDirectoryName(path),"appearance.json");
   var draft=seeded.Copy();draft.Appearance="Classic";draft.ColorMode="Dark";draft.MaximizeOutlookOnOpen=false;Store.Save(appearancePath,draft);
   var reread=Store.Load(appearancePath);Check(reread.Appearance=="Classic"&&reread.ColorMode=="Dark"&&seeded.ColorMode=="Light"&&!reread.MaximizeOutlookOnOpen&&seeded.MaximizeOutlookOnOpen,"Local appearance and window preference round-trip and independent draft");
   var work=seeded.Profiles[0];seeded.AutoStartProfileId=work.Id;
   Check(!ProfilePresets.Ensure(layout,seeded),"No empty presets with no applications");
   // Existing fixture files from AppDiscovery and OfficeDiscovery; recreate canonical ticker at direct path.
   File.WriteAllText(ticker,"test");
   var agendaEntry=new Entry{Name="Agenda",Target=internalPath,Category="Office Tools"};
   var tickerEntry=new Entry{Name="Mail Ticker",Target=ticker,Category="Office Tools"};
   seeded.Entries.AddRange(new[]{agendaEntry,tickerEntry});seeded.Entries.AddRange(office);
   work.EntryIds.Add(tickerEntry.Id);
   var outlook=Path.Combine(install,"OUTLOOK.EXE");File.WriteAllText(outlook,"fixture");
   var powerpoint=Path.Combine(install,"POWERPNT.EXE");File.WriteAllText(powerpoint,"fixture");
   var outlookEntry=new Entry{Name="Microsoft Outlook",Category="MSOffice",Target=outlook};
   var pptEntry=new Entry{Name="Microsoft PowerPoint",Category="MSOffice",Target=powerpoint};
   seeded.Entries.AddRange(new[]{outlookEntry,pptEntry});
   // Arguments are never copied into presets; ambiguous commands cannot be selected.
   seeded.Entries.Add(new Entry{Name="Word with arguments",Category="MSOffice",Target=office[0].Target,Args=new[]{"custom"}});
   Check(ProfilePresets.Ensure(layout,seeded)&&seeded.Profiles.Count==5,"Four presets created");
   Func<string,LaunchProfile> byName=n=>seeded.Profiles.Single(p=>p.Name==n);
   Check(byName("Автозагрузка").EntryIds.SequenceEqual(new[]{agendaEntry.Id,tickerEntry.Id}),"Startup preset contains only Office Tools background utilities");
   Check(byName("Почта и календарь").EntryIds.Count==3&&byName("Документы").EntryIds.Count==3&&byName("Совещания").EntryIds.Count==3,"Preset contents");
   Check(seeded.AutoStartProfileId==work.Id&&work.EntryIds.SequenceEqual(new[]{tickerEntry.Id}),"Existing profile and autostart untouched");
   Check(!ProfilePresets.Ensure(layout,seeded),"Preset creation is idempotent");
   seeded.Profiles.Remove(byName("Автозагрузка"));byName("Документы").Name="Мои документы";byName("Мои документы").EntryIds.Clear();
   Store.Save(oldPath,seeded);seeded=Store.Load(oldPath);
   Check(!ProfilePresets.Ensure(layout,seeded)&&seeded.Profiles.Count==4&&seeded.Profiles.Single(p=>p.Name=="Мои документы").EntryIds.Count==0,"Deletion, rename, edits survive restart");
   var collision=new Catalog{Entries=new List<Entry>(seeded.Entries)};
   collision.Profiles.Add(new LaunchProfile{Name="Автозагрузка",EntryIds=new List<string>{pptEntry.Id}});
   ProfilePresets.Ensure(layout,collision);Check(collision.Profiles.Single(p=>p.Name=="Автозагрузка").EntryIds.SequenceEqual(new[]{pptEntry.Id}),"Existing same-name profile is untouched");
   var delayed=new Catalog{Entries=new List<Entry>{agendaEntry}};
   Check(ProfilePresets.Ensure(layout,delayed)&&delayed.Profiles.Count==4&&!delayed.SeededPresets.Contains("documents"),"Unavailable preset deferred");
   delayed.Entries.AddRange(office);Check(ProfilePresets.Ensure(layout,delayed)&&delayed.Profiles.Count==5&&delayed.Profiles.Single(p=>p.Name=="Автозагрузка").EntryIds.Count==1,"Later detection creates missing preset without changing previous ones");
   var limit=new Catalog{Entries=new List<Entry>(seeded.Entries)};for(int z=1;z<32;z++)limit.Profiles.Add(new LaunchProfile{Name="Custom "+z});
   Check(!ProfilePresets.Ensure(layout,limit)&&limit.Profiles.Count==32,"Presets respect catalog profile limit");
   Console.WriteLine("Preset checks passed: four predefined profiles, safe startup, deferred discovery, old catalog, idempotency, collision, deletion, rename and limit.");
   if(args.Length==2){
    var rt=RuntimeLocator.Find(args[0],null);
    Check(rt!=null&&rt.Local&&rt.Version.ToString()=="10.0.16","Local runtime detection");
    var p=new ProcessStartInfo(args[1]){UseShellExecute=false,RedirectStandardOutput=true,RedirectStandardError=true};
    p.EnvironmentVariables["DOTNET_ROOT_X64"]="C:\\invalid";RuntimeLocator.Apply(p,rt);
    Check(!p.EnvironmentVariables.ContainsKey("DOTNET_ROOT_X64")&&p.EnvironmentVariables["DOTNET_ROOT"]==rt.Root,"Child environment");
    using(var process=Process.Start(p)){
      var stdout=process.StandardOutput.ReadToEndAsync();var stderr=process.StandardError.ReadToEndAsync();
      if(!process.WaitForExit(20000)){process.Kill();throw new Exception("Probe timeout");}
      string output=stdout.GetAwaiter().GetResult();
      Check(process.ExitCode==0&&output.Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries).Length==2&&output.Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries).All(line=>line.StartsWith(rt.Root,StringComparison.OrdinalIgnoreCase)),"Probe actual local framework paths: "+output+stderr.GetAwaiter().GetResult());
      Console.WriteLine(output);
    }
   }
   Console.WriteLine("Catalog checks passed: 127 records, Unicode, spaces, UNC, argument handling, duplicate, validation, backup, missing target.");
   return 0;
  }finally{if(Directory.Exists(Path.GetDirectoryName(path)))Directory.Delete(Path.GetDirectoryName(path),true);}
 }
}


