using OfficeTools;
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Diagnostics;

class CatalogChecks {
 static void Check(bool condition,string message){if(!condition)throw new Exception(message);}
 static void Reject(Action action){try{action();}catch(InvalidDataException){return;}throw new Exception("Expected rejection.");}
 static int Main(string[] args){
  var path=Path.Combine(Path.GetTempPath(),"OfficeLauncher-"+Guid.NewGuid().ToString("N"),"catalog.json");
  try{
   var layout=Path.Combine(Path.GetDirectoryName(path),"Office Tools");
   Layout.Ensure(layout);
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
