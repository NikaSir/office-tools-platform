using OfficeTools;
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;

class CatalogChecks {
 static void Check(bool condition,string message){if(!condition)throw new Exception(message);}
 static void Reject(Action action){try{action();}catch(InvalidDataException){return;}throw new Exception("Expected rejection.");}
 static int Main(){
  var path=Path.Combine(Path.GetTempPath(),"OfficeLauncher-"+Guid.NewGuid().ToString("N"),"catalog.json");
  try{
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
   Console.WriteLine("Catalog checks passed: 127 records, Unicode, spaces, UNC, argument handling, duplicate, validation, backup, missing target.");
   return 0;
  }finally{if(Directory.Exists(Path.GetDirectoryName(path)))Directory.Delete(Path.GetDirectoryName(path),true);}
 }
}
