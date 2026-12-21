using System;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace OfficeTools {
    [DataContract] internal sealed class OutlookLifecycleSettings {
        [DataMember(Name="version")] public int Version=1;
        [DataMember(Name="start")] public bool Start;
        [DataMember(Name="minimized")] public bool Minimized;
        [DataMember(Name="hold")] public bool Hold;
        [DataMember(Name="recover")] public bool Recover;
        [DataMember(Name="closeOwned")] public bool CloseOwned;
        internal OutlookLifecycleOptions Options(){return new OutlookLifecycleOptions{StartAtLauncherStart=Start,StartMinimized=Minimized,KeepRunning=Hold,RecoverAfterCrash=Recover,CloseOwnedOnExit=CloseOwned};}
        internal static OutlookLifecycleSettings Load(string path){
            if(!File.Exists(path))return new OutlookLifecycleSettings();
            using(var stream=File.OpenRead(path)){
                if(stream.Length>4096)throw new InvalidDataException("Настройки Outlook слишком велики.");
                var result=(OutlookLifecycleSettings)new DataContractJsonSerializer(typeof(OutlookLifecycleSettings)).ReadObject(stream);
                if(result==null||result.Version!=1)throw new InvalidDataException("Неподдерживаемая версия настроек Outlook.");
                return result;
            }
        }
        internal static void Save(string path,OutlookLifecycleSettings data){
            if(data==null||data.Version!=1)throw new InvalidDataException("Некорректные настройки Outlook.");
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try{
                using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                    new DataContractJsonSerializer(typeof(OutlookLifecycleSettings)).WriteObject(stream,data);stream.Flush(true);
                }
                if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
            }finally{if(File.Exists(temp))File.Delete(temp);}
        }
    }
}
