using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Security.Principal;
using System.Security.AccessControl;

namespace OfficeTools {
    // All methods other than initial acquisition are serialized by the Launcher UI.
    internal sealed class OutlookManager:IDisposable {
        readonly Catalog settings; readonly EventWaitHandle owner; readonly OutlookLifecycle lifecycle=new OutlookLifecycle();
        readonly OutlookRetryPolicy policy;
        Process owned; DateTime started; string image;
        internal bool Paused {get;private set;}
        OutlookManager(Catalog settings,EventWaitHandle owner){this.settings=settings.Copy();this.owner=owner;policy=new OutlookRetryPolicy(settings.StartOutlook);}
        internal static bool ClientsRunning(){
            using(var self=Process.GetCurrentProcess()){
                foreach(var name in new[]{"OfficeAgenda","OfficeMailTicker"}){
                    var list=Process.GetProcessesByName(name);
                    try{foreach(var p in list){try{if(p.SessionId==self.SessionId&&!p.HasExited)return true;}catch(InvalidOperationException){}catch(System.ComponentModel.Win32Exception){return true;}}}
                    finally{foreach(var p in list)p.Dispose();}
                }
            }
            return false;
        }
        internal static bool TickerCompatible(OwnedTool[] tools){
            using(var self=Process.GetCurrentProcess()){
                var list=Process.GetProcessesByName("OfficeMailTicker");
                try{foreach(var p in list){try{if(p.SessionId==self.SessionId&&!p.HasExited&&!tools.Any(t=>t.OwnsReadyProcess(p.Id)))return false;}catch(InvalidOperationException){}catch(System.ComponentModel.Win32Exception){return false;}}}
                finally{foreach(var p in list)p.Dispose();}
            }return true;
        }
        internal static OutlookManager TryAcquire(Catalog config,out string status){
            status="Управление выключено";if(!config.ManageOutlook)return null;
            try{
                if(ClientsRunning()){status="Закройте Agenda и Ticker и перезапустите Launcher";return null;}
                foreach(var spec in new[]{new[]{"OfficeAgenda.exe","0.1.1-beta001"},new[]{"OfficeMailTicker.exe","0.4.56-beta003"}}){
                    var eligible=config.Entries.Where(e=>e.Kind=="external-exe").Select(e=>new {Entry=e,Path=Layout.Resolve(Store.Root,e.Target)})
                        .Where(x=>String.Equals(Path.GetFileName(x.Path),spec[0],StringComparison.OrdinalIgnoreCase)&&OwnedTool.Eligible(Store.Root,x.Entry,x.Path)).ToArray();
                    if(eligible.Length!=1||!FileVersionInfo.GetVersionInfo(eligible[0].Path).ProductVersion.StartsWith(spec[1],StringComparison.Ordinal)){
                        status="Требуются совместимые Agenda и Ticker из комплекта beta010";return null;
                    }
                }
                bool created;
                var security=new EventWaitHandleSecurity();
                using(var user=WindowsIdentity.GetCurrent()){
                    security.AddAccessRule(new EventWaitHandleAccessRule(user.User,EventWaitHandleRights.FullControl,AccessControlType.Allow));
                    var marker=new EventWaitHandle(false,EventResetMode.ManualReset,@"Local\OfficeTools.OutlookOwner.v1."+user.User.Value,out created,security);
                    if(!created){marker.Dispose();status="Другой владелец управления Outlook в этом сеансе";return null;}
                    status="Управление Outlook включено";return new OutlookManager(config,marker);
                }
            }catch(Exception ex){status="Управление Outlook не активировано: "+ex.Message;return null;}
        }
        void Adopt(Process p){
            if(p==null)return;
            try{
                if(p.HasExited){p.Dispose();return;}
                image=p.MainModule.FileName;started=p.StartTime;
                if(!String.Equals(Path.GetFileName(image),"OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase)){p.Dispose();return;}
                owned?.Dispose();owned=p;
            }catch{p.Dispose();}
        }
        internal string Open(){
            Paused=false;var p=lifecycle.Launch(true,false);Adopt(p);return "Команда открытия Outlook передана";
        }
        internal void TogglePause(){Paused=!Paused;if(!Paused)policy.Reset();}
        internal string Tick(){
            bool crash=false;
            if(owned!=null&&owned.HasExited){crash=OutlookRetryPolicy.ConfirmedCrash(owned.ExitCode);owned.Dispose();owned=null;}
            bool running=lifecycle.IsRunning();
            if(policy.ShouldLaunch(running,settings.HoldOutlook,settings.RecoverOutlook&&crash,Paused,DateTime.UtcNow)){
                try{Adopt(lifecycle.Launch(false,settings.MinimizeOutlook));}
                catch(Exception ex){return "Не удалось запустить Outlook: "+ex.Message;}
            }
            return Paused?"Удержание Outlook приостановлено":running?"Outlook работает":"Outlook не запущен";
        }
        internal string Close(){
            if(!settings.CloseOutlook||owned==null||owned.HasExited)return null;
            if(ClientsRunning())return "Outlook оставлен запущенным: приложения Tools ещё работают.";
            var result=lifecycle.CloseOwned(owned,started,image);
            return result==OutlookCloseResult.Closed||result==OutlookCloseResult.NotRunning?null:"Outlook оставлен запущенным. Проверьте открытые окна и запросы сохранения.";
        }
        public void Dispose(){owned?.Dispose();owner.Dispose();}
    }

    internal sealed class OutlookRetryPolicy {
        bool startup,armed,crashPending; int attempts; DateTime next;
        internal OutlookRetryPolicy(bool startup){this.startup=startup;}
        internal static bool ConfirmedCrash(int code){return code==unchecked((int)0xc0000005)||code==unchecked((int)0xc0000409)||code==unchecked((int)0xc000001d);}
        internal void Reset(){attempts=0;next=DateTime.MinValue;}
        internal bool ShouldLaunch(bool running,bool hold,bool crash,bool paused,DateTime now){
            if(running){startup=false;armed=true;crashPending=false;Reset();return false;}
            if(crash)crashPending=true;
            if(paused)return false;
            if(!(startup||(armed&&hold)||crashPending)||attempts>=3||now<next)return false;
            attempts++;next=now.AddSeconds(15*(1<<(attempts-1)));
            return true;
        }
    }
}
