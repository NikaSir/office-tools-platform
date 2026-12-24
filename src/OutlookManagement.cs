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
        internal static bool IsOutlookEntry(Entry entry){
            return entry!=null&&entry.Kind=="external-exe"&&String.Equals(Path.GetFileName(entry.Target),"OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase);
        }
        internal static Entry[] OrderProfile(Entry[] entries){
            return entries.Where(e=>!IsOutlookEntry(e)).Concat(entries.Where(IsOutlookEntry).Take(1)).ToArray();
        }
        internal static string[] RequiredClients(Entry[] entries){
            return entries.Where(e=>e.Kind=="external-exe"&&String.Equals(e.Category,"Office Tools",StringComparison.OrdinalIgnoreCase)&&
                (String.Equals(Path.GetFileName(e.Target),"OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase)||
                 String.Equals(Path.GetFileName(e.Target),"OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase)))
                .Select(e=>Layout.Resolve(Store.Root,e.Target)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }
        internal static bool ClientsReady(OwnedTool[] tools,string[] required){
            return required.All(path=>tools.Any(t=>t.ReadyForPath(path)))&&TickerCompatible(tools);
        }
        internal static bool WaitForClients(OwnedTool[] tools,string[] required,int milliseconds){
            var clock=Stopwatch.StartNew();
            do{
                if(ClientsReady(tools,required))return true;
                if(clock.ElapsedMilliseconds>=milliseconds)return false;
                Thread.Sleep(Math.Min(100,Math.Max(1,milliseconds-(int)clock.ElapsedMilliseconds)));
            }while(true);
        }
        internal static bool CompatibleTickerVersion(string value){
            return String.Equals(value,"0.4.56-beta016",StringComparison.Ordinal);
        }
        // The SDK embeds SourceRevisionId in ProductVersion for the compact Agenda build.
        // Match only the intended prerelease and an optional full hexadecimal Git revision.
        internal static bool CompatibleAgendaVersion(string value){
            if(value==null)return false;
            string candidate=value.StartsWith("0.1.1-beta014",StringComparison.Ordinal)?"0.1.1-beta014":value.StartsWith("0.1.1-beta012",StringComparison.Ordinal)?"0.1.1-beta012":value.StartsWith("0.1.1-beta011",StringComparison.Ordinal)?"0.1.1-beta011":value.StartsWith("0.1.1-beta010",StringComparison.Ordinal)?"0.1.1-beta010":value.StartsWith("0.1.1-beta009",StringComparison.Ordinal)?"0.1.1-beta009":value.StartsWith("0.1.1-beta008",StringComparison.Ordinal)?"0.1.1-beta008":value.StartsWith("0.1.1-beta007",StringComparison.Ordinal)?"0.1.1-beta007":value.StartsWith("0.1.1-beta006",StringComparison.Ordinal)?"0.1.1-beta006":value.StartsWith("0.1.1-beta005",StringComparison.Ordinal)?"0.1.1-beta005":value.StartsWith("0.1.1-beta004",StringComparison.Ordinal)?"0.1.1-beta004":value.StartsWith("0.1.1-beta003",StringComparison.Ordinal)?"0.1.1-beta003":"0.1.1-beta002";
            if(String.Equals(value,candidate,StringComparison.Ordinal))return true;
            if(!value.StartsWith(candidate+"+",StringComparison.Ordinal))return false;
            var revision=value.Substring(candidate.Length+1);
            return (revision.Length==40||revision.Length==64)&&revision.All(c=>(c>='0'&&c<='9')||(c>='a'&&c<='f')||(c>='A'&&c<='F'));
        }
        internal static OutlookManager TryAcquire(Catalog config,out string status){
            status="Управление выключено";if(!config.ManageOutlook)return null;
            try{
                if(ClientsRunning()){status="Закройте Agenda и Ticker и перезапустите Launcher";return null;}
                foreach(var spec in new[]{new[]{"OfficeAgenda.exe","0.1.1-beta014"},new[]{"OfficeMailTicker.exe","0.4.56-beta016"}}){
                    var matches=config.Entries.Where(e=>e.Kind=="external-exe").Select(e=>new {Entry=e,Path=Layout.Resolve(Store.Root,e.Target)})
                        .Where(x=>String.Equals(Path.GetFileName(x.Path),spec[0],StringComparison.OrdinalIgnoreCase)).ToArray();
                    var eligible=matches.Where(x=>OwnedTool.Eligible(Store.Root,x.Entry,x.Path)).ToArray();
                    string label=spec[0]=="OfficeMailTicker.exe"?"Mail Ticker":"Agenda";
                    if(eligible.Length!=1){
                        status=label+": "+(matches.Length==0?"нет в каталоге":eligible.Length>1?"несколько допустимых записей":"путь или параметры не соответствуют Office Tools");
                        OutlookAccess.Log(label+": catalog candidates "+matches.Length+", eligible "+eligible.Length);return null;
                    }
                    var actual=FileVersionInfo.GetVersionInfo(eligible[0].Path).ProductVersion;
                    if(!(spec[0]=="OfficeMailTicker.exe"?CompatibleTickerVersion(actual):CompatibleAgendaVersion(actual))){
                        status=label+": требуется "+spec[1]+", обнаружена "+(String.IsNullOrEmpty(actual)?"неизвестная версия":actual);
                        OutlookAccess.Log(label+": incompatible product version");return null;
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
            var p=lifecycle.Launch(true,false);Adopt(p);Paused=false;policy.Reset();return "Outlook: команда открытия передана";
        }
        internal string PauseCaption=>Paused?"Возобновить удержание Outlook":"Пауза удержания Outlook";
        internal void TogglePause(){Paused=!Paused;if(!Paused)policy.Reset();}
        internal string Tick(){
            bool crash=false;
            if(owned!=null&&owned.HasExited){int code=owned.ExitCode;crash=OutlookRetryPolicy.ConfirmedCrash(code);OutlookAccess.Log("owned Outlook exited: 0x"+unchecked((uint)code).ToString("X8"));owned.Dispose();owned=null;}
            bool running=lifecycle.IsRunning();
            if(policy.ShouldLaunch(running,settings.HoldOutlook,settings.RecoverOutlook&&crash,Paused,DateTime.UtcNow)){
                try{Adopt(lifecycle.Launch(false,settings.MinimizeOutlook));return "Outlook: команда запуска передана, ожидание процесса";}
                catch(Exception ex){return "Не удалось запустить Outlook: "+ex.Message;}
            }
            if(Paused)return running?"Outlook работает; удержание на паузе":"Outlook не запущен; удержание на паузе";
            if(running)return owned!=null&&!owned.HasExited?"Outlook работает (собственный экземпляр)":"Outlook работает (внешний экземпляр)";
            return policy.WaitingStatus(DateTime.UtcNow)??"Outlook не запущен";
        }
        internal string Close(){
            if(!settings.CloseOutlook)return null;
            if(owned==null||owned.HasExited)return lifecycle.IsRunning()?"Outlook оставлен запущенным: внешний экземпляр, не запущенный Launcher.":null;
            if(ClientsRunning())return "Outlook оставлен запущенным: приложения Tools ещё работают.";
            var result=lifecycle.CloseOwned(owned,started,image);
            if(result==OutlookCloseResult.Closed||result==OutlookCloseResult.NotRunning)return null;
            if(result==OutlookCloseResult.TimedOut)return "Outlook оставлен запущенным: штатное завершение не подтверждено за отведённое время.";
            return "Outlook оставлен запущенным: безопасное закрытие не подтверждено. Проверьте запросы сохранения или диалог Outlook.";
        }
        public void Dispose(){owned?.Dispose();owner.Dispose();}
    }

    internal sealed class OutlookRetryPolicy {
        bool startup,armed,crashPending; int attempts; DateTime next; DateTime? observedRunning;
        internal OutlookRetryPolicy(bool startup){this.startup=startup;}
        internal static bool ConfirmedCrash(int code){return code==unchecked((int)0xc0000005)||code==unchecked((int)0xc0000409)||code==unchecked((int)0xc000001d);}
        internal void Reset(){attempts=0;next=DateTime.MinValue;}
        internal string WaitingStatus(DateTime now){if(attempts>=3)return "Outlook: исчерпан лимит автоматических попыток; откройте вручную";if(attempts>0&&next>now)return "Outlook: повтор через "+Math.Ceiling((next-now).TotalSeconds)+" с";return null;}
        internal bool ShouldLaunch(bool running,bool hold,bool crash,bool paused,DateTime now){
            if(running){startup=false;armed=true;crashPending=false;if(!observedRunning.HasValue)observedRunning=now;if(now-observedRunning.Value>=TimeSpan.FromSeconds(60))Reset();return false;}
            observedRunning=null;
            if(crash)crashPending=true;
            if(paused)return false;
            if(!(startup||(armed&&hold)||crashPending)||attempts>=3||now<next)return false;
            attempts++;next=now.AddSeconds(15*(1<<(attempts-1)));
            return true;
        }
    }
}


