using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Principal;

namespace OfficeTools {
    internal interface IOutlookLifecyclePlatform {
        OutlookObservation Observe(out OutlookExitEvidence evidence);
        bool Start(bool minimized);
        bool CloseOwned();
    }
    // Serialized caller contract: execute all operations on one worker, never on a UI thread.
    // The authority predicate is supplied by the versioned client coordination layer.
    internal sealed class OutlookLifecycleController {
        readonly IOutlookLifecyclePlatform platform;
        readonly OutlookLifecyclePolicy policy;
        readonly Func<bool> hasAuthority;
        public OutlookLifecycleController(IOutlookLifecyclePlatform platform,OutlookLifecycleOptions options,Func<bool> hasAuthority){
            this.platform=platform;policy=new OutlookLifecyclePolicy(options);this.hasAuthority=hasAuthority;
        }
        public string Tick(long nowMs){
            if(!hasAuthority()){policy.Pause();return "Управление не активировано";}
            OutlookExitEvidence evidence;
            var observed=platform.Observe(out evidence);
            var action=policy.Observe(observed,evidence,nowMs);
            if(action==OutlookAction.Start||action==OutlookAction.StartMinimized){
                if(!hasAuthority()){policy.Pause();return "Полномочия потеряны";}
                return platform.Start(action==OutlookAction.StartMinimized)?"Запуск запрошен":"Запуск не подтверждён";
            }
            if(policy.RetriesExhausted&&observed==OutlookObservation.Stopped)return "Лимит повторов исчерпан";
            return Describe(observed);
        }
        public void RequestStart(){if(hasAuthority())policy.RequestStart();}
        public void Pause(){policy.Pause();}
        public bool Exit(bool systemShutdown){
            if(systemShutdown||!hasAuthority()){policy.Exit(OutlookObservation.Unknown,true);return false;}
            OutlookExitEvidence evidence;
            var action=policy.Exit(platform.Observe(out evidence),false);
            return action==OutlookAction.RequestGracefulClose&&hasAuthority()&&platform.CloseOwned();
        }
        public static string Describe(OutlookObservation observed){
            switch(observed){
                case OutlookObservation.Stopped:return "Outlook не запущен";
                case OutlookObservation.ExternalRunning:return "Outlook запущен вне управления";
                case OutlookObservation.OwnedRunning:return "Outlook запущен загрузчиком";
                default:return "Состояние Outlook неизвестно";
            }
        }
    }

    // Classic Outlook only. Never infer ownership from a name, PID or existing COM object.
    // This adapter deliberately does not use COM activation or terminate a process.
    internal sealed class WindowsOutlookPlatform:IOutlookLifecyclePlatform,IDisposable {
        readonly string installedPath;
        readonly int session;
        readonly string sid;
        Process owned;
        DateTime ownedStartedUtc;
        [DllImport("advapi32.dll",SetLastError=true)]
        static extern bool OpenProcessToken(IntPtr process,uint access,out IntPtr token);
        [DllImport("kernel32.dll",SetLastError=true)]
        static extern bool CloseHandle(IntPtr handle);
        public WindowsOutlookPlatform(string installedPath){
            this.installedPath=installedPath;
            using(var current=Process.GetCurrentProcess())session=current.SessionId;
            using(var identity=WindowsIdentity.GetCurrent())sid=identity.User.Value;
        }
        bool MatchesPathAndUser(Process p){
            if(p.SessionId!=session||String.IsNullOrEmpty(installedPath)||
                !String.Equals(Path.GetFullPath(p.MainModule.FileName),installedPath,StringComparison.OrdinalIgnoreCase))return false;
            IntPtr token;
            if(!OpenProcessToken(p.Handle,8,out token))throw new InvalidOperationException("Не удалось проверить владельца Outlook.");
            try{using(var identity=new WindowsIdentity(token))return identity.User!=null&&identity.User.Value==sid;}
            finally{CloseHandle(token);}
        }
        bool IsOwned(Process p){
            return owned!=null&&!owned.HasExited&&p.Id==owned.Id&&p.StartTime.ToUniversalTime()==ownedStartedUtc&&MatchesPathAndUser(p);
        }
        void ForgetOwner(){if(owned!=null){owned.Dispose();owned=null;}}
        public OutlookObservation Observe(out OutlookExitEvidence evidence){
            evidence=OutlookExitEvidence.Unknown;
            try{
                if(String.IsNullOrEmpty(installedPath)||!File.Exists(installedPath))return OutlookObservation.Unknown;
                if(owned!=null&&owned.HasExited){
                    int code=owned.ExitCode;
                    if(code==0)evidence=OutlookExitEvidence.Normal;
                    else if(code==unchecked((int)0xc0000005)||code==unchecked((int)0xc0000409)||code==unchecked((int)0xc0000374))evidence=OutlookExitEvidence.Abnormal;
                    ForgetOwner();
                }
                var found=Process.GetProcessesByName("OUTLOOK");
                try{
                    int count=0;bool own=false,ambiguous=false;
                    foreach(var p in found){
                        if(p.SessionId!=session)continue;
                        // Another user's or mismatching executable in the same session is ambiguous: do not launch or close.
                        if(!MatchesPathAndUser(p)){ambiguous=true;continue;}
                        count++;own|=IsOwned(p);
                    }
                    if(ambiguous||count>1){ForgetOwner();return OutlookObservation.Unknown;}
                    if(count==0)return OutlookObservation.Stopped;
                    if(!own)ForgetOwner();
                    return own?OutlookObservation.OwnedRunning:OutlookObservation.ExternalRunning;
                }finally{foreach(var p in found)p.Dispose();}
            }catch(System.ComponentModel.Win32Exception){ForgetOwner();return OutlookObservation.Unknown;}
            catch(InvalidOperationException){ForgetOwner();return OutlookObservation.Unknown;}
            catch(UnauthorizedAccessException){ForgetOwner();return OutlookObservation.Unknown;}
            catch(System.Security.SecurityException){ForgetOwner();return OutlookObservation.Unknown;}
            catch(IOException){ForgetOwner();return OutlookObservation.Unknown;}
        }
        public bool Start(bool minimized){
            OutlookExitEvidence evidence;
            if(Observe(out evidence)!=OutlookObservation.Stopped)return false;
            var before=DateTime.UtcNow;
            Process started=null;
            try{
                started=Process.Start(new ProcessStartInfo(installedPath){UseShellExecute=true,WorkingDirectory=Path.GetDirectoryName(installedPath),WindowStyle=minimized?ProcessWindowStyle.Minimized:ProcessWindowStyle.Normal});
                if(started==null)return false;
                // Process.Start may return a transient launcher or redirected process: never adopt it without proof.
                var time=started.StartTime.ToUniversalTime();
                if(time<before||started.HasExited||!MatchesPathAndUser(started))return true;
                ForgetOwner();ownedStartedUtc=time;owned=started;started=null;
                OutlookExitEvidence ignored;
                Observe(out ignored); // ambiguity revokes ownership
                return true;
            }catch(System.ComponentModel.Win32Exception){return false;}
            catch(InvalidOperationException){return false;}
            catch(UnauthorizedAccessException){return false;}
            catch(System.Security.SecurityException){return false;}
            catch(IOException){return false;}
            finally{if(started!=null)started.Dispose();}
        }
        public bool CloseOwned(){
            OutlookExitEvidence evidence;
            if(Observe(out evidence)!=OutlookObservation.OwnedRunning||owned==null)return false;
            try{
                owned.Refresh();
                // CloseMainWindow asks Outlook to close normally; no Kill, no retry and no bypass of prompts.
                // If no safe window exists or the user cancels Outlook's prompt, leave Outlook running.
                return IsOwned(owned)&&owned.MainWindowHandle!=IntPtr.Zero&&owned.CloseMainWindow();
            }catch(System.ComponentModel.Win32Exception){return false;}
            catch(InvalidOperationException){return false;}
            catch(UnauthorizedAccessException){return false;}
            catch(System.Security.SecurityException){return false;}
            catch(IOException){return false;}
        }
        public void Dispose(){ForgetOwner();}
    }
}
