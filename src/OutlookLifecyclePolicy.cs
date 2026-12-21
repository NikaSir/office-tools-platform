using System;

namespace OfficeTools {
    // OS-free policy. The adapter verifies same-user/session identity and executes actions.
    internal enum OutlookObservation { Unknown, Stopped, ExternalRunning, OwnedRunning }
    internal enum OutlookExitEvidence { Unknown, Normal, Abnormal }
    internal enum OutlookAction { None, Start, StartMinimized, RequestGracefulClose }
    internal sealed class OutlookLifecycleOptions {
        public bool StartAtLauncherStart, StartMinimized, KeepRunning, RecoverAfterCrash, CloseOwnedOnExit;
    }
    internal sealed class OutlookLifecyclePolicy {
        internal const int MaximumAttempts=4;
        readonly OutlookLifecycleOptions options;
        bool startRequested, manualRequested, armed, paused, exiting, closeRequested;
        int attempts;
        long nextAttempt;
        long? observedRunningSince;
        OutlookObservation last=OutlookObservation.Unknown;
        public OutlookLifecyclePolicy(OutlookLifecycleOptions options) {
            if(options==null)throw new ArgumentNullException("options");
            this.options=options; startRequested=options.StartAtLauncherStart;
        }
        public bool RetriesExhausted {get{return attempts>=MaximumAttempts;}}
        public void RequestStart(){
            if(exiting)return;
            paused=false;startRequested=true;manualRequested=true;attempts=0;nextAttempt=0;
        }
        public void Pause(){
            paused=true;armed=false;startRequested=false;manualRequested=false;
        }
        // Explicit Launcher exit only. The caller must revalidate ownership before closing.
        public OutlookAction Exit(OutlookObservation current,bool systemShutdown){
            exiting=true;startRequested=false;armed=false;
            if(!systemShutdown&&!closeRequested&&options.CloseOwnedOnExit&&current==OutlookObservation.OwnedRunning){
                closeRequested=true;return OutlookAction.RequestGracefulClose;
            }
            closeRequested=true;return OutlookAction.None;
        }
        // nowMs must be monotonic. An issued Start reserves an attempt even if the adapter fails.
        public OutlookAction Observe(OutlookObservation current,OutlookExitEvidence evidence,long nowMs){
            if(exiting)return OutlookAction.None;
            if(current==OutlookObservation.Unknown){observedRunningSince=null;return OutlookAction.None;} // no absence proof
            if(current==OutlookObservation.OwnedRunning||current==OutlookObservation.ExternalRunning){
                if(last!=current||!observedRunningSince.HasValue)observedRunningSince=nowMs;
                last=current;
                if(!paused){
                    armed=true;startRequested=false;manualRequested=false;
                    // A brief process appearance is not successful recovery.
                    if(nowMs-observedRunningSince.Value>=120000){attempts=0;nextAttempt=0;}
                }
                return OutlookAction.None;
            }
            if(last==OutlookObservation.OwnedRunning&&armed&&options.RecoverAfterCrash&&evidence==OutlookExitEvidence.Abnormal)
                startRequested=true;
            last=current;observedRunningSince=null;
            if(paused||(!startRequested&&!(options.KeepRunning&&armed))||RetriesExhausted||nowMs<nextAttempt)
                return OutlookAction.None;
            attempts++;
            // 15s, 30s, 60s, 120s; no hot loop, explicit request re-arms.
            nextAttempt=nowMs+15000L*(1L<<(attempts-1));
            return options.StartMinimized&&!manualRequested?OutlookAction.StartMinimized:OutlookAction.Start;
        }
    }
}
