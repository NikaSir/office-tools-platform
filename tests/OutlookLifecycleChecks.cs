using System;

namespace OfficeTools {
    internal static class OutlookLifecycleChecks {
        static int checks;
        static void Equal(OutlookAction want,OutlookAction got){
            checks++;if(want!=got)throw new Exception("Expected "+want+", got "+got+" at check "+checks);
        }
        static readonly OutlookObservation Stopped=OutlookObservation.Stopped, Owned=OutlookObservation.OwnedRunning, External=OutlookObservation.ExternalRunning, Unknown=OutlookObservation.Unknown;
        static readonly OutlookExitEvidence No=OutlookExitEvidence.Unknown, Bad=OutlookExitEvidence.Abnormal;
        public static void Main(){
            var p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions());
            Equal(OutlookAction.None,p.Observe(Stopped,No,0));
            Equal(OutlookAction.None,p.Observe(External,No,1));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,2));
            Equal(OutlookAction.None,p.Exit(Owned,false));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{StartAtLauncherStart=true,StartMinimized=true});
            Equal(OutlookAction.None,p.Observe(Unknown,No,0));
            Equal(OutlookAction.StartMinimized,p.Observe(Stopped,No,1));
            Equal(OutlookAction.None,p.Observe(Stopped,No,15000));
            Equal(OutlookAction.StartMinimized,p.Observe(Stopped,No,15001));
            Equal(OutlookAction.None,p.Observe(Stopped,No,45000));
            Equal(OutlookAction.StartMinimized,p.Observe(Stopped,No,45001));
            Equal(OutlookAction.StartMinimized,p.Observe(Stopped,No,105001));
            Equal(OutlookAction.None,p.Observe(Stopped,No,1000000));
            if(!p.RetriesExhausted)throw new Exception("Retry cap");
            p.RequestStart();
            Equal(OutlookAction.Start,p.Observe(Stopped,No,1000001));
            Equal(OutlookAction.None,p.Observe(Owned,No,1000002));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,1000003));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{StartAtLauncherStart=true,CloseOwnedOnExit=true});
            Equal(OutlookAction.None,p.Observe(External,No,0));
            Equal(OutlookAction.None,p.Observe(Stopped,No,1)); // startup satisfied externally
            Equal(OutlookAction.None,p.Exit(External,false));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{KeepRunning=true,CloseOwnedOnExit=true});
            Equal(OutlookAction.None,p.Observe(Stopped,No,0)); // hold must first be armed
            Equal(OutlookAction.None,p.Observe(External,No,1));
            Equal(OutlookAction.Start,p.Observe(Stopped,OutlookExitEvidence.Normal,2));
            p.Pause();
            Equal(OutlookAction.None,p.Observe(Owned,No,3));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,4));
            p.RequestStart();
            Equal(OutlookAction.Start,p.Observe(Stopped,No,5));
            Equal(OutlookAction.RequestGracefulClose,p.Exit(Owned,false));
            Equal(OutlookAction.None,p.Exit(Owned,false));
            p.RequestStart();
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,6));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{RecoverAfterCrash=true,CloseOwnedOnExit=true});
            Equal(OutlookAction.None,p.Observe(Owned,No,0));
            Equal(OutlookAction.None,p.Observe(Stopped,OutlookExitEvidence.Normal,1));
            Equal(OutlookAction.None,p.Observe(Owned,No,2));
            Equal(OutlookAction.None,p.Observe(Stopped,No,3));
            Equal(OutlookAction.None,p.Observe(External,No,4));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,5));
            Equal(OutlookAction.None,p.Observe(Owned,No,6));
            Equal(OutlookAction.None,p.Observe(Unknown,No,7));
            Equal(OutlookAction.Start,p.Observe(Stopped,Bad,8));
            Equal(OutlookAction.None,p.Exit(Owned,true));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,9));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{CloseOwnedOnExit=true});
            Equal(OutlookAction.None,p.Exit(Unknown,false));
            Equal(OutlookAction.None,p.Exit(Owned,false));
            p=new OutlookLifecyclePolicy(new OutlookLifecycleOptions{StartAtLauncherStart=true,KeepRunning=true});
            Equal(OutlookAction.Start,p.Observe(Stopped,No,0));
            Equal(OutlookAction.None,p.Observe(Owned,No,1));
            Equal(OutlookAction.None,p.Observe(Stopped,Bad,2)); // rapid crash does not reset backoff
            Equal(OutlookAction.Start,p.Observe(Stopped,No,15000));
            Equal(OutlookAction.None,p.Observe(Owned,No,15001));
            Equal(OutlookAction.None,p.Observe(Owned,No,135001)); // healthy period resets budget
            Equal(OutlookAction.Start,p.Observe(Stopped,Bad,135002));
            Console.WriteLine("Outlook lifecycle checks: "+checks+" passed");
        }
    }
}
