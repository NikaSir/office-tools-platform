using System;

namespace OfficeTools {
    internal static class OutlookLifecycleChecks {
        static int checks;
        static void Equal(OutlookAction want,OutlookAction got){
            checks++;if(want!=got)throw new Exception("Expected "+want+", got "+got+" at check "+checks);
        }
        static readonly OutlookObservation Stopped=OutlookObservation.Stopped, Owned=OutlookObservation.OwnedRunning, External=OutlookObservation.ExternalRunning, Unknown=OutlookObservation.Unknown;
        static readonly OutlookExitEvidence No=OutlookExitEvidence.Unknown, Bad=OutlookExitEvidence.Abnormal;
        sealed class FakePlatform:IOutlookLifecyclePlatform {
            public OutlookObservation State=Stopped;
            public int Observations,Starts,Closes;
            public bool Minimized;
            public Action OnObserve;
            public OutlookObservation Observe(out OutlookExitEvidence evidence){Observations++;evidence=No;OnObserve?.Invoke();return State;}
            public bool Start(bool minimized){Starts++;Minimized=minimized;return true;}
            public bool CloseOwned(){Closes++;return true;}
        }
        static void Assert(bool value,string label){checks++;if(!value)throw new Exception(label);}
        static void VerifyAdapter(){
            bool authority=false;
            var fake=new FakePlatform();
            var options=new OutlookLifecycleOptions{StartAtLauncherStart=true,StartMinimized=true,KeepRunning=true,CloseOwnedOnExit=true};
            var ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            ctrl.Tick(0);ctrl.RequestStart();Assert(fake.Observations==0&&fake.Starts==0,"No authority: no observation or launch");
            authority=true;ctrl.Tick(1);Assert(fake.Starts==0,"Policy paused on lost authority");
            ctrl.RequestStart();ctrl.Tick(2);Assert(fake.Starts==1&&!fake.Minimized,"Explicit start normal window");
            fake.State=Owned;ctrl.Tick(3);authority=false;Assert(!ctrl.Exit(false)&&fake.Closes==0,"No authority: no close");
            fake=new FakePlatform();authority=true;ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            ctrl.Tick(0);Assert(fake.Starts==1&&fake.Minimized,"Automatic minimized request");
            fake.State=External;Assert(!ctrl.Exit(false)&&fake.Closes==0,"External process not closed");
            fake=new FakePlatform{State=Owned};ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            Assert(ctrl.Exit(false)&&fake.Closes==1,"Owned process graceful close endpoint");
            Assert(!ctrl.Exit(false)&&fake.Closes==1,"Close not repeated");
            fake=new FakePlatform{State=Owned};ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            Assert(!ctrl.Exit(true)&&fake.Closes==0,"Windows shutdown no close");
            fake=new FakePlatform();ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            fake.OnObserve=()=>authority=false;ctrl.Tick(0);Assert(fake.Starts==0,"Authority revoked just before start");
            authority=true;fake=new FakePlatform{State=Owned};ctrl=new OutlookLifecycleController(fake,options,()=>authority);
            fake.OnObserve=()=>authority=false;Assert(!ctrl.Exit(false)&&fake.Closes==0,"Authority revoked just before close");
            string folder=System.IO.Path.Combine(System.IO.Path.GetTempPath(),"OfficeToolsLifecycle-"+Guid.NewGuid().ToString("N"));
            string path=System.IO.Path.Combine(folder,"outlook.json");
            try{
                var settings=OutlookLifecycleSettings.Load(path);
                Assert(!settings.Start&&!settings.Minimized&&!settings.Hold&&!settings.Recover&&!settings.CloseOwned,"Config defaults off");
                Assert(!System.IO.Directory.Exists(folder),"Load missing must not create files");
                settings.Start=true;settings.Hold=true;OutlookLifecycleSettings.Save(path,settings);
                var restored=OutlookLifecycleSettings.Load(path);Assert(restored.Start&&restored.Hold&&!restored.CloseOwned,"Settings roundtrip");
                restored.Start=false;OutlookLifecycleSettings.Save(path,restored);Assert(!OutlookLifecycleSettings.Load(path).Start,"Atomic replacement");
                System.IO.File.WriteAllText(path,@"{""version"":99}");
                bool rejected=false;try{OutlookLifecycleSettings.Load(path);}catch(System.IO.InvalidDataException){rejected=true;}
                Assert(rejected&&System.IO.File.ReadAllText(path)==@"{""version"":99}","Unknown version preserved");
            }finally{if(System.IO.Directory.Exists(folder))System.IO.Directory.Delete(folder,true);}
        }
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
            VerifyAdapter();
            Console.WriteLine("Outlook lifecycle checks: "+checks+" passed");
        }
    }
}
