using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Threading;
using System.Windows.Forms;
namespace OfficeTools {
    static class LauncherUiChecks {
        static void Check(bool ok,string message){if(!ok)throw new Exception(message);}
        static Control[] Walk(Control c){return new[]{c}.Concat(c.Controls.Cast<Control>().SelectMany(Walk)).ToArray();}
        static T Find<T>(Control c,string name) where T:Control{return (T)c.Controls.Find(name,true).Single();}
        static Entry Item(string id,string name,string path,string category){return new Entry{Id=Guid.NewGuid().ToString("N"),Name=name,Target=path,Category=category,Kind="external-exe"};}
        static void Pump(){Application.DoEvents();}
        static void WaitForPresentation(NikaSWindow window){var clock=System.Diagnostics.Stopwatch.StartNew();while(window.IsPresentationPending&&clock.ElapsedMilliseconds<2500){Pump();Thread.Sleep(10);}Pump();Check(!window.IsPresentationPending&&Math.Abs(window.Opacity-1)<0.001,"Prepared window did not become fully visible");}
        static void Capture(Control control,string path){
            Pump();Thread.Sleep(120);Pump();
            using(var image=new Bitmap(control.Width,control.Height)){
                var origin=control is Form ? ((Form)control).Location : control.PointToScreen(Point.Empty);
                bool live=false;
                try{
                    using(var graphics=Graphics.FromImage(image))graphics.CopyFromScreen(origin,Point.Empty,image.Size);
                    // A non-interactive runner may have no desktop. Capture a true control render instead.
                    var colors=new HashSet<int>();for(int y=0;y<image.Height;y+=5)for(int x=0;x<image.Width;x+=5)colors.Add(image.GetPixel(x,y).ToArgb());
                    live=colors.Count>16;
                }catch(System.ComponentModel.Win32Exception){}
                if(!live)control.DrawToBitmap(image,new Rectangle(0,0,image.Width,image.Height));
                if(live && control is NikaSWindow && !SystemInformation.HighContrast){
                    Color header=Color.FromArgb(255,233,168);
                    int y=Math.Max(4,(int)Math.Round(25*control.DeviceDpi/96f));
                    int x=Math.Max(2,(int)Math.Round(3*control.DeviceDpi/96f));
                    bool Near(Color c,Color expected){return Math.Abs(c.R-expected.R)<=4&&Math.Abs(c.G-expected.G)<=4&&Math.Abs(c.B-expected.B)<=4;}
                    Check(Near(image.GetPixel(x,y),header)&&Near(image.GetPixel(image.Width-1-x,y),header),"Live window has mismatching side header margins");
                    Check(Near(image.GetPixel(image.Width/2,x),header),"Live window has mismatching top header margin");
                    Check(Near(image.GetPixel(image.Width-1-x,image.Height/2),Color.White),"Live background differs from the white Mail Ticker surface");
                }
                Console.WriteLine(Path.GetFileName(path)+": "+(live?"screen capture":"control render"));
                image.Save(path,System.Drawing.Imaging.ImageFormat.Png);
            }
        }
        static void CheckWindowStyle(Form form){
            if(SystemInformation.HighContrast)return;
            var header=Find<TableLayoutPanel>(form,"NikaSHeader");
            var underlay=Find<Control>(form,"NikaSHeaderUnderlay");
            Color expectedHeader=Color.FromArgb(255,233,168);
            Check(form.BackColor.ToArgb()==Color.White.ToArgb(),"Window background must match Mail Ticker Surface (#FFFFFF)");
            Check(header.BackColor.ToArgb()==expectedHeader.ToArgb(),"Header color differs from Mail Ticker");
            Check(underlay.Visible&&underlay.BackColor.ToArgb()==expectedHeader.ToArgb(),"Header edge fill missing or wrong color");
            Check(underlay.Left==0&&underlay.Top==0&&underlay.Width==form.ClientSize.Width&&underlay.Bottom==header.Bottom,"Header must fill top and side window margins");
            Check(header.Font.FontFamily.Name=="Segoe UI","Header font family differs");Check(form.Font.SizeInPoints==11f,"Body font differs from Ticker settings");
            var caption=Find<Button>(form,"NikaSCaptionClose");
            Check(!caption.TabStop&&caption.AccessibleName=="Закрыть","Caption close must not acquire ordinary dialog tab focus");
            // Render the actual caption in its resting state, including every pixel
            // outside the X. A permanent round outline is not allowed.
            caption.GetType().GetMethod("OnMouseLeave",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic)
                .Invoke(caption,new object[]{EventArgs.Empty});
            using(var image=new Bitmap(caption.Width,caption.Height)){
                caption.DrawToBitmap(image,caption.ClientRectangle);
                int glyph=(int)Math.Ceiling(8*caption.DeviceDpi/96f);
                for(int y=0;y<image.Height;y++)for(int x=0;x<image.Width;x++)
                    if(Math.Abs(x-image.Width/2)>glyph||Math.Abs(y-image.Height/2)>glyph)
                        Check(image.GetPixel(x,y).ToArgb()==expectedHeader.ToArgb(),"Caption close has a permanent outline");
            }

        }
        static void CheckAppearanceRows(ProfileDialog dialog){
            var rows=Find<TableLayoutPanel>(dialog,"AppearanceRows");
            var style=Find<ComboBox>(dialog,"Appearance");var color=Find<ComboBox>(dialog,"ColorMode");
            Check(rows.RowCount==2&&rows.RowStyles.Cast<RowStyle>().All(r=>r.SizeType==SizeType.Absolute),"Appearance rows must reserve measured native control heights");
            Check(rows.ClientRectangle.Contains(style.Bounds)&&rows.ClientRectangle.Contains(color.Bounds),"Appearance selector is clipped: panel="+rows.ClientRectangle+" style="+style.Bounds+" color="+color.Bounds+" rows="+String.Join(",",rows.GetRowHeights()));
            Check(style.Height>=style.PreferredHeight&&color.Height>=color.PreferredHeight,"Native selector height clipped");
            Check(color.Top-style.Bottom>=style.Margin.Bottom+color.Margin.Top&&rows.ClientSize.Height-color.Bottom>=color.Margin.Bottom,"Appearance selector borders must have clear space: panel="+rows.ClientRectangle+" style="+style.Bounds+" color="+color.Bounds);
        }
        static void CheckFooter(Form form,bool reset){
            var footer=Find<Panel>(form,"DialogFooter");
            var version=Find<Label>(form,"DialogVersion");var bar=Find<Panel>(form,"DialogCommandBar");
            Check(form.Font.SizeInPoints==11f&&version.Font.SizeInPoints==9f,"Fonts must match Mail Ticker");
            Check(version.Text=="Версия "+Brand.Version&&version.Parent==footer&&version.Top>0&&version.Bottom<=bar.Top&&version.PreferredSize.Width<=version.Width,"Version must fit below divider and above controls");
            Check(footer.ClientRectangle.Contains(bar.Bounds)&&footer.ClientRectangle.Contains(version.Bounds),"Footer is clipped");
            Check(form.Controls.Find("ResetSettings",true).Length==(reset?1:0),"Reset command must exist only in settings");
        }
        static void CheckFlatTabs(Control strip,int selected){
            var buttons=strip.Controls.OfType<NikaSSettingsTabStrip.TabButton>().ToArray();
            Check(buttons.Length==(strip.Name=="SettingsTabStrip"?7:4),"Wrong tab count");
            Check(buttons.Count(b=>b.Selected)==1&&buttons[selected].Selected,"Flat tab selection incorrect");
            foreach(var b in buttons){
                Check(b.Visible&&b.Width>0&&b.Height>=30,"Flat tab hidden or too small");
                Check(strip.ClientRectangle.Contains(b.Bounds),"Flat tab clipped");
                if(!SystemInformation.HighContrast)using(var bmp=new Bitmap(b.Width,b.Height)){
                    b.DrawToBitmap(bmp,b.ClientRectangle);
                    var pixel=bmp.GetPixel(b.Width/2,b.Height-1);
                    Check(pixel.ToArgb()==(b.Selected?NikaSColors.Action:NikaSColors.Surface).ToArgb(),"Flat tab underline or surface differs from contract");
                }
            }
        }
        static void Cards(FlowLayoutPanel panel,int count){
            var buttons=panel.Controls.OfType<Button>().ToArray();Check(buttons.Length==count,"Wrong card count "+buttons.Length);
            foreach(var b in buttons){Check(b.IsHandleCreated,"No card handle");Check(b.Image!=null,"Missing artwork");using(var bmp=new Bitmap(b.Image)){Check(bmp.Width>20,"Invalid artwork");Check(Enumerable.Range(0,bmp.Width).Any(x=>Enumerable.Range(0,bmp.Height).Any(y=>bmp.GetPixel(x,y).A>0)),"Empty artwork");}Check(b.Width>0&&b.Height>0,"Card has no bounds");}
        }
        static void CheckProfileLayout(ProfileDialog profile){
            var viewport=Find<Panel>(profile,"ProfileViewport");var body=Find<TableLayoutPanel>(profile,"ProfileBody");
            var members=Find<CheckedListBox>(profile,"ProfileMembers");var footer=Find<Panel>(profile,"DialogFooter");
            var hint=Find<TableLayoutPanel>(profile,"ProfileHint");
            Check(members.Visible&&members.Bottom<=hint.Top&&hint.Bottom<=body.ClientSize.Height,"Profile list or hint clipped");
            Check(members.Height>=70&&viewport.RectangleToScreen(viewport.ClientRectangle).Bottom<=footer.RectangleToScreen(footer.ClientRectangle).Top,"Profile list or footer overlaps");
            Check(footer.Bottom<=profile.ClientSize.Height,"Footer clipped");
            Check(Screen.FromControl(profile).WorkingArea.Contains(profile.Bounds),"Profile window overlaps taskbar or monitor boundary");
        }
        [STAThread] static int Main(string[] args){
            try{
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
                Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
                var catalog=new Catalog{ColorMode="Light",Entries=new List<Entry>{
                    Item("1","Office Agenda","./Apps/Office Agenda/OfficeAgenda.exe","Office Tools"),
                    Item("2","Office Mail Ticker","./Apps/Office Mail Ticker/OfficeMailTicker.exe","Office Tools"),
                    Item("3","Office Link","./Apps/Office Link/OfficeLink.exe","Office Tools"),
                    Item("4","Заметки","C:/Windows/notepad.exe","Внешние"),
                    Item("5","Microsoft Word","C:/Program Files/Microsoft Office/root/Office16/WINWORD.EXE","MSOffice")}};
                catalog.Profiles[0].EntryIds.Add(catalog.Entries[1].Id);
                var second=new LaunchProfile{Name="Совещания",EntryIds=new List<string>{catalog.Entries[0].Id,catalog.Entries[4].Id}};catalog.Profiles.Add(second);catalog.AutoStartProfileId=catalog.Profiles[0].Id;
                using(var signal=new EventWaitHandle(false,EventResetMode.AutoReset))
                using(var form=new Launcher(signal,false,catalog)){
                    var binding=System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic;
                    var busyField=typeof(Launcher).GetField("outlookBusy",binding);
                    busyField.SetValue(form,true);
                    Check(!form.CanMutateExtensions(),"Extension registration must refuse a pending Outlook lifecycle transition");
                    busyField.SetValue(form,false);
                    var pendingField=typeof(Launcher).GetField("outlookOpenPending",binding);
                    pendingField.SetValue(form,true);
                    Check(!form.CanMutateExtensions(),"Extension registration must refuse pending manual Outlook start");
                    pendingField.SetValue(form,false);
                    using(var extensionProbe=new ExtensionsDialog(null,form.Icon,true)){
                        var extField=typeof(Launcher).GetField("extensionsWindow",binding);
                        var extBusy=typeof(ExtensionsDialog).GetField("busy",binding);
                        extField.SetValue(form,extensionProbe);
                        extBusy.SetValue(extensionProbe,true);
                        Check(!form.CanStartOutlook(),"Outlook startup must be refused while extension registration is in progress");
                        extBusy.SetValue(extensionProbe,false);
                        extField.SetValue(form,null);
                    }
                    Check(form.CanStartOutlook()&&form.CanMutateExtensions(),"Normal operation resumes after extension transaction");
                    var startMethod=typeof(Launcher).GetMethod("StartInBackground",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic);Check(startMethod!=null,"Launcher must have a separate background startup");startMethod.Invoke(form,null);Pump();Check(!form.Visible&&form.PresentationCount==0,"Initial startup must not show main window");
                    form.Text="Office Tools Launcher — демонстрационный каталог";form.ShowPrepared(false);WaitForPresentation(form);Check(form.PresentationCount==1,"Main prepared presentation missing");CheckWindowStyle(form);
                    var cards=Find<FlowLayoutPanel>(form,"ApplicationCards");var list=Find<ListView>(form,"ApplicationTable");var search=Find<TextBox>(form,"ApplicationSearch");var toggle=Find<Button>(form,"ViewToggle");
                    Cards(cards,3);Check(cards.Visible&&!list.Visible,"Default view is not cards");CheckFlatTabs(Find<FlowLayoutPanel>(form,"LauncherFilterStrip"),1);
                    Check(Walk(form).OfType<Button>().Single(b=>b.Text=="Office Tools").AccessibleName.Contains("выбрано"),"Default category is not Office Tools");
                    Walk(form).OfType<Button>().Single(b=>b.Text=="Все").PerformClick();Pump();Cards(cards,5);
                    search.Text="Agenda";Pump();Cards(cards,1);
                    search.Text="nothing matches";Pump();Cards(cards,0);Check(cards.Controls.OfType<Label>().Any(),"Missing empty state");
                    search.Clear();Pump();Cards(cards,5);
                    Walk(form).OfType<Button>().Single(b=>b.Text=="Office Tools").PerformClick();Pump();Cards(cards,3);
                    Walk(form).OfType<Button>().Single(b=>b.Text=="MSOffice").PerformClick();Pump();Cards(cards,1);
                    Walk(form).OfType<Button>().Single(b=>b.Text=="Внешние").PerformClick();Pump();Cards(cards,1);
                    Walk(form).OfType<Button>().Single(b=>b.Text=="Все").PerformClick();Pump();Cards(cards,5);
                    toggle.PerformClick();Pump();Check(list.Visible&&!cards.Visible&&list.Items.Count==5,"Table view broken");
                    toggle.PerformClick();Pump();Cards(cards,5);
                    form.Size=new Size(650,430);Pump();Cards(cards,5);CheckWindowStyle(form);CheckFlatTabs(Find<FlowLayoutPanel>(form,"LauncherFilterStrip"),0);
                    form.Size=new Size(880,620);Pump();Cards(cards,5);CheckWindowStyle(form);
                    var header=Find<TableLayoutPanel>(form,"NikaSHeader");Check(header.Visible&&header.Height>30,"NikaS header missing");
                    var artwork=Find<PictureBox>(form,"LauncherArtwork");Check(artwork.Visible,"Header artwork hidden");
                    using(var image=new Bitmap(artwork.Image)){int blue=0;for(int y=0;y<image.Height;y++)for(int x=0;x<image.Width;x++){var c=image.GetPixel(x,y);if(c.B>170&&c.R<100&&c.G<150&&c.A>200)blue++;}Check(blue>100,"Header artwork invalid");}
                    Capture(form,args[0]);
                    bool openedHistory=false;
                    using(var recovery=SettingsBackupUi.RecoveryDialog("Обнаружен прерванный импорт. Сначала верните исходные настройки.","Операция: test\r\nВернуть исходный файл: Ticker/options.txt","Откатить изменения",true,()=>openedHistory=true)){
                        recovery.Show(form);Pump();
                        Check(Find<TextBox>(recovery,"RecoveryDetails").ReadOnly&&Find<Button>(recovery,"RecoverSettings").Enabled,"Recovery dialog actions");
                        Find<Button>(recovery,"RecoveryHistory").PerformClick();Check(openedHistory,"Recovery history action");
                        Capture(recovery,Path.Combine(Path.GetDirectoryName(args[0]),"Launcher-0.1.4-recovery.png"));
                        recovery.Size=recovery.MinimumSize;Pump();
                        foreach(string name in new[]{"RecoverSettings","RecoveryHistory","ExitRecovery"}){
                            var button=Find<Button>(recovery,name);
                            Check(button.Visible&&button.Parent.ClientRectangle.Contains(button.Bounds),"Recovery button clipped: "+name);
                        }
                    }
                    using(var recovery=SettingsBackupUi.RecoveryDialog("Восстановление не завершено.","Повреждён журнал","Повторить",false,()=>{})){
                        Check(!Find<Button>(recovery,"RecoverSettings").Enabled&&Find<Button>(recovery,"ExitRecovery").Enabled,"Corrupt journal must not enable mutation");
                    }

                    string prefix=Path.Combine(Path.GetDirectoryName(args[0]),"Launcher-0.1.4-");
                    Check(form.Controls.Find("ExtensionsButton",true).Length==0,"Extensions outside settings");
                    using(var extensions=new ExtensionsDialog(null,form.Icon,true)){
                        extensions.Show(form);Pump();CheckWindowStyle(extensions);CheckFooter(extensions,false);
                        var extensionsList=Find<ListView>(extensions,"ExtensionList");
                        Check(SystemInformation.HighContrast||extensionsList.BorderStyle==BorderStyle.FixedSingle,"Extensions must retain a thin outer table border");
                        Check(extensionsList.Items.Count==3,"Expected only Word, Outlook and Explorer extensions");
                        Check(Brand.Version=="0.1.4","Dialog version must match tested candidate");
                        Check(!Find<Button>(extensions,"InstallExtension").Enabled&&!Find<Button>(extensions,"UpdateExtension").Enabled&&!Find<Button>(extensions,"RemoveExtension").Enabled,"Demo must not run installers");
                        Check(extensions.Controls.Find("ApproveTreePackage",true).Length==0,"Normal mode has no separate tree approval");
                        extensionsList.Items[1].Selected=true;Pump();
                        Find<Button>(extensions,"RefreshExtensions").PerformClick();Pump();
                        Check(extensionsList.Items.Count==3,"Refresh lost extension entries");
                        Capture(extensions,prefix+"extensions.png");extensions.Close();
                    }
                    using(var legacy=new ExtensionsDialog(null,form.Icon,false,
                        spec=>new ExtensionInfo{State=ExtensionState.Unknown},
                        ()=>new ExplorerInfo{Known=false,Status="Требуется проверка"},
                        ()=>new ConversationInfo{State=ConversationState.OtherOwned,Legacy=true,PackageReady=true})){
                        legacy.Show(form);Pump();
                        var entries=Find<ListView>(legacy,"ExtensionList");
                        for(int i=0;i<100&&entries.Items.Count!=4;i++){Pump();Thread.Sleep(20);}
                        Check(entries.Items.Count==4,"Legacy cleanup row must appear only for old registration");
                        entries.Items[3].Selected=true;Pump();
                        Check(!Find<Button>(legacy,"InstallExtension").Visible&&!Find<Button>(legacy,"UpdateExtension").Visible,
                            "Legacy cleanup cannot install or update separate experiment");
                        Check(legacy.Controls.Find("ApproveTreePackage",true).Length==0,"Legacy cleanup uses pinned manifest only");
                        Check(Find<Button>(legacy,"RemoveExtension").Visible,"Legacy remove remains visible");
                        legacy.Close();
                    }
                    // Slow read-only extension probe must not block first paint or closing.
                    using(var gate=new ManualResetEvent(false))
                    using(var started=new ManualResetEvent(false))
                    using(var finished=new ManualResetEvent(false))
                    using(var slow=new ExtensionsDialog(null,form.Icon,false,
                        spec=>{started.Set();try{gate.WaitOne(5000);return new ExtensionInfo{State=ExtensionState.Unknown};}finally{finished.Set();}},
                        ()=>new ExplorerInfo{Known=false,Status="Требуется проверка"},
                        ()=>new ConversationInfo{State=ConversationState.Unverified})){
                        try{
                            var clock=System.Diagnostics.Stopwatch.StartNew();
                            slow.Show(form);Pump();
                            Check(clock.ElapsedMilliseconds<2500,"Slow probe blocked rendering");
                            Check(slow.Visible&&Find<ListView>(slow,"ExtensionList").Items.Count==3,"Immediate placeholders missing");
                            for(int i=0;i<100&&!started.WaitOne(0);i++){Pump();Thread.Sleep(20);}
                            Check(started.WaitOne(0),"Background probe was not scheduled");
                            Check(!Find<Button>(slow,"InstallExtension").Enabled&&!Find<Button>(slow,"RefreshExtensions").Enabled,"Commands available during probe");
                            slow.Close();Pump();Check(!slow.Visible,"Cannot close while reading status");
                        }finally{gate.Set();finished.WaitOne(2000);Pump();}
                    }
                    using(var resetDialog=new ProfileDialog(catalog,false,form.Icon,false,null,0)){
                        resetDialog.Show(form);Pump();CheckAppearanceRows(resetDialog);
                        var style=Find<ComboBox>(resetDialog,"Appearance");var color=Find<ComboBox>(resetDialog,"ColorMode");
                        Check(style.Items.Cast<string>().SequenceEqual(new[]{"Office Tools","Классическое"})&&color.Items.Cast<string>().SequenceEqual(new[]{"Системная","Светлая","Тёмная"}),"Unified appearance labels");
                        if(!SystemInformation.HighContrast){
                            var handle=style.Handle;style.DroppedDown=true;Pump();style.SelectedIndex=1;Pump();
                            Check(style.Handle==handle,"Open dropdown must retain its native handle");
                            style.DroppedDown=false;Pump();Check(resetDialog.ThemeClassic,"Classic preview");CheckAppearanceRows(resetDialog);
                            color.SelectedIndex=2;Pump();Check(resetDialog.ThemeDark,"Dark preview");
                            style.SelectedIndex=0;Pump();Check(!resetDialog.ThemeClassic&&resetDialog.ThemeDark,"Office Tools dark preview");
                            color.SelectedIndex=1;Pump();CheckWindowStyle(resetDialog);CheckAppearanceRows(resetDialog);
                            Check(catalog.Appearance=="OfficeTools"&&catalog.ColorMode=="Light","Preview does not commit catalog");
                        }
                        var animate=Find<CheckBox>(resetDialog,"AnimateWindows");animate.Checked=true;
                        var duration=Find<NumericUpDown>(resetDialog,"AnimationDuration");duration.Value=650;
                        Find<Button>(resetDialog,"ResetSettings").ContextMenuStrip.Items[0].PerformClick();Pump();
                        Check(!animate.Checked&&duration.Value==Catalog.DefaultAnimationDurationMs&&resetDialog.Result.Profiles.Count==catalog.Profiles.Count,"Reset must restore draft without deleting profiles");
                        resetDialog.SelectSection(2);Pump();
                        Find<CheckBox>(resetDialog,"Startup").Checked=true;
                        Find<ComboBox>(resetDialog,"LaunchProfile").SelectedIndex=1;
                        Find<Button>(resetDialog,"ResetSettings").ContextMenuStrip.Items[0].PerformClick();Pump();
                        Check(!resetDialog.Startup&&resetDialog.Result.AutoStartProfileId==null&&resetDialog.Result.LaunchProfileId==null&&resetDialog.Result.Profiles.Count==catalog.Profiles.Count&&catalog.AutoStartProfileId!=null,"Startup reset changed profiles or original");
                        resetDialog.SelectSection(3);Pump();
                        var mainWindow=Find<ComboBox>(resetDialog,"MainOutlookWindow");
                        Check(mainWindow.Enabled&&mainWindow.SelectedIndex==1,"Manual window state available without lifecycle management");
                        mainWindow.SelectedIndex=0;Pump();
                        Check(!resetDialog.Result.MaximizeOutlookOnOpen&&catalog.MaximizeOutlookOnOpen,"Manual window preference is independent draft");
                        Find<Button>(resetDialog,"ResetSettings").ContextMenuStrip.Items[0].PerformClick();Pump();
                        Check(mainWindow.SelectedIndex==1&&resetDialog.Result.MaximizeOutlookOnOpen,"Reset restores manual maximize default");
                        if(SystemInformation.HighContrast)resetDialog.Close();else Find<Button>(resetDialog,"NikaSCaptionClose").PerformClick();Pump();
                        Check(!resetDialog.Visible,"Caption close must still close settings");
                    }
                    using(var profile=new ProfileDialog(catalog,false,form.Icon,false)){
                        profile.Show(form);Pump();CheckWindowStyle(profile);
                        Check(Find<Panel>(profile,"DialogFooter").Visible,"Profile footer missing");CheckFooter(profile,true);
                        var name=Find<TextBox>(profile,"ProfileName");Check(name.Text=="Рабочий","Profile draft missing");
                        Check(profile.CancelButton!=null&&profile.AcceptButton!=null,"Missing keyboard commands");
                        var selector=Find<ComboBox>(profile,"ProfileSelector");var members=Find<CheckedListBox>(profile,"ProfileMembers");var auto=Find<ComboBox>(profile,"AutoStartProfile");
                        Check(selector.Items.Count==2&&auto.SelectedIndex==1&&members.CheckedItems.Count==1,"Profile initial choices");
                        selector.SelectedIndex=1;Pump();Check(members.CheckedItems.Count==2,"Second profile membership");
                        profile.SelectSection(2);Pump();
                        var startup=Find<CheckBox>(profile,"Startup");
                        Check(startup.Visible&&auto.Visible&&!members.Visible&&auto.Bottom<=Find<Label>(profile,"StartupStatus").Top,"Startup page layout");Check(!auto.Enabled,"Disabled startup must be explicit");
                        var launch=Find<ComboBox>(profile,"LaunchProfile");Check(launch.Enabled&&launch.SelectedIndex==0,"Manual launch profile must default to none independently of Windows");launch.SelectedIndex=2;Pump();Check(profile.Result.LaunchProfileId==second.Id,"Manual launch profile not selected");
                        startup.Checked=true;Pump();Check(auto.Enabled,"Enabled startup must allow profile choice");
                        auto.SelectedIndex=2;Pump();Check(profile.Result.AutoStartProfileId==second.Id,"Autostart choice");
                        Capture(profile,prefix+"startup.png");profile.SelectSection(1);Pump();
                        Check(members.Visible&&!startup.Visible&&members.CheckedItems.Count==2,"Separate profile page lost selections");
                        var find=Find<TextBox>(profile,"ProfileSearch");find.Text="MSOffice";Pump();Check(members.Items.Count==1&&members.CheckedItems.Count==1,"Search selected membership");
                        find.Text="not found";Pump();Check(members.Items.Count==0&&profile.Result.Profiles[1].EntryIds.Count==2,"Search keeps hidden selections");find.Clear();Pump();
                        profile.SelectSection(2);Pump();startup.Checked=false;Pump();Check(!auto.Enabled&&profile.Result.AutoStartProfileId==second.Id,"Disabled startup retains choice");startup.Checked=true;Pump();
                        profile.SelectSection(1);Pump();Find<Button>(profile,"NewProfile").PerformClick();Pump();name.Text="Документы";Pump();members.SetItemChecked(4,true);Pump();
                        Check(profile.Result.Profiles.Count==3&&profile.Result.Profiles[2].EntryIds.Contains(catalog.Entries[4].Id),"New profile membership");
                        Check(profile.Result.Profiles[2].Name=="Документы"&&profile.Result.AutoStartProfileId==second.Id,"Rename retains auto choice");
                        var tabs=Find<NikaSSettingsPages>(profile,"SettingsTabs");Check(tabs.TabPages.Cast<TabPage>().Select(t=>t.Text).SequenceEqual(new[]{"Общие","Профили","Автозапуск","Outlook","Компоненты","Расширения","Резервное копирование"}),"Settings sections missing");
                        profile.SelectSection(6);Pump();Check(Find<Button>(profile,"ExportSettings").Visible&&Find<Button>(profile,"ImportSettings").Visible&&Find<Button>(profile,"SettingsRecoveryHistory").Visible,"Backup controls visible");
                        profile.SelectSection(1);Pump();
                        if(!SystemInformation.HighContrast){
                            var strip=Find<NikaSSettingsTabStrip>(profile,"SettingsTabStrip");
                            Check(tabs.DisplayRectangle==tabs.ClientRectangle,"Settings contains a native tab frame");
                            Check(strip.Font.SizeInPoints == 12f, "Settings tab font must be readable");
                            CheckFlatTabs(strip,1);
                            strip.Controls.OfType<NikaSSettingsTabStrip.TabButton>().ElementAt(2).PerformClick();Pump();
                            Check(tabs.SelectedIndex==2,"Flat tab click does not switch settings");
                            CheckFlatTabs(strip,2);
                            tabs.SelectedIndex=1;Pump();
                        }
                        foreach(var page in new[]{0,2,3,4,5,1}){tabs.SelectedIndex=page;Pump();}
                        tabs.SelectedIndex=3;Pump();Check(profile.Controls.Find("ManageOutlook",true).OfType<CheckBox>().Count()==1,"Outlook lifecycle must be configurable in Launcher");var manage=Find<CheckBox>(profile,"ManageOutlook");Check(!manage.Checked,"Outlook management must be explicit");manage.Checked=true;Pump();var startOutlook=Find<CheckBox>(profile,"StartOutlook");Check(startOutlook.Enabled&&!startOutlook.Checked,"Outlook start opt-in");startOutlook.Checked=true;tabs.SelectedIndex=0;Pump();tabs.SelectedIndex=3;Pump();Check(startOutlook.Checked,"Outlook draft not retained");
                        tabs.SelectedIndex=0;Pump();Check(profile.Controls.Find("AnimationDuration",true).OfType<NumericUpDown>().Count()==1,"Animation duration must be adjustable");var duration=Find<NumericUpDown>(profile,"AnimationDuration");Check(!duration.Enabled&&duration.Value==300,"Default duration and disabled state");Find<CheckBox>(profile,"AnimateWindows").Checked=true;Pump();Check(duration.Enabled,"Duration must be editable when animation enabled");duration.Value=650;tabs.SelectedIndex=1;Pump();tabs.SelectedIndex=0;Pump();Check(duration.Value==650&&profile.Result.AnimationDurationMs==650,"Duration survives tab exchange");Find<CheckBox>(profile,"AnimateWindows").Checked=false;Pump();Check(!duration.Enabled&&duration.Value==650,"Disabling animation retains duration");Check(profile.Controls.Find("CloseToolsOnExit",true).Length==0,"Managed shutdown must not be optional");Find<CheckBox>(profile,"AnimateWindows").Checked=true;Capture(profile,prefix+"settings.png");tabs.SelectedIndex=1;Pump();Check(profile.Result.AnimateWindows&&profile.Result.LaunchProfileId==second.Id,"Lifecycle/animation draft lost on tab exchange");
                        Check(name.Text=="Документы"&&members.GetItemChecked(4)&&profile.Result.AutoStartProfileId==second.Id,"Switching settings tabs lost draft");
                        selector.SelectedIndex=0;Pump();Check(members.CheckedItems.Count==1,"Switch preserves membership");
                        CheckProfileLayout(profile);
                        profile.Size=profile.MinimumSize;profile.FitWorkArea();Pump();CheckProfileLayout(profile);CheckFooter(profile,true);if(!SystemInformation.HighContrast)CheckFlatTabs(Find<NikaSSettingsTabStrip>(profile,"SettingsTabStrip"),1);
                        profile.SelectSection(2);Pump();
                        Check(auto.Visible&&launch.Visible&&auto.SelectedIndex==2&&launch.SelectedIndex==2&&startup.Checked,"Startup selections lost at minimum size");
                        profile.SelectSection(1);Pump();
                        Capture(profile,prefix+"profile-small.png");
                        profile.Size=new Size(760,690);profile.FitWorkArea();Pump();CheckProfileLayout(profile);Capture(profile,prefix+"profile.png");selector.SelectedIndex=1;profile.DeleteCurrent();Pump();
                        Check(profile.Result.AutoStartProfileId==null&&profile.Result.LaunchProfileId==null&&profile.Result.Profiles.Count==2&&catalog.Profiles.Count==2&&catalog.AutoStartProfileId==catalog.Profiles[0].Id,"Deletion and draft isolation");
                        profile.Close();
                    }
                    using(var entry=new EntryDialog(catalog.Entries[1],null,false,catalog.Profiles)){
                        entry.Show(form);Pump();CheckWindowStyle(entry);Check(Find<Panel>(entry,"DialogFooter").Visible,"Editor footer missing");
                        Check(Find<CheckedListBox>(entry,"EntryProfiles").CheckedItems.Count==1,"Entry membership");Capture(entry,prefix+"entry.png");entry.Close();
                    }
                    var menu=form.TrayMenuForChecks;Check(menu.Font.Name=="Segoe UI"&&menu.Font.SizeInPoints==10,"Tray font differs from Mail Ticker");
                    Check(menu.Items.OfType<ToolStripSeparator>().Count()==3&&menu.Items.OfType<ToolStripMenuItem>().Any(item=>item.Text=="Настройки…"),"Tray settings and sections missing");
                    menu.Show(form,new Point(40,40));Pump();Capture(menu,prefix+"tray.png");menu.Close();Pump();
                    var openSettings=menu.Items.OfType<ToolStripMenuItem>().Single(x=>x.Text=="Настройки…");
                    Check(menu.Items[0].Text=="Открыть Outlook"&&!menu.Items.OfType<ToolStripMenuItem>().Any(x=>x.Text.StartsWith("Расширения")||x.Text.StartsWith("Компоненты")),"Unexpected tray actions");
                    var openMain=menu.Items.OfType<ToolStripMenuItem>().Single(x=>x.Text=="Открыть Launcher");
                    form.Hide();Pump();openSettings.PerformClick();Pump();
                    var detached=form.SettingsForChecks;Check(detached!=null&&detached.Visible&&!form.Visible&&detached.Owner==null,"Settings exposed the main form");WaitForPresentation(detached);Check(detached.PresentationCount==1,"Settings prepared presentation missing");
                    openSettings.PerformClick();Pump();Check(ReferenceEquals(detached,form.SettingsForChecks),"Duplicate settings window");
                    for(int i=0;i<20&&!Find<Label>(detached,"RuntimeInfo").Text.Contains("Демонстрационный режим");i++){Pump();Thread.Sleep(10);}
                    Check(Find<Label>(detached,"OutlookInfo").Text.Contains("Демонстрационный режим")&&Find<Label>(detached,"RuntimeInfo").Text.Contains("Демонстрационный режим"),"Hidden settings diagnostics were not warmed");
                    detached.SelectSection(5);Pump();var openExtensions=Find<Button>(detached,"ExtensionsButton");
                    openExtensions.PerformClick();Pump();var ext=form.ExtensionsForChecks;
                    Check(ext!=null&&ext.Visible&&!form.Visible&&ext.Owner==null,"Extensions exposed the main form");WaitForPresentation(ext);Check(ext.PresentationCount==1,"Extensions prepared presentation missing");
                    openExtensions.PerformClick();Pump();Check(ReferenceEquals(ext,form.ExtensionsForChecks),"Duplicate extensions window");
                    Find<Button>(ext,"CloseExtensions").PerformClick();Pump();Check(ReferenceEquals(ext,form.ExtensionsForChecks)&&!ext.Visible&&!form.Visible,"Closing extensions must hide without exposing main");
                    openExtensions.PerformClick();Pump();Check(ReferenceEquals(ext,form.ExtensionsForChecks)&&ext.Visible,"Repeated open recreated extension window");WaitForPresentation(ext);Check(ext.PresentationCount==2,"Reopened extension skipped prepared presentation");
                    Find<Button>(ext,"CloseExtensions").PerformClick();Pump();
                    Find<Button>(detached,"CancelSettings").PerformClick();Pump();Check(form.SettingsForChecks==null&&!form.Visible,"Closing settings exposed main");
                    openMain.PerformClick();Pump();Cards(cards,3);Check(form.Visible,"Main could not reopen");
                    int renderCount=form.RenderCountForChecks;var firstCard=cards.Controls[0];
                    form.Hide();var watch=System.Diagnostics.Stopwatch.StartNew();openMain.PerformClick();WaitForPresentation(form);watch.Stop();
                    Check(ReferenceEquals(firstCard,cards.Controls[0])&&renderCount==form.RenderCountForChecks,"Warm reveal rebuilt unchanged cards");
                    Console.WriteLine("Warm main reveal with unchanged controls: "+watch.ElapsedMilliseconds+" ms (CI only)");
                    toggle.PerformClick();Pump();Walk(form).OfType<Button>().Single(b=>b.Text=="MSOffice").PerformClick();Pump();
                    form.Hide();openMain.PerformClick();Pump();Check(list.Visible&&list.Items.Count==3,"Reopen must reset category without resetting view");
                    toggle.PerformClick();Pump();
                    // Fade can be cancelled by hiding and a later presentation must not inherit stale callbacks.
                    using(var animated=new ProfileDialog(catalog,false,form.Icon,false)){
                        animated.ShowPrepared(true);Check(animated.PresentationCount==1,"Animation presentation not prepared");
                        animated.Hide();Pump();Check(!animated.IsPresentationPending&&Math.Abs(animated.Opacity-1)<0.001,"Hide left stale fade/opacity");
                        var fadeClock=System.Diagnostics.Stopwatch.StartNew();animated.ShowPrepared(true,650);WaitForPresentation(animated);if(!SystemInformation.HighContrast&&SystemInformation.IsMenuAnimationEnabled)Check(fadeClock.ElapsedMilliseconds>=600,"Configured fade duration ignored");Check(animated.PresentationCount==2,"Animated repeat not prepared");
                        animated.Hide();animated.ShowPrepared(false);WaitForPresentation(animated);Check(animated.PresentationCount==3,"Nonanimated repeat not prepared");animated.Close();
                    }
                    form.Close();
                }
                // Reverse the catalog: Office Tools must still be checked before hidden categories.
                var priorityCatalog=catalog.Copy();priorityCatalog.Entries.Reverse();
                using(var checkedFirst=new ManualResetEvent(false))
                using(var releaseProbe=new ManualResetEvent(false))
                using(var signal=new EventWaitHandle(false,EventResetMode.AutoReset)){
                    string firstCategory=null;int count=0;
                    using(var priority=new Launcher(signal,false,priorityCatalog,e=>{
                        if(Interlocked.Increment(ref count)==1){firstCategory=e.Category;checkedFirst.Set();releaseProbe.WaitOne(3000);}
                        return "Готово";
                    })){
                        try{priority.Show();Pump();for(int i=0;i<100&&!checkedFirst.WaitOne(0);i++){Pump();Thread.Sleep(20);}Check(checkedFirst.WaitOne(0)&&firstCategory=="Office Tools","Background priority ignored visible category");
                            Check(priority.Visible,"Slow app probe blocked main window");}
                        finally{releaseProbe.Set();priority.Close();Pump();}
                    }
                }
                Console.WriteLine("Real WinForms window: cards, owned artwork, search, filters, table, resizing and Mail Ticker header/background parity passed.");return 0;
            }catch(Exception ex){Console.Error.WriteLine(ex);return 1;}
        }
    }
}


