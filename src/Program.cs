using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeTools {
    static class Program {
        [STAThread] static void Main(string[] args) {
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            string id="Local\\OfficeLauncher."+WindowsIdentity.GetCurrent().User.Value;
            bool first;
            using(var mutex=new Mutex(true,id,out first))
            using(var reveal=new EventWaitHandle(false,EventResetMode.AutoReset,id+".Reveal")) {
                if(!first) {reveal.Set();return;}
                try {
                    OfficeTools.Layout.Ensure(OfficeTools.Layout.Root);
                    if(!SettingsBackupUi.ApplyPending())return;
                    using(var form=new Launcher(reveal,args.Contains("--minimized")))
                    using(var context=new ApplicationContext()){
                        form.FormClosed+=(s,e)=>context.ExitThread();
                        EventHandler start=null;
                        start=(s,e)=>{Application.Idle-=start;form.StartInBackground();};
                        Application.Idle+=start;
                        try{Application.Run(context);}finally{Application.Idle-=start;}
                    }
                } catch(Exception ex) {MessageBox.Show(ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);}
                finally {mutex.ReleaseMutex();}
            }
        }
    }
    sealed class Launcher:NikaSWindow {
        Catalog catalog; readonly ListView list=new ListView(); readonly TextBox search=new TextBox();
        readonly FlowLayoutPanel cards=new FlowLayoutPanel(); readonly Label status=new Label();
        readonly NotifyIcon tray=new NotifyIcon(); readonly System.Windows.Forms.Timer signal=new System.Windows.Forms.Timer();
        readonly EventWaitHandle reveal; EventWaitHandle openOutlookRequest; ManagedCommands managedCommands; bool exit; bool minimized; bool profileRunning; bool disposed; bool refreshing; bool tableMode; bool startupConfigured; bool profileEditing; bool backgroundStarted;
        readonly string file=Store.CatalogPath;
        readonly Icon brandIcon=Brand.Load("launcher",32);
        readonly Icon trayIcon=Brand.Load("launcher",32);
        readonly ContextMenuStrip cardMenu=new ContextMenuStrip(), actionsMenu=new ContextMenuStrip();
        readonly List<Button> filters=new List<Button>();
        readonly ContextMenuStrip trayMenu=new ContextMenuStrip();
        readonly ToolStripMenuItem trayProfiles=new ToolStripMenuItem("Запустить профиль"), actionProfiles=new ToolStripMenuItem("Запустить профиль");
        readonly Font menuFont=new Font("Segoe UI",10f);
        readonly bool isDemo;
        readonly Func<Entry,string> readStatus;
        ProfileDialog settingsWindow;
        ExtensionsDialog extensionsWindow;
        bool importing,discovering,probeRunning,runtimeRunning,navigating,exitRequested;
        readonly List<OwnedTool> ownedTools=new List<OwnedTool>();
        readonly System.Windows.Forms.Timer probeTimer=new System.Windows.Forms.Timer{Interval=120};
        readonly System.Windows.Forms.Timer warmTimer=new System.Windows.Forms.Timer{Interval=500};
        readonly System.Windows.Forms.Timer outlookTimer=new System.Windows.Forms.Timer{Interval=3000};
        readonly ToolStripMenuItem outlookState=new ToolStripMenuItem("Outlook: управление выключено"){Enabled=false};
        readonly ToolStripMenuItem outlookPause=new ToolStripMenuItem("Пауза удержания Outlook"){Enabled=false};
        OutlookManager outlookManager;bool outlookBusy,outlookOpenPending;string[] profileRequiredClients=new string[0];
        Catalog renderedCatalog,menuCatalog;
        string renderedKey;
        int renderCount;
        readonly HashSet<string> forceArtwork=new HashSet<string>();
        int launchInFlight;
        readonly HashSet<string> pending=new HashSet<string>();
        readonly Dictionary<string,AppProbe> cache=new Dictionary<string,AppProbe>();
        string runtimeCaption="Проверяется Desktop Runtime 10 x64";
        sealed class AppProbe:IDisposable{
            internal string Key,State; internal Bitmap Image; internal int Size; internal DateTime Checked;
            public void Dispose(){if(Image!=null){Image.Dispose();Image=null;}}
        }
        Button viewButton;
        string filter="Office Tools", selectedId;
        int page=0;
        const int PageSize=60;
        readonly Button prevPage=new Button{Text="‹",AutoSize=true,AccessibleName="Предыдущая страница"}, nextPage=new Button{Text="›",AutoSize=true,AccessibleName="Следующая страница"};
        readonly Label pageLabel=new Label{AutoSize=true,TextAlign=ContentAlignment.MiddleLeft,Margin=new Padding(8,10,8,0)};
        public Launcher(EventWaitHandle reveal,bool minimized,Catalog demo=null,Func<Entry,string> readStatus=null) {
            this.readStatus=readStatus??new Func<Entry,string>(SafeStatus);
            this.reveal=reveal;this.minimized=minimized;isDemo=demo!=null;
            SuspendLayout();
            startupConfigured=!isDemo&&ReadStartup();
            tableMode=!isDemo&&ReadViewMode();
            Text="Office Tools Launcher"; Icon=brandIcon; Size=new Size(880,620); MinimumSize=new Size(650,430); AutoScaleMode=AutoScaleMode.Dpi; StartPosition=FormStartPosition.CenterScreen; Brand.FormStyle(this);
            try {catalog=demo??Store.Load(file);
                string legacy=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OfficeTools","Catalog","catalog.json");
                if(demo==null&&!File.Exists(file)&&File.Exists(legacy))MessageBox.Show("Найден старый каталог beta001. Он сохранён без изменений; перенос выполняется отдельно.","Office Launcher");} catch(Exception ex) {
                MessageBox.Show("Каталог не загружен. Исходный файл сохранён. "+ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);throw;
            }
            LauncherAppearance.Style=catalog.Appearance;LauncherAppearance.Mode=catalog.ColorMode;
            var root=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(24)};
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var header=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,12)};
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var heading=new Label{Text="Рабочее пространство",Font=new Font("Segoe UI Semibold",14F),AutoSize=true,Dock=DockStyle.Fill,Margin=new Padding(0,7,0,0)};
            header.Controls.Add(heading,0,0);
            var commands=new FlowLayoutPanel{AutoSize=true,WrapContents=false,Margin=Padding.Empty,Anchor=AnchorStyles.Right|AnchorStyles.Top};
            var add=AddButton(commands,"+ Добавить",()=>Add(null));var more=AddButton(commands,"⋯",()=>{});more.AccessibleName="Дополнительные команды";more.MinimumSize=new Size(46,34);more.Click+=(sender,args)=>actionsMenu.Show(more,new Point(0,more.Height));header.Controls.Add(commands,1,0);
            root.Controls.Add(header,0,0);
            var searchRow=new TableLayoutPanel{AutoSize=true,Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,12)};
            searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            searchRow.Controls.Add(new Label{Text="Поиск приложений",AutoSize=true,Margin=new Padding(0,6,12,0)},0,0);
            search.Name="ApplicationSearch";search.Dock=DockStyle.Fill;search.AccessibleName="Поиск приложений";search.Margin=new Padding(0,2,0,2);searchRow.Controls.Add(search,1,0);root.Controls.Add(searchRow,0,1);
            var tabs=new FlowLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Anchor=AnchorStyles.Left,WrapContents=false,Margin=Padding.Empty};
            foreach(string label in new[]{"Все","Office Tools","MSOffice","Внешние"}){var key=label;var tab=new NikaSSettingsTabStrip.TabButton{Text=key,Tag=key};tab.Click+=(s,e)=>{filter=key;page=0;StyleTabs();QueueVisible();RefreshItems();};tabs.Controls.Add(tab);filters.Add(tab);}
            var tabBar=new TableLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,12)};tabBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tabBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));tabBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tabs.Name="LauncherFilterStrip";tabs.Margin=Padding.Empty;tabBar.Controls.Add(tabs,0,0);
            tabBar.Paint+=(s,e)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(ThemeBorder))e.Graphics.DrawLine(pen,0,tabBar.ClientSize.Height-1,tabBar.ClientSize.Width-1,tabBar.ClientSize.Height-1);};
            var viewBar=new FlowLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=false,Anchor=AnchorStyles.Right,Margin=Padding.Empty};
            viewButton=AddButton(viewBar,tableMode?"Карточки":"Таблица",()=>SwitchView());viewButton.Name="ViewToggle";tabBar.Controls.Add(viewBar,1,0);root.Controls.Add(tabBar,0,2);
            var content=new Panel{Dock=DockStyle.Fill,Margin=new Padding(0)};
            cards.Name="ApplicationCards";cards.Dock=DockStyle.Fill;cards.AutoScroll=true;cards.WrapContents=true;cards.FlowDirection=FlowDirection.LeftToRight;cards.Padding=new Padding(0);cards.Margin=new Padding(0);cards.AllowDrop=true;
            list.Name="ApplicationTable";list.Dock=DockStyle.Fill;list.View=View.Details;list.FullRowSelect=true;list.MultiSelect=false;list.HideSelection=false;list.AllowDrop=true;
            list.Columns.Add("Приложение",210);list.Columns.Add("Категория",120);list.Columns.Add("Тип",100);list.Columns.Add("Состояние",245);list.Columns.Add("Профили",75);
            list.DoubleClick+=(sender,args)=>LaunchSelected();list.KeyDown+=(sender,args)=>{if(args.KeyCode==Keys.Enter){LaunchSelected();args.Handled=true;}};
            list.SelectedIndexChanged+=(sender,args)=>{if(!refreshing&&list.SelectedItems.Count>0)selectedId=((Entry)list.SelectedItems[0].Tag).Id;};
            foreach(Control drop in new Control[]{cards,list}){drop.DragEnter+=(sender,args)=>{if(args.Data.GetDataPresent(DataFormats.FileDrop))args.Effect=DragDropEffects.Copy;};drop.DragDrop+=(sender,args)=>{var paths=(string[])args.Data.GetData(DataFormats.FileDrop);foreach(var path in paths.Take(20))Add(path);};}
            content.Controls.Add(list);content.Controls.Add(cards);list.Visible=tableMode;cards.Visible=!tableMode;if(tableMode)list.BringToFront();else cards.BringToFront();root.Controls.Add(content,0,3);
            var footer=new TableLayoutPanel{Name="LauncherFooter",Dock=DockStyle.Fill,AutoSize=true,ColumnCount=1,RowCount=2,Margin=new Padding(0,8,0,0)};footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));footer.Controls.Add(DialogChrome.VersionLabel("LauncherVersion",false),0,0);
            var foot=new FlowLayoutPanel{Name="LauncherCommandBar",Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=Padding.Empty,Padding=Padding.Empty};
            footer.Paint+=(s,e)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(ThemeBorder))e.Graphics.DrawLine(pen,0,0,footer.ClientSize.Width-1,0);};
            status.AutoSize=true;status.Margin=new Padding(0,10,12,0);foot.Controls.Add(status);foot.Controls.Add(prevPage);foot.Controls.Add(pageLabel);foot.Controls.Add(nextPage);footer.Controls.Add(foot,0,1);root.Controls.Add(footer,0,4);Controls.Add(root);
            prevPage.Click+=(sender,args)=>{if(page>0){page--;RefreshItems();}};nextPage.Click+=(sender,args)=>{page++;RefreshItems();};
            cardMenu.Items.Add("Запустить",null,(sender,args)=>LaunchSelected());cardMenu.Items.Add("Изменить",null,(sender,args)=>Edit());cardMenu.Items.Add("Удалить запись",null,(sender,args)=>Remove());
            cardMenu.Opening+=(sender,args)=>{if(cardMenu.SourceControl is Button && cardMenu.SourceControl.Tag is Entry)selectedId=((Entry)cardMenu.SourceControl.Tag).Id;foreach(ToolStripItem item in cardMenu.Items)item.Enabled=Selected()!=null;};
            list.ContextMenuStrip=cardMenu;
            actionsMenu.Items.Add("Импорт portable",null,(sender,args)=>Import());actionsMenu.Items.Add("Изменить запись",null,(sender,args)=>Edit());actionsMenu.Items.Add("Удалить запись",null,(sender,args)=>Remove());actionsMenu.Items.Add("Настройки…",null,(sender,args)=>ProfileSettings());actionsMenu.Items.Add(actionProfiles);
            actionsMenu.Items.Add(new ToolStripSeparator());actionsMenu.Items.Add("Обновить список",null,(sender,args)=>RefreshCatalog());
            actionsMenu.Opening+=(sender,args)=>{actionsMenu.Items[1].Enabled=Selected()!=null;actionsMenu.Items[2].Enabled=Selected()!=null;};
            Brand.Apply(this);Brand.ButtonStyle(add,true);StyleTabs();
            foreach(var menu in new[]{cardMenu,actionsMenu,trayMenu}){menu.Font=menuFont;menu.ShowImageMargin=true;}
            trayMenu.Items.Add("Открыть Outlook",null,async(s,e)=>await OpenOutlook()).Font=new Font(menuFont,FontStyle.Bold);
            trayMenu.Items.Add("Открыть Launcher",null,(sender,args)=>Reveal());
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add(trayProfiles);
            trayMenu.Items.Add(outlookPause);trayMenu.Items.Add(outlookState);
            outlookPause.Click+=(s,e)=>{if(outlookManager!=null&&!outlookBusy&&!outlookOpenPending){outlookManager.TogglePause();UpdateOutlookMenu(outlookManager.Paused?"Удержание Outlook приостановлено":"Удержание Outlook возобновлено");}};
            outlookTimer.Tick+=async(s,e)=>await OutlookTick();
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add("Обновить",null,(sender,args)=>RefreshCatalog());
            trayMenu.Items.Add("Настройки…",null,(sender,args)=>ProfileSettings());
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add("Выход",null,(sender,args)=>RequestExit());
            search.TextChanged+=(sender,args)=>{if(navigating)return;page=0;QueueVisible();RefreshItems();};
            DpiChanged+=(sender,args)=>{QueueAll();RefreshItems();};
            InitializeNikaSChrome();ApplyLauncherAppearance();
            if(demo==null){
                RememberPlacement("launcher-window.txt");
                tray.Icon=trayIcon;tray.Text="Office Tools Launcher "+Brand.Version;tray.ContextMenuStrip=trayMenu;tray.Visible=true;tray.DoubleClick+=(sender,args)=>Reveal();
                var requestSecurity=new System.Security.AccessControl.EventWaitHandleSecurity();
                using(var user=WindowsIdentity.GetCurrent()){
                    requestSecurity.AddAccessRule(new System.Security.AccessControl.EventWaitHandleAccessRule(user.User,System.Security.AccessControl.EventWaitHandleRights.FullControl,System.Security.AccessControl.AccessControlType.Allow));
                    bool created;openOutlookRequest=new EventWaitHandle(false,EventResetMode.AutoReset,@"Local\OfficeLauncher.OpenOutlook.v1."+user.User.Value,out created,requestSecurity);
                }
                signal.Interval=500;signal.Tick+=async(sender,args)=>{if(reveal.WaitOne(0))Reveal();if(openOutlookRequest.WaitOne(0))await OpenOutlook();};signal.Start();
                FormClosing+=(sender,args)=>{if(!exit&&args.CloseReason==CloseReason.UserClosing){args.Cancel=true;Hide();SavePlacement(false);}};

            }
            probeTimer.Tick+=(sender,args)=>{probeTimer.Stop();StartProbes();};
            warmTimer.Tick+=(sender,args)=>{warmTimer.Stop();if(!disposed&&!isDemo&&extensionsWindow==null)PrepareExtensions();};
            if(isDemo)Shown+=(sender,args)=>StartInBackground();
            QueueAll();ResumeLayout(true);RefreshItems();
        }
        protected override void OnAppearanceApplied(){
            foreach(var menu in new[]{cardMenu,actionsMenu,trayMenu})Brand.ApplyMenu(menu,ThemeDark);
        }
        internal void StartInBackground(){
            if(backgroundStarted||disposed)return;backgroundStarted=true;
            var handle=Handle; // create hidden UI-thread handle without calling Show
            QueueAll();ScheduleProbes();RefreshRuntime();
            if(!isDemo){
                managedCommands=new ManagedCommands(fields=>PostUi(()=>HandleManagedCommand(fields)));
                string outlookStatus;outlookManager=OutlookManager.TryAcquire(catalog,out outlookStatus);UpdateOutlookMenu(outlookStatus);
                if(outlookManager!=null)outlookTimer.Start();
                var id=catalog.StartupProfile(minimized,startupConfigured);if(id!=null)RunProfile(id,true);DiscoverAsync();warmTimer.Start();
            }
        }
        Button AddButton(FlowLayoutPanel p,string name,Action action){var b=new NikaSSettingsButton{Text=name,AutoSize=true};b.Click+=(sender,args)=>action();p.Controls.Add(b);return b;}
        int Px(int logical){return Math.Max(1,(int)Math.Round(logical*DeviceDpi/96.0));}
        void StyleTabs(){foreach(var tab in filters){var selected=String.Equals((string)tab.Tag,filter);if(tab is NikaSSettingsTabStrip.TabButton styled){styled.Selected=selected;styled.TabStop=true;styled.Invalidate();}tab.AccessibleName=tab.Text+(selected?" (выбрано)":"");}}
        static void ActivateWindow(Form window){
            if(window.WindowState==FormWindowState.Minimized)window.WindowState=FormWindowState.Normal;
            window.Activate();window.BringToFront();
        }
        internal bool CanMutateExtensions()=>!exitRequested&&!profileRunning&&launchInFlight==0&&!outlookBusy&&!outlookOpenPending;
        internal bool CanStartOutlook()=>!exitRequested&&(extensionsWindow==null||!extensionsWindow.OperationInProgress);
        ExtensionsDialog PrepareExtensions(){
            if(extensionsWindow!=null&&!extensionsWindow.IsDisposed)return extensionsWindow;
            var dialog=new ExtensionsDialog(isDemo?null:Store.Root,brandIcon,isDemo,allowMutation:CanMutateExtensions,keepAlive:true);
            extensionsWindow=dialog;
            dialog.FormClosed+=(s,e)=>{if(ReferenceEquals(extensionsWindow,dialog))extensionsWindow=null;};
            if(dialog.StartPosition!=FormStartPosition.Manual)dialog.StartPosition=FormStartPosition.CenterScreen;
            // Prepare the native top-level handle while hidden; first show is never a rebuild.
            var handle=dialog.Handle;dialog.PerformLayout();
            return dialog;
        }
        void Extensions(){
            var dialog=PrepareExtensions();if(!dialog.Visible)dialog.ShowPrepared(catalog.AnimateWindows,catalog.AnimationDurationMs);ActivateWindow(dialog);
        }
        internal ContextMenuStrip TrayMenuForChecks {get{return trayMenu;}}
        internal ProfileDialog SettingsForChecks=>settingsWindow;
        internal int RenderCountForChecks=>renderCount;
        internal ExtensionsDialog ExtensionsForChecks=>extensionsWindow;
        static string ViewPath=>Path.Combine(Store.Root,"Config","Launcher","view-mode.txt");
        static bool ReadViewMode(){try{return File.ReadAllText(ViewPath).Trim()=="table";}catch(Exception ex) when(ex is IOException||ex is UnauthorizedAccessException||ex is System.Security.SecurityException){return false;}}
        void SaveViewMode(){
            if(isDemo)return;
            try{
                string path=ViewPath,temp=path+".tmp";File.WriteAllText(temp,tableMode?"table":"cards");
                if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
            }catch(Exception ex) when(ex is IOException||ex is UnauthorizedAccessException||ex is System.Security.SecurityException){status.Text="Не удалось сохранить вид: "+ex.Message;}
        }
        void SwitchView(){tableMode=!tableMode;list.Visible=tableMode;cards.Visible=!tableMode;if(tableMode)list.BringToFront();else cards.BringToFront();viewButton.Text=tableMode?"Карточки":"Таблица";RefreshItems();SaveViewMode();}
        void Reveal(){
            navigating=true;
            try{if(filter!="Office Tools"){filter="Office Tools";StyleTabs();}page=0;selectedId=null;if(search.Text.Length>0)search.Clear();}
            finally{navigating=false;}
            // Build changed content before showing the window; identical views retain every control.
            QueueAll();RefreshItems();
            if(WindowState==FormWindowState.Minimized)WindowState=FormWindowState.Normal;
            ShowPrepared(catalog.AnimateWindows,catalog.AnimationDurationMs);Activate();ScheduleProbes();RefreshRuntime();DiscoverAsync();
        }
        void RefreshCatalog(){QueueAll(true);if(Visible)RefreshItems();ScheduleProbes();RefreshRuntime();DiscoverAsync();}
        void DiscoverAsync(){
            if(isDemo||profileEditing||importing||discovering||disposed||!IsHandleCreated)return;
            discovering=true;var origin=catalog;var snapshot=origin.Copy();
            Task.Run(()=>{
                Catalog next=null;string error=null;
                try{
                    var added=AppDiscovery.FindNew(Store.Root,snapshot.Entries);
                    added.AddRange(OfficeDiscovery.FindNew(Store.Root,snapshot.Entries.Concat(added)));
                    snapshot.Entries.AddRange(added);
                    bool presetsChanged=ProfilePresets.Ensure(Store.Root,snapshot);
                    if(added.Count!=0||presetsChanged)next=snapshot;
                }catch(Exception ex){error=ex.Message;}
                PostUi(()=>{
                    try{
                        if(disposed||IsDisposed)return;
                        if(error!=null){status.Text="Не удалось обновить каталог: "+error;return;}
                        if(profileEditing||importing||!ReferenceEquals(origin,catalog)||next==null)return;
                        Store.Save(file,next);catalog=next;QueueAll();
                        if(Visible)RefreshItems();else RebuildProfileMenus();
                    }catch(Exception ex){if(!disposed)status.Text="Не удалось обновить каталог: "+ex.Message;}
                    finally{discovering=false;if(!disposed)ScheduleProbes();}
                });
            });
        }
        void UpdateOutlookMenu(string state=null){
            if(disposed||IsDisposed)return;
            if(state!=null){
                outlookState.ToolTipText=state;
                string text=state.Replace('\r',' ').Replace('\n',' ');
                outlookState.Text=text.Length>115?text.Substring(0,112)+"…":text;
            }
            outlookPause.Text=outlookManager?.PauseCaption??"Пауза удержания Outlook";
            outlookPause.Enabled=outlookManager!=null&&!outlookBusy&&!outlookOpenPending&&!exitRequested;
        }
        async Task OutlookTick(){
            if(outlookManager==null||outlookBusy||outlookOpenPending||!CanStartOutlook()||profileRunning||launchInFlight!=0)return;
            outlookBusy=true;UpdateOutlookMenu();
            try{
                var tools=ownedTools.ToArray();var required=profileRequiredClients.ToArray();
                var state=await Task.Run(()=>OutlookManager.ClientsReady(tools,required)?outlookManager.Tick():"Outlook: ожидание готовности Agenda/Ticker");
                UpdateOutlookMenu(state);
            }
            catch(Exception ex){UpdateOutlookMenu("Outlook: "+ex.Message);}
            finally{outlookBusy=false;UpdateOutlookMenu();}
        }
        async Task OpenOutlook(bool manual=true){
            if(isDemo||outlookOpenPending)return;
            if(!CanStartOutlook()){if(extensionsWindow!=null&&extensionsWindow.OperationInProgress)ActivateWindow(extensionsWindow);return;}
            outlookOpenPending=true;UpdateOutlookMenu();
            bool acquired=false;
            try{
                var wait=System.Diagnostics.Stopwatch.StartNew();
                while(outlookBusy&&wait.ElapsedMilliseconds<5000)await Task.Delay(100);
                if(outlookBusy||disposed||!CanStartOutlook()){UpdateOutlookMenu("Outlook: другая операция ещё выполняется");return;}
                outlookBusy=true;acquired=true;UpdateOutlookMenu("Outlook: открытие главного окна");
                bool maximize=manual&&catalog.MaximizeOutlookOnOpen;
                var state=await Task.Run(()=>{
                    if(outlookManager!=null){
                        return outlookManager.Open(maximize);
                    }
                    using(var process=new OutlookLifecycle().Launch(true,false,maximize)){}return "Outlook: команда открытия передана";
                });
                UpdateOutlookMenu(catalog.ManageOutlook&&outlookManager==null?state+"; автоматическое управление не активировано (перезапустите Launcher и Tools)":state);
            }
            catch(Exception ex){if(!disposed)MessageBox.Show(ex.Message,"Office Launcher");UpdateOutlookMenu("Outlook: "+ex.Message);}
            finally{if(acquired)outlookBusy=false;outlookOpenPending=false;UpdateOutlookMenu();}
        }
        async void RequestExit(){
            if(exitRequested)return;
            if(extensionsWindow!=null&&extensionsWindow.OperationInProgress){
                ActivateWindow(extensionsWindow);MessageBox.Show(extensionsWindow,"Дождитесь завершения операции над расширением.","Office Launcher");return;
            }
            if(importing||profileRunning||launchInFlight!=0||outlookBusy||outlookOpenPending){MessageBox.Show("Дождитесь завершения запуска или импорта.","Office Launcher");return;}
            if(settingsWindow!=null&&!settingsWindow.IsDisposed&&MessageBox.Show(settingsWindow,"Закрыть Launcher? Несохранённые настройки будут отменены.","Office Launcher",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;
            exitRequested=true;outlookTimer.Stop();
            if(ownedTools.Count>0){
                var tools=ownedTools.ToArray();
                var outcomes=await Task.WhenAll(tools.Select(tool=>Task.Run(()=>tool.RequestClose()?null:tool.Name)));
                var remaining=outcomes.Where(name=>name!=null).Distinct().ToArray();
                if(disposed)return;
                if(remaining.Length>0)MessageBox.Show("Не подтвердили штатное завершение и оставлены запущенными (проверьте совместимость версий): "+String.Join(", ",remaining)+". Закройте их вручную при необходимости.","Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Information);
            }
            if(outlookManager!=null){try{var warning=await Task.Run(()=>outlookManager.Close());if(!String.IsNullOrEmpty(warning))MessageBox.Show(warning,"Office Launcher");}catch(Exception ex){MessageBox.Show("Outlook оставлен запущенным: "+ex.Message,"Office Launcher");}}
            exit=true;settingsWindow?.Close();extensionsWindow?.CloseForExit();Close();
        }
        string Fingerprint(Entry e)=>e.Id+"|"+e.Kind+"|"+e.Target+"|"+e.Runtime+"|"+e.Category+"|"+e.Name;
        bool NeedsProbe(Entry e){var p=Cached(e);return p==null||p.Size!=Px(50)||DateTime.UtcNow-p.Checked>TimeSpan.FromSeconds(60);}
        void QueueAll(bool force=false){foreach(var e in catalog.Entries){if(force||NeedsProbe(e))pending.Add(e.Id);if(force)forceArtwork.Add(e.Id);}PruneCache();}
        void QueueVisible(){foreach(var e in catalog.Entries.Where(Matches))if(NeedsProbe(e))pending.Add(e.Id);}
        void ScheduleProbes(){if(!disposed&&!exitRequested&&!probeRunning&&pending.Count>0&&!probeTimer.Enabled)probeTimer.Start();}
        void PruneCache(){
            var ids=new HashSet<string>(catalog.Entries.Select(e=>e.Id));
            pending.RemoveWhere(id=>!ids.Contains(id));forceArtwork.RemoveWhere(id=>!ids.Contains(id));
            foreach(var id in cache.Keys.Where(id=>!ids.Contains(id)).ToArray()){cache[id].Dispose();cache.Remove(id);}
        }
        AppProbe Cached(Entry e){AppProbe p;return cache.TryGetValue(e.Id,out p)&&p.Key==Fingerprint(e)?p:null;}
        string CachedStatus(Entry e)=>Cached(e)?.State??"Проверяется…";
        Bitmap CachedArtwork(Entry e){var p=Cached(e);int size=Px(50);return p!=null&&p.Image!=null&&p.Size==size?new Bitmap(p.Image):Brand.Artwork(Brand.Key(e),size);}
        // Worker continuations never touch WinForms controls directly. The handle can disappear
        // while a probe is running; discard the result instead of reviving a closed window.
        bool PostUi(Action apply){
            if(disposed||IsDisposed||!IsHandleCreated)return false;
            try{BeginInvoke(apply);return true;}
            catch(InvalidOperationException){return false;}
        }
        void StartProbes(){
            if(probeRunning||disposed||exitRequested||!IsHandleCreated)return;
            var e=catalog.Entries.FirstOrDefault(x=>pending.Contains(x.Id)&&Matches(x))??
                catalog.Entries.FirstOrDefault(x=>pending.Contains(x.Id));
            if(e==null)return;
            probeRunning=true;pending.Remove(e.Id);string key=Fingerprint(e);int size=Px(50);var oldProbe=Cached(e);bool needImage=forceArtwork.Remove(e.Id)||oldProbe==null||oldProbe.Image==null||oldProbe.Size!=size;
            Task.Run(()=>{
                var result=new AppProbe{Key=key,Size=size,Checked=DateTime.UtcNow};
                try{result.State=readStatus(e);}catch{result.State="Неизвестно";}
                if(needImage)try{result.Image=Brand.EntryArtwork(e,size);}catch(Exception){}
                if(!PostUi(()=>FinishProbe(e.Id,key,result)))result.Dispose();
            });
        }
        void FinishProbe(string id,string key,AppProbe result){
            try{
                if(disposed||IsDisposed){result.Dispose();return;}
                var current=catalog.Entries.FirstOrDefault(x=>x.Id==id);
                if(current==null||Fingerprint(current)!=key){result.Dispose();return;}
                AppProbe previous;bool changedArtwork=result.Image!=null;
                if(cache.TryGetValue(id,out previous)){if(!changedArtwork&&previous.Key==key&&previous.Size==result.Size){result.Image=previous.Image;previous.Image=null;}previous.Dispose();}
                cache[id]=result;
                if(!Visible||!Matches(current))return;
                foreach(var card in cards.Controls.OfType<LauncherCard>().Where(c=>c.Tag is Entry tagged&&tagged.Id==id).ToArray()){
                    card.SetState(result.State);if(changedArtwork){var old=card.Image;card.Image=CachedArtwork(current);old?.Dispose();}
                }
                foreach(ListViewItem row in list.Items)if(row.Tag is Entry tagged&&tagged.Id==id)row.SubItems[3].Text=result.State;
            }finally{probeRunning=false;if(!disposed&&!IsDisposed)ScheduleProbes();}
        }
        void RefreshRuntime(){
            if(runtimeRunning||disposed||!IsHandleCreated)return;runtimeRunning=true;
            Task.Run(()=>{
                string caption;
                try{var rt=RuntimeLocator.Current();caption=rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption;}
                catch{caption="Runtime: состояние неизвестно";}
                PostUi(()=>{runtimeRunning=false;if(disposed||IsDisposed)return;runtimeCaption=caption;if(Visible)UpdateFooter();});
            });
        }
        void UpdateFooter(){status.Text=catalog.Entries.Count(Matches)+" из "+catalog.Entries.Count+" приложений • "+runtimeCaption;}
        Entry Selected(){return catalog.Entries.FirstOrDefault(e=>e.Id==selectedId);}
        void ReloadCategories(){page=0;}
        bool Matches(Entry e){bool own=String.Equals(e.Category,"Office Tools",StringComparison.OrdinalIgnoreCase);bool office=String.Equals(e.Category,"MSOffice",StringComparison.OrdinalIgnoreCase);return (filter=="Все"||(filter=="Office Tools"&&own)||(filter=="MSOffice"&&office)||(filter=="Внешние"&&!own&&!office))&&(e.Name+" "+e.Category+" "+e.Target).IndexOf(search.Text,StringComparison.CurrentCultureIgnoreCase)>=0;}
        void ClearCards(){while(cards.Controls.Count>0){var c=cards.Controls[0];cards.Controls.Remove(c);c.Dispose();}}
        Button CreateCard(Entry entry,string state){
            var bitmap=CachedArtwork(entry);var b=new LauncherCard(entry,state){Name="AppCard",Tag=entry,Image=bitmap,TextImageRelation=TextImageRelation.ImageAboveText,ImageAlign=ContentAlignment.MiddleCenter,TextAlign=ContentAlignment.MiddleCenter,Size=new Size(Px(158),Px(168)),Margin=new Padding(0,0,Px(12),Px(12)),Padding=new Padding(Px(6)),AutoEllipsis=true,AccessibleName=entry.Name+", "+state,ContextMenuStrip=cardMenu};
            Brand.CardStyle(b);b.MouseDown+=(sender,args)=>selectedId=entry.Id;b.Enter+=(sender,args)=>selectedId=entry.Id;
            b.Click+=(sender,args)=>{selectedId=entry.Id;LaunchSelected();};b.AllowDrop=true;b.DragEnter+=(sender,args)=>{if(args.Data.GetDataPresent(DataFormats.FileDrop))args.Effect=DragDropEffects.Copy;};b.DragDrop+=(sender,args)=>{var paths=(string[])args.Data.GetData(DataFormats.FileDrop);foreach(var path in paths.Take(20))Add(path);};return b;
        }
        void RefreshItems(){
            if(refreshing)return;
            string key=filter+"|"+search.Text+"|"+page+"|"+tableMode+"|"+DeviceDpi;
            if(ReferenceEquals(renderedCatalog,catalog)&&renderedKey==key){UpdateFooter();if(Visible)ScheduleProbes();return;}
            refreshing=true;renderCount++;list.BeginUpdate();cards.SuspendLayout();
            try{
                var visible=catalog.Entries.Where(Matches).ToArray();if(!visible.Any(e=>e.Id==selectedId))selectedId=null;
                int pages=Math.Max(1,(visible.Length+PageSize-1)/PageSize);page=Math.Min(page,pages-1);
                list.Items.Clear();ClearCards();
                if(tableMode){foreach(var e in visible){string st=CachedStatus(e);var row=new ListViewItem(new[]{e.Name,e.Category,e.Kind,st,String.Join(", ",catalog.Profiles.Where(p=>p.EntryIds.Contains(e.Id)).Select(p=>p.Name))}){Tag=e};list.Items.Add(row);if(e.Id==selectedId)row.Selected=true;}}
                else if(visible.Length==0){cards.Controls.Add(new Label{Text=catalog.Entries.Count==0?"Пока нет приложений. Нажмите «Добавить».":"По заданным условиям ничего не найдено.",AutoSize=true,Padding=new Padding(Px(8))});}
                else foreach(var e in visible.Skip(page*PageSize).Take(PageSize))cards.Controls.Add(CreateCard(e,CachedStatus(e)));
                if(!ReferenceEquals(menuCatalog,catalog)){RebuildProfileMenus();menuCatalog=catalog;}UpdateFooter();
                prevPage.Visible=nextPage.Visible=pageLabel.Visible=!tableMode&&pages>1;prevPage.Enabled=page>0;nextPage.Enabled=page+1<pages;pageLabel.Text=(page+1)+" / "+pages;
                renderedCatalog=catalog;renderedKey=filter+"|"+search.Text+"|"+page+"|"+tableMode+"|"+DeviceDpi;
            }finally{cards.ResumeLayout(true);list.EndUpdate();refreshing=false;}
            if(Visible)ScheduleProbes();
        }
        string SafeStatus(Entry e){try{return Store.Status(e);}catch{return "Неизвестно";}}
        void Components(){
            var rt=RuntimeLocator.Current();
            MessageBox.Show(this,"Каталог: "+OfficeTools.Layout.Root+Environment.NewLine+(rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption+Environment.NewLine+rt.Root)+Environment.NewLine+".NET Framework используется Launcher независимо. Развёртывание Runtime — отдельный пакет.","Компоненты",MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        void Error(Exception ex){MessageBox.Show(this,ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
        bool Commit(Catalog next) {try{Store.Save(file,next);catalog=next;QueueAll();ReloadCategories();RefreshItems();return true;}catch(Exception ex){Error(ex);return false;}}
        Catalog Copy(){return catalog.Copy();}
        bool CanEditCatalog(){if(!profileEditing&&!importing)return true;MessageBox.Show(this,"Сначала закройте настройки или дождитесь завершения импорта.","Office Launcher");return false;}
        void Add(string path){if(!CanEditCatalog())return;using(var d=new EntryDialog(null,path,true,catalog.Profiles,filter=="MSOffice"?"MSOffice":filter=="Office Tools"?"Office Tools":"Общие")){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries.Add(e);next.SetMembership(e.Id,d.SelectedProfiles);Commit(next);}catch(Exception ex){Error(ex);}}}
        void Edit(){if(!CanEditCatalog())return;var old=Selected();if(old==null)return;using(var d=new EntryDialog(old,null,true,catalog.Profiles)){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>x.Id!=old.Id&&Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries[next.Entries.FindIndex(x=>x.Id==old.Id)]=e;next.SetMembership(e.Id,d.SelectedProfiles);Commit(next);}catch(Exception ex){Error(ex);}}}
        void Remove(){if(!CanEditCatalog())return;var old=Selected();if(old==null)return;if(MessageBox.Show(this,"Удалить запись? Исходный файл и portable-копия останутся на диске.","Удаление записи",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;var next=Copy();next.Entries.RemoveAll(e=>e.Id==old.Id);next.SetMembership(old.Id,new string[0]);Commit(next);}
        async void Import(){
            if(!CanEditCatalog())return;
            using(var pick=new OpenFileDialog{Filter="Программы (*.exe)|*.exe",CheckFileExists=true}) {
                if(pick.ShowDialog(this)!=DialogResult.OK)return;
                string path=pick.FileName;
                var choice=MessageBox.Show(this,"Скопировать весь каталог с зависимостями? Да — каталог; Нет — только EXE.\nНе импортируйте установщики. Запуск автоматически не выполняется.","Импорт portable",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
                if(choice==DialogResult.Cancel)return;
                importing=true;
                try{var e=await Task.Run(()=>Portable.Import(path,choice==DialogResult.Yes,Path.GetFileNameWithoutExtension(path),"Portable"));var next=Copy();next.Entries.Add(e);if(!Commit(next))MessageBox.Show(this,"Копия сохранена в "+Path.GetDirectoryName(OfficeTools.Layout.Resolve(Store.Root,e.Target))+", запись не добавлена.");}catch(Exception ex){Error(ex);}finally{importing=false;}
            }
        }
        async void HandleManagedCommand(string[] fields){
            if(exitRequested||disposed)return;
            bool agenda=fields[0]=="agenda";
            string module=agenda?"Office Agenda":"Office Mail Ticker";
            string target=Path.Combine(Store.Root,"Apps",module,agenda?"OfficeAgenda.exe":"OfficeMailTicker.exe");
            var entry=new Entry{Name=module,Category="Office Tools",Target=OfficeTools.Layout.Encode(Store.Root,target),
                WorkingDirectory=OfficeTools.Layout.Encode(Store.Root,Path.GetDirectoryName(target)),Runtime=agenda?"desktop10-x64":"",
                Args=fields[0]!="tree"?new string[0]:new[]{"--outlook-conversation",fields[1],fields[2]}};
            await RunOne(entry);
        }
        internal const string ApprovedAgendaExe="54763d4bb4b3bd31bd97d3c2b767a21c043821c60754947440c60f907cd0f079";
        static OwnedTool LaunchVerified(Entry e){
            if(e.Kind=="web")return Store.LaunchTracked(e);
            string target=OfficeTools.Layout.Resolve(Store.Root,e.Target),name=Path.GetFileName(target);
            if(String.Equals(name,"OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase))return ConversationExtension.LaunchManaged(e);
            if(String.Equals(name,"OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase)){
                string expected=Path.Combine(Store.Root,"Apps","Office Agenda","OfficeAgenda.exe");
                if(!String.Equals(target,expected,StringComparison.OrdinalIgnoreCase)||!OfficeExtensions.Ordinary(target))throw new IOException("Требуется Agenda из общего пакета Office Tools.");
                using(var stream=new FileStream(target,FileMode.Open,FileAccess.Read,FileShare.Read)){
                    if(!OfficeExtensions.MatchesHash(stream,ApprovedAgendaExe))throw new IOException("Agenda: контрольная сумма не совпадает. Запуск запрещён.");
                    return Store.LaunchTracked(e);
                }
            }
            return Store.LaunchTracked(e);
        }
        async Task RunOne(Entry e,bool manual=true){if(exitRequested)return;if(OutlookManager.IsOutlookEntry(e)){await OpenOutlook(manual);return;}if(extensionsWindow!=null&&extensionsWindow.OperationInProgress){ActivateWindow(extensionsWindow);return;}launchInFlight++;try{var owned=await Task.Run(()=>LaunchVerified(e));if(disposed){owned?.Dispose();return;}if(owned!=null)ownedTools.Add(owned);status.Text="Команда запуска передана: "+e.Name;}catch(Exception ex){if(!disposed)Error(ex);}finally{launchInFlight--;}}
        async void LaunchSelected(){var e=Selected();if(e==null)return;if(e.Kind=="shortcut"&&MessageBox.Show(this,"Открыть ярлык "+e.Target+"? Проверьте назначение ярлыка в свойствах Windows.","Открытие ярлыка",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;await RunOne(e);}
        void RebuildProfileMenus(){
            foreach(var menu in new[]{trayProfiles,actionProfiles}){
                while(menu.DropDownItems.Count>0){var item=menu.DropDownItems[0];menu.DropDownItems.RemoveAt(0);item.Dispose();}
                foreach(var p in catalog.Profiles){
                    var id=p.Id;var count=catalog.LaunchEntries(id).Length;
                    var item=new ToolStripMenuItem(p.Name.Replace("&","&&")+" ("+count+")"+(startupConfigured&&id==catalog.AutoStartProfileId?" — автозапуск":"")){Enabled=count>0&&!profileRunning,AccessibleName=p.Name};
                    item.Click+=(sender,args)=>RunProfile(id);menu.DropDownItems.Add(item);
                }
                menu.Enabled=catalog.Profiles.Any(p=>p.EntryIds.Count>0)&&!profileRunning;
            }
        }
        async void RunProfile(string id,bool automatic=false){
            if(profileRunning||exitRequested)return;
            if(extensionsWindow!=null&&extensionsWindow.OperationInProgress){ActivateWindow(extensionsWindow);return;}
            var entries=catalog.LaunchEntries(id);if(entries.Length==0)return;
            if(outlookManager!=null){profileRequiredClients=OutlookManager.RequiredClients(entries);entries=OutlookManager.OrderProfile(entries);}
            profileRunning=true;trayProfiles.Enabled=actionProfiles.Enabled=false;
            try{foreach(var e in entries){await RunOne(e,!automatic);await Task.Delay(350);}}
            finally{profileRunning=false;if(!disposed)RebuildProfileMenus();}
        }
        static bool ReadStartup(){try{return Store.StartupEnabled();}catch(UnauthorizedAccessException){return false;}catch(System.Security.SecurityException){return false;}catch(IOException){return false;}}
        void ProfileSettings(int initialTab=0){
            if(settingsWindow!=null&&!settingsWindow.IsDisposed){
                if(initialTab!=0)settingsWindow.SelectSection(initialTab);ActivateWindow(settingsWindow);return;
            }
            if(profileRunning||importing)return;
            startupConfigured=!isDemo&&ReadStartup();profileEditing=true;
            var dialog=new ProfileDialog(catalog,startupConfigured,brandIcon,!isDemo,(draft,start)=>{
                var next=Copy();next.Profiles=draft.Profiles.Select(p=>p.Copy()).ToList();next.AutoStartProfileId=draft.AutoStartProfileId;next.LaunchProfileId=draft.LaunchProfileId;next.CloseToolsOnExit=draft.CloseToolsOnExit;next.AnimateWindows=draft.AnimateWindows;next.Appearance=draft.Appearance;next.ColorMode=draft.ColorMode;next.AnimationDurationMs=draft.AnimationDurationMs;next.ManageOutlook=draft.ManageOutlook;next.StartOutlook=draft.StartOutlook;next.MinimizeOutlook=draft.MinimizeOutlook;next.MaximizeOutlookOnOpen=draft.MaximizeOutlookOnOpen;next.HoldOutlook=draft.HoldOutlook;next.RecoverOutlook=draft.RecoverOutlook;next.CloseOutlook=draft.CloseOutlook;
                if(!isDemo)Store.SaveProfiles(file,next,start,Application.ExecutablePath);
                catalog=next;startupConfigured=start;
                LauncherAppearance.Style=next.Appearance;LauncherAppearance.Mode=next.ColorMode;
                SetAppearance(next.Appearance,next.ColorMode);
                if(extensionsWindow!=null&&!extensionsWindow.IsDisposed)extensionsWindow.SetAppearance(next.Appearance,next.ColorMode);
                if(Visible){ReloadCategories();RefreshItems();}else RebuildProfileMenus();
            },initialTab,Extensions);
            settingsWindow=dialog;
            dialog.FormClosed+=(s,e)=>{if(ReferenceEquals(settingsWindow,dialog)){settingsWindow=null;profileEditing=false;}};
            if(dialog.StartPosition!=FormStartPosition.Manual)dialog.StartPosition=FormStartPosition.CenterScreen;
            try{dialog.ShowPrepared(catalog.AnimateWindows,catalog.AnimationDurationMs);ActivateWindow(dialog);}catch{settingsWindow=null;profileEditing=false;dialog.Dispose();throw;}
        }
        protected override void Dispose(bool disposing){if(disposing&&!disposed){disposed=true;managedCommands?.Dispose();probeTimer.Dispose();warmTimer.Dispose();outlookTimer.Dispose();outlookManager?.Dispose();foreach(var owned in ownedTools)owned.Dispose();ownedTools.Clear();settingsWindow?.Dispose();extensionsWindow?.Dispose();foreach(var p in cache.Values)p.Dispose();cache.Clear();signal.Stop();signal.Dispose();openOutlookRequest?.Dispose();tray.Visible=false;tray.Icon=null;tray.ContextMenuStrip=null;tray.Dispose();trayMenu.Dispose();cardMenu.Dispose();actionsMenu.Dispose();base.Dispose(true);menuFont.Dispose();brandIcon.Dispose();trayIcon.Dispose();return;}base.Dispose(disposing);}
    }
    sealed class EntryDialog:NikaSWindow {
        readonly TextBox name=new TextBox(),target=new TextBox(),category=new TextBox(),args=new TextBox(),work=new TextBox();
        readonly ComboBox kind=new NikaSSettingsChoice(),runtime=new NikaSSettingsChoice(); readonly CheckedListBox profile=new CheckedListBox{Name="EntryProfiles",CheckOnClick=true,IntegralHeight=false,Height=88}; readonly string id;
        public string[] SelectedProfiles {get;private set;}=new string[0];
        readonly Icon dialogIcon=Brand.Load("launcher",32);
        public Entry Result {get;private set;}
        public EntryDialog(Entry old,string path,bool remember=true,IEnumerable<LaunchProfile> profiles=null,string initialCategory="Общие"){
            id=old==null?Guid.NewGuid().ToString("N"):old.Id;
            Text=old==null?"Добавить запись":"Изменить запись"; Icon=dialogIcon; Size=new Size(680,590);MinimumSize=new Size(550,480);StartPosition=FormStartPosition.CenterParent;AutoScaleMode=AutoScaleMode.Dpi;Brand.FormStyle(this);
            MinimizeBox=false;MaximizeBox=false;var grid=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,Padding=new Padding(20),AutoScroll=true};grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,140));grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));Controls.Add(grid);
            kind.DropDownStyle=ComboBoxStyle.DropDownList;kind.Items.AddRange(new object[]{"external-exe","shortcut","web","file","folder","portable"});
            runtime.DropDownStyle=ComboBoxStyle.DropDownList;runtime.Items.AddRange(new object[]{"","desktop10-x64"});
            Func<string,string> infer=p=>Directory.Exists(p)?"folder":Path.GetExtension(p).Equals(".exe",StringComparison.OrdinalIgnoreCase)?"external-exe":Path.GetExtension(p).Equals(".lnk",StringComparison.OrdinalIgnoreCase)?"shortcut":"file";
            name.Text=old!=null?old.Name:path==null?"":Path.GetFileNameWithoutExtension(path);target.Text=old!=null?old.Target:path??"";category.Text=old!=null?old.Category:initialCategory;kind.SelectedItem=old!=null?old.Kind:path==null?"external-exe":infer(path);args.Multiline=true;args.Height=70;args.Text=old!=null?String.Join(Environment.NewLine,old.Args):"";work.Text=old!=null?old.WorkingDirectory:"";runtime.SelectedItem=old!=null?old.Runtime:"";foreach(var p in profiles??Enumerable.Empty<LaunchProfile>())profile.Items.Add(p,old!=null&&p.EntryIds.Contains(old.Id));profile.AccessibleName="Включить в профили";
            Row(grid,"Название",name);Row(grid,"Тип",kind);Row(grid,"Категория",category);
            var targetPanel=new TableLayoutPanel{AutoSize=true,Dock=DockStyle.Fill,ColumnCount=2,Margin=Padding.Empty};targetPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));targetPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));target.Dock=DockStyle.Fill;targetPanel.Controls.Add(target,0,0);var browse=new NikaSSettingsButton{Text="…",AutoSize=true};browse.Click+=(s,e)=>{if((string)kind.SelectedItem=="folder"){using(var picker=new FolderBrowserDialog()){if(picker.ShowDialog(this)==DialogResult.OK)target.Text=picker.SelectedPath;}}else{using(var picker=new OpenFileDialog()){if(picker.ShowDialog(this)==DialogResult.OK){target.Text=picker.FileName;kind.SelectedItem=infer(picker.FileName);if(String.IsNullOrWhiteSpace(name.Text))name.Text=Path.GetFileNameWithoutExtension(picker.FileName);}}}};targetPanel.Controls.Add(browse,1,0);Row(grid,"Цель",targetPanel);
            Row(grid,"Аргументы (по строке)",args);Row(grid,"Рабочая папка",work);Row(grid,"Зависимость",runtime);Row(grid,"Профили",profile);grid.RowCount++;grid.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            if(old!=null&&old.Kind=="portable"){kind.Enabled=false;target.ReadOnly=true;browse.Enabled=false;}
            var ok=new NikaSSettingsButton{Text="Сохранить",AutoSize=true};var cancel=new NikaSSettingsButton{Text="Отмена",DialogResult=DialogResult.Cancel,AutoSize=true};Controls.Add(DialogChrome.Footer(ok,cancel));CancelButton=cancel;
            ok.Click+=(s,e)=>{try{
                var x=new Entry{Id=id,Name=name.Text.Trim(),Kind=(string)kind.SelectedItem,Target=target.Text.Trim(),Category=category.Text.Trim(),Args=args.Lines.Where(a=>a.Length>0).ToArray(),WorkingDirectory=work.Text.Trim(),Runtime=(string)runtime.SelectedItem};
                if(x.Kind!="web")x.Target=OfficeTools.Layout.Encode(Store.Root,x.Target);
                if(!String.IsNullOrWhiteSpace(x.WorkingDirectory))x.WorkingDirectory=OfficeTools.Layout.Encode(Store.Root,x.WorkingDirectory);
                if(x.Kind=="portable"&&(old==null||old.Kind!="portable"))throw new InvalidOperationException("Используйте команду «Импорт portable».");
                Store.Validate(x);SelectedProfiles=profile.CheckedItems.Cast<LaunchProfile>().Select(p=>p.Id).ToArray();if(x.Kind=="shortcut"&&SelectedProfiles.Length>0)throw new InvalidOperationException("Ярлыки LNK не поддерживаются в профилях.");
                Result=x;DialogResult=DialogResult.OK;Close();
            }catch(Exception ex){MessageBox.Show(this,ex.Message,"Проверка записи",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};AcceptButton=ok;Brand.Apply(this);Brand.ButtonStyle(ok,true);InitializeNikaSChrome();ApplyLauncherAppearance();if(remember)RememberPlacement("entry-window.txt");
        }
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing)dialogIcon.Dispose();}
        static void Row(TableLayoutPanel grid,string label,Control c){int r=grid.RowCount++;grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.Controls.Add(new Label{Text=label,AutoSize=true,Margin=new Padding(3,8,3,3)},0,r);c.Dock=DockStyle.Fill;grid.Controls.Add(c,1,r);}
    }
}


