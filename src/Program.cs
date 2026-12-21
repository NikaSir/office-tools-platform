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
                    using(var form=new Launcher(reveal,args.Contains("--minimized"))) Application.Run(form);
                } catch(Exception ex) {MessageBox.Show(ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);}
                finally {mutex.ReleaseMutex();}
            }
        }
    }
    sealed class Launcher:NikaSWindow {
        Catalog catalog; readonly ListView list=new ListView(); readonly TextBox search=new TextBox();
        readonly FlowLayoutPanel cards=new FlowLayoutPanel(); readonly Label status=new Label();
        readonly NotifyIcon tray=new NotifyIcon(); readonly System.Windows.Forms.Timer signal=new System.Windows.Forms.Timer();
        readonly EventWaitHandle reveal; bool exit; bool minimized; bool profileRunning; bool disposed; bool refreshing; bool tableMode; bool startupConfigured; bool profileEditing;
        readonly string file=Store.CatalogPath;
        readonly Icon brandIcon=Brand.Load("launcher",32);
        readonly Icon trayIcon=Brand.Load("launcher",32);
        readonly ContextMenuStrip cardMenu=new ContextMenuStrip(), actionsMenu=new ContextMenuStrip();
        readonly List<Button> filters=new List<Button>();
        readonly ContextMenuStrip trayMenu=new ContextMenuStrip();
        readonly ToolStripMenuItem trayProfiles=new ToolStripMenuItem("Запустить профиль"), actionProfiles=new ToolStripMenuItem("Запустить профиль");
        readonly Font menuFont=new Font("Segoe UI",10f);
        readonly bool isDemo;
        Button viewButton;
        string filter="Все", selectedId;
        int page=0;
        const int PageSize=60;
        readonly Button prevPage=new Button{Text="‹",AutoSize=true,AccessibleName="Предыдущая страница"}, nextPage=new Button{Text="›",AutoSize=true,AccessibleName="Следующая страница"};
        readonly Label pageLabel=new Label{AutoSize=true,TextAlign=ContentAlignment.MiddleLeft,Margin=new Padding(8,10,8,0)};
        public Launcher(EventWaitHandle reveal,bool minimized,Catalog demo=null) {
            this.reveal=reveal;this.minimized=minimized;isDemo=demo!=null;
            startupConfigured=!isDemo&&ReadStartup();
            Text="Office Tools Launcher"; Icon=brandIcon; Size=new Size(880,620); MinimumSize=new Size(650,430); AutoScaleMode=AutoScaleMode.Dpi; StartPosition=FormStartPosition.CenterScreen; Brand.FormStyle(this);
            try {catalog=demo??Store.Load(file);
                string legacy=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OfficeTools","Catalog","catalog.json");
                if(demo==null&&!File.Exists(file)&&File.Exists(legacy))MessageBox.Show("Найден старый каталог beta001. Он сохранён без изменений; перенос выполняется отдельно.","Office Launcher");} catch(Exception ex) {
                MessageBox.Show("Каталог не загружен. Исходный файл сохранён. "+ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);throw;
            }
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
            foreach(string label in new[]{"Все","Office Tools","MSOffice","Внешние"}){var key=label;var tab=AddButton(tabs,key,()=>{filter=key;page=0;StyleTabs();RefreshItems();});tab.Tag=key;filters.Add(tab);}
            var tabBar=new TableLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,12)};tabBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tabBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));tabBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tabs.Margin=Padding.Empty;tabBar.Controls.Add(tabs,0,0);
            var viewBar=new FlowLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,WrapContents=false,Anchor=AnchorStyles.Right,Margin=Padding.Empty};
            viewButton=AddButton(viewBar,"Таблица",()=>SwitchView());viewButton.Name="ViewToggle";tabBar.Controls.Add(viewBar,1,0);root.Controls.Add(tabBar,0,2);
            var content=new Panel{Dock=DockStyle.Fill,Margin=new Padding(0)};
            cards.Name="ApplicationCards";cards.Dock=DockStyle.Fill;cards.AutoScroll=true;cards.WrapContents=true;cards.FlowDirection=FlowDirection.LeftToRight;cards.Padding=new Padding(0);cards.Margin=new Padding(0);cards.AllowDrop=true;
            list.Name="ApplicationTable";list.Dock=DockStyle.Fill;list.View=View.Details;list.FullRowSelect=true;list.MultiSelect=false;list.HideSelection=false;list.AllowDrop=true;
            list.Columns.Add("Приложение",210);list.Columns.Add("Категория",120);list.Columns.Add("Тип",100);list.Columns.Add("Состояние",245);list.Columns.Add("Профили",75);
            list.DoubleClick+=(sender,args)=>LaunchSelected();list.KeyDown+=(sender,args)=>{if(args.KeyCode==Keys.Enter){LaunchSelected();args.Handled=true;}};
            list.SelectedIndexChanged+=(sender,args)=>{if(!refreshing&&list.SelectedItems.Count>0)selectedId=((Entry)list.SelectedItems[0].Tag).Id;};
            foreach(Control drop in new Control[]{cards,list}){drop.DragEnter+=(sender,args)=>{if(args.Data.GetDataPresent(DataFormats.FileDrop))args.Effect=DragDropEffects.Copy;};drop.DragDrop+=(sender,args)=>{var paths=(string[])args.Data.GetData(DataFormats.FileDrop);foreach(var path in paths.Take(20))Add(path);};}
            content.Controls.Add(list);content.Controls.Add(cards);list.Visible=false;cards.BringToFront();root.Controls.Add(content,0,3);
            var foot=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=new Padding(0,12,0,0)};
            status.AutoSize=true;status.Margin=new Padding(0,10,12,0);foot.Controls.Add(status);foot.Controls.Add(prevPage);foot.Controls.Add(pageLabel);foot.Controls.Add(nextPage);root.Controls.Add(foot,0,4);Controls.Add(root);
            prevPage.Click+=(sender,args)=>{if(page>0){page--;RefreshItems();}};nextPage.Click+=(sender,args)=>{page++;RefreshItems();};
            cardMenu.Items.Add("Запустить",null,(sender,args)=>LaunchSelected());cardMenu.Items.Add("Изменить",null,(sender,args)=>Edit());cardMenu.Items.Add("Удалить запись",null,(sender,args)=>Remove());
            cardMenu.Opening+=(sender,args)=>{if(cardMenu.SourceControl is Button && cardMenu.SourceControl.Tag is Entry)selectedId=((Entry)cardMenu.SourceControl.Tag).Id;foreach(ToolStripItem item in cardMenu.Items)item.Enabled=Selected()!=null;};
            list.ContextMenuStrip=cardMenu;
            actionsMenu.Items.Add("Компоненты",null,(sender,args)=>Components());actionsMenu.Items.Add("Импорт portable",null,(sender,args)=>Import());actionsMenu.Items.Add("Изменить запись",null,(sender,args)=>Edit());actionsMenu.Items.Add("Удалить запись",null,(sender,args)=>Remove());actionsMenu.Items.Add("Профили и автозапуск",null,(sender,args)=>ProfileSettings());actionsMenu.Items.Add(actionProfiles);
            actionsMenu.Items.Add("Microsoft Outlook…",null,(sender,args)=>OutlookSettings());
            actionsMenu.Items.Add(new ToolStripSeparator());actionsMenu.Items.Add("Обновить список",null,(sender,args)=>{Discover();RefreshItems();});
            actionsMenu.Opening+=(sender,args)=>{actionsMenu.Items[2].Enabled=Selected()!=null;actionsMenu.Items[3].Enabled=Selected()!=null;};
            Brand.Apply(this);Brand.ButtonStyle(add,true);StyleTabs();
            foreach(var menu in new[]{cardMenu,actionsMenu,trayMenu}){menu.Font=menuFont;menu.ShowImageMargin=true;}
            trayMenu.Items.Add("Открыть Launcher",null,(sender,args)=>Reveal());
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add(trayProfiles);
            trayMenu.Items.Add("Обновить список",null,(sender,args)=>{Discover();RefreshItems();});
            trayMenu.Items.Add("Компоненты…",null,(sender,args)=>WithWindow(Components));
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add("Настройки…",null,(sender,args)=>WithWindow(ProfileSettings));
            trayMenu.Items.Add("Microsoft Outlook…",null,(sender,args)=>WithWindow(OutlookSettings));
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add("Выход",null,(sender,args)=>{exit=true;Close();});
            search.TextChanged+=(sender,args)=>{page=0;RefreshItems();};
            DpiChanged+=(sender,args)=>RefreshItems();
            InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(demo==null){
                RememberPlacement("launcher-window.txt");
                tray.Icon=trayIcon;tray.Text="Office Tools Launcher "+Brand.Version;tray.ContextMenuStrip=trayMenu;tray.Visible=true;tray.DoubleClick+=(sender,args)=>Reveal();
                signal.Interval=500;signal.Tick+=(sender,args)=>{if(reveal.WaitOne(0))Reveal();};signal.Start();
                FormClosing+=(sender,args)=>{if(!exit&&args.CloseReason==CloseReason.UserClosing){args.Cancel=true;SavePlacement(false);Hide();}};
                Shown+=(sender,args)=>{if(minimized)Hide();var id=catalog.StartupProfile(minimized,startupConfigured);if(id!=null)RunProfile(id);};
            }
            if(!isDemo)Discover();
            RefreshItems();
        }
        Button AddButton(FlowLayoutPanel p,string name,Action action){var b=new NikaSSettingsButton{Text=name,AutoSize=true};b.Click+=(sender,args)=>action();p.Controls.Add(b);return b;}
        int Px(int logical){return Math.Max(1,(int)Math.Round(logical*DeviceDpi/96.0));}
        void StyleTabs(){foreach(var tab in filters){Brand.ButtonStyle(tab,false);var selected=String.Equals((string)tab.Tag,filter);if(tab is NikaSSettingsButton styled){styled.SelectedTab=selected;styled.Invalidate();}tab.AccessibleName=tab.Text+(selected?" (выбрано)":"");}}
        void WithWindow(Action action){Reveal();action();}
        internal ContextMenuStrip TrayMenuForChecks {get{return trayMenu;}}
        void SwitchView(){tableMode=!tableMode;list.Visible=tableMode;cards.Visible=!tableMode;if(tableMode)list.BringToFront();else cards.BringToFront();viewButton.Text=tableMode?"Карточки":"Таблица";RefreshItems();}
        void Reveal(){if(!isDemo)Discover();Show();WindowState=FormWindowState.Normal;Activate();RefreshItems();}
        void Discover(){
            if(isDemo||profileEditing)return;
            try{
                var added=AppDiscovery.FindNew(Store.Root,catalog.Entries);added.AddRange(OfficeDiscovery.FindNew(Store.Root,catalog.Entries.Concat(added)));
                var next=Copy();next.Entries.AddRange(added);
                bool presetsChanged=ProfilePresets.Ensure(Store.Root,next);
                if(added.Count==0&&!presetsChanged)return;
                Store.Save(file,next);catalog=next;
            }catch(Exception ex){Error(new IOException("Не удалось обновить каталог приложений: "+ex.Message,ex));}
        }
        Entry Selected(){return catalog.Entries.FirstOrDefault(e=>e.Id==selectedId);}
        void ReloadCategories(){page=0;}
        bool Matches(Entry e){bool own=String.Equals(e.Category,"Office Tools",StringComparison.OrdinalIgnoreCase);bool office=String.Equals(e.Category,"MSOffice",StringComparison.OrdinalIgnoreCase);return (filter=="Все"||(filter=="Office Tools"&&own)||(filter=="MSOffice"&&office)||(filter=="Внешние"&&!own&&!office))&&(e.Name+" "+e.Category+" "+e.Target).IndexOf(search.Text,StringComparison.CurrentCultureIgnoreCase)>=0;}
        void ClearCards(){while(cards.Controls.Count>0){var c=cards.Controls[0];cards.Controls.Remove(c);c.Dispose();}}
        Button CreateCard(Entry entry,string state){
            var bitmap=Brand.EntryArtwork(entry,Px(50));var b=new LauncherCard(entry,state){Name="AppCard",Tag=entry,Image=bitmap,TextImageRelation=TextImageRelation.ImageAboveText,ImageAlign=ContentAlignment.MiddleCenter,TextAlign=ContentAlignment.MiddleCenter,Size=new Size(Px(158),Px(168)),Margin=new Padding(0,0,Px(12),Px(12)),Padding=new Padding(Px(6)),AutoEllipsis=true,AccessibleName=entry.Name+", "+state,ContextMenuStrip=cardMenu};
            Brand.CardStyle(b);b.Disposed+=(sender,args)=>bitmap.Dispose();b.MouseDown+=(sender,args)=>selectedId=entry.Id;b.Enter+=(sender,args)=>selectedId=entry.Id;
            b.Click+=(sender,args)=>{selectedId=entry.Id;LaunchSelected();};b.AllowDrop=true;b.DragEnter+=(sender,args)=>{if(args.Data.GetDataPresent(DataFormats.FileDrop))args.Effect=DragDropEffects.Copy;};b.DragDrop+=(sender,args)=>{var paths=(string[])args.Data.GetData(DataFormats.FileDrop);foreach(var path in paths.Take(20))Add(path);};return b;
        }
        void RefreshItems(){
            if(refreshing)return;refreshing=true;list.BeginUpdate();cards.SuspendLayout();
            try{
                var visible=catalog.Entries.Where(Matches).ToArray();if(!visible.Any(e=>e.Id==selectedId))selectedId=null;
                int pages=Math.Max(1,(visible.Length+PageSize-1)/PageSize);page=Math.Min(page,pages-1);
                list.Items.Clear();ClearCards();
                if(tableMode){foreach(var e in visible){string st=SafeStatus(e);var row=new ListViewItem(new[]{e.Name,e.Category,e.Kind,st,String.Join(", ",catalog.Profiles.Where(p=>p.EntryIds.Contains(e.Id)).Select(p=>p.Name))}){Tag=e};list.Items.Add(row);if(e.Id==selectedId)row.Selected=true;}}
                else if(visible.Length==0){cards.Controls.Add(new Label{Text=catalog.Entries.Count==0?"Пока нет приложений. Нажмите «Добавить».":"По заданным условиям ничего не найдено.",AutoSize=true,Padding=new Padding(Px(8))});}
                else foreach(var e in visible.Skip(page*PageSize).Take(PageSize))cards.Controls.Add(CreateCard(e,SafeStatus(e)));
                RebuildProfileMenus();var rt=RuntimeLocator.Current();status.Text=visible.Length+" из "+catalog.Entries.Count+" приложений • "+(rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption)+" • "+Brand.Version;
                prevPage.Visible=nextPage.Visible=pageLabel.Visible=!tableMode&&pages>1;prevPage.Enabled=page>0;nextPage.Enabled=page+1<pages;pageLabel.Text=(page+1)+" / "+pages;
            }finally{cards.ResumeLayout(true);list.EndUpdate();refreshing=false;}
        }
        string SafeStatus(Entry e){try{return Store.Status(e);}catch{return "Неизвестно";}}
        void Components(){
            var rt=RuntimeLocator.Current();
            MessageBox.Show(this,"Каталог: "+OfficeTools.Layout.Root+Environment.NewLine+(rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption+Environment.NewLine+rt.Root)+Environment.NewLine+".NET Framework используется Launcher независимо. Развёртывание Runtime — отдельный пакет.","Компоненты",MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        void Error(Exception ex){MessageBox.Show(this,ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
        bool Commit(Catalog next) {try{Store.Save(file,next);catalog=next;ReloadCategories();RefreshItems();return true;}catch(Exception ex){Error(ex);return false;}}
        Catalog Copy(){return catalog.Copy();}
        void Add(string path){using(var d=new EntryDialog(null,path,true,catalog.Profiles,filter=="MSOffice"?"MSOffice":filter=="Office Tools"?"Office Tools":"Общие")){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries.Add(e);next.SetMembership(e.Id,d.SelectedProfiles);Commit(next);}catch(Exception ex){Error(ex);}}}
        void Edit(){var old=Selected();if(old==null)return;using(var d=new EntryDialog(old,null,true,catalog.Profiles)){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>x.Id!=old.Id&&Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries[next.Entries.FindIndex(x=>x.Id==old.Id)]=e;next.SetMembership(e.Id,d.SelectedProfiles);Commit(next);}catch(Exception ex){Error(ex);}}}
        void Remove(){var old=Selected();if(old==null)return;if(MessageBox.Show(this,"Удалить запись? Исходный файл и portable-копия останутся на диске.","Удаление записи",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;var next=Copy();next.Entries.RemoveAll(e=>e.Id==old.Id);next.SetMembership(old.Id,new string[0]);Commit(next);}
        async void Import(){
            using(var pick=new OpenFileDialog{Filter="Программы (*.exe)|*.exe",CheckFileExists=true}) {
                if(pick.ShowDialog(this)!=DialogResult.OK)return;
                string path=pick.FileName;
                var choice=MessageBox.Show(this,"Скопировать весь каталог с зависимостями? Да — каталог; Нет — только EXE.\nНе импортируйте установщики. Запуск автоматически не выполняется.","Импорт portable",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
                if(choice==DialogResult.Cancel)return;
                try{var e=await Task.Run(()=>Portable.Import(path,choice==DialogResult.Yes,Path.GetFileNameWithoutExtension(path),"Portable"));var next=Copy();next.Entries.Add(e);if(!Commit(next))MessageBox.Show(this,"Копия сохранена в "+Path.GetDirectoryName(OfficeTools.Layout.Resolve(Store.Root,e.Target))+", запись не добавлена.");}catch(Exception ex){Error(ex);}
            }
        }
        async Task RunOne(Entry e){try{await Task.Run(()=>Store.Launch(e));status.Text="Команда запуска передана: "+e.Name;}catch(Exception ex){Error(ex);}}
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
        async void RunProfile(string id){
            if(profileRunning)return;
            var entries=catalog.LaunchEntries(id);if(entries.Length==0)return;
            profileRunning=true;trayProfiles.Enabled=actionProfiles.Enabled=false;
            try{foreach(var e in entries){await RunOne(e);await Task.Delay(350);}}
            finally{profileRunning=false;if(!disposed)RebuildProfileMenus();}
        }
        static bool ReadStartup(){try{return Store.StartupEnabled();}catch(UnauthorizedAccessException){return false;}catch(System.Security.SecurityException){return false;}catch(IOException){return false;}}
        void OutlookSettings(){
            if(profileEditing||profileRunning)return;
            profileEditing=true;
            try{
                string path=Path.Combine(Store.Root,"Config","Launcher","outlook-lifecycle.json");
                var settings=isDemo?new OutlookLifecycleSettings():OutlookLifecycleSettings.Load(path);
                using(var dialog=new OutlookSettingsDialog(settings,brandIcon,!isDemo,draft=>{
                    if(!isDemo)OutlookLifecycleSettings.Save(path,draft);
                },isDemo?(Func<string>)null:()=> {
                    var outlookPath=OfficeDiscovery.FindClassicOutlook();
                    if(outlookPath==null)return "Классический Outlook не обнаружен";
                    using(var platform=new WindowsOutlookPlatform(outlookPath)){
                        OutlookExitEvidence evidence;
                        return OutlookLifecycleController.Describe(platform.Observe(out evidence));
                    }
                }))dialog.ShowDialog(this);
            }catch(Exception ex){Error(ex);}
            finally{profileEditing=false;}
        }
        void ProfileSettings(){
            if(profileRunning||profileEditing)return;
            startupConfigured=ReadStartup();profileEditing=true;
            try{using(var d=new ProfileDialog(catalog,startupConfigured,brandIcon,!isDemo,(draft,start)=>{
                var next=Copy();next.Profiles=draft.Profiles.Select(p=>p.Copy()).ToList();next.AutoStartProfileId=draft.AutoStartProfileId;
                Store.SaveProfiles(file,next,start,Application.ExecutablePath);
                catalog=next;startupConfigured=start;
            })){
                if(d.ShowDialog(this)!=DialogResult.OK)return;
                ReloadCategories();RefreshItems();
            }}finally{profileEditing=false;}
        }
        protected override void Dispose(bool disposing){if(disposing&&!disposed){disposed=true;signal.Stop();signal.Dispose();tray.Visible=false;tray.Icon=null;tray.ContextMenuStrip=null;tray.Dispose();trayMenu.Dispose();cardMenu.Dispose();actionsMenu.Dispose();base.Dispose(true);menuFont.Dispose();brandIcon.Dispose();trayIcon.Dispose();return;}base.Dispose(disposing);}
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
            }catch(Exception ex){MessageBox.Show(this,ex.Message,"Проверка записи",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};AcceptButton=ok;Brand.Apply(this);Brand.ButtonStyle(ok,true);InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);if(remember)RememberPlacement("entry-window.txt");
        }
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing)dialogIcon.Dispose();}
        static void Row(TableLayoutPanel grid,string label,Control c){int r=grid.RowCount++;grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.Controls.Add(new Label{Text=label,AutoSize=true,Margin=new Padding(3,8,3,3)},0,r);c.Dock=DockStyle.Fill;grid.Controls.Add(c,1,r);}
    }
}
