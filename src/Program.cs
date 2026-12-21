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
    sealed class Launcher:Form {
        Catalog catalog; readonly ListView list=new ListView(); readonly TextBox search=new TextBox();
        readonly FlowLayoutPanel cards=new FlowLayoutPanel(); readonly Label status=new Label();
        readonly NotifyIcon tray=new NotifyIcon(); readonly System.Windows.Forms.Timer signal=new System.Windows.Forms.Timer();
        readonly EventWaitHandle reveal; bool exit; bool minimized; bool profileRunning; bool disposed; bool refreshing; bool tableMode;
        readonly string file=Store.CatalogPath;
        readonly Icon brandIcon=Brand.Load("launcher",32);
        readonly Icon trayIcon=Brand.Load("launcher",32);
        readonly ContextMenuStrip cardMenu=new ContextMenuStrip(), actionsMenu=new ContextMenuStrip();
        readonly List<Button> filters=new List<Button>();
        Button viewButton;
        string filter="Все", selectedId;
        int page=0;
        const int PageSize=60;
        readonly Button prevPage=new Button{Text="‹",AutoSize=true,AccessibleName="Предыдущая страница"}, nextPage=new Button{Text="›",AutoSize=true,AccessibleName="Следующая страница"};
        readonly Label pageLabel=new Label{AutoSize=true,TextAlign=ContentAlignment.MiddleLeft,Margin=new Padding(8,10,8,0)};
        public Launcher(EventWaitHandle reveal,bool minimized,Catalog demo=null) {
            this.reveal=reveal;this.minimized=minimized;
            Text="Office Tools Launcher"; Icon=brandIcon; Size=new Size(880,620); MinimumSize=new Size(650,430); AutoScaleMode=AutoScaleMode.Dpi; StartPosition=FormStartPosition.CenterScreen; Brand.FormStyle(this);
            try {catalog=demo??Store.Load(file);
                string legacy=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OfficeTools","Catalog","catalog.json");
                if(demo==null&&!File.Exists(file)&&File.Exists(legacy))MessageBox.Show("Найден старый каталог beta001. Он сохранён без изменений; перенос выполняется отдельно.","Office Launcher");} catch(Exception ex) {
                MessageBox.Show("Каталог не загружен. Исходный файл сохранён. "+ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);throw;
            }
            var root=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(24)};
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var header=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,ColumnCount=3,RowCount=1,Margin=new Padding(0,0,0,16)};
            header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var artwork=new PictureBox{Name="LauncherArtwork",Size=new Size(52,52),SizeMode=PictureBoxSizeMode.Zoom,Image=Brand.Artwork("launcher",64),Margin=new Padding(0,0,12,0)};
            var headerBitmap=artwork.Image;artwork.Disposed+=(sender,args)=>headerBitmap.Dispose();header.Controls.Add(artwork,0,0);
            var heading=new Label{Text="Office Tools Launcher",Font=new Font("Segoe UI Semibold",18F),AutoSize=true,Dock=DockStyle.Fill,Margin=new Padding(0,9,0,0)};
            header.Controls.Add(heading,1,0);
            var commands=new FlowLayoutPanel{AutoSize=true,WrapContents=false,Margin=new Padding(0,8,0,0),Anchor=AnchorStyles.Right|AnchorStyles.Top};
            var add=AddButton(commands,"+ Добавить",()=>Add(null));var more=AddButton(commands,"⋯",()=>{});more.AccessibleName="Дополнительные команды";more.Click+=(sender,args)=>actionsMenu.Show(more,new Point(0,more.Height));header.Controls.Add(commands,2,0);
            root.Controls.Add(header,0,0);
            var searchRow=new TableLayoutPanel{AutoSize=true,Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,12)};
            searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            searchRow.Controls.Add(new Label{Text="Поиск",AutoSize=true,Margin=new Padding(0,6,12,0)},0,0);
            search.Name="ApplicationSearch";search.Dock=DockStyle.Fill;search.AccessibleName="Поиск приложений";search.Margin=new Padding(0,2,0,2);searchRow.Controls.Add(search,1,0);root.Controls.Add(searchRow,0,1);
            var tabs=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill,WrapContents=true,Margin=new Padding(0,0,0,12)};
            foreach(string label in new[]{"Все","Office Tools","Внешние"}){var key=label;var tab=AddButton(tabs,key,()=>{filter=key;page=0;StyleTabs();RefreshItems();});tab.Tag=key;filters.Add(tab);}
            viewButton=AddButton(tabs,"Таблица",()=>SwitchView());viewButton.Name="ViewToggle";root.Controls.Add(tabs,0,2);
            var content=new Panel{Dock=DockStyle.Fill,Margin=new Padding(0)};
            cards.Name="ApplicationCards";cards.Dock=DockStyle.Fill;cards.AutoScroll=true;cards.WrapContents=true;cards.FlowDirection=FlowDirection.LeftToRight;cards.Padding=new Padding(0);cards.Margin=new Padding(0);cards.AllowDrop=true;
            list.Name="ApplicationTable";list.Dock=DockStyle.Fill;list.View=View.Details;list.FullRowSelect=true;list.MultiSelect=false;list.HideSelection=false;list.AllowDrop=true;
            list.Columns.Add("Приложение",210);list.Columns.Add("Категория",120);list.Columns.Add("Тип",100);list.Columns.Add("Состояние",245);list.Columns.Add("Профиль",75);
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
            actionsMenu.Items.Add("Компоненты",null,(sender,args)=>Components());actionsMenu.Items.Add("Импорт portable",null,(sender,args)=>Import());actionsMenu.Items.Add("Изменить запись",null,(sender,args)=>Edit());actionsMenu.Items.Add("Удалить запись",null,(sender,args)=>Remove());actionsMenu.Items.Add("Профиль и автозапуск",null,(sender,args)=>ProfileSettings());actionsMenu.Items.Add("Запустить профиль",null,(sender,args)=>RunProfile());
            actionsMenu.Opening+=(sender,args)=>{actionsMenu.Items[2].Enabled=Selected()!=null;actionsMenu.Items[3].Enabled=Selected()!=null;};
            Brand.Apply(this);Brand.ButtonStyle(add,true);StyleTabs();
            search.TextChanged+=(sender,args)=>{page=0;RefreshItems();};
            DpiChanged+=(sender,args)=>RefreshItems();
            if(demo==null){
                tray.Icon=trayIcon;tray.Text="Office Launcher";tray.Visible=true;
                var menu=new ContextMenuStrip();menu.Items.Add("Открыть Launcher",null,(sender,args)=>Reveal());menu.Items.Add("Запустить профиль",null,(sender,args)=>RunProfile());menu.Items.Add("Выход",null,(sender,args)=>{exit=true;Close();});tray.ContextMenuStrip=menu;tray.DoubleClick+=(sender,args)=>Reveal();
                signal.Interval=500;signal.Tick+=(sender,args)=>{if(reveal.WaitOne(0))Reveal();};signal.Start();
                FormClosing+=(sender,args)=>{if(!exit&&args.CloseReason==CloseReason.UserClosing){args.Cancel=true;Hide();}};
                Shown+=(sender,args)=>{if(minimized)Hide();if(minimized&&catalog.StartProfile)RunProfile();};
            }
            RefreshItems();
        }
        Button AddButton(FlowLayoutPanel p,string name,Action action){var b=new Button{Text=name,AutoSize=true};b.Click+=(sender,args)=>action();p.Controls.Add(b);return b;}
        int Px(int logical){return Math.Max(1,(int)Math.Round(logical*DeviceDpi/96.0));}
        void StyleTabs(){foreach(var tab in filters){Brand.ButtonStyle(tab,false);if(!SystemInformation.HighContrast&&String.Equals((string)tab.Tag,filter)){tab.BackColor=Color.FromArgb(255,242,200);tab.FlatAppearance.BorderColor=Color.FromArgb(245,196,67);}tab.AccessibleName=tab.Text+(String.Equals((string)tab.Tag,filter)?" (выбрано)":"");}}
        void SwitchView(){tableMode=!tableMode;list.Visible=tableMode;cards.Visible=!tableMode;if(tableMode)list.BringToFront();else cards.BringToFront();viewButton.Text=tableMode?"Карточки":"Таблица";RefreshItems();}
        void Reveal(){Show();WindowState=FormWindowState.Normal;Activate();RefreshItems();}
        Entry Selected(){return catalog.Entries.FirstOrDefault(e=>e.Id==selectedId);}
        void ReloadCategories(){page=0;}
        bool Matches(Entry e){bool own=String.Equals(e.Category,"Office Tools",StringComparison.OrdinalIgnoreCase);return (filter=="Все"||(filter=="Office Tools"&&own)||(filter=="Внешние"&&!own))&&(e.Name+" "+e.Category+" "+e.Target).IndexOf(search.Text,StringComparison.CurrentCultureIgnoreCase)>=0;}
        void ClearCards(){while(cards.Controls.Count>0){var c=cards.Controls[0];cards.Controls.Remove(c);c.Dispose();}}
        Button CreateCard(Entry entry,string state){
            var bitmap=Brand.Artwork(Brand.Key(entry),Px(50));var b=new Button{Name="AppCard",Tag=entry,Image=bitmap,Text=entry.Name+"\n"+entry.Category+"\n"+state,TextImageRelation=TextImageRelation.ImageAboveText,ImageAlign=ContentAlignment.MiddleCenter,TextAlign=ContentAlignment.MiddleCenter,Size=new Size(Px(150),Px(158)),Margin=new Padding(0,0,Px(12),Px(12)),Padding=new Padding(Px(6)),AutoEllipsis=true,AccessibleName=entry.Name+", "+state,ContextMenuStrip=cardMenu};
            Brand.CardStyle(b);b.Disposed+=(sender,args)=>bitmap.Dispose();b.MouseDown+=(sender,args)=>selectedId=entry.Id;b.Enter+=(sender,args)=>selectedId=entry.Id;
            b.Click+=(sender,args)=>{selectedId=entry.Id;LaunchSelected();};b.AllowDrop=true;b.DragEnter+=(sender,args)=>{if(args.Data.GetDataPresent(DataFormats.FileDrop))args.Effect=DragDropEffects.Copy;};b.DragDrop+=(sender,args)=>{var paths=(string[])args.Data.GetData(DataFormats.FileDrop);foreach(var path in paths.Take(20))Add(path);};return b;
        }
        void RefreshItems(){
            if(refreshing)return;refreshing=true;list.BeginUpdate();cards.SuspendLayout();
            try{
                var visible=catalog.Entries.Where(Matches).ToArray();if(!visible.Any(e=>e.Id==selectedId))selectedId=null;
                int pages=Math.Max(1,(visible.Length+PageSize-1)/PageSize);page=Math.Min(page,pages-1);
                list.Items.Clear();ClearCards();
                if(tableMode){foreach(var e in visible){string st=SafeStatus(e);var row=new ListViewItem(new[]{e.Name,e.Category,e.Kind,st,e.Profile?"Да":""}){Tag=e};list.Items.Add(row);if(e.Id==selectedId)row.Selected=true;}}
                else if(visible.Length==0){cards.Controls.Add(new Label{Text=catalog.Entries.Count==0?"Пока нет приложений. Нажмите «Добавить».":"По заданным условиям ничего не найдено.",AutoSize=true,Padding=new Padding(Px(8))});}
                else foreach(var e in visible.Skip(page*PageSize).Take(PageSize))cards.Controls.Add(CreateCard(e,SafeStatus(e)));
                var rt=RuntimeLocator.Current();status.Text=visible.Length+" из "+catalog.Entries.Count+" приложений • "+(rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption);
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
        Catalog Copy(){return new Catalog{Entries=new List<Entry>(catalog.Entries),ProfileName=catalog.ProfileName,StartProfile=catalog.StartProfile};}
        void Add(string path){using(var d=new EntryDialog(null,path)){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries.Add(e);Commit(next);}catch(Exception ex){Error(ex);}}}
        void Edit(){var old=Selected();if(old==null)return;using(var d=new EntryDialog(old,null)){if(d.ShowDialog(this)!=DialogResult.OK)return;try{var e=d.Result;if(catalog.Entries.Any(x=>x.Id!=old.Id&&Store.Equivalent(x,e)))throw new InvalidOperationException("Такая команда уже есть.");var next=Copy();next.Entries[next.Entries.FindIndex(x=>x.Id==old.Id)]=e;Commit(next);}catch(Exception ex){Error(ex);}}}
        void Remove(){var old=Selected();if(old==null)return;if(MessageBox.Show(this,"Удалить запись? Исходный файл и portable-копия останутся на диске.","Удаление записи",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;var next=Copy();next.Entries.RemoveAll(e=>e.Id==old.Id);Commit(next);}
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
        async void RunProfile(){if(profileRunning)return;profileRunning=true;try{foreach(var e in catalog.Entries.Where(x=>x.Profile).ToArray()){if(e.Kind=="shortcut")continue;await RunOne(e);await Task.Delay(350);}}finally{profileRunning=false;}}
        void ProfileSettings(){
            using(var d=new Form{Text="Профиль и автозапуск",Size=new Size(490,230),StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false}){
                Brand.FormStyle(d);d.Icon=brandIcon;d.AutoScaleMode=AutoScaleMode.Dpi;d.Size=new Size(570,300);
                var p=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.TopDown,WrapContents=false,Padding=new Padding(16)};d.Controls.Add(p);
                var name=new TextBox{Width=420,Text=catalog.ProfileName};p.Controls.Add(new Label{Text="Имя профиля",AutoSize=true});p.Controls.Add(name);
                var startup=new CheckBox{Text="Запускать Launcher вместе с Windows",AutoSize=true,Checked=Store.StartupEnabled()};var profile=new CheckBox{Text="При автозапуске Launcher запускать записи профиля",AutoSize=true,Checked=catalog.StartProfile};p.Controls.Add(startup);p.Controls.Add(profile);
                p.Controls.Add(new Label{Text="Ярлыки LNK не запускаются автоматически.",AutoSize=true});
                var ok=new Button{Text="Сохранить",DialogResult=DialogResult.OK,AutoSize=true};p.Controls.Add(ok);d.AcceptButton=ok;Brand.Apply(d);Brand.ButtonStyle(ok,true);
                if(d.ShowDialog(this)!=DialogResult.OK)return;
                var next=Copy();next.ProfileName=String.IsNullOrWhiteSpace(name.Text)?"Рабочий":name.Text;next.StartProfile=profile.Checked;
                if(Commit(next)){try{Store.SetStartup(startup.Checked,Application.ExecutablePath);}catch(Exception ex){Error(ex);}}
            }
        }
        protected override void Dispose(bool disposing){if(disposing&&!disposed){disposed=true;signal.Stop();signal.Dispose();tray.Visible=false;tray.Icon=null;var menu=tray.ContextMenuStrip;tray.ContextMenuStrip=null;tray.Dispose();if(menu!=null)menu.Dispose();cardMenu.Dispose();actionsMenu.Dispose();base.Dispose(true);brandIcon.Dispose();trayIcon.Dispose();return;}base.Dispose(disposing);}
    }
    sealed class EntryDialog:Form {
        readonly TextBox name=new TextBox(),target=new TextBox(),category=new TextBox(),args=new TextBox(),work=new TextBox();
        readonly ComboBox kind=new ComboBox(),runtime=new ComboBox(); readonly CheckBox profile=new CheckBox(); readonly string id;
        readonly Icon dialogIcon=Brand.Load("launcher",32);
        public Entry Result {get;private set;}
        public EntryDialog(Entry old,string path){
            id=old==null?Guid.NewGuid().ToString("N"):old.Id;
            Text=old==null?"Добавить запись":"Изменить запись"; Icon=dialogIcon; Size=new Size(680,590);MinimumSize=new Size(550,480);StartPosition=FormStartPosition.CenterParent;AutoScaleMode=AutoScaleMode.Dpi;Brand.FormStyle(this);
            var grid=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,Padding=new Padding(12),AutoScroll=true};grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,140));grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));Controls.Add(grid);
            var heading=Brand.Heading(Text,dialogIcon);grid.RowCount=1;grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.Controls.Add(heading,0,0);grid.SetColumnSpan(heading,2);
            kind.DropDownStyle=ComboBoxStyle.DropDownList;kind.Items.AddRange(new object[]{"external-exe","shortcut","web","file","folder","portable"});
            runtime.DropDownStyle=ComboBoxStyle.DropDownList;runtime.Items.AddRange(new object[]{"","desktop10-x64"});
            Func<string,string> infer=p=>Directory.Exists(p)?"folder":Path.GetExtension(p).Equals(".exe",StringComparison.OrdinalIgnoreCase)?"external-exe":Path.GetExtension(p).Equals(".lnk",StringComparison.OrdinalIgnoreCase)?"shortcut":"file";
            name.Text=old!=null?old.Name:path==null?"":Path.GetFileNameWithoutExtension(path);target.Text=old!=null?old.Target:path??"";category.Text=old!=null?old.Category:"Общие";kind.SelectedItem=old!=null?old.Kind:path==null?"external-exe":infer(path);args.Multiline=true;args.Height=70;args.Text=old!=null?String.Join(Environment.NewLine,old.Args):"";work.Text=old!=null?old.WorkingDirectory:"";runtime.SelectedItem=old!=null?old.Runtime:"";profile.Text="Включить в профиль";profile.Checked=old!=null&&old.Profile;
            Row(grid,"Название",name);Row(grid,"Тип",kind);Row(grid,"Категория",category);
            var targetPanel=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill,WrapContents=false};target.Width=280;targetPanel.Controls.Add(target);var browse=new Button{Text="…",AutoSize=true};browse.Click+=(s,e)=>{if((string)kind.SelectedItem=="folder"){using(var picker=new FolderBrowserDialog()){if(picker.ShowDialog(this)==DialogResult.OK)target.Text=picker.SelectedPath;}}else{using(var picker=new OpenFileDialog()){if(picker.ShowDialog(this)==DialogResult.OK){target.Text=picker.FileName;kind.SelectedItem=infer(picker.FileName);if(String.IsNullOrWhiteSpace(name.Text))name.Text=Path.GetFileNameWithoutExtension(picker.FileName);}}}};targetPanel.Controls.Add(browse);Row(grid,"Цель",targetPanel);
            Row(grid,"Аргументы (по строке)",args);Row(grid,"Рабочая папка",work);Row(grid,"Зависимость",runtime);Row(grid,"Профиль",profile);
            if(old!=null&&old.Kind=="portable"){kind.Enabled=false;target.ReadOnly=true;browse.Enabled=false;}
            var controls=new FlowLayoutPanel{AutoSize=true,Dock=DockStyle.Fill};var ok=new Button{Text="Сохранить",AutoSize=true};var cancel=new Button{Text="Отмена",DialogResult=DialogResult.Cancel,AutoSize=true};controls.Controls.Add(ok);controls.Controls.Add(cancel);Row(grid,"",controls);CancelButton=cancel;
            ok.Click+=(s,e)=>{try{
                var x=new Entry{Id=id,Name=name.Text.Trim(),Kind=(string)kind.SelectedItem,Target=target.Text.Trim(),Category=category.Text.Trim(),Args=args.Lines.Where(a=>a.Length>0).ToArray(),WorkingDirectory=work.Text.Trim(),Runtime=(string)runtime.SelectedItem,Profile=profile.Checked};
                if(x.Kind!="web")x.Target=OfficeTools.Layout.Encode(Store.Root,x.Target);
                if(!String.IsNullOrWhiteSpace(x.WorkingDirectory))x.WorkingDirectory=OfficeTools.Layout.Encode(Store.Root,x.WorkingDirectory);
                if(x.Kind=="portable"&&(old==null||old.Kind!="portable"))throw new InvalidOperationException("Используйте команду «Импорт portable».");
                Store.Validate(x);if(x.Kind=="shortcut"&&x.Profile)throw new InvalidOperationException("Ярлыки LNK не поддерживаются в автоматическом профиле.");
                Result=x;DialogResult=DialogResult.OK;Close();
            }catch(Exception ex){MessageBox.Show(this,ex.Message,"Проверка записи",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};AcceptButton=ok;Brand.Apply(this);Brand.ButtonStyle(ok,true);
        }
        protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing)dialogIcon.Dispose();}
        static void Row(TableLayoutPanel grid,string label,Control c){int r=grid.RowCount++;grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.Controls.Add(new Label{Text=label,AutoSize=true,Margin=new Padding(3,8,3,3)},0,r);c.Dock=DockStyle.Fill;grid.Controls.Add(c,1,r);}
    }
}
