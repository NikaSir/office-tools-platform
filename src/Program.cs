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
        readonly ComboBox categories=new ComboBox(); readonly Label status=new Label();
        readonly NotifyIcon tray=new NotifyIcon(); readonly System.Windows.Forms.Timer signal=new System.Windows.Forms.Timer();
        readonly EventWaitHandle reveal; bool exit; bool minimized; bool profileRunning;
        readonly string file=Store.CatalogPath;
        readonly Icon brandIcon=Brand.Load("launcher",32);
        readonly Icon trayIcon=Brand.Load("launcher",32);
        ImageList appIcons, largeIcons;
        Button launchButton;
        public Launcher(EventWaitHandle reveal,bool minimized) {
            this.reveal=reveal;this.minimized=minimized;
            Text="Office Launcher"; Icon=brandIcon; Size=new Size(960,590); MinimumSize=new Size(650,430); AutoScaleMode=AutoScaleMode.Dpi; StartPosition=FormStartPosition.CenterScreen; Brand.FormStyle(this);
            try {catalog=Store.Load(file);
                string legacy=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OfficeTools","Catalog","catalog.json");
                if(!File.Exists(file)&&File.Exists(legacy))MessageBox.Show("Найден старый каталог beta001. Он сохранён без изменений; перенос выполняется отдельно.","Office Launcher");} catch(Exception ex) {
                MessageBox.Show("Каталог не загружен. Исходный файл сохранён. "+ex.Message,"Office Launcher",MessageBoxButtons.OK,MessageBoxIcon.Error);
                throw;
            }
            var root=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(16)};
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.Percent,100)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(Brand.Heading("Office Launcher",brandIcon),0,0);
            var filters=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Fill,WrapContents=true};
            filters.Controls.Add(new Label {Text="Поиск",AutoSize=true,Margin=new Padding(3,8,3,3)}); search.Width=220;search.AccessibleName="Поиск приложений";categories.AccessibleName="Категория"; filters.Controls.Add(search);
            filters.Controls.Add(new Label{Text="Категория",AutoSize=true,Margin=new Padding(10,8,3,3)}); categories.Width=160;categories.DropDownStyle=ComboBoxStyle.DropDownList;filters.Controls.Add(categories); var view=new Button{Text="Таблица",AutoSize=true,AccessibleName="Переключить вид каталога"};
            view.Click+=(s,e)=>{var selected=Selected();list.View=list.View==View.Details?View.LargeIcon:View.Details;view.Text=list.View==View.Details?"Значки":"Таблица";if(selected!=null)foreach(ListViewItem item in list.Items)if(((Entry)item.Tag).Id==selected.Id){item.Selected=true;item.Focused=true;item.EnsureVisible();break;}};filters.Controls.Add(view);root.Controls.Add(filters,0,1);
            var actions=new FlowLayoutPanel {AutoSize=true,Dock=DockStyle.Fill,WrapContents=true};
            AddButton(actions,"Компоненты",Components); AddButton(actions,"Добавить",()=>Add(null)); AddButton(actions,"Импорт portable",Import); AddButton(actions,"Изменить",Edit); AddButton(actions,"Удалить запись",Remove); launchButton=AddButton(actions,"Запустить",()=>LaunchSelected()); AddButton(actions,"Профиль",ProfileSettings); AddButton(actions,"Запуск профиля",()=>RunProfile()); root.Controls.Add(actions,0,2);
            list.Dock=DockStyle.Fill; list.View=View.LargeIcon; list.AutoArrange=true;list.ShowItemToolTips=true;list.FullRowSelect=true;list.MultiSelect=false;list.HideSelection=false;list.AllowDrop=true;
            list.Columns.Add("Приложение",210);list.Columns.Add("Категория",120);list.Columns.Add("Тип",100);list.Columns.Add("Состояние",245);list.Columns.Add("Профиль",75);
            list.DoubleClick+=(s,e)=>LaunchSelected();list.KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Enter) {LaunchSelected();e.Handled=true;}};
            list.DragEnter+=(s,e)=>{if(e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect=DragDropEffects.Copy;};
            list.DragDrop+=(s,e)=>{var paths=(string[])e.Data.GetData(DataFormats.FileDrop);foreach(var p in paths.Take(20)) Add(p);}; root.Controls.Add(list,0,3);
            status.AutoSize=true;status.Padding=new Padding(0,6,0,0);root.Controls.Add(status,0,4);Controls.Add(root);
            Brand.Apply(this);Brand.ButtonStyle(launchButton,true);
            CreateImages(); DpiChanged+=(s,e)=>{CreateImages();RefreshItems();};
            search.TextChanged+=(s,e)=>RefreshItems();categories.SelectedIndexChanged+=(s,e)=>RefreshItems();
            tray.Icon=trayIcon;tray.Text="Office Launcher";tray.Visible=true;
            var menu=new ContextMenuStrip();menu.Items.Add("Открыть Launcher",null,(s,e)=>Reveal());menu.Items.Add("Запустить профиль",null,(s,e)=>RunProfile());menu.Items.Add("Выход",null,(s,e)=>{exit=true;Close();});tray.ContextMenuStrip=menu;tray.DoubleClick+=(s,e)=>Reveal();
            signal.Interval=500;signal.Tick+=(s,e)=>{if(reveal.WaitOne(0)) Reveal();};signal.Start();
            FormClosing+=(s,e)=>{if(!exit&&e.CloseReason==CloseReason.UserClosing){e.Cancel=true;Hide();}};
            Shown+=(s,e)=>{if(minimized)Hide(); if(minimized&&catalog.StartProfile)RunProfile();};
            ReloadCategories(); RefreshItems();
        }
        Button AddButton(FlowLayoutPanel p,string name,Action action) {var b=new Button{Text=name,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink};b.Click+=(s,e)=>action();p.Controls.Add(b);return b;}
        void CreateImages(){
            var next=MakeImages(24);var big=MakeImages(56);
            var previous=appIcons;var oldBig=largeIcons;appIcons=next;largeIcons=big;list.SmallImageList=next;list.LargeImageList=big;if(previous!=null)previous.Dispose();if(oldBig!=null)oldBig.Dispose();
        }
        ImageList MakeImages(int logical){
            var size=Math.Max(16,Math.Min(192,(int)Math.Round(logical*DeviceDpi/96.0)));var images=new ImageList{ColorDepth=ColorDepth.Depth32Bit,ImageSize=new Size(size,size)};
            foreach(var key in new[]{"launcher","agenda","ticker","link","folder","web","file","app"})using(var ico=Brand.Load(key,size))images.Images.Add(key,ico);
            return images;
        }
        void Reveal(){Show();WindowState=FormWindowState.Normal;Activate();RefreshItems();}
        Entry Selected(){return list.SelectedItems.Count==0?null:(Entry)list.SelectedItems[0].Tag;}
        void ReloadCategories(){string old=categories.SelectedItem as string;categories.Items.Clear();categories.Items.Add("Все");foreach(var cat in catalog.Entries.Select(e=>e.Category).Distinct().OrderBy(x=>x))categories.Items.Add(cat);categories.SelectedItem=categories.Items.Contains(old??"")?old:"Все";}
        void RefreshItems(){
            var current=Selected();list.BeginUpdate();list.Items.Clear();
            foreach(var e in catalog.Entries.Where(x=>(categories.SelectedItem==null||categories.SelectedItem.ToString()=="Все"||x.Category==categories.SelectedItem.ToString())&&(x.Name+" "+x.Category+" "+x.Target).IndexOf(search.Text,StringComparison.CurrentCultureIgnoreCase)>=0)){
                string st;try{st=Store.Status(e);}catch{st="Неизвестно";}
                var row=new ListViewItem(new[]{e.Name,e.Category,e.Kind,st,e.Profile?"Да":""}){Tag=e,ImageKey=Brand.Key(e),ToolTipText=e.Name+" • "+e.Category+" • "+st};list.Items.Add(row);if(current!=null&&e.Id==current.Id)row.Selected=true;
            }
            list.EndUpdate();var rt=RuntimeLocator.Current();status.Text=catalog.Entries.Count+" записей • "+(rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption);
        }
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
        protected override void Dispose(bool disposing){if(disposing){signal.Stop();signal.Dispose();tray.Visible=false;tray.Dispose();list.SmallImageList=null;list.LargeImageList=null;if(appIcons!=null)appIcons.Dispose();if(largeIcons!=null)largeIcons.Dispose();brandIcon.Dispose();trayIcon.Dispose();}base.Dispose(disposing);}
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
        protected override void Dispose(bool disposing){if(disposing)dialogIcon.Dispose();base.Dispose(disposing);}
        static void Row(TableLayoutPanel grid,string label,Control c){int r=grid.RowCount++;grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));grid.Controls.Add(new Label{Text=label,AutoSize=true,Margin=new Padding(3,8,3,3)},0,r);c.Dock=DockStyle.Fill;grid.Controls.Add(c,1,r);}
    }
}
