using System;
using System.Drawing;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
namespace OfficeTools {
    internal static class DialogChrome {
        internal static TableLayoutPanel Footer(Button ok,Button cancel){
            var bar=new TableLayoutPanel{Name="DialogFooter",Dock=DockStyle.Bottom,AutoSize=true,ColumnCount=2,RowCount=1,Padding=new Padding(16,8,16,8)};
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var version=new Label{Text="Версия "+Brand.Version,ForeColor=NikaSColors.Secondary,AutoSize=true,Anchor=AnchorStyles.Left};
            bar.Controls.Add(version,0,0);
            var commands=new FlowLayoutPanel{AutoSize=true,Anchor=AnchorStyles.Right,WrapContents=false,Margin=Padding.Empty};
            if(cancel!=null){cancel.MinimumSize=new Size(94,36);commands.Controls.Add(cancel);}
            ok.MinimumSize=new Size(108,36);commands.Controls.Add(ok);bar.Controls.Add(commands,1,0);
            bar.Paint+=(sender,args)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(NikaSColors.Border))args.Graphics.DrawLine(pen,0,0,bar.ClientSize.Width,0);};
            return bar;
        }
    }
    internal sealed class ProfileDialog:NikaSWindow {
        readonly TextBox name=new TextBox{Name="ProfileName",MaxLength=150};
        readonly NikaSSettingsChoice selector=new NikaSSettingsChoice{Name="ProfileSelector",DropDownStyle=ComboBoxStyle.DropDownList};
        readonly NikaSSettingsChoice autoSelector=new NikaSSettingsChoice{Name="AutoStartProfile",DropDownStyle=ComboBoxStyle.DropDownList};
        readonly CheckedListBox members=new CheckedListBox{Name="ProfileMembers",CheckOnClick=true,IntegralHeight=false};
        readonly NikaSSettingsCheckBox startup=new NikaSSettingsCheckBox{Name="Startup",Text="Запускать Launcher вместе с Windows",AutoSize=true,Styled=true};
        readonly Label validation=new Label{AutoSize=true,ForeColor=Color.Firebrick};
        readonly NikaSSettingsButton create=new NikaSSettingsButton{Name="NewProfile",Text="+ Создать",AutoSize=true};
        readonly NikaSSettingsButton delete=new NikaSSettingsButton{Name="DeleteProfile",Text="Удалить",AutoSize=true};
        readonly Catalog draft;
        LaunchProfile current;
        bool updating;
        sealed class Member {
            internal Entry Entry;
            public override string ToString(){return Entry.Name+" — "+Entry.Category;}
        }
        sealed class Choice {
            internal string Id,Name;
            public override string ToString(){return Name;}
        }
        internal Catalog Result{get{return draft;}}
        internal bool Startup{get{return startup.Checked;}}
        internal ProfileDialog(Catalog original,bool start,Icon icon,bool remember){
            draft=original.Copy();
            Text="Профили и автозапуск";Icon=icon;Size=new Size(740,570);MinimumSize=new Size(600,460);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,Padding=new Padding(22,16,22,10),AutoScroll=true};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            void Row(Control control,bool fill=false){int row=body.RowCount++;body.RowStyles.Add(new RowStyle(fill?SizeType.Percent:SizeType.AutoSize,fill?100:0));body.Controls.Add(control,0,row);}
            Row(new Label{Text="Профили",AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,0,0,6)});
            var profileRow=new TableLayoutPanel{ColumnCount=3,Dock=DockStyle.Top,AutoSize=true,Margin=Padding.Empty};
            profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            selector.Dock=DockStyle.Fill;selector.AccessibleName="Редактируемый профиль";profileRow.Controls.Add(selector,0,0);profileRow.Controls.Add(create,1,0);profileRow.Controls.Add(delete,2,0);Row(profileRow);
            Row(new Label{Text="Имя профиля",AutoSize=true,Margin=new Padding(0,8,0,4)});
            name.Dock=DockStyle.Top;name.Margin=new Padding(0,0,0,7);Row(name);
            Row(new Label{Text="Приложения профиля",AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,6,0,4)});
            members.Dock=DockStyle.Fill;members.MinimumSize=new Size(0,90);members.AccessibleName="Приложения выбранного профиля";Row(members,true);
            Row(new Label{Text="Одно приложение может входить в несколько профилей. Ярлыки LNK не включаются.",AutoSize=true,Margin=new Padding(0,3,0,8)});
            Row(new Label{Text="Автозапуск",AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,5,0,5)});
            startup.Checked=start;startup.Margin=new Padding(0,3,0,5);Row(startup);
            var autoRow=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=2,Margin=Padding.Empty};
            autoRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));autoRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            autoRow.Controls.Add(new Label{Text="Профиль при входе в Windows",AutoSize=true,Margin=new Padding(0,6,10,0)},0,0);
            autoSelector.Dock=DockStyle.Fill;autoSelector.AccessibleName="Профиль автозапуска";autoRow.Controls.Add(autoSelector,1,0);Row(autoRow);
            Row(validation);
            var cancel=new NikaSSettingsButton{Text="Отмена",DialogResult=DialogResult.Cancel};
            var ok=new NikaSSettingsButton{Name="SaveProfiles",Text="Сохранить"};
            Controls.Add(body);Controls.Add(DialogChrome.Footer(ok,cancel));CancelButton=cancel;AcceptButton=ok;
            Brand.Apply(this);Brand.ButtonStyle(ok,true);
            // Rebuilding choices must never overwrite the selected startup id.
            selector.SelectedIndexChanged+=(s,e)=>{if(!updating)SelectProfile(selector.SelectedItem as LaunchProfile);};
            name.TextChanged+=(s,e)=>{if(!updating&&current!=null){current.Name=name.Text;int at=selector.SelectedIndex;if(at>=0){updating=true;selector.Items[at]=current;selector.SelectedIndex=at;updating=false;}RebuildAuto();}};
            members.ItemCheck+=(s,e)=>{if(!updating&&current!=null){var id=((Member)members.Items[e.Index]).Entry.Id;current.EntryIds.RemoveAll(x=>x==id);if(e.NewValue==CheckState.Checked)current.EntryIds.Add(id);}};
            autoSelector.SelectedIndexChanged+=(s,e)=>{if(!updating)draft.AutoStartProfileId=(autoSelector.SelectedItem as Choice)?.Id;};
            create.Click+=(s,e)=>{if(draft.Profiles.Count>=32)return;string unique="Новый профиль";int i=2;while(draft.Profiles.Any(p=>String.Equals(p.Name.Trim(),unique,StringComparison.OrdinalIgnoreCase)))unique="Новый профиль "+i++;var item=new LaunchProfile{Name=unique};draft.Profiles.Add(item);RebuildProfiles(item.Id);name.Focus();name.SelectAll();};
            delete.Click+=(s,e)=>{if(current==null)return;if(MessageBox.Show(this,"Удалить профиль «"+current.Name+"»? Приложения останутся в каталоге.","Удалить профиль",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;DeleteCurrent();};
            ok.Click+=(s,e)=>{try{
                foreach(var p in draft.Profiles)p.Name=p.Name.Trim();
                Store.ValidateCatalog(draft);DialogResult=DialogResult.OK;Close();
            }catch(Exception ex){validation.Text=ex.Message;}};
            RebuildProfiles(draft.AutoStartProfileId??draft.Profiles.FirstOrDefault()?.Id);
            InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(remember)RememberPlacement("profiles-window.txt");
        }
        void RebuildProfiles(string id){
            updating=true;selector.Items.Clear();foreach(var p in draft.Profiles)selector.Items.Add(p);
            selector.SelectedItem=draft.Profiles.FirstOrDefault(p=>p.Id==id)??draft.Profiles.FirstOrDefault();updating=false;
            SelectProfile(selector.SelectedItem as LaunchProfile);RebuildAuto();
        }
        void SelectProfile(LaunchProfile p){
            current=p;updating=true;
            name.Text=p?.Name??"";name.Enabled=p!=null;members.Enabled=p!=null;delete.Enabled=p!=null;create.Enabled=draft.Profiles.Count<32;
            members.Items.Clear();
            if(p!=null)foreach(var e in draft.Entries.Where(x=>x.Kind!="shortcut"))members.Items.Add(new Member{Entry=e},p.EntryIds.Contains(e.Id));
            updating=false;
        }
        void RebuildAuto(){
            updating=true;autoSelector.Items.Clear();autoSelector.Items.Add(new Choice{Name="Не запускать профиль"});
            foreach(var p in draft.Profiles)autoSelector.Items.Add(new Choice{Id=p.Id,Name=String.IsNullOrWhiteSpace(p.Name)?"(без имени)":p.Name});
            autoSelector.SelectedItem=autoSelector.Items.Cast<Choice>().FirstOrDefault(c=>c.Id==draft.AutoStartProfileId)??(Choice)autoSelector.Items[0];
            updating=false;
        }
        internal void DeleteCurrent(){
            if(current==null)return;
            if(draft.AutoStartProfileId==current.Id)draft.AutoStartProfileId=null;
            draft.Profiles.Remove(current);RebuildProfiles(null);
        }
    }
}
