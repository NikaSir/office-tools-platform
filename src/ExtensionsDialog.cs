using System;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeTools {
    internal sealed class ExtensionsDialog:NikaSWindow {
        readonly string root;
        readonly bool demo;
        readonly ListView list=new ListView{Name="ExtensionList",View=View.Details,FullRowSelect=true,MultiSelect=false,HideSelection=false,Dock=DockStyle.Fill};
        readonly Label detail=new Label{Name="ExtensionDetail",Dock=DockStyle.Fill,AutoEllipsis=true};
        readonly Label result=new Label{Name="ExtensionResult",Dock=DockStyle.Fill,AutoEllipsis=true};
        readonly NikaSSettingsButton install=new NikaSSettingsButton{Name="InstallExtension",Text="Установить"};
        readonly NikaSSettingsButton update=new NikaSSettingsButton{Name="UpdateExtension",Text="Обновить"};
        readonly NikaSSettingsButton remove=new NikaSSettingsButton{Name="RemoveExtension",Text="Удалить"};
        readonly NikaSSettingsButton refresh=new NikaSSettingsButton{Name="RefreshExtensions",Text="Проверить состояние"};
        readonly NikaSSettingsButton close=new NikaSSettingsButton{Text="Закрыть",DialogResult=DialogResult.Cancel};
        ExtensionInfo[] states;
        bool busy;
        internal ExtensionsDialog(string root,Icon icon,bool demo=false) {
            this.root=root;this.demo=demo;
            Text="Расширения Office";Icon=icon;Size=new Size(780,480);MinimumSize=new Size(630,400);AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(20,16,20,12)};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute,74));body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Absolute,36));
            body.Controls.Add(new Label{Text="Office Link — кнопка «Вставить ссылку 1С»",AutoSize=true,Font=new Font("Segoe UI Semibold",12F),Margin=new Padding(0,0,0,10)},0,0);
            list.Columns.Add("Приложение",160);list.Columns.Add("Состояние",300);list.Columns.Add("Комплект",120);
            body.Controls.Add(list,0,1);body.Controls.Add(detail,0,2);
            var commands=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=Padding.Empty};
            commands.Controls.AddRange(new Control[]{install,update,remove,refresh});body.Controls.Add(commands,0,3);body.Controls.Add(result,0,4);
            Controls.Add(body);Controls.Add(DialogChrome.Footer(close,null));CancelButton=close;
            Brand.Apply(this);Brand.ButtonStyle(close,false);
            list.SelectedIndexChanged+=(s,e)=>SetCommands();
            refresh.Click+=(s,e)=>RefreshState();
            install.Click+=(s,e)=>Execute(ExtensionAction.Install);
            update.Click+=(s,e)=>Execute(ExtensionAction.Update);
            remove.Click+=(s,e)=>Execute(ExtensionAction.Remove);
            FormClosing+=(s,e)=>{if(busy)e.Cancel=true;};
            InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(!demo)RememberPlacement("extensions-window.txt");
            RefreshState();
        }
        int Selected=>list.SelectedIndices.Count==0?-1:list.SelectedIndices[0];
        void RefreshState(){
            int selected=Math.Max(0,Selected);
            states=demo?new[]{new ExtensionInfo{State=ExtensionState.Current,PackageReady=true},new ExtensionInfo{State=ExtensionState.NotRegistered,PackageReady=true}}:
                OfficeExtensions.Specs.Select(s=>OfficeExtensions.Inspect(root,s)).ToArray();
            list.BeginUpdate();list.Items.Clear();
            for(int i=0;i<states.Length;i++){
                var info=states[i];var item=new ListViewItem("Microsoft "+OfficeExtensions.Specs[i].App);
                item.SubItems.Add(OfficeExtensions.StateText(info.State));item.SubItems.Add(info.PackageReady?OfficeExtensions.Version:"Недоступен");list.Items.Add(item);
            }
            list.Items[Math.Min(selected,list.Items.Count-1)].Selected=true;
            list.EndUpdate();SetCommands();
        }
        void SetCommands(){
            int i=Selected;var state=i<0||states==null?null:states[i];
            install.Enabled=!busy&&!demo&&state!=null&&state.Can(ExtensionAction.Install);
            update.Enabled=!busy&&!demo&&state!=null&&state.Can(ExtensionAction.Update);
            remove.Enabled=!busy&&!demo&&state!=null&&state.Can(ExtensionAction.Remove);
            refresh.Enabled=!busy;close.Enabled=!busy;
            Brand.ButtonStyle(install,install.Enabled);Brand.ButtonStyle(update,!install.Enabled&&update.Enabled);
            detail.Text=demo?"Демонстрационные данные. Команды установки отключены.":state==null?"Выберите расширение.":String.IsNullOrWhiteSpace(state.Detail)?"Сохраните документы и закройте выбранное приложение Office перед изменением.":state.Detail;
            if(state!=null&&state.State==ExtensionState.Current)update.Text="Переустановить";else update.Text="Обновить";
        }
        async void Execute(ExtensionAction action){
            int i=Selected;if(busy||demo||i<0||!states[i].Can(action))return;
            var spec=OfficeExtensions.Specs[i];
            string verb=action==ExtensionAction.Remove?"Удалить":action==ExtensionAction.Install?"Установить":"Обновить / переустановить";
            if(MessageBox.Show(this,verb+" Office Link для "+spec.App+"?\nСохраните документы и закройте "+spec.App+". Используется локальный проверенный комплект 1.4.2.","Расширения",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
            busy=true;result.Text="Выполняется: "+verb+"…";SetCommands();
            string message;
            try{message=await Task.Run(()=>OfficeExtensions.Run(root,spec,action));}
            catch(Exception ex){message=ex.Message;}
            finally{busy=false;RefreshState();}
            result.Text=message.Split('\n')[0];
            MessageBox.Show(this,message,"Результат операции",MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
    }
}
