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
        ExplorerInfo explorer;
        string treeState;
        const int ExplorerRow=2, TreeRow=3;
        bool busy;
        internal ExtensionsDialog(string root,Icon icon,bool demo=false) {
            this.root=root;this.demo=demo;
            Text="Расширения Office";Icon=icon;Size=new Size(860,510);MinimumSize=new Size(700,430);AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(20,16,20,12)};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute,90));body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Absolute,36));
            body.Controls.Add(new Label{Text="Управление расширениями Office Tools",AutoSize=true,Font=new Font("Segoe UI Semibold",12F),Margin=new Padding(0,0,0,10)},0,0);
            list.Columns.Add("Расширение",240);list.Columns.Add("Состояние",320);list.Columns.Add("Комплект",145);
            body.Controls.Add(list,0,1);body.Controls.Add(detail,0,2);
            var commands=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=Padding.Empty};
            commands.Controls.AddRange(new Control[]{install,update,remove,refresh});body.Controls.Add(commands,0,3);body.Controls.Add(result,0,4);
            Controls.Add(body);Controls.Add(DialogChrome.Footer(close,null));CancelButton=close;
            Brand.Apply(this);Brand.ButtonStyle(close,false);
            list.SelectedIndexChanged+=(s,e)=>SetCommands();
            refresh.Click+=(s,e)=>RefreshState();
            install.Click+=(s,e)=>Execute(ExtensionAction.Install);
            update.Click+=(s,e)=>Execute(Selected>=0&&Selected<states.Length&&states[Selected].State==ExtensionState.NeedsRecovery?ExtensionAction.Recover:ExtensionAction.Update);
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
            explorer=demo?new ExplorerInfo{Known=true,Supported=true,Status="Не зарегистрирован",Detail="Требуется подписанный MSIX."}:ExplorerExtension.ReadState(root);
            treeState=demo?"Экспериментальная версия":TreeStatus();
            list.BeginUpdate();list.Items.Clear();
            for(int i=0;i<states.Length;i++){
                var info=states[i];var item=new ListViewItem("Office Tools Add-in — "+OfficeExtensions.Specs[i].App);
                item.SubItems.Add(OfficeExtensions.StateText(info.State));item.SubItems.Add(info.PackageReady?OfficeExtensions.Version:"Недоступен");list.Items.Add(item);
            }
            var explorerRow=new ListViewItem("Отправить через Outlook");explorerRow.SubItems.Add(explorer.Status);explorerRow.SubItems.Add(explorer.SignedCandidate?ExplorerExtension.DisplayVersion:"Нужна подпись");list.Items.Add(explorerRow);
            var treeRow=new ListViewItem("Дерево переписки — Outlook");treeRow.SubItems.Add(treeState);treeRow.SubItems.Add("Эксперимент");list.Items.Add(treeRow);
            list.Items[Math.Min(selected,list.Items.Count-1)].Selected=true;
            list.EndUpdate();SetCommands();
        }
        static string TreeStatus(){
            try{
                using(var user=Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.CurrentUser,Microsoft.Win32.RegistryView.Registry64))
                using(var key=user.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin")){
                    if(key==null)return "Не зарегистрировано";
                    return String.Equals(key.GetValue("NikaSOutlookMailTickerOwner") as string,"{18BB805B-78F9-46FB-81B9-B52BF73BDA16}",StringComparison.Ordinal)?(Equals(key.GetValue("LoadBehavior"),0)?"Отключена · прежняя":"Регистрация найдена · эксперимент"):"Требуется проверка";
                }
            }catch{return "Требуется проверка";}
        }
        bool Can(int index,ExtensionAction action){
            if(index==ExplorerRow)return explorer!=null&&explorer.Can(action);
            return index>=0&&states!=null&&index<states.Length&&states[index].Can(action);
        }
        void SetCommands(){
            int i=Selected;var state=i<0||states==null||i>=states.Length?null:states[i];
            install.Enabled=!busy&&!demo&&Can(i,ExtensionAction.Install);
            update.Enabled=!busy&&!demo&&(Can(i,ExtensionAction.Update)||(state!=null&&state.Can(ExtensionAction.Recover)));
            remove.Enabled=!busy&&!demo&&Can(i,ExtensionAction.Remove);
            refresh.Enabled=!busy;close.Enabled=!busy;
            Brand.ButtonStyle(install,install.Enabled);Brand.ButtonStyle(update,!install.Enabled&&update.Enabled);
            detail.Text=demo?"Демонстрационные данные. Команды установки отключены.":i==ExplorerRow?explorer.Detail:i==TreeRow?"Прежняя экспериментальная надстройка Mail Ticker. При переходе её регистрация отключается, дерево входит в Office Tools Add-in Outlook.":state==null?"Выберите расширение.":String.IsNullOrWhiteSpace(state.Detail)?"Сохраните документы и закройте выбранное приложение Office перед изменением.":state.Detail;
            update.Text=state!=null&&state.State==ExtensionState.NeedsRecovery?"Восстановить":state!=null&&state.State==ExtensionState.Current?"Переустановить":"Обновить";
        }
        async void Execute(ExtensionAction action){
            int i=Selected;if(busy||demo||!Can(i,action))return;
            bool isExplorer=i==ExplorerRow;var spec=isExplorer?null:OfficeExtensions.Specs[i];
            string verb=action==ExtensionAction.Remove?"Удалить":action==ExtensionAction.Install?"Установить":action==ExtensionAction.Recover?"Восстановить":"Обновить / переустановить";
            string prompt=isExplorer?verb+" «Отправить через Outlook» для текущего пользователя?\nИспользуется MSIX издателя "+ExplorerExtension.Publisher+". Windows проверит доверие к подписи.":verb+" Office Tools Add-in для "+spec.App+"?\nСохраните документы и закройте "+spec.App+". Используется локальный проверенный комплект "+OfficeExtensions.Version+". При удалении восстанавливается прежнее состояние Link и дерева.";
            if(MessageBox.Show(this,prompt,"Расширения",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
            busy=true;result.Text="Выполняется: "+verb+"…";SetCommands();
            string message;
            try{message=await Task.Run(()=>isExplorer?ExplorerExtension.Run(root,action):OfficeExtensions.Run(root,spec,action));}
            catch(Exception ex){message=ex.Message;}
            finally{busy=false;RefreshState();}
            result.Text=message.Split('\n')[0];
            MessageBox.Show(this,message,"Результат операции",MessageBoxButtons.OK,message.StartsWith("Ошибка")||message.StartsWith("Команда недоступна")||message.StartsWith("Windows Appx:")?MessageBoxIcon.Warning:MessageBoxIcon.Information);
        }
    }
}
