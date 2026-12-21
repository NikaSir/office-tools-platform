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
        ConversationInfo tree;
        string treePin;
        readonly NikaSSettingsButton approve=new NikaSSettingsButton{Name="ApproveTreePackage",Text="Подтвердить SHA-256"};
        const int ExplorerRow=2, TreeRow=3;
        bool busy;
        internal ExtensionsDialog(string root,Icon icon,bool demo=false) {
            this.root=root;this.demo=demo;
            Text="Расширения Office";Icon=icon;Size=new Size(920,560);MinimumSize=new Size(700,470);AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(20,16,20,12)};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute,90));body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Absolute,36));
            body.Controls.Add(new Label{Text="Управление расширениями Office Tools",AutoSize=true,Font=new Font("Segoe UI Semibold",12F),Margin=new Padding(0,0,0,10)},0,0);
            list.Columns.Add("Расширение",240);list.Columns.Add("Состояние",320);list.Columns.Add("Комплект",145);
            body.Controls.Add(list,0,1);body.Controls.Add(detail,0,2);
            var commands=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=Padding.Empty};
            commands.Controls.AddRange(new Control[]{install,update,remove,approve,refresh});body.Controls.Add(commands,0,3);body.Controls.Add(result,0,4);
            Controls.Add(body);Controls.Add(DialogChrome.Footer(close,null));CancelButton=close;
            Brand.Apply(this);Brand.ButtonStyle(close,false);
            list.SelectedIndexChanged+=(s,e)=>SetCommands();
            refresh.Click+=(s,e)=>RefreshState();
            approve.Click+=(s,e)=>Approve();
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
            tree=demo?new ConversationInfo{State=ConversationState.Absent,Detail="Эксперимент выключен."}:ConversationExtension.Inspect(root,treePin);
            list.BeginUpdate();list.Items.Clear();
            for(int i=0;i<states.Length;i++){
                var info=states[i];var item=new ListViewItem("Office Tools Add-in — "+OfficeExtensions.Specs[i].App);
                item.SubItems.Add(OfficeExtensions.StateText(info.State));item.SubItems.Add(info.PackageReady?OfficeExtensions.Version:"Недоступен");list.Items.Add(item);
            }
            var explorerRow=new ListViewItem("Отправить через Outlook");explorerRow.SubItems.Add(explorer.Status);explorerRow.SubItems.Add(explorer.SignedCandidate?ExplorerExtension.DisplayVersion:"Нужна подпись");list.Items.Add(explorerRow);
            var treeRow=new ListViewItem("Дерево переписки — Outlook");treeRow.SubItems.Add(ConversationExtension.Caption(tree.State));treeRow.SubItems.Add(tree.PackageReady?ConversationExtension.Version:"Эксперимент");list.Items.Add(treeRow);
            list.Items[Math.Min(selected,list.Items.Count-1)].Selected=true;
            list.EndUpdate();SetCommands();
        }
        sealed class ApprovalWindow:NikaSWindow {
            internal void ApplyChrome(){InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);}
        }
        void Approve(){
            if(busy||demo||Selected!=TreeRow)return;
            using(var dialog=new ApprovalWindow{Text="Подтверждение комплекта дерева",Size=new Size(650,285),MinimumSize=new Size(550,250),
                StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,MaximizeBox=false}){
                Brand.FormStyle(dialog);
                var content=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(20)};
                content.RowStyles.Add(new RowStyle(SizeType.Percent,100));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                content.Controls.Add(new Label{Dock=DockStyle.Fill,Text="Введите SHA-256 файла OfficeMailTicker.integrity из отчёта проверенной сборки GitHub Actions Mail Ticker "+ConversationExtension.Version+". Не вычисляйте ожидаемую сумму из проверяемого комплекта. Подтверждение действует до закрытия раздела."},0,0);
                var digest=new TextBox{Name="TreeManifestDigest",Dock=DockStyle.Fill,MaxLength=64,Text=treePin??"",AccessibleName="SHA-256 манифеста из CI"};
                content.Controls.Add(digest,0,1);
                var footer=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.RightToLeft};
                var cancel=new NikaSSettingsButton{Text="Отмена",DialogResult=DialogResult.Cancel};
                var ok=new NikaSSettingsButton{Text="Проверить",DialogResult=DialogResult.OK,Enabled=ConversationExtension.ValidDigest(digest.Text.Trim())};
                digest.TextChanged+=(s,e)=>ok.Enabled=ConversationExtension.ValidDigest(digest.Text.Trim());
                footer.Controls.Add(cancel);footer.Controls.Add(ok);content.Controls.Add(footer,0,2);
                dialog.Controls.Add(content);dialog.AcceptButton=ok;dialog.CancelButton=cancel;
                Brand.Apply(dialog);Brand.ButtonStyle(ok,true);
                dialog.ApplyChrome();
                if(dialog.ShowDialog(this)!=DialogResult.OK)return;
                treePin=digest.Text.Trim();
            }
            RefreshState();
        }
        bool Can(int index,ExtensionAction action){
            if(index==TreeRow)return tree!=null&&tree.Can(action);
            if(index==ExplorerRow)return explorer!=null&&explorer.Can(action);
            return index>=0&&states!=null&&index<states.Length&&states[index].Can(action);
        }
        void SetCommands(){
            int i=Selected;var state=i<0||states==null||i>=states.Length?null:states[i];
            install.Enabled=!busy&&!demo&&Can(i,ExtensionAction.Install);
            update.Enabled=!busy&&!demo&&(Can(i,ExtensionAction.Update)||(state!=null&&state.Can(ExtensionAction.Recover)));
            remove.Enabled=!busy&&!demo&&Can(i,ExtensionAction.Remove);
            approve.Visible=i==TreeRow;approve.Enabled=!busy&&!demo&&i==TreeRow;
            refresh.Enabled=!busy;close.Enabled=!busy;
            Brand.ButtonStyle(install,install.Enabled);Brand.ButtonStyle(update,!install.Enabled&&update.Enabled);
            detail.Text=demo?"Демонстрационные данные. Команды установки отключены.":i==ExplorerRow?explorer.Detail:i==TreeRow?tree.Detail:state==null?"Выберите расширение.":String.IsNullOrWhiteSpace(state.Detail)?"Сохраните документы и закройте выбранное приложение Office перед изменением.":state.Detail;
            install.Text=i==TreeRow?"Включить эксперимент":"Установить";
            remove.Text=i==TreeRow?"Отключить и удалить":"Удалить";
            update.Text=i==TreeRow?"Переустановить эксперимент":state!=null&&state.State==ExtensionState.NeedsRecovery?"Восстановить":state!=null&&state.State==ExtensionState.Current?"Переустановить":"Обновить";
        }
        async void Execute(ExtensionAction action){
            int i=Selected;if(busy||demo||!Can(i,action))return;
            bool isExplorer=i==ExplorerRow,isTree=i==TreeRow;var spec=isExplorer||isTree?null:OfficeExtensions.Specs[i];
            string verb=action==ExtensionAction.Remove?"Удалить":action==ExtensionAction.Install?"Установить":action==ExtensionAction.Recover?"Восстановить":"Обновить / переустановить";
            string prompt=isTree?(action==ExtensionAction.Remove?"Отключить эксперимент и удалить отдельную надстройку дерева?":"Явно включить экспериментальное дерево переписки ("+ConversationExtension.Version+")?")+
                "\nСохраните работу, закройте Outlook и Mail Ticker. Office Link и настройки Ленты не меняются."
                :isExplorer?verb+" «Отправить через Outlook» для текущего пользователя?\nИспользуется MSIX издателя "+ExplorerExtension.Publisher+". Windows проверит доверие к подписи.":verb+" Office Tools Add-in для "+spec.App+"?\nСохраните документы и закройте "+spec.App+". Используется локальный проверенный комплект "+OfficeExtensions.Version+". При удалении восстанавливается прежнее состояние Link и дерева.";
            if(MessageBox.Show(this,prompt,"Расширения",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
            busy=true;result.Text="Выполняется: "+verb+"…";SetCommands();
            string message;
            try{message=await Task.Run(()=>isTree?ConversationExtension.Run(root,treePin,action):isExplorer?ExplorerExtension.Run(root,action):OfficeExtensions.Run(root,spec,action));}
            catch(Exception ex){message=ex.Message;}
            finally{busy=false;RefreshState();}
            result.Text=message.Split('\n')[0];
            MessageBox.Show(this,message,"Результат операции",MessageBoxButtons.OK,message.StartsWith("Ошибка")||message.StartsWith("Команда недоступна")||message.StartsWith("Windows Appx:")?MessageBoxIcon.Warning:MessageBoxIcon.Information);
        }
    }
}
