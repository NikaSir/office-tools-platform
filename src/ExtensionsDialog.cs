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
        readonly NikaSSettingsButton close=new NikaSSettingsButton{Name="CloseExtensions",Text="Закрыть",DialogResult=DialogResult.Cancel};
        ExtensionInfo[] states;
        ExplorerInfo explorer;
        ConversationInfo tree;
        string treePin;
        readonly NikaSSettingsButton approve=new NikaSSettingsButton{Name="ApproveTreePackage",Text="Подтвердить SHA-256"};
        const int ExplorerRow=2, TreeRow=3;
        bool busy,checking,keepAlive,refreshPending,initializingRows;
        int refreshGeneration;
        readonly System.Windows.Forms.Timer openTimer=new System.Windows.Forms.Timer{Interval=150};
        internal bool OperationInProgress=>busy;
        readonly Func<ExtensionSpec,ExtensionInfo> inspect;
        readonly Func<ExplorerInfo> inspectExplorer;
        readonly Func<string,ConversationInfo> inspectTree;
        readonly Func<bool> allowMutation;
        internal ExtensionsDialog(string root,Icon icon,bool demo=false,Func<ExtensionSpec,ExtensionInfo> inspect=null,Func<ExplorerInfo> inspectExplorer=null,Func<string,ConversationInfo> inspectTree=null,Func<bool> allowMutation=null,bool keepAlive=false) {
            this.root=root;this.demo=demo;this.keepAlive=keepAlive;
            SuspendLayout();
            this.allowMutation=allowMutation??(()=>true);
            this.inspect=inspect??(spec=>OfficeExtensions.Inspect(root,spec));
            this.inspectExplorer=inspectExplorer??(()=>ExplorerExtension.ReadState(root));
            this.inspectTree=inspectTree??(pin=>ConversationExtension.Inspect(root,pin));
            Text="Расширения Office";Icon=icon;Size=new Size(920,560);MinimumSize=new Size(700,470);AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(24,16,24,18)};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute,90));body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Absolute,36));
            body.Controls.Add(new Label{Text="Управление расширениями Office Tools",AutoSize=true,Font=new Font("Segoe UI",11F,FontStyle.Bold),Margin=new Padding(0,0,0,10)},0,0);
            if(!SystemInformation.HighContrast)list.BorderStyle=BorderStyle.FixedSingle;
            list.Columns.Add("Расширение",240);list.Columns.Add("Состояние",320);list.Columns.Add("Комплект",145);
            body.Controls.Add(list,0,1);body.Controls.Add(detail,0,2);
            var commands=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=Padding.Empty};
            commands.Controls.AddRange(new Control[]{install,update,remove,approve,refresh});body.Controls.Add(commands,0,3);body.Controls.Add(result,0,4);
            Controls.Add(body);Controls.Add(DialogChrome.Footer(close,null));CancelButton=close;
            Brand.Apply(this);Brand.ButtonStyle(close,false);
            list.SelectedIndexChanged+=(s,e)=>{if(!initializingRows)SetCommands();};
            refresh.Click+=async(s,e)=>await RefreshState();
            approve.Click+=(s,e)=>Approve();
            install.Click+=(s,e)=>Execute(ExtensionAction.Install);
            update.Click+=(s,e)=>Execute(states!=null&&Selected>=0&&Selected<states.Length&&states[Selected]!=null&&states[Selected].State==ExtensionState.NeedsRecovery?ExtensionAction.Recover:ExtensionAction.Update);
            remove.Click+=(s,e)=>Execute(ExtensionAction.Remove);
            close.Click+=(s,e)=>Close();
            FormClosing+=(s,e)=>{
                if(busy){e.Cancel=true;return;}
                if(this.keepAlive&&e.CloseReason==CloseReason.UserClosing){e.Cancel=true;Hide();SavePlacement(false);}
            };
            InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(!demo)RememberPlacement("extensions-window.txt");
            // Populate lightweight placeholders before showing the window; no OS probes in the constructor.
            if(demo)ShowDemo();else ResetRows();
            openTimer.Tick+=async(s,e)=>{openTimer.Stop();if(Visible)await RefreshState();};
            VisibleChanged+=(s,e)=>{
                if(Disposing||IsDisposed)return;
                if(Visible){if(demo)ShowDemo();else{refreshPending=true;SetCommands();openTimer.Start();}}
                else if(this.keepAlive){openTimer.Stop();refreshPending=false;refreshGeneration++;treePin=null;tree=null;Row(TreeRow,"Требуется проверка","Эксперимент");SetCommands();}
            };
            ResumeLayout(true);
        }
        internal void CloseForExit(){keepAlive=false;Close();}
        protected override void Dispose(bool disposing){if(disposing){keepAlive=false;openTimer.Dispose();}base.Dispose(disposing);}
        int Selected=>list.SelectedIndices.Count==0?-1:list.SelectedIndices[0];
        void ResetRows(){
            int selected=Math.Max(0,Selected);
            states=new ExtensionInfo[OfficeExtensions.Specs.Length];explorer=null;tree=null;
            initializingRows=true;list.BeginUpdate();list.Items.Clear();
            foreach(var spec in OfficeExtensions.Specs)AddRow("Office Tools Add-in — "+spec.App);
            AddRow("Отправить через Outlook");AddRow("Дерево переписки — Outlook");
            list.Items[Math.Min(selected,list.Items.Count-1)].Selected=true;
            list.EndUpdate();initializingRows=false;SetCommands();
        }
        void AddRow(string name){var item=new ListViewItem(name);item.SubItems.Add("Проверяется…");item.SubItems.Add("—");list.Items.Add(item);}
        void Row(int index,string state,string package){list.Items[index].SubItems[1].Text=state;list.Items[index].SubItems[2].Text=package;}
        void PutOffice(int i,ExtensionInfo info){states[i]=info;Row(i,OfficeExtensions.StateText(info.State),info.PackageReady?OfficeExtensions.Version:"Недоступен");SetCommands();}
        void PutExplorer(ExplorerInfo info){explorer=info;Row(ExplorerRow,info.Status,info.SignedCandidate?ExplorerExtension.DisplayVersion:"Нужна подпись");SetCommands();}
        void PutTree(ConversationInfo info){tree=info;Row(TreeRow,ConversationExtension.Caption(info.State),info.PackageReady?ConversationExtension.Version:"Эксперимент");SetCommands();}
        void ShowDemo(){
            ResetRows();PutOffice(0,new ExtensionInfo{State=ExtensionState.Current,PackageReady=true});
            PutOffice(1,new ExtensionInfo{State=ExtensionState.NotRegistered,PackageReady=true});
            PutExplorer(new ExplorerInfo{Known=true,Supported=true,Status="Не зарегистрирован",Detail="Требуется подписанный MSIX."});
            PutTree(new ConversationInfo{State=ConversationState.Absent,Detail="Эксперимент выключен."});
        }
        bool Alive=>!IsDisposed&&!Disposing&&IsHandleCreated;
        async Task RefreshState(){
            if(checking||busy){refreshPending=true;return;}
            if(demo){ShowDemo();return;}
            checking=true;refreshPending=false;result.Text="Проверка состояния…";SetCommands();
            int generation=refreshGeneration;string pin=treePin;
            try{
                for(int i=0;i<OfficeExtensions.Specs.Length;i++){
                    var spec=OfficeExtensions.Specs[i];
                    ExtensionInfo info;
                    try{info=await Task.Run(()=>inspect(spec));}catch(Exception ex){info=new ExtensionInfo{State=ExtensionState.Unknown,Detail=ex.Message};}
                    if(!Alive||generation!=refreshGeneration||!Visible)return;PutOffice(i,info);
                }
                ExplorerInfo exp;
                try{exp=await Task.Run(inspectExplorer);}catch(Exception ex){exp=new ExplorerInfo{Known=false,Status="Требуется проверка",Detail=ex.Message};}
                if(!Alive||generation!=refreshGeneration||!Visible)return;PutExplorer(exp);
                ConversationInfo conversation;
                try{conversation=await Task.Run(()=>inspectTree(pin));}catch(Exception ex){conversation=new ConversationInfo{State=ConversationState.Error,Detail=ex.Message};}
                if(!Alive||generation!=refreshGeneration||!Visible)return;PutTree(conversation);result.Text="Проверка завершена.";
            }finally{checking=false;if(Alive){SetCommands();if(Visible&&refreshPending)openTimer.Start();}}
        }
        sealed class ApprovalWindow:NikaSWindow {
            internal void ApplyChrome(){InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);}
        }
        async void Approve(){
            if(busy||checking||refreshPending||demo||Selected!=TreeRow)return;
            using(var dialog=new ApprovalWindow{Text="Подтверждение комплекта дерева",Size=new Size(650,285),MinimumSize=new Size(550,250),
                StartPosition=FormStartPosition.CenterParent,MinimizeBox=false,MaximizeBox=false}){
                Brand.FormStyle(dialog);
                var content=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(20)};
                content.RowStyles.Add(new RowStyle(SizeType.Percent,100));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                content.Controls.Add(new Label{Dock=DockStyle.Fill,Text="При необходимости сверки введите закреплённый SHA-256 файла OfficeMailTicker.integrity из отчёта проверенной сборки GitHub Actions Mail Ticker "+ConversationExtension.Version+". Не вычисляйте ожидаемую сумму из проверяемого комплекта. Комплект beta026 уже содержит независимую проверенную сумму."},0,0);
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
            await RefreshState();
        }
        bool Can(int index,ExtensionAction action){
            if(index==TreeRow)return tree!=null&&tree.Can(action);
            if(index==ExplorerRow)return explorer!=null&&explorer.Can(action);
            return index>=0&&states!=null&&index<states.Length&&states[index]!=null&&states[index].Can(action);
        }
        void SetCommands(){
            int i=Selected;var state=i<0||states==null||i>=states.Length?null:states[i];
            install.Enabled=!busy&&!checking&&!refreshPending&&!demo&&Can(i,ExtensionAction.Install);
            update.Enabled=!busy&&!checking&&!refreshPending&&!demo&&(Can(i,ExtensionAction.Update)||(state!=null&&state.Can(ExtensionAction.Recover)));
            remove.Enabled=!busy&&!checking&&!refreshPending&&!demo&&Can(i,ExtensionAction.Remove);
            approve.Visible=i==TreeRow;approve.Enabled=!busy&&!checking&&!refreshPending&&!demo&&i==TreeRow;
            refresh.Enabled=!busy&&!checking&&!refreshPending;close.Enabled=!busy;
            Brand.ButtonStyle(install,install.Enabled);Brand.ButtonStyle(update,!install.Enabled&&update.Enabled);
            detail.Text=refreshPending?"Сохранённые данные. Ожидается повторная проверка.":demo?"Демонстрационные данные. Команды установки отключены.":i==ExplorerRow?(explorer?.Detail??"Проверяется…"):i==TreeRow?(tree?.Detail??"Проверяется…"):state==null?(checking?"Проверяется…":"Выберите расширение."):String.IsNullOrWhiteSpace(state.Detail)?"Сохраните документы и закройте выбранное приложение Office перед изменением.":state.Detail;
            install.Text=i==TreeRow?"Включить эксперимент":"Установить";
            remove.Text=i==TreeRow?(tree!=null&&tree.Legacy?"Отключить и удалить":"Отключить эксперимент"):"Удалить";
            update.Text=i==TreeRow?"Переустановить эксперимент":state!=null&&state.State==ExtensionState.NeedsRecovery?"Восстановить":state!=null&&state.State==ExtensionState.Current?"Переустановить":"Обновить";
        }
        async void Execute(ExtensionAction action){
            int i=Selected;if(busy||checking||refreshPending||demo||!Can(i,action))return;
            if(!allowMutation()){MessageBox.Show(this,"Дождитесь завершения запуска приложений Launcher.","Расширения");return;}
            bool isExplorer=i==ExplorerRow,isTree=i==TreeRow;var spec=isExplorer||isTree?null:OfficeExtensions.Specs[i];
            string verb=action==ExtensionAction.Remove?"Удалить":action==ExtensionAction.Install?"Установить":action==ExtensionAction.Recover?"Восстановить":"Обновить / переустановить";
            string prompt=isTree?(action==ExtensionAction.Remove?(tree!=null&&tree.Legacy?"Отключить и удалить прежнюю отдельную надстройку дерева?":"Отключить встроенное дерево, сохранив единую надстройку?"):"Явно включить встроенное дерево переписки ("+ConversationExtension.Version+")?")+
                "\nСохраните работу, закройте Outlook и Mail Ticker. Ссылки, календарь и настройки Ленты не меняются."
                :isExplorer?verb+" «Отправить через Outlook» для текущего пользователя?\nИспользуется MSIX издателя "+ExplorerExtension.Publisher+". Windows проверит доверие к подписи.":verb+" Office Tools Add-in для "+spec.App+"?\nСохраните документы и закройте "+spec.App+". Используется локальный проверенный комплект "+OfficeExtensions.Version+". При удалении восстанавливается прежнее состояние Link и дерева.";
            if(MessageBox.Show(this,prompt,"Расширения",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)return;
            if(!allowMutation()){MessageBox.Show(this,"Дождитесь завершения запуска приложений Launcher.","Расширения");return;}
            busy=true;result.Text="Выполняется: "+verb+"…";SetCommands();
            string message;
            try{message=await Task.Run(()=>isTree?ConversationExtension.Run(root,treePin,action):isExplorer?ExplorerExtension.Run(root,action):OfficeExtensions.Run(root,spec,action));}
            catch(Exception ex){message=ex.Message;}
            finally{busy=false;}
            await RefreshState();if(!Alive)return;
            result.Text=message.Split('\n')[0];
            MessageBox.Show(this,message,"Результат операции",MessageBoxButtons.OK,message.StartsWith("Ошибка")||message.StartsWith("Команда недоступна")||message.StartsWith("Windows Appx:")?MessageBoxIcon.Warning:MessageBoxIcon.Information);
        }
    }
}

