using System;
using System.Drawing;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
namespace OfficeTools {
    internal static class DialogChrome {
        internal static Label VersionLabel(string name="DialogVersion",bool inset=true){
            var label=new Label{Name=name,Text="Версия "+Brand.Version,ForeColor=NikaSColors.Secondary,AutoSize=true,Dock=DockStyle.Fill,Margin=new Padding(0,2,0,0),Padding=inset?new Padding(18,6,18,3):new Padding(0,6,0,3),TextAlign=ContentAlignment.MiddleLeft};
            var font=new Font("Segoe UI",9f,FontStyle.Regular,GraphicsUnit.Point);label.Font=font;label.Disposed+=(s,e)=>font.Dispose();return label;
        }
        internal static TableLayoutPanel Footer(Button ok,Button cancel,Button reset=null){
            var footer=new TableLayoutPanel{Name="DialogFooter",Dock=DockStyle.Bottom,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,RowCount=2,Margin=Padding.Empty};
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footer.Controls.Add(VersionLabel(),0,0);
            var bar=new TableLayoutPanel{Name="DialogCommandBar",Dock=DockStyle.Fill,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=2,RowCount=1,Padding=new Padding(15,0,15,8),Margin=Padding.Empty};
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var commands=new FlowLayoutPanel{AutoSize=true,Anchor=AnchorStyles.Right,WrapContents=false,Margin=Padding.Empty};
            if(cancel!=null){cancel.MinimumSize=new Size(94,36);commands.Controls.Add(cancel);}
            ok.MinimumSize=new Size(108,36);commands.Controls.Add(ok);bar.Controls.Add(commands,1,0);
            if(reset!=null){reset.Anchor=AnchorStyles.Left;bar.Controls.Add(reset,0,0);}
            if(cancel!=null){var font=new Font("Segoe UI",11f,FontStyle.Bold,GraphicsUnit.Point);ok.Font=font;ok.Disposed+=(s,e)=>font.Dispose();}
            footer.Paint+=(sender,args)=>{if(!SystemInformation.HighContrast)using(var pen=new Pen(LauncherAppearance.Dark(bar)?DarkColors.Border:NikaSColors.Border))args.Graphics.DrawLine(pen,0,0,footer.ClientSize.Width,0);};
            footer.Controls.Add(bar,0,1);return footer;
        }
    }
    internal sealed class ProfileDialog:NikaSWindow {
        readonly TextBox name=new TextBox{Name="ProfileName",MaxLength=150};
        readonly NikaSSettingsChoice selector=new NikaSSettingsChoice{Name="ProfileSelector",DropDownStyle=ComboBoxStyle.DropDownList};
        readonly NikaSSettingsChoice autoSelector=new NikaSSettingsChoice{Name="AutoStartProfile",DropDownStyle=ComboBoxStyle.DropDownList};
        readonly NikaSSettingsChoice launchSelector=new NikaSSettingsChoice{Name="LaunchProfile",DropDownStyle=ComboBoxStyle.DropDownList};
        readonly NikaSSettingsChoice appearance=new NikaSSettingsChoice{Name="Appearance",AccessibleName="Оформление",DropDownStyle=ComboBoxStyle.DropDownList,Dock=DockStyle.Fill};
        readonly NikaSSettingsChoice colorMode=new NikaSSettingsChoice{Name="ColorMode",AccessibleName="Цветовой режим",DropDownStyle=ComboBoxStyle.DropDownList,Dock=DockStyle.Fill};
        readonly string[] appearanceValues={"OfficeTools","Classic"}, colorModeValues={"System","Light","Dark"};
        bool appearancePosted;
        readonly NikaSSettingsCheckBox animateWindows=new NikaSSettingsCheckBox{Name="AnimateWindows",Text="Плавное появление окон",AutoSize=true,Styled=true};
        readonly NumericUpDown animationDuration=new NumericUpDown{Name="AnimationDuration",AccessibleName="Длительность анимации, мс",Minimum=Catalog.MinAnimationDurationMs,Maximum=Catalog.MaxAnimationDurationMs,Increment=50,Width=100};
        readonly CheckedListBox members=new CheckedListBox{Name="ProfileMembers",CheckOnClick=true,IntegralHeight=false};
        readonly NikaSSettingsCheckBox startup=new NikaSSettingsCheckBox{Name="Startup",Text="Запускать Launcher вместе с Windows",AutoSize=true,Styled=true};
        readonly TextBox search=new TextBox{Name="ProfileSearch",AccessibleName="Поиск приложений профиля"};
        readonly Label count=new Label{Name="ProfileCount",AutoSize=true,ForeColor=NikaSColors.Secondary};
        readonly Label startupStatus=new Label{Name="StartupStatus",AutoSize=true,ForeColor=NikaSColors.Secondary};
        readonly NikaSSettingsButton create=new NikaSSettingsButton{Name="NewProfile",Text="+ Создать",AutoSize=true};
        readonly NikaSSettingsButton delete=new NikaSSettingsButton{Name="DeleteProfile",Text="Удалить",AutoSize=true};
        readonly Catalog draft;
        readonly NikaSSettingsPages tabs=new NikaSSettingsPages{Name="SettingsTabs",Dock=DockStyle.Fill};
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
        internal ProfileDialog(Catalog original,bool start,Icon icon,bool remember,Action<Catalog,bool> apply=null,int initialTab=1,Action openExtensions=null){
            draft=original.Copy();
            Text="Настройки загрузчика";Icon=icon;Size=new Size(760,690);MinimumSize=new Size(600,680);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            // The scroll viewport owns all content. Only the application list grows; footer is outside it.
            // At small monitor heights the entire body can scroll, never clip the last combo box.
            var viewport=new Panel{Name="ProfileViewport",Dock=DockStyle.Fill,AutoScroll=true};
            var body=new TableLayoutPanel{Name="ProfileBody",Dock=DockStyle.Top,ColumnCount=1,RowCount=3,Padding=new Padding(24,16,24,18),Margin=Padding.Empty};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.RowStyles.Add(new RowStyle(SizeType.Percent,100));body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            TableLayoutPanel Section(string sectionName){
                var section=new TableLayoutPanel{Name=sectionName,Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,Margin=Padding.Empty};
                section.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));return section;
            }
            void Row(TableLayoutPanel section,Control control){
                int row=section.RowCount++;section.RowStyles.Add(new RowStyle(SizeType.AutoSize));section.Controls.Add(control,0,row);
            }
            Label Heading(string label)=>new Label{Text=label,AutoSize=true,Font=new Font("Segoe UI",11f,FontStyle.Bold),Margin=new Padding(0,0,0,6)};
            var top=Section("ProfileIdentity");
            Row(top,Heading("Профили"));
            var profileRow=new TableLayoutPanel{ColumnCount=3,Dock=DockStyle.Top,AutoSize=true,Margin=Padding.Empty,Padding=new Padding(0,0,0,4)};
            profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));profileRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            selector.Dock=DockStyle.Fill;selector.AccessibleName="Редактируемый профиль";profileRow.Controls.Add(selector,0,0);profileRow.Controls.Add(create,1,0);profileRow.Controls.Add(delete,2,0);Row(top,profileRow);
            Row(top,new Label{Text="Имя профиля",AutoSize=true,Margin=new Padding(0,6,0,4)});
            name.Dock=DockStyle.Top;name.Margin=new Padding(0,0,0,10);Row(top,name);
            Row(top,Heading("Приложения профиля"));
            var searchRow=new TableLayoutPanel{ColumnCount=2,AutoSize=true,Dock=DockStyle.Top,Margin=new Padding(0,0,0,6)};
            searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));searchRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            searchRow.Controls.Add(new Label{Text="Поиск",AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(0,0,12,0)},0,0);
            search.Dock=DockStyle.Fill;searchRow.Controls.Add(search,1,0);Row(top,searchRow);
            count.Margin=new Padding(0,0,0,5);Row(top,count);
            body.Controls.Add(top,0,0);
            members.Dock=DockStyle.Fill;members.Margin=new Padding(0,0,0,10);members.AccessibleName="Приложения выбранного профиля";members.HorizontalScrollbar=true;
            body.Controls.Add(members,0,1);
            var bottom=Section("ProfileHint");
            var hint=new Label{Text="Приложение может входить в несколько профилей. Ярлыки LNK исключены.",AutoSize=true,Margin=new Padding(0,0,0,12)};
            Row(bottom,hint);
            var startupPanel=Section("ProfileStartupBlock");
            startupPanel.Padding=new Padding(24,16,24,18);
            Row(startupPanel,Heading("Запуск Launcher"));
            Row(startupPanel,new Label{Text="Профиль при обычном запуске Launcher",AutoSize=true,Margin=new Padding(0,0,0,4)});
            launchSelector.Dock=DockStyle.Top;launchSelector.Margin=new Padding(0,0,0,9);launchSelector.AccessibleName="Профиль запуска Launcher";Row(startupPanel,launchSelector);
            Row(startupPanel,Heading("Вход в Windows"));
            startup.Checked=start;startup.Margin=new Padding(0,0,0,9);Row(startupPanel,startup);
            Row(startupPanel,new Label{Text="Профиль при входе в Windows",AutoSize=true,Margin=new Padding(0,0,0,4)});
            autoSelector.Dock=DockStyle.Top;autoSelector.Margin=new Padding(0,0,0,7);autoSelector.AccessibleName="Профиль автозапуска";Row(startupPanel,autoSelector);
            startupStatus.Margin=new Padding(0,0,0,2);Row(startupPanel,startupStatus);
            body.Controls.Add(bottom,0,2);viewport.Controls.Add(body);
            var cancel=new NikaSSettingsButton{Name="CancelSettings",Text="Отмена",DialogResult=DialogResult.Cancel};
            cancel.Click+=(s,e)=>Close();
            var ok=new NikaSSettingsButton{Name="SaveProfiles",Text="Сохранить"};
            
            var general=new TabPage("Общие"){BackColor=Color.White};
            var profiles=new TabPage("Профили"){BackColor=Color.White};
            var autostart=new TabPage("Автозапуск"){BackColor=Color.White,AutoScroll=true};
            autostart.Controls.Add(startupPanel);
            startupPanel.SizeChanged+=(s,e)=>startupStatus.MaximumSize=new Size(Math.Max(1,startupPanel.ClientSize.Width-startupPanel.Padding.Horizontal-4),0);
            var outlook=new TabPage("Outlook"){BackColor=Color.White};
            var components=new TabPage("Компоненты"){BackColor=Color.White};
            var extensions=new TabPage("Расширения"){BackColor=Color.White};
            var backup=new TabPage("Резервное копирование"){BackColor=Color.White};
            tabs.TabPages.AddRange(new[]{general,profiles,autostart,outlook,components,extensions,backup});
            InfoPage(backup,"Резервное копирование","Сохраните действующие настройки всех компонентов в ZIP. Восстановление требует перезапуска и отдельного подтверждения; расширения регистрируются штатно.");
            var backupPanel=(TableLayoutPanel)backup.Controls[0];
            var saveBackup=new NikaSSettingsButton{Name="ExportSettings",Text="Сохранить настройки…",AutoSize=true,Enabled=remember,Margin=new Padding(0,16,0,0)};
            var restoreBackup=new NikaSSettingsButton{Name="ImportSettings",Text="Восстановить настройки…",AutoSize=true,Enabled=remember,Margin=new Padding(0,8,0,0)};
            saveBackup.Click+=(s,e)=>SettingsBackupUi.Save(this);restoreBackup.Click+=(s,e)=>SettingsBackupUi.Stage(this);
            backupPanel.Controls.Add(saveBackup,0,2);backupPanel.Controls.Add(restoreBackup,0,3);
            var history=new NikaSSettingsButton{Name="SettingsRecoveryHistory",Text="Архивы и журналы восстановления…",AutoSize=true,Enabled=remember,Margin=new Padding(0,8,0,0)};
            history.Click+=(s,e)=>SettingsBackupUi.OpenHistory(this);backupPanel.Controls.Add(history,0,4);
            var info=InfoPage(extensions,"Расширения Office","Проверка состояния, установка, обновление и удаление расширений Outlook, Word и Проводника.");
            info.Name="ExtensionInfo";
            var manageExtensions=new NikaSSettingsButton{Name="ExtensionsButton",Text="Управление расширениями…",AutoSize=true,Enabled=openExtensions!=null,Margin=new Padding(0,16,0,0)};
            manageExtensions.Click+=(s,e)=>openExtensions?.Invoke();
            ((TableLayoutPanel)extensions.Controls[0]).Controls.Add(manageExtensions,0,2);
            profiles.Controls.Add(viewport);
            var generalPanel=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=1,Padding=new Padding(24,16,24,18)};
            generalPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));general.AutoScroll=true;general.Controls.Add(generalPanel);
            Row(generalPanel,Heading("Внешний вид"));
            var appearanceRows=new TableLayoutPanel{Name="AppearanceRows",AutoSize=false,Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right,ColumnCount=2,RowCount=2,Margin=new Padding(8,0,0,12),Padding=new Padding(0,0,0,3)};
            appearanceRows.RowStyles.Add(new RowStyle(SizeType.Absolute,34));
            appearanceRows.RowStyles.Add(new RowStyle(SizeType.Absolute,34));
            appearanceRows.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            appearanceRows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            appearance.Items.AddRange(new[] {"Office Tools","Классическое"});colorMode.Items.AddRange(new[]{"Системная","Светлая","Тёмная"});
            appearance.SelectedIndex=Math.Max(0,Array.IndexOf(appearanceValues,draft.Appearance));colorMode.SelectedIndex=Math.Max(0,Array.IndexOf(colorModeValues,draft.ColorMode));
            var appearanceLabel=new Label{Text="Оформление",AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(0,3,14,3)};
            var colorModeLabel=new Label{Text="Цветовой режим",AutoSize=true,Anchor=AnchorStyles.Left,Margin=new Padding(0,3,14,3)};
            foreach(var chooser in new[]{appearance,colorMode}){
                chooser.Dock=DockStyle.None;
                chooser.Anchor=AnchorStyles.Left|AnchorStyles.Right;
                chooser.Margin=new Padding(0,3,0,3);
            }
            appearanceRows.Controls.Add(appearanceLabel,0,0);
            appearanceRows.Controls.Add(appearance,1,0);
            appearanceRows.Controls.Add(colorModeLabel,0,1);
            appearanceRows.Controls.Add(colorMode,1,1);
            // The WinForms nested AutoSize table can report less than a native
            // ComboBox's fixed height. Allocate measured rows and a minimum full
            // table height. Recalculate for inherited font and per-monitor DPI.
            bool sizingAppearance=false;
            void MeasureAppearanceRows(){
                if(sizingAppearance||appearanceRows.IsDisposed)return;
                sizingAppearance=true;
                try{
                    int RowHeight(ComboBox chooser,Label label)=>Math.Max(Math.Max(chooser.Height,chooser.PreferredHeight)+chooser.Margin.Vertical,
                        label.PreferredHeight+label.Margin.Vertical)+2;
                    int first=RowHeight(appearance,appearanceLabel),second=RowHeight(colorMode,colorModeLabel);
                    int total=first+second+appearanceRows.Padding.Vertical;
                    if(appearanceRows.RowStyles[0].Height!=first)appearanceRows.RowStyles[0].Height=first;
                    if(appearanceRows.RowStyles[1].Height!=second)appearanceRows.RowStyles[1].Height=second;
                    if(appearanceRows.MinimumSize.Height!=total)appearanceRows.MinimumSize=new Size(0,total);
                    if(appearanceRows.Height!=total)appearanceRows.Height=total;
                }finally{sizingAppearance=false;}
            }
            appearanceRows.Layout+=(s,e)=>MeasureAppearanceRows();
            appearance.FontChanged+=(s,e)=>MeasureAppearanceRows();colorMode.FontChanged+=(s,e)=>MeasureAppearanceRows();
            appearanceRows.DpiChangedAfterParent+=(s,e)=>MeasureAppearanceRows();
            Row(generalPanel,appearanceRows);
            MeasureAppearanceRows();
            void UpdateAppearanceDraft(){
                if(appearance.SelectedIndex<0||colorMode.SelectedIndex<0)return;
                draft.Appearance=appearanceValues[appearance.SelectedIndex];draft.ColorMode=colorModeValues[colorMode.SelectedIndex];
                if(!IsHandleCreated||!Visible){SetAppearance(draft.Appearance,draft.ColorMode);return;}
                if(appearancePosted)return;appearancePosted=true;
                BeginInvoke((Action)(()=>{appearancePosted=false;if(!IsDisposed&&!Disposing&&!appearance.DroppedDown&&!colorMode.DroppedDown)SetAppearance(draft.Appearance,draft.ColorMode);}));
            }
            appearance.SelectedIndexChanged+=(s,e)=>UpdateAppearanceDraft();colorMode.SelectedIndexChanged+=(s,e)=>UpdateAppearanceDraft();
            appearance.DropDownClosed+=(s,e)=>UpdateAppearanceDraft();colorMode.DropDownClosed+=(s,e)=>UpdateAppearanceDraft();
            Row(generalPanel,Heading("Поведение"));
            animateWindows.Checked=draft.AnimateWindows;Row(generalPanel,animateWindows);animationDuration.Value=draft.AnimationDurationMs;animationDuration.Enabled=draft.AnimateWindows;
            var durationRow=new FlowLayoutPanel{AutoSize=true,WrapContents=false,Margin=new Padding(8,3,0,10)};
            durationRow.Controls.Add(new Label{Text="Длительность, мс",AutoSize=true,Margin=new Padding(0,5,12,0)});
            durationRow.Controls.Add(animationDuration);Row(generalPanel,durationRow);
            animateWindows.CheckedChanged+=(s,e)=>{draft.AnimateWindows=animateWindows.Checked;animationDuration.Enabled=animateWindows.Checked;};
            animationDuration.ValueChanged+=(s,e)=>draft.AnimationDurationMs=(int)animationDuration.Value;
            // Lifecycle is mandatory; preserve the obsolete data field for rollback only.
            var closeHint=new Label{Text="Agenda и Mail Ticker запускаются и завершаются вместе с Launcher. Управление Outlook настраивается отдельно.",AutoSize=true,MaximumSize=new Size(500,0),Margin=new Padding(0,4,0,10)};Row(generalPanel,closeHint);
            Row(generalPanel,new Label{Name="GeneralInfo",Text="Приложений в каталоге: "+draft.Entries.Count+"\nПрофилей: "+draft.Profiles.Count,AutoSize=true});
            general.SizeChanged+=(s,e)=>{var width=Math.Max(100,general.ClientSize.Width-48);animateWindows.MaximumSize=new Size(width,0);closeHint.MaximumSize=new Size(width,0);};

            Label outlookInfo=InfoPage(outlook,"Классический Outlook","Наличие Outlook: ожидает проверки.");
            var outlookPanel=(TableLayoutPanel)outlook.Controls[0];
            var manage=new NikaSSettingsCheckBox{Name="ManageOutlook",Text="Управлять Outlook из Launcher",AutoSize=true,Styled=true,Checked=draft.ManageOutlook};
            var mainWindow=new NikaSSettingsChoice{Name="MainOutlookWindow",AccessibleName="Состояние основного окна",DropDownStyle=ComboBoxStyle.DropDownList,Dock=DockStyle.Top};
            mainWindow.Items.AddRange(new object[]{"Как есть","Развернуть на весь экран"});
            mainWindow.SelectedIndex=draft.MaximizeOutlookOnOpen?1:0;
            mainWindow.SelectedIndexChanged+=(s,e)=>draft.MaximizeOutlookOnOpen=mainWindow.SelectedIndex==1;
            var mainWindowLabel=new Label{Text=mainWindow.AccessibleName,AutoSize=true,Margin=new Padding(3,10,3,3)};
            outlookPanel.Controls.Add(mainWindowLabel,0,2);
            outlookPanel.Controls.Add(mainWindow,0,3);
            outlookPanel.Controls.Add(manage,0,4);
            var outlookOptions=new[]{
                new NikaSSettingsCheckBox{Name="StartOutlook",Text="Запускать Outlook при запуске Launcher",Checked=draft.StartOutlook},
                new NikaSSettingsCheckBox{Name="MinimizeOutlook",Text="Запрашивать свёрнутый автоматический запуск",Checked=draft.MinimizeOutlook},
                new NikaSSettingsCheckBox{Name="HoldOutlook",Text="Удерживать Outlook запущенным",Checked=draft.HoldOutlook},
                new NikaSSettingsCheckBox{Name="RecoverOutlook",Text="Восстанавливать после подтверждённого сбоя",Checked=draft.RecoverOutlook},
                new NikaSSettingsCheckBox{Name="CloseOutlook",Text="Завершать собственный Outlook при выходе",Checked=draft.CloseOutlook}};
            int outlookRow=5;foreach(var option in outlookOptions){option.AutoSize=true;option.Margin=new Padding(3,5,3,5);option.Styled=true;option.Enabled=manage.Checked;outlookPanel.Controls.Add(option,0,outlookRow++);}
            manage.CheckedChanged+=(s,e)=>{draft.ManageOutlook=manage.Checked;foreach(var option in outlookOptions)option.Enabled=manage.Checked;};
            outlookOptions[0].CheckedChanged+=(s,e)=>draft.StartOutlook=outlookOptions[0].Checked;
            outlookOptions[1].CheckedChanged+=(s,e)=>draft.MinimizeOutlook=outlookOptions[1].Checked;
            outlookOptions[2].CheckedChanged+=(s,e)=>draft.HoldOutlook=outlookOptions[2].Checked;
            outlookOptions[3].CheckedChanged+=(s,e)=>draft.RecoverOutlook=outlookOptions[3].Checked;
            outlookOptions[4].CheckedChanged+=(s,e)=>draft.CloseOutlook=outlookOptions[4].Checked;
            var outlookHint=new Label{Text="Состояние окна применяется при следующем ручном открытии. Изменения автоматического управления — после перезапуска Launcher и Tools. Уже открытый Outlook не закрывается Launcher.",AutoSize=true,MaximumSize=new Size(500,0),Margin=new Padding(0,8,0,0)};
            outlookPanel.Controls.Add(outlookHint,0,outlookRow);
            outlook.SizeChanged+=(s,e)=>{int width=Math.Max(100,outlook.ClientSize.Width-48);outlookHint.MaximumSize=new Size(width,0);manage.MaximumSize=new Size(width,0);foreach(var option in outlookOptions)option.MaximumSize=new Size(width,0);};
            Label runtimeInfo=InfoPage(components,"Среда выполнения","Launcher использует .NET Framework 4.8.\nDesktop Runtime 10 x64: ожидает проверки.");
            bool outlookChecked=false,runtimeChecked=false;
            async Task CheckOutlook(){
                if(outlookChecked)return;outlookChecked=true;
                outlookInfo.Text="Проверка установленного Outlook…";
                string status;
                try{status=remember?await Task.Run(()=>OfficeDiscovery.FindClassicOutlook()==null?"Классический Outlook не обнаружен":"Классический Outlook обнаружен"):"Демонстрационный режим";}
                catch(Exception){status="Не удалось проверить наличие Outlook";}
                if(!IsDisposed&&!Disposing)outlookInfo.Text=status;
            }
            async Task CheckRuntime(){
                if(runtimeChecked)return;runtimeChecked=true;
                runtimeInfo.Text="Launcher использует .NET Framework 4.8.\nПроверка Desktop Runtime 10 x64…";
                string status;
                try{status=remember?await Task.Run(()=>{var rt=RuntimeLocator.Current();return rt==null?"Desktop Runtime 10 x64 не найдена":rt.Caption+"\n"+rt.Root;}):"Демонстрационный режим";}
                catch(Exception){status="Не удалось проверить Desktop Runtime";}
                if(!IsDisposed&&!Disposing)runtimeInfo.Text="Launcher использует .NET Framework 4.8.\n\n"+status+"\n\nДля компактной Agenda требуется отдельно доступная .NET Desktop Runtime 10 x64.";
            }
            tabs.SelectedIndex=Math.Max(0,Math.Min(tabs.TabCount-1,initialTab));
            tabs.SelectedIndexChanged+=async(s,e)=>{
                if(!Visible)return;
                if(tabs.SelectedTab==outlook)await CheckOutlook();
                else if(tabs.SelectedTab==components)await CheckRuntime();
            };
            Shown+=async(s,e)=>{
                bool runtimeFirst=tabs.SelectedTab==components;
                var first=runtimeFirst?CheckRuntime():CheckOutlook();
                await Task.Yield();if(IsDisposed||Disposing)return;
                var second=runtimeFirst?CheckOutlook():CheckRuntime();
                await Task.WhenAll(first,second);
            };
            var settingsTabFont=new Font("Segoe UI",12f);
            foreach (TabPage page in tabs.TabPages) page.Font=Font;
            tabs.Font=settingsTabFont;
            tabs.Styled=!SystemInformation.HighContrast;
            var tabStrip=new NikaSSettingsTabStrip(tabs){Name="SettingsTabStrip",Visible=tabs.Styled};
            tabStrip.Disposed+=(s,e)=>settingsTabFont.Dispose();
            var reset=new NikaSSettingsButton{Name="ResetSettings",Text="Сбросить…",AutoSize=true,MinimumSize=new Size(96,36)};
            var resetMenu=new ContextMenuStrip{Font=Font};
            void RestoreSection(TabPage section){
                if(section==general){appearance.SelectedIndex=0;colorMode.SelectedIndex=0;animateWindows.Checked=false;animationDuration.Value=Catalog.DefaultAnimationDurationMs;}
                else if(section==autostart){startup.Checked=false;draft.AutoStartProfileId=null;draft.LaunchProfileId=null;RebuildAuto();}
                else if(section==outlook){mainWindow.SelectedIndex=1;manage.Checked=false;foreach(var option in outlookOptions)option.Checked=false;}
            }
            var resetTab=resetMenu.Items.Add("Эту вкладку",null,(s,e)=>RestoreSection(tabs.SelectedTab));
            resetMenu.Items.Add("Все настройки…",null,(s,e)=>{
                if(MessageBox.Show(this,"Вернуть настройки оформления, запуска, анимации и Outlook к исходным значениям? Каталог, профили и состав профилей сохранятся. Изменения вступят в силу только после сохранения.","Сброс настроек",MessageBoxButtons.OKCancel,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)!=DialogResult.OK)return;
                RestoreSection(general);RestoreSection(autostart);RestoreSection(outlook);
            });
            resetMenu.Opening+=(s,e)=>resetTab.Enabled=tabs.SelectedTab==general||tabs.SelectedTab==autostart||tabs.SelectedTab==outlook;
            reset.ContextMenuStrip=resetMenu;reset.Disposed+=(s,e)=>resetMenu.Dispose();
            reset.Click+=(s,e)=>resetMenu.Show(reset,Point.Empty,ToolStripDropDownDirection.AboveRight);
            Controls.Add(tabs);Controls.Add(DialogChrome.Footer(ok,cancel,reset));Controls.Add(tabStrip);CancelButton=cancel;AcceptButton=ok;
            bool sizing=false;
            void FitBody(){
                if(sizing||viewport.ClientSize.Width<=0)return;sizing=true;
                try{
                    int width=Math.Max(1,viewport.ClientSize.Width-body.Padding.Horizontal-4);
                    hint.MaximumSize=new Size(width,0);
                    var proposed=new Size(width,0);
                    int min=top.GetPreferredSize(proposed).Height+bottom.GetPreferredSize(proposed).Height+body.Padding.Vertical+members.Margin.Vertical+(int)Math.Round(110*DeviceDpi/96f)+8;
                    int height=Math.Max(viewport.ClientSize.Height,min);
                    if(body.Height!=height)body.Height=height;
                }finally{sizing=false;}
            }
            viewport.SizeChanged+=(s,e)=>FitBody();body.Layout+=(s,e)=>FitBody();Shown+=(s,e)=>{FitWorkArea();FitBody();};DpiChanged+=(s,e)=>BeginInvoke((Action)(()=>{FitWorkArea();FitBody();}));
            Brand.Apply(this);Brand.ButtonStyle(ok,true);reset.Kind=NikaSSettingsButtonKind.Neutral;reset.Invalidate();
            // Rebuilding choices must never overwrite the selected startup id.
            selector.SelectedIndexChanged+=(s,e)=>{if(!updating)SelectProfile(selector.SelectedItem as LaunchProfile);};
            name.TextChanged+=(s,e)=>{if(!updating&&current!=null){current.Name=name.Text;int at=selector.SelectedIndex;if(at>=0){updating=true;selector.Items[at]=current;selector.SelectedIndex=at;updating=false;}RebuildAuto();}};
            members.ItemCheck+=(s,e)=>{if(!updating&&current!=null){var id=((Member)members.Items[e.Index]).Entry.Id;current.EntryIds.RemoveAll(x=>x==id);if(e.NewValue==CheckState.Checked)current.EntryIds.Add(id);UpdateCount();UpdateStartupStatus();}};
            autoSelector.SelectedIndexChanged+=(s,e)=>{if(!updating){draft.AutoStartProfileId=(autoSelector.SelectedItem as Choice)?.Id;UpdateStartupStatus();}};
            launchSelector.SelectedIndexChanged+=(s,e)=>{if(!updating)draft.LaunchProfileId=(launchSelector.SelectedItem as Choice)?.Id;};
            startup.CheckedChanged+=(s,e)=>UpdateStartupStatus();
            search.TextChanged+=(s,e)=>{if(!updating)FillMembers();};
            create.Click+=(s,e)=>{if(draft.Profiles.Count>=32)return;string unique="Новый профиль";int i=2;while(draft.Profiles.Any(p=>String.Equals(p.Name.Trim(),unique,StringComparison.OrdinalIgnoreCase)))unique="Новый профиль "+i++;var item=new LaunchProfile{Name=unique};draft.Profiles.Add(item);RebuildProfiles(item.Id);name.Focus();name.SelectAll();};
            delete.Click+=(s,e)=>{if(current==null)return;if(MessageBox.Show(this,"Удалить профиль «"+current.Name+"»? Приложения останутся в каталоге.","Удалить профиль",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return;DeleteCurrent();};
            ok.Click+=(s,e)=>{try{
                foreach(var p in draft.Profiles)p.Name=p.Name.Trim();
                Store.ValidateCatalog(draft);apply?.Invoke(draft,startup.Checked);DialogResult=DialogResult.OK;Close();
            }catch(Exception ex){MessageBox.Show(this,ex.Message,"Проверка профилей",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};
            RebuildProfiles(draft.AutoStartProfileId??draft.Profiles.FirstOrDefault()?.Id);
            InitializeNikaSChrome();SetAppearance(draft.Appearance,draft.ColorMode);
            if(remember)RememberPlacement("profiles-window.txt");
        }
        internal void SelectSection(int index){tabs.SelectedIndex=Math.Max(0,Math.Min(tabs.TabCount-1,index));}
        static Label InfoPage(TabPage page,string heading,string value){
            var panel=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=1,Padding=new Padding(24,16,24,18)};
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            panel.Controls.Add(new Label{Text=heading,AutoSize=true,Font=new Font("Segoe UI",11f,FontStyle.Bold)},0,0);
            var label=new Label{Name=page.Text=="Outlook"?"OutlookInfo":page.Text=="Компоненты"?"RuntimeInfo":"GeneralInfo",Text=value,AutoSize=true,Margin=new Padding(0,12,0,0)};
            panel.Controls.Add(label,0,1);page.AutoScroll=true;page.Controls.Add(panel);
            page.SizeChanged+=(s,e)=>label.MaximumSize=new Size(Math.Max(100,page.ClientSize.Width-48),0);
            return label;
        }
        internal void FitWorkArea(){
            var area=Screen.FromControl(this).WorkingArea;
            if(area.IsEmpty)return;
            MinimumSize=new Size(Math.Min((int)Math.Round(600*DeviceDpi/96f),area.Width),Math.Min((int)Math.Round(680*DeviceDpi/96f),area.Height));
            int width=Math.Min(Width,area.Width),height=Math.Min(Height,area.Height);
            int x=Math.Max(area.Left,Math.Min(Left,area.Right-width)),y=Math.Max(area.Top,Math.Min(Top,area.Bottom-height));
            var bounds=new Rectangle(x,y,width,height);if(Bounds!=bounds)Bounds=bounds;
        }
        void RebuildProfiles(string id){
            updating=true;selector.Items.Clear();foreach(var p in draft.Profiles)selector.Items.Add(p);
            selector.SelectedItem=draft.Profiles.FirstOrDefault(p=>p.Id==id)??draft.Profiles.FirstOrDefault();updating=false;
            SelectProfile(selector.SelectedItem as LaunchProfile);RebuildAuto();
        }
        void SelectProfile(LaunchProfile p){
            current=p;updating=true;
            name.Text=p?.Name??"";name.Enabled=p!=null;members.Enabled=p!=null;search.Enabled=p!=null;delete.Enabled=p!=null;create.Enabled=draft.Profiles.Count<32;
            updating=false;FillMembers();
        }
        void FillMembers(){
            updating=true;members.BeginUpdate();
            try{
                members.Items.Clear();
                if(current!=null)foreach(var e in draft.Entries.Where(x=>x.Kind!="shortcut"&&(x.Name+" "+x.Category).IndexOf(search.Text,StringComparison.CurrentCultureIgnoreCase)>=0))
                    members.Items.Add(new Member{Entry=e},current.EntryIds.Contains(e.Id));
                members.ClearSelected();if(members.Items.Count>0)members.TopIndex=0;
            }finally{members.EndUpdate();updating=false;}
            UpdateCount();
        }
        void UpdateCount(){
            int total=draft.Entries.Count(e=>e.Kind!="shortcut");
            count.Text=current==null?"Создайте профиль": "Выбрано: "+current.EntryIds.Count+" из "+total+(String.IsNullOrEmpty(search.Text)?"":" · Найдено: "+members.Items.Count);
        }
        void UpdateStartupStatus(){
            autoSelector.Enabled=startup.Checked;
            var p=draft.Profiles.FirstOrDefault(x=>x.Id==draft.AutoStartProfileId);
            startupStatus.Text=!startup.Checked?"Автозапуск выключен. Выбранный профиль сохранится.":p==null?"При входе запустится только Launcher (в трее).":"При входе будет запущено приложений: "+p.EntryIds.Count;
        }
        void RebuildAuto(){
            updating=true;autoSelector.Items.Clear();launchSelector.Items.Clear();autoSelector.Items.Add(new Choice{Name="Не запускать профиль"});launchSelector.Items.Add(new Choice{Name="Не запускать профиль"});
            foreach(var p in draft.Profiles){var label=String.IsNullOrWhiteSpace(p.Name)?"(без имени)":p.Name;autoSelector.Items.Add(new Choice{Id=p.Id,Name=label});launchSelector.Items.Add(new Choice{Id=p.Id,Name=label});}
            autoSelector.SelectedItem=autoSelector.Items.Cast<Choice>().FirstOrDefault(c=>c.Id==draft.AutoStartProfileId)??(Choice)autoSelector.Items[0];
            launchSelector.SelectedItem=launchSelector.Items.Cast<Choice>().FirstOrDefault(c=>c.Id==draft.LaunchProfileId)??(Choice)launchSelector.Items[0];
            updating=false;UpdateStartupStatus();
        }
        internal void DeleteCurrent(){
            if(current==null)return;
            if(draft.AutoStartProfileId==current.Id)draft.AutoStartProfileId=null;
            if(draft.LaunchProfileId==current.Id)draft.LaunchProfileId=null;
            draft.Profiles.Remove(current);RebuildProfiles(null);
        }
    }
}

