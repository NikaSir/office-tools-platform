using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeTools {
    internal sealed class OutlookSettingsDialog:NikaSWindow {
        readonly NikaSSettingsCheckBox start=Check("StartOutlook","Запускать Outlook при запуске Launcher");
        readonly NikaSSettingsCheckBox minimized=Check("MinimizedOutlook","Запускать Outlook свёрнутым");
        readonly NikaSSettingsCheckBox hold=Check("HoldOutlook","Удерживать Outlook работающим");
        readonly NikaSSettingsCheckBox recover=Check("RecoverOutlook","Восстанавливать после подтверждённой аварии");
        readonly NikaSSettingsCheckBox close=Check("CloseOutlook","Закрывать запущенный Launcher Outlook при выходе");
        readonly Label state=new Label{Name="OutlookState",Text="Состояние: проверяется…",AutoSize=true};
        internal OutlookSettingsDialog(OutlookLifecycleSettings current,Icon icon,bool remember,Action<OutlookLifecycleSettings> save,Func<string> observe=null){
            Text="Microsoft Outlook";Icon=icon;Size=new Size(650,510);MinimumSize=new Size(550,420);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            var viewport=new Panel{Name="OutlookViewport",Dock=DockStyle.Fill,AutoScroll=true};
            var body=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,Padding=new Padding(20)};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            Action<Control> row=c=>{int i=body.RowCount++;body.RowStyles.Add(new RowStyle(SizeType.AutoSize));c.Margin=new Padding(0,0,0,10);body.Controls.Add(c,0,i);};
            row(new Label{Text="Жизненный цикл Outlook",AutoSize=true,Font=new Font("Segoe UI Semibold",12)});
            row(new Label{Name="OutlookGate",Text="Управление пока не активно. Настройки сохраняются для последующей совместимой версии Agenda и Mail Ticker.",AutoSize=true,MaximumSize=new Size(450,0),ForeColor=NikaSColors.Secondary});
            row(state);row(start);row(minimized);row(hold);row(recover);row(close);
            row(new Label{Text="Outlook, запущенный самостоятельно, не закрывается. При удержании Outlook может открыться снова после обычного выхода.",AutoSize=true,MaximumSize=new Size(450,0),ForeColor=NikaSColors.Secondary});
            start.Checked=current.Start;minimized.Checked=current.Minimized;hold.Checked=current.Hold;recover.Checked=current.Recover;close.Checked=current.CloseOwned;
            viewport.Controls.Add(body);Controls.Add(viewport);
            var ok=new NikaSSettingsButton{Name="SaveOutlook",Text="Сохранить",AutoSize=true};
            var cancel=new NikaSSettingsButton{Text="Отмена",DialogResult=DialogResult.Cancel,AutoSize=true};
            Controls.Add(DialogChrome.Footer(ok,cancel));CancelButton=cancel;AcceptButton=ok;
            ok.Click+=(s,e)=>{try{save(new OutlookLifecycleSettings{Start=start.Checked,Minimized=minimized.Checked,Hold=hold.Checked,Recover=recover.Checked,CloseOwned=close.Checked});DialogResult=DialogResult.OK;Close();}
                catch(Exception ex){MessageBox.Show(this,ex.Message,"Настройки Outlook",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};
            Shown+=async(s,e)=>{
                if(observe==null){state.Text="Состояние: недоступно";return;}
                try{var result=await Task.Run(observe);if(!IsDisposed&&!Disposing)state.Text="Состояние: "+result;}
                catch(Exception){if(!IsDisposed&&!Disposing)state.Text="Состояние: неизвестно";}
            };
            Brand.Apply(this);Brand.ButtonStyle(ok,true);InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(remember)RememberPlacement("outlook-window.txt");
        }
        static NikaSSettingsCheckBox Check(string name,string label){return new NikaSSettingsCheckBox{Name=name,Text=label,AutoSize=true,Styled=true};}
    }
}
