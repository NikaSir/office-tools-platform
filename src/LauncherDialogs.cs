using System;
using System.Drawing;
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
        readonly TextBox name=new TextBox{Name="ProfileName"};
        readonly NikaSSettingsCheckBox startup=new NikaSSettingsCheckBox{Name="Startup",Text="Запускать Launcher вместе с Windows",AutoSize=true,Styled=true};
        readonly NikaSSettingsCheckBox profile=new NikaSSettingsCheckBox{Name="StartProfile",Text="Запускать приложения профиля при автозапуске Launcher",AutoSize=true,Styled=true};
        internal string ProfileName{get{return name.Text;}}
        internal bool Startup{get{return startup.Checked;}}
        internal bool StartProfile{get{return profile.Checked;}}
        internal ProfileDialog(string profileName,bool start,bool auto,Icon icon,bool remember){
            Text="Профиль и автозапуск";Icon=icon;Size=new Size(650,360);MinimumSize=new Size(560,320);
            AutoScaleMode=AutoScaleMode.Dpi;StartPosition=FormStartPosition.CenterParent;MinimizeBox=false;MaximizeBox=false;Brand.FormStyle(this);
            if(!SystemInformation.HighContrast)BackColor=NikaSColors.Surface;
            var body=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,Padding=new Padding(22,16,22,10),AutoScroll=true};
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            void Row(Control control){int row=body.RowCount++;body.RowStyles.Add(new RowStyle(SizeType.AutoSize));body.Controls.Add(control,0,row);}
            Row(new Label{Text="Рабочий профиль",AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,0,0,8)});
            Row(new Label{Text="Имя профиля",AutoSize=true,Margin=new Padding(0,0,0,4)});
            name.Text=profileName;name.Dock=DockStyle.Top;name.Margin=new Padding(0,0,0,14);Row(name);
            Row(new Label{Text="Автозапуск",AutoSize=true,Font=new Font("Segoe UI Semibold",11f),Margin=new Padding(0,0,0,5)});
            startup.Checked=start;profile.Checked=auto;startup.Margin=new Padding(0,3,0,5);profile.Margin=new Padding(0,3,0,5);
            Row(startup);Row(profile);
            Row(new Label{Text="Ярлыки LNK не запускаются автоматически.",AutoSize=true,ForeColor=NikaSColors.Secondary,Margin=new Padding(0,6,0,0)});
            var cancel=new NikaSSettingsButton{Text="Отмена",DialogResult=DialogResult.Cancel};
            var ok=new NikaSSettingsButton{Text="Сохранить",DialogResult=DialogResult.OK};
            Controls.Add(body);Controls.Add(DialogChrome.Footer(ok,cancel));CancelButton=cancel;AcceptButton=ok;
            Brand.Apply(this);Brand.ButtonStyle(ok,true);InitializeNikaSChrome();ApplyNikaSChrome(!SystemInformation.HighContrast,false,NikaSColors.Border);
            if(remember)RememberPlacement("profile-window.txt");
        }
    }
}
