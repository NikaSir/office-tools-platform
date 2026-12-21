using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace OfficeTools {
    internal static class Brand {
        static readonly Color Canvas=Color.FromArgb(243,244,246), Ink=Color.FromArgb(32,38,46), Accent=Color.FromArgb(245,196,67), Header=Color.FromArgb(255,233,168), Border=Color.FromArgb(131,142,155);
        internal static Icon Load(string key,int size=32) {
            using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icons."+key+".ico")) {
                if(s==null)throw new InvalidOperationException("Missing icon: "+key);
                using(var ico=new Icon(s,size,size))return (Icon)ico.Clone();
            }
        }
        internal static void FormStyle(Form form) {
            form.Font=new Font("Segoe UI",10F,FontStyle.Regular,GraphicsUnit.Point);
            if(!SystemInformation.HighContrast) {form.BackColor=Canvas;form.ForeColor=Ink;}
        }
        internal static void Apply(Control c) {
            if(SystemInformation.HighContrast)return;
            if(c is ListView || c is TextBoxBase || c is ComboBox){c.BackColor=Color.White;c.ForeColor=Ink;}
            else if(c is Button)ButtonStyle((Button)c,false);
            else if(c is Panel || c is Label || c is CheckBox){c.ForeColor=Ink;}
            foreach(Control child in c.Controls)Apply(child);
        }
        internal static void ButtonStyle(Button b,bool primary) {
            b.MinimumSize=new Size(0,34);b.AutoSize=true;b.Padding=new Padding(8,3,8,3);
            if(SystemInformation.HighContrast)return;
            b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderColor=Border;b.FlatAppearance.MouseOverBackColor=Color.FromArgb(255,242,200);b.FlatAppearance.MouseDownBackColor=Color.FromArgb(255,233,168);
            b.UseVisualStyleBackColor=false;b.BackColor=primary?Accent:Color.White;b.ForeColor=Ink;
        }
        internal static FlowLayoutPanel Heading(string title,Icon icon) {
            var p=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=false,Padding=new Padding(10,8,10,8),Margin=new Padding(0,0,0,8)};
            p.BackColor=SystemInformation.HighContrast?SystemColors.Control:Header;
            var pic=new PictureBox{Width=28,Height=28,SizeMode=PictureBoxSizeMode.Zoom,Image=icon.ToBitmap(),Margin=new Padding(0,0,10,0)};
            pic.Disposed+=(s,e)=>pic.Image.Dispose();p.Controls.Add(pic);
            p.Controls.Add(new Label{Text=title,AutoSize=true,Font=new Font("Segoe UI Semibold",13F),Margin=new Padding(0,2,0,0),ForeColor=SystemInformation.HighContrast?SystemColors.ControlText:Ink});
            return p;
        }
        internal static string Key(Entry e) {
            var target=e.Target??"";
            if(e.Kind=="web")return "web";
            if(e.Kind=="folder")return "folder";
            if(e.Kind=="file"||e.Kind=="shortcut")return "file";
            string file=target.Split('/','\\')[target.Split('/','\\').Length-1];
            if(file.Equals("OfficeAgenda.exe",StringComparison.OrdinalIgnoreCase))return "agenda";
            if(file.Equals("OfficeMailTicker.exe",StringComparison.OrdinalIgnoreCase))return "ticker";
            if(file.Equals("OfficeLink.exe",StringComparison.OrdinalIgnoreCase))return "link";
            if(file.Equals("OfficeLauncher.exe",StringComparison.OrdinalIgnoreCase))return "launcher";
            return "app";
        }
    }
}
