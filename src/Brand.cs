using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace OfficeTools {
    internal interface ILauncherAppearance {
        bool ThemeClassic {get;}
        bool ThemeDark {get;}
    }
    internal static class LauncherAppearance {
        internal static string Style="OfficeTools", Mode="Light";
        internal static bool IsDark(string mode) {
            if(SystemInformation.HighContrast)return false;
            if(mode=="Dark")return true;
            if(mode!="System")return false;
            try {using(var key=Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                return key!=null&&Equals(key.GetValue("AppsUseLightTheme"),0);}
            catch(Exception ex) when(ex is UnauthorizedAccessException||ex is System.Security.SecurityException||ex is IOException){return false;}
        }
        internal static bool Classic(Control control)=>((control.FindForm() as ILauncherAppearance)?.ThemeClassic??Style=="Classic")||SystemInformation.HighContrast;
        internal static bool Dark(Control control)=>!SystemInformation.HighContrast&&((control.FindForm() as ILauncherAppearance)?.ThemeDark??IsDark(Mode));
    }
    internal static class Brand {
        internal const string Version="0.1.1-beta036";
        static readonly Color Ink=NikaSColors.Ink, Accent=NikaSColors.Action, Header=Color.FromArgb(255,233,168), Border=Color.FromArgb(131,142,155);
        internal static Icon Load(string key,int size=32) {
            using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icons."+key+".ico")) {
                if(s==null)throw new InvalidOperationException("Missing icon: "+key);
                using(var ico=new Icon(s,size,size))return (Icon)ico.Clone();
            }
        }
        // Decode PNG pixels directly. WinForms ImageList may retain an Icon until its handle exists;
        // direct owned bitmaps avoid both deferred Icon access and GDI's ICO alpha conversion.
        internal static Bitmap Artwork(string key,int size) {
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icons."+key+".ico")) {
                if(stream==null)throw new InvalidOperationException("Missing icon: "+key);
                using(var reader=new BinaryReader(stream)) {
                    reader.ReadUInt16();reader.ReadUInt16();int count=reader.ReadUInt16(),chosen=0,offset=0,length=0;
                    for(int i=0;i<count;i++){
                        int w=reader.ReadByte();if(w==0)w=256;reader.ReadBytes(7);
                        int len=reader.ReadInt32(),at=reader.ReadInt32();
                        if(chosen==0||(chosen<size&&w>chosen)||(chosen>=size&&w>=size&&w<chosen)){chosen=w;offset=at;length=len;}
                    }
                    stream.Position=offset;
                    using(var data=new MemoryStream(reader.ReadBytes(length)))using(var image=new Bitmap(data)) {
                        var bitmap=new Bitmap(size,size,System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                        using(var graphics=Graphics.FromImage(bitmap)){graphics.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;graphics.DrawImage(image,0,0,size,size);}
                        return bitmap;
                    }
                }
            }
        }
        // Read the installed executable's own icon without starting it or copying its resources to disk.
        internal static Bitmap EntryArtwork(Entry entry,int size) {
            var key=Key(entry);
            if((entry.Kind=="external-exe"||entry.Kind=="portable") &&
                !(String.Equals(entry.Category,"Office Tools",StringComparison.OrdinalIgnoreCase)&&key!="app")) {
                try{
                    string path=Layout.Resolve(Store.Root,entry.Target);
                    if(!path.StartsWith(@"\\",StringComparison.Ordinal)&&new DriveInfo(Path.GetPathRoot(path)).DriveType==DriveType.Fixed&&File.Exists(path)){
                        using(var icon=Icon.ExtractAssociatedIcon(path))if(icon!=null)using(var image=icon.ToBitmap()){
                            var bitmap=new Bitmap(size,size,System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                            using(var g=Graphics.FromImage(bitmap)){g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;g.DrawImage(image,0,0,size,size);}
                            return bitmap;
                        }
                    }
                }catch(Exception ex) when(ex is IOException||ex is ArgumentException||ex is UnauthorizedAccessException||ex is System.ComponentModel.Win32Exception||ex is System.Runtime.InteropServices.ExternalException||ex is NotSupportedException||ex is System.Security.SecurityException){}
            }
            return Artwork(key,size);
        }
        internal static void ApplyMenu(ContextMenuStrip menu,bool dark) {
            menu.ForeColor=dark?DarkColors.Ink:Color.Empty;
            if(dark)menu.Renderer=new TickerDarkMenuRenderer();else menu.RenderMode=ToolStripRenderMode.ManagerRenderMode;
        }
        internal static void ApplyTheme(Control control,bool classic,bool dark) {
            bool palette=!SystemInformation.HighContrast&&(!classic||dark);
            Color surface=palette?(dark?DarkColors.Surface:NikaSColors.Surface):SystemColors.Control;
            Color ink=palette?(dark?DarkColors.Ink:NikaSColors.Ink):SystemColors.ControlText;
            if(control is NikaSSettingsChoice choice){choice.Dark=dark;choice.Styled=palette;}
            else if(control is NikaSSettingsPages pages){pages.Styled=palette;}
            else if(control is NikaSSettingsTabStrip strip){strip.Dark=dark;strip.Visible=palette;}
            else if(control is NikaSSettingsTabStrip.TabButton tab){tab.Dark=dark;tab.Classic=classic;tab.Invalidate();}
            else if(control is NikaSSettingsCheckBox check){check.Dark=dark;check.Styled=palette;check.ForeColor=ink;}
            else if(control is NikaSSettingsButton button){button.Dark=dark;button.Styled=palette;button.BackColor=palette?surface:Color.Empty;button.ForeColor=palette?ink:Color.Empty;button.Invalidate();}
            else if(control is Button basic){
                if(basic.Name=="AppCard"){CardStyle(basic);basic.Invalidate();}
                else {basic.UseVisualStyleBackColor=!palette;basic.FlatStyle=palette?FlatStyle.Flat:FlatStyle.System;basic.BackColor=palette?surface:Color.Empty;basic.ForeColor=palette?ink:Color.Empty;basic.FlatAppearance.BorderColor=dark?DarkColors.Border:NikaSColors.Border;basic.FlatAppearance.MouseOverBackColor=dark?DarkColors.Selected:NikaSColors.Selected;}
            }
            else if(control is ListView||control is TextBoxBase||control is ComboBox||control is ListBox||control is NumericUpDown){
                control.BackColor=palette?(dark?DarkColors.Canvas:NikaSColors.Surface):Color.Empty;control.ForeColor=palette?ink:Color.Empty;
            }
            else if(control is TabPage page){page.UseVisualStyleBackColor=!palette;page.BackColor=palette?surface:Color.Empty;page.ForeColor=ink;}
            else if(control is Panel){control.BackColor=surface;control.ForeColor=ink;}
            else if(control is Label){
                bool secondary=control.Name=="DialogVersion"||control.Name=="LauncherVersion"||control.Name=="ProfileCount"||control.Name=="StartupStatus";
                control.ForeColor=palette&&secondary?(dark?DarkColors.Secondary:NikaSColors.Secondary):ink;
            }
            else if(control is CheckBox)control.ForeColor=ink;
            if(control.ContextMenuStrip!=null)ApplyMenu(control.ContextMenuStrip,dark);
            foreach(Control child in control.Controls)ApplyTheme(child,classic,dark);
            control.Invalidate();
        }
        internal static void CardStyle(Button b) {
            bool dark=LauncherAppearance.Dark(b), palette=!SystemInformation.HighContrast&&(!LauncherAppearance.Classic(b)||dark);
            b.FlatStyle=palette?FlatStyle.Flat:FlatStyle.System;
            b.UseVisualStyleBackColor=!palette;
            b.BackColor=palette?(dark?DarkColors.Surface:Color.White):Color.Empty;
            b.ForeColor=palette?(dark?DarkColors.Ink:Ink):Color.Empty;
            if(palette){b.FlatAppearance.BorderColor=dark?DarkColors.Border:NikaSColors.Border;b.FlatAppearance.MouseOverBackColor=dark?DarkColors.Selected:NikaSColors.Selected;b.FlatAppearance.MouseDownBackColor=dark?DarkColors.Canvas:NikaSColors.Selected;}
        }
        internal static void FormStyle(Form form) {
            form.Font=new Font("Segoe UI",11F,FontStyle.Regular,GraphicsUnit.Point);
            if(!SystemInformation.HighContrast) {form.BackColor=NikaSColors.Surface;form.ForeColor=Ink;}
        }
        internal static void Apply(Control c) {
            if(SystemInformation.HighContrast)return;
            if(c is NikaSSettingsChoice choice){choice.Styled=true;}
            else if(c is ListView || c is TextBoxBase || c is ComboBox){c.BackColor=Color.White;c.ForeColor=Ink;}
            else if(c is NikaSSettingsTabStrip.TabButton){}
            else if(c is Button)ButtonStyle((Button)c,false);
            else if(c is NikaSSettingsCheckBox checkbox){checkbox.Styled=!SystemInformation.HighContrast;}
            else if(c is Label && (c.Name=="DialogVersion"||c.Name=="LauncherVersion")){c.ForeColor=NikaSColors.Secondary;}
            else if(c is Panel || c is Label || c is CheckBox){c.ForeColor=Ink;}
            foreach(Control child in c.Controls)Apply(child);
        }
        internal static void ButtonStyle(Button b,bool primary) {
            b.MinimumSize=new Size(b.MinimumSize.Width,Math.Max(b.MinimumSize.Height,34));b.AutoSize=true;b.Padding=new Padding(8,3,8,3);
            if(b is NikaSSettingsButton styled){styled.Kind=primary?NikaSSettingsButtonKind.Primary:NikaSSettingsButtonKind.Neutral;styled.Dark=LauncherAppearance.Dark(b);styled.Styled=!SystemInformation.HighContrast&&(!LauncherAppearance.Classic(b)||styled.Dark);styled.FlatStyle=FlatStyle.Standard;styled.Padding=new Padding(14,3,14,3);styled.Invalidate();return;}
            if(SystemInformation.HighContrast)return;
            b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderColor=Border;b.FlatAppearance.MouseOverBackColor=Color.FromArgb(255,242,200);b.FlatAppearance.MouseDownBackColor=Color.FromArgb(255,233,168);
            b.UseVisualStyleBackColor=false;b.BackColor=primary?Accent:Color.White;b.ForeColor=Ink;
        }
        internal static FlowLayoutPanel Heading(string title,Icon icon) {
            var p=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=false,Padding=new Padding(10,8,10,8),Margin=new Padding(0,0,0,8)};
            p.BackColor=SystemInformation.HighContrast?SystemColors.Control:Header;
            var pic=new PictureBox{Width=28,Height=28,SizeMode=PictureBoxSizeMode.Zoom,Image=Artwork("launcher",32),Margin=new Padding(0,0,10,0)};
            var bitmap=pic.Image;pic.Disposed+=(s,e)=>bitmap.Dispose();p.Controls.Add(pic);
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


