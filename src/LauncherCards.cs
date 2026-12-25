using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
namespace OfficeTools {
    internal sealed class LauncherCard:Button {
        readonly string title, category;
        string state;
        bool hot;
        internal LauncherCard(Entry entry,string state){
            title=entry.Name;category=entry.Category;this.state=state;
            Text=title+"\n"+category+"\n"+state;
            AccessibleName=title+", "+category+", "+state;
            SetStyle(ControlStyles.OptimizedDoubleBuffer,true);
        }
        internal void SetState(string value){
            if(state==value)return;state=value;Text=title+"\n"+category+"\n"+state;
            AccessibleName=title+", "+category+", "+state;Invalidate();
        }
        protected override void Dispose(bool disposing){
            if(disposing){var owned=Image;Image=null;owned?.Dispose();}
            base.Dispose(disposing);
        }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hot=true;Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hot=false;Invalidate();}
        protected override void OnPaint(PaintEventArgs e){
            bool dark=LauncherAppearance.Dark(this);
            if(SystemInformation.HighContrast||LauncherAppearance.Classic(this)&&!dark){base.OnPaint(e);return;}
            Color surface=dark?DarkColors.Surface:NikaSColors.Surface, selected=dark?DarkColors.Selected:NikaSColors.Selected,
                ink=dark?DarkColors.Ink:NikaSColors.Ink, secondary=dark?DarkColors.Secondary:NikaSColors.Secondary,
                rule=dark?DarkColors.Border:NikaSColors.Border;
            var g=e.Graphics;float scale=DeviceDpi/96f;
            int P(int n){return Math.Max(1,(int)Math.Round(n*scale));}
            g.Clear(Parent==null?surface:Parent.BackColor);g.SmoothingMode=SmoothingMode.AntiAlias;
            using(var shape=NikaSSettingsGeometry.Rounded(new RectangleF(scale/2,scale/2,Width-scale,Height-scale),(LauncherAppearance.Classic(this)?0:12)*scale))
            using(var fill=new SolidBrush(hot?selected:surface))
            using(var border=new Pen(Focused&&ShowFocusCues?(dark?Color.FromArgb(174,207,255):Color.FromArgb(37,99,166)):rule,Focused&&ShowFocusCues?2*scale:scale)){
                g.FillPath(fill,shape);g.DrawPath(border,shape);
            }
            int iconSize=P(48);
            if(Image!=null)g.DrawImage(Image,new Rectangle((Width-iconSize)/2,P(15),iconSize,iconSize));
            var flags=TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.WordBreak|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix;
            using(var bold=new Font(Font.FontFamily,10.5f,FontStyle.Bold,GraphicsUnit.Point))
            using(var small=new Font(Font.FontFamily,9f,FontStyle.Regular,GraphicsUnit.Point)){
                TextRenderer.DrawText(g,title,bold,new Rectangle(P(8),P(67),Width-P(16),P(39)),ink,flags);
                TextRenderer.DrawText(g,category,small,new Rectangle(P(8),P(107),Width-P(16),P(20)),secondary,flags);
                var color=state=="Готово"?(dark?Color.FromArgb(143,216,169):Color.FromArgb(0x23,0x6B,0x45)):secondary;
                TextRenderer.DrawText(g,state,small,new Rectangle(P(8),P(127),Width-P(16),P(29)),color,flags);
            }
        }
    }
}
