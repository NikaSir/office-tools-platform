using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
namespace OfficeTools {
    static class BrandChecks {
        [STAThread] static int Main(string[] args) {
            try {
                foreach(var key in new[]{"launcher","agenda","ticker","link","folder","web","file","app"})
                    foreach(var size in new[]{16,20,24,32})using(var icon=Brand.Load(key,size))using(var bmp=icon.ToBitmap()) {
                        if(bmp.Width!=size||bmp.Height!=size)throw new Exception("Wrong icon size "+key+" "+size);
                    }
                using(var ico=Icon.ExtractAssociatedIcon(args[0])) {
                    if(ico==null)throw new Exception("EXE icon missing.");
                    using(var bmp=ico.ToBitmap())using(var brand=Brand.Load("launcher",bmp.Width))using(var expected=brand.ToBitmap()) {
                        // The shell can scale or premultiply pixels. Verify the glyph's yellow accent and dark tile.
                        int yellow=0, dark=0;
                        for(int y=0;y<bmp.Height;y++)for(int x=0;x<bmp.Width;x++){var c=bmp.GetPixel(x,y);if(c.A>200&&c.R>210&&c.G>150&&c.G<225&&c.B<120)yellow++;if(c.A>200&&c.R<70&&c.G<75&&c.B<80)dark++;}
                        if(yellow<3||dark<10)throw new Exception("EXE icon is not branded.");
                    }
                }
                if(Brand.Key(new Entry{Kind="external-exe",Target="./Apps/Office Agenda/OfficeAgenda.exe"})!="agenda"||Brand.Key(new Entry{Kind="web",Target="https://example.org/a?x=1"})!="web"||Brand.Key(new Entry{Kind="external-exe",Target="C:/test.exe"})!="app")throw new Exception("Icon mapping");
                Console.WriteLine("Brand icons, EXE glyph and catalog mapping passed.");return 0;
            }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        }
    }
}
