using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
namespace OfficeTools {
    static class BrandChecks {
        static Bitmap ReadPngFrame(string key,int size) {
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("OfficeTools.Icons."+key+".ico"))
            using(var reader=new BinaryReader(stream)) {
                reader.ReadUInt16();reader.ReadUInt16();var n=reader.ReadUInt16();
                for(int i=0;i<n;i++){
                    int w=reader.ReadByte(),h=reader.ReadByte();reader.ReadBytes(6);int len=reader.ReadInt32(),offset=reader.ReadInt32();
                    if(w==size&&h==size){stream.Position=offset;using(var data=new MemoryStream(reader.ReadBytes(len)))using(var image=new Bitmap(data))return new Bitmap(image);}
                }
            }
            throw new Exception("Missing PNG icon frame: "+key);
        }
        [STAThread] static int Main(string[] args) {
            try {
                foreach(var key in new[]{"launcher","agenda","ticker","link","folder","web","file","app"})
                    foreach(var size in new[]{16,20,24,32})using(var icon=Brand.Load(key,size))using(var bmp=icon.ToBitmap()) {
                        if(bmp.Width!=size||bmp.Height!=size)throw new Exception("Wrong icon size "+key+" "+size);
                    }
                foreach(var key in new[]{"launcher","agenda","ticker","link"})using(var bmp=ReadPngFrame(key,32)){
                    var target=key=="launcher"?Color.FromArgb(37,99,235):key=="agenda"?Color.FromArgb(43,99,177):key=="ticker"?Color.FromArgb(22,133,125):Color.FromArgb(184,133,32);
                    int palette=0;for(int y=0;y<bmp.Height;y++)for(int x=0;x<bmp.Width;x++){var c=bmp.GetPixel(x,y);if(c.A>220&&Math.Abs(c.R-target.R)<12&&Math.Abs(c.G-target.G)<12&&Math.Abs(c.B-target.B)<12)palette++;}
                    if(palette<200)throw new Exception("Wrong brand palette: "+key);
                }
                using(var ico=Icon.ExtractAssociatedIcon(args[0])) {
                    if(ico==null)throw new Exception("EXE icon missing.");
                    using(var bmp=ico.ToBitmap())using(var brand=Brand.Load("launcher",bmp.Width))using(var expected=brand.ToBitmap()) {
                        // Four white outlined circles on blue; check both colors in the extracted shell icon.
                        int blue=0, white=0;
                        for(int y=0;y<bmp.Height;y++)for(int x=0;x<bmp.Width;x++){var c=bmp.GetPixel(x,y);if(c.A>200&&c.B>170&&c.R<100&&c.G<150)blue++;if(c.A>200&&c.R>220&&c.G>220&&c.B>220)white++;}
                        if(blue<10||white<3)throw new Exception("EXE icon is not branded.");
                    }
                }
                if(Brand.Key(new Entry{Kind="external-exe",Target="./Apps/Office Agenda/OfficeAgenda.exe"})!="agenda"||Brand.Key(new Entry{Kind="web",Target="https://example.org/a?x=1"})!="web"||Brand.Key(new Entry{Kind="external-exe",Target="C:/test.exe"})!="app")throw new Exception("Icon mapping");
                // Use the built EXE as an arbitrary external program: the source glyph must be extracted, not the generic app icon.
                using(var actual=Brand.EntryArtwork(new Entry{Target=args[0],Category="Общие"},50))
                using(var fallback=Brand.Artwork("app",50)){
                    int blue=0,different=0;
                    for(int y=0;y<50;y++)for(int x=0;x<50;x++){var c=actual.GetPixel(x,y);if(c.A>200&&c.B>170&&c.R<100&&c.G<150)blue++;if(c.ToArgb()!=fallback.GetPixel(x,y).ToArgb())different++;}
                    if(blue<100||different<100)throw new Exception("External EXE source icon was not extracted.");
                }
                using(var missing=Brand.EntryArtwork(new Entry{Target=@"C:\missing-"+Guid.NewGuid().ToString("N")+".exe"},50))
                using(var fallback=Brand.Artwork("app",50))
                    if(missing.GetPixel(25,25).ToArgb()!=fallback.GetPixel(25,25).ToArgb())throw new Exception("Missing EXE fallback failed.");
                Console.WriteLine("Brand icons, EXE glyph and catalog mapping passed.");return 0;
            }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        }
    }
}
