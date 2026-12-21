using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
Console.WriteLine(RuntimeEnvironment.GetRuntimeDirectory());
Console.WriteLine(typeof(Form).Assembly.Location);
return Environment.Version.Major==10 ? 0 : 1;
