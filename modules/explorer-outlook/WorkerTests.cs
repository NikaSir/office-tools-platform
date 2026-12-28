// SPDX-License-Identifier: MIT
using System;
using System.IO;
internal static class WorkerTests
{
    private static void Reject(string[] files)
    {
        try { Program.Validate(files); }
        catch (InvalidOperationException) { return; }
        throw new Exception("Invalid selection accepted");
    }
    public static int Main()
    {
        string dir=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try {
            string first=Path.Combine(dir,"файл один.txt");
            string second=Path.Combine(dir,"two.txt");
            File.WriteAllText(first,"test");
            File.WriteAllText(second,"test");
            Program.Validate(new[]{first});
            Program.Validate(new[]{first,second});
            Reject(new string[0]);
            Reject(new string[101]);
            Reject(new[]{"relative.txt"});
            Reject(new[]{"C:relative.txt"});
            Reject(new[]{dir});
            Reject(new[]{Path.Combine(dir,"missing.txt")});
            Reject(new[]{first,Path.Combine(dir,"missing.txt")});
            Console.WriteLine("Worker selection validation OK (no Outlook activation)");
            return 0;
        } finally { Directory.Delete(dir,true); }
    }
}
