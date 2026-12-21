// SPDX-License-Identifier: MIT
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class Program
{
    internal const int MaxFiles = 100;
    [STAThread]
    private static int Main(string[] args)
    {
        object outlook = null, mail = null, attachments = null;
        try
        {
            Validate(args);
            var outlookType = Type.GetTypeFromProgID("Outlook.Application", false);
            if (outlookType == null)
                throw new InvalidOperationException("Не найден классический Microsoft Outlook.");
            try { outlook = Marshal.GetActiveObject("Outlook.Application"); }
            catch (COMException ex)
            {
                if (ex.ErrorCode != unchecked((int)0x800401E3)) throw;
                outlook = Activator.CreateInstance(outlookType);
            }
            if (outlook == null)
                throw new InvalidOperationException("Не удалось запустить Outlook.");
            mail = ((dynamic)outlook).CreateItem(0);
            attachments = ((dynamic)mail).Attachments;
            for (int i = 0; i < args.Length; i++)
            {
                object attachment = null;
                try { attachment = ((dynamic)attachments).Add(args[i], 1, Type.Missing, Type.Missing); }
                catch (COMException)
                {
                    throw new InvalidOperationException("Outlook не смог добавить файл № " + (i + 1) + ". Проверьте доступ и ограничения Outlook.");
                }
                finally { Release(attachment); }
            }
            // Display only after ALL attachments were accepted. Never invoke Send.
            ((dynamic)mail).Display(false);
            return 0;
        }
        catch (InvalidOperationException ex)
        {
            Error(ex.Message);
            return 1;
        }
        catch (Exception)
        {
            Error("Не удалось создать письмо. Проверьте классический Outlook, профиль и доступ к файлам.");
            return 1;
        }
        finally
        {
            Release(attachments);
            Release(mail);
            Release(outlook);
            // Do not quit the user's Outlook or save/send the message.
        }
    }

    internal static void Validate(string[] args)
    {
        if (args == null || args.Length == 0 || args.Length > MaxFiles)
            throw new InvalidOperationException("Выберите от 1 до 100 файлов.");
        for (int i = 0; i < args.Length; i++)
        {
            string path = args[i];
            // Accept absolute drive or UNC paths, not relative or drive-relative input.
            bool absolute = path != null && ((path.Length >= 3 && char.IsLetter(path[0]) &&
                path[1] == ':' && path[2] == '\\') ||
                (path.StartsWith(@"\\") && !path.StartsWith(@"\\.\") && !path.StartsWith(@"\\?\")));
            if (!absolute || !File.Exists(path))
                throw new InvalidOperationException("Файл № " + (i + 1) + " отсутствует или недоступен.");
        }
    }

    private static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value))
            Marshal.ReleaseComObject(value);
    }

    private static void Error(string message)
    {
        MessageBox.Show(message, "Office Tools — Outlook", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}
