using System;
using System.Diagnostics;
using System.IO;
using System.Net.Sockets;
using System.Reflection;
using System.Security.Cryptography;
using System.Threading;
using System.Windows.Forms;

// A single distributable EXE containing the client, server, contract, and XAML.
static class Launcher
{
    static bool Ready()
    {
        try { using (var socket = new TcpClient()) return socket.ConnectAsync("localhost", 8739).Wait(300) && socket.Connected; }
        catch { return false; }
    }
    [STAThread]
    static void Main()
    {
        try
        {
            var assembly = Assembly.GetExecutingAssembly();
            string version;
            using (var hash = SHA256.Create())
            using (var file = File.OpenRead(assembly.Location))
                version = BitConverter.ToString(hash.ComputeHash(file)).Replace("-", "").Substring(0, 20);
            var directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Sberegatel", "portable", version);
            using (var mutex = new Mutex(false, "Local\\SberegatelLauncher"))
            {
                if (!mutex.WaitOne(TimeSpan.FromSeconds(20))) throw new IOException("Другой запуск ещё выполняется. Повторите попытку.");
                try
                {
                    Directory.CreateDirectory(directory);
                    foreach (var name in new[] { "Sberegatel.exe", "Sberegatel.Server.exe", "Sberegatel.Contracts.dll", "MainWindow.xaml" })
                    {
                        var target = Path.Combine(directory, name);
                        if (File.Exists(target)) continue;
                        var temporary = target + ".tmp";
                        using (var input = assembly.GetManifestResourceStream(name))
                        using (var output = File.Create(temporary)) input.CopyTo(output);
                        File.Move(temporary, target);
                    }
                    if (!Ready())
                    {
                        Process.Start(new ProcessStartInfo(Path.Combine(directory, "Sberegatel.Server.exe")) { WorkingDirectory = directory, UseShellExecute = true, WindowStyle = ProcessWindowStyle.Hidden });
                        var deadline = DateTime.UtcNow.AddSeconds(12);
                        while (!Ready() && DateTime.UtcNow < deadline) Thread.Sleep(150);
                        if (!Ready()) throw new IOException("Не удалось запустить сервер приложения. Проверьте, свободен ли порт 8739.");
                    }
                    Process.Start(new ProcessStartInfo(Path.Combine(directory, "Sberegatel.exe")) { WorkingDirectory = directory, UseShellExecute = true });
                }
                finally { mutex.ReleaseMutex(); }
            }
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, "Сберегатель — запуск", MessageBoxButtons.OK, MessageBoxIcon.Error); Environment.ExitCode = 1; }
    }
}
