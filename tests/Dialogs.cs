using System;
using System.Data.SqlClient;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Sberegatel;

// Exercises the real dialog click handlers on the WPF dispatcher against the live server.
class DialogTests
{
    static int count;
    static readonly BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    static void Check(bool ok, string name) { if (!ok) throw new Exception(name); Console.WriteLine("PASS: " + name); count++; }
    static Session SessionOf(Client client) { return (Session)typeof(Client).GetField("session", Private).GetValue(client); }
    static Task Invoke(Client client, string method, params object[] args) { return (Task)typeof(Client).GetMethod(method, Private).Invoke(client, args); }
    static StackPanel Form(Window dialog) { return (StackPanel)dialog.Content; }
    static IEnumerable<UIElement> Descendants(Panel panel)
    {
        foreach (UIElement child in panel.Children)
        {
            yield return child;
            var nested = child as Panel;
            if (nested != null) foreach (var descendant in Descendants(nested)) yield return descendant;
        }
    }
    static T[] Controls<T>(Window dialog) { return Descendants(Form(dialog)).OfType<T>().ToArray(); }
    static void Click(Button button) { button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent)); }
    static void Shot(Window dialog, string name)
    {
        dialog.UpdateLayout();
        var bitmap = new RenderTargetBitmap((int)dialog.ActualWidth, (int)dialog.ActualHeight, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(dialog); var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using (var stream = File.Create(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, name))) encoder.Save(stream);
    }

    static async Task Dialog(Client client, string method, string title, Action<Window> fill, Func<Window, bool> done = null, params object[] args)
    {
        Exception failure = null; bool started = false, completed = false;
        var deadline = DateTime.UtcNow.AddSeconds(20);
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
        timer.Tick += (s, e) =>
        {
            var dialog = Application.Current.Windows.OfType<Window>().FirstOrDefault(w => w.Title == title);
            if (dialog == null) return;
            try
            {
                if (DateTime.UtcNow > deadline) throw new Exception("Dialog timed out: " + title + " / " + string.Join("; ", Controls<TextBlock>(dialog).Select(t => t.Text)));
                if (!started) { started = true; fill(dialog); }
                else if (done != null && done(dialog)) { completed = true; dialog.Close(); }
            }
            catch (Exception ex) { failure = ex; dialog.Close(); }
        };
        timer.Start();
        try { await Invoke(client, method, args); }
        finally { timer.Stop(); }
        if (failure != null) throw failure;
        Check(started && (done == null || completed), method + " dialog completed");
    }

    static Task Account(Client client, string login, string password, bool register, bool expectError = false, bool exerciseReveal = false)
    {
        return Dialog(client, "Account", "Вход и регистрация", d =>
        {
            Controls<TextBox>(d)[0].Text = login;
            Controls<PasswordBox>(d)[0].Password = password;
            Controls<CheckBox>(d)[0].IsChecked = register;
            if (exerciseReveal)
            {
                var masked = Controls<PasswordBox>(d)[0];
                var visible = Controls<TextBox>(d).Single(t => t.Name == "VisiblePassword");
                var toggle = Controls<Button>(d).Single(b => b.Name == "TogglePassword");
                Check(masked.Visibility == Visibility.Visible && visible.Visibility == Visibility.Collapsed, "Password initially masked");
                Shot(d, "password-hidden.png");
                Click(toggle);
                Check(visible.Visibility == Visibility.Visible && masked.Visibility == Visibility.Collapsed && visible.Text == password, "Show entered password");
                Shot(d, "password-visible.png");
                visible.Text = password + "wrong";
                Click(toggle);
                Check(masked.Visibility == Visibility.Visible && masked.Password == password + "wrong" && visible.Text == "", "Hide preserves edits and clears visible text");
                Click(toggle);
                // Submit a correction while still visible. The masked field deliberately has the old value.
                visible.Text = password;
            }
            Click(Controls<Button>(d).Single(b => (string)b.Content == "Продолжить"));
        }, expectError ? new Func<Window, bool>(d => Controls<TextBlock>(d).Any(t => t.Text.Length > 0 && t.Foreground == System.Windows.Media.Brushes.Firebrick)) : null);
    }

    [STAThread]
    static void Main()
    {
        var app = new Application(); var client = new Client();
        var window = (Window)typeof(Client).GetField("w", Private).GetValue(client);
        string login = "dialog_" + Guid.NewGuid().ToString("N").Substring(0, 12);
        app.Dispatcher.BeginInvoke(new Action(async () =>
        {
            try
            {
                await Task.Delay(1500);
                await Account(client, login, "Test!12345", true, false, true);
                Check(SessionOf(client).User.Login == login, "Registration through real controls");
                await Invoke(client, "Account");
                await Account(client, login, "Test!12345", true, true);
                Check(SessionOf(client) == null, "Duplicate registration stays signed out");
                await Account(client, login, "Wrong!12345", false, true);
                Check(SessionOf(client) == null, "Wrong password stays signed out");
                await Account(client, login, "Test!12345", false);
                Check(SessionOf(client).User.Login == login, "Login through real controls");
                await Dialog(client, "Edit", "Новая цель", d =>
                {
                    var fields = Controls<TextBox>(d); fields[0].Text = "Dialog regression goal"; fields[1].Text = "Tests"; fields[2].Text = "1000,00";
                    Click(Controls<Button>(d)[0]);
                }, null, new object[] { null });
                var grid = (DataGrid)window.FindName("GoalsGrid");
                Check(grid.Items.Count == 1, "Goal saved through dialog"); grid.SelectedIndex = 0;
                await Dialog(client, "Entries", "Журнал накоплений", d =>
                {
                    Controls<TextBox>(d)[0].Text = "123,45"; Controls<TextBox>(d)[1].Text = "Dialog deposit";
                    Click(Controls<Button>(d)[0]);
                }, d => Controls<TextBlock>(d).Any(t => t.Text == "Взнос сохранён."));
                // Sessions belong to the live server, so inspect persisted amounts through SQL.
                using (var c = new SqlConnection(Service.Database))
                {
                    c.Open(); var cmd = new SqlCommand("SELECT e.Amount FROM Entries e JOIN Goals g ON g.Id=e.GoalId JOIN Users u ON u.Id=g.UserId WHERE u.Login=@login", c);
                    cmd.Parameters.AddWithValue("@login", login); Check((decimal)cmd.ExecuteScalar() == 123.45m, "Deposit saved from UI to SQL");
                }
                grid.SelectedIndex = 0;
                await Dialog(client, "Entries", "Журнал накоплений", d =>
                {
                    Controls<ListBox>(d)[0].SelectedIndex = 0; Controls<TextBox>(d)[0].Text = "234,56";
                    Click(Controls<Button>(d)[1]);
                }, d => Controls<TextBlock>(d).Any(t => t.Text == "Взнос сохранён."));
                using (var c = new SqlConnection(Service.Database))
                {
                    c.Open(); var cmd = new SqlCommand("SELECT e.Amount FROM Entries e JOIN Goals g ON g.Id=e.GoalId JOIN Users u ON u.Id=g.UserId WHERE u.Login=@login", c);
                    cmd.Parameters.AddWithValue("@login", login); Check((decimal)cmd.ExecuteScalar() == 234.56m, "Deposit updated from UI to SQL");
                }
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); Environment.ExitCode = 1; }
            finally
            {
                using (var c = new SqlConnection(Service.Database))
                {
                    c.Open(); var cmd = new SqlCommand("DELETE Entries WHERE GoalId IN(SELECT Id FROM Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login=@login)); DELETE Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login=@login); DELETE Users WHERE Login=@login", c);
                    cmd.Parameters.AddWithValue("@login", login); cmd.ExecuteNonQuery();
                }
                app.Shutdown();
            }
        }));
        app.Run();
        if (Environment.ExitCode == 0) Console.WriteLine("TOTAL DIALOG PASSED: " + count);
    }
}
