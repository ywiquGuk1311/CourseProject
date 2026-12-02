using System;
using System.IO;
using System.Reflection;
using System.ServiceModel;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Sberegatel;
class InterfaceTest
{
    static int count; static void Check(bool ok, string name) { if (!ok) throw new Exception(name); Console.WriteLine("PASS: " + name); count++; }
    static async Task Load(Client client) { await (Task)typeof(Client).GetMethod("Load", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(client, null); }
    static void Shot(Window w, string file) { w.UpdateLayout(); var bmp = new RenderTargetBitmap((int)w.ActualWidth, (int)w.ActualHeight, 96, 96, PixelFormats.Pbgra32); var background = new DrawingVisual(); using (var dc = background.RenderOpen()) { dc.DrawRectangle(w.Background, null, new Rect(0, 0, w.ActualWidth, w.ActualHeight)); } bmp.Render(background); bmp.Render(w); var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(bmp)); using (var stream = File.Create(file)) png.Save(stream); }
    [STAThread]
    static void Main(string[] args)
    {
        var app = new Application(); var client = new Client(); var window = (Window)typeof(Client).GetField("w", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(client); app.Dispatcher.BeginInvoke(new Action(async () =>
        {
            try
            {
                await Task.Delay(1600); var grid = (DataGrid)window.FindName("GoalsGrid"); Check(grid.Items.Count == 3, "Guest has three demo goals"); Check(!((Button)window.FindName("NewGoal")).IsEnabled, "Guest write controls disabled");
                var search = (TextBox)window.FindName("Search"); search.Text = "НОУТБУК"; Check(grid.Items.Count == 1, "Case-insensitive UI search"); search.Text = "missing_987"; Check(grid.Items.Count == 0, "Empty search result"); search.Clear(); Check(grid.Items.Count == 3, "Clearing UI search");
                var filter = (ComboBox)window.FindName("StatusFilter"); filter.SelectedIndex = 2; Check(grid.Items.Count == 1, "Completed status filter"); filter.SelectedIndex = 0; var sort = (ComboBox)window.FindName("Sort"); sort.SelectedIndex = 3; Check(((Goal)grid.Items[0]).Target == 150000, "Descending amount sort"); sort.SelectedIndex = 0;
                Shot(window, Path.Combine(args[0], "guest.png"));
                foreach (var login in new[] { "demo", "admin" }) { var factory = new ChannelFactory<IService>(Connection.Binding(), new EndpointAddress(Connection.DefaultAddress)); var service = factory.CreateChannel(); var session = service.Login(login, login == "demo" ? "Demo!2026" : "Admin!2026"); typeof(Client).GetField("session", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(client, session); await Load(client); Check(((Button)window.FindName("NewGoal")).IsEnabled, login + " can create goals"); var tab = (TabItem)window.FindName("AdminTab"); Check(tab.Visibility == (login == "admin" ? Visibility.Visible : Visibility.Collapsed), login + " role UI"); if (login == "admin") tab.IsSelected = true; await Task.Delay(350); window.UpdateLayout(); Shot(window, Path.Combine(args[0], login + ".png")); service.Logout(session.Token); ((IClientChannel)service).Close(); factory.Close(); }
                Console.WriteLine("TOTAL UI PASSED: " + count);
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); Environment.ExitCode = 1; }
            finally { app.Shutdown(); }
        })); app.Run();
    }
}



