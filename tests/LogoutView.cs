using System;
using System.Reflection;
using System.ServiceModel;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Sberegatel;
class LogoutViewTest {
 static readonly BindingFlags P=BindingFlags.Instance|BindingFlags.NonPublic;
 [STAThread] static void Main(){var app=new Application();var c=new Client();var w=(Window)typeof(Client).GetField("w",P).GetValue(c);
 app.Dispatcher.BeginInvoke(new Action(async()=>{try{await Task.Delay(1500);
 var f=new ChannelFactory<IService>(Connection.Binding(),new EndpointAddress(Connection.DefaultAddress));var service=f.CreateChannel();var session=service.Login("admin","Admin!2026");
 typeof(Client).GetField("session",P).SetValue(c,session);await (Task)typeof(Client).GetMethod("Load",P).Invoke(c,null);
 var tab=(TabItem)w.FindName("AdminTab");tab.IsSelected=true;w.UpdateLayout();
 await (Task)typeof(Client).GetMethod("Account",P).Invoke(c,null);w.UpdateLayout();
 if(tab.Visibility!=Visibility.Collapsed)throw new Exception("Admin tab remained visible");Console.WriteLine("PASS: Admin tab hidden after logout");
 if(((TabControl)tab.Parent).SelectedIndex!=0)throw new Exception("Hidden admin content remained selected");Console.WriteLine("PASS: Logout selects financial goals tab");
 if(((DataGrid)w.FindName("GoalsGrid")).Items.Count!=3)throw new Exception("Guest goals not restored");Console.WriteLine("PASS: Guest demo goals restored after administrator logout");
 ((IClientChannel)service).Close();f.Close();Console.WriteLine("TOTAL LOGOUT VIEW PASSED: 3");
 }catch(Exception e){Console.Error.WriteLine(e);Environment.ExitCode=1;}finally{app.Shutdown();}}));app.Run();}
}
