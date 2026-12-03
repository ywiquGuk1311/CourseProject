using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Reflection;
using System.Globalization;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Speech.Synthesis;
using System.Data.SqlClient;
using Sberegatel;

class RecordDemo {
 static readonly BindingFlags P=BindingFlags.Instance|BindingFlags.NonPublic;
 static string folder; static Client client; static Window main; static int frame; static string caption="Сберегатель"; static List<string> stages=new List<string>();
 static Task Invoke(string name,params object[] args){return (Task)typeof(Client).GetMethod(name,P).Invoke(client,args);}
 static T UI<T>(string name) where T:class{return main.FindName(name) as T;}
 static IEnumerable<UIElement> Children(Panel p){foreach(UIElement x in p.Children){yield return x;var q=x as Panel;if(q!=null)foreach(var a in Children(q))yield return a;}}
 static T[] Controls<T>(Window d){return Children((StackPanel)d.Content).OfType<T>().ToArray();}
 static void Click(Button b){b.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));}
 static void Capture(){
  if(main==null||!main.IsVisible)return;
  main.UpdateLayout();var v=new DrawingVisual();
  using(var dc=v.RenderOpen()){
   dc.DrawRectangle(new SolidColorBrush(Color.FromRgb(243,248,245)),null,new Rect(0,0,1280,900));
   dc.DrawText(new FormattedText(caption,CultureInfo.GetCultureInfo("ru-RU"),FlowDirection.LeftToRight,new Typeface("Arial"),26,new SolidColorBrush(Color.FromRgb(20,92,72))),new Point(40,20));
   var bitmap=new RenderTargetBitmap((int)main.ActualWidth,(int)main.ActualHeight,96,96,PixelFormats.Pbgra32);bitmap.Render(main);
   dc.DrawImage(bitmap,new Rect(40,75,1200,750));
   foreach(Window d in Application.Current.Windows){if(d==main||!d.IsVisible)continue;d.UpdateLayout();var b=new RenderTargetBitmap((int)d.ActualWidth,(int)d.ActualHeight,96,96,PixelFormats.Pbgra32);b.Render(d);dc.DrawImage(b,new Rect((1280-d.ActualWidth)/2,90+(730-d.ActualHeight)/2,d.ActualWidth,d.ActualHeight));}
  }
  var image=new RenderTargetBitmap(1280,900,96,96,PixelFormats.Pbgra32);image.Render(v);var enc=new PngBitmapEncoder();enc.Frames.Add(BitmapFrame.Create(image));using(var f=File.Create(Path.Combine(folder,"frame-"+(frame++).ToString("D5")+".png")))enc.Save(f);
 }
 static async Task Stage(string title,string speech,int minSeconds=6){
  caption=title;int start=frame;string audio=Path.Combine(folder,"audio-"+stages.Count.ToString("D2")+".wav");
  using(var synth=new SpeechSynthesizer()){synth.SelectVoice("Microsoft Irina Desktop");synth.Rate=1;synth.SetOutputToWaveFile(audio);synth.Speak(speech);}
  double duration=new FileInfo(audio).Length/32000.0;int target=start+(int)Math.Ceiling(Math.Max(minSeconds,duration+1)*2);
  while(frame<target)await Task.Delay(100);
  stages.Add(start+"\t"+frame+"\t"+title+"\t"+speech+"\t"+audio);
 }
 static async Task Dialog(string method,string title,Func<Window,Task> action,params object[] args){
  bool started=false;Exception error=null;var timer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(100)};
  timer.Tick+=async(s,e)=>{var d=Application.Current.Windows.OfType<Window>().FirstOrDefault(w=>w.Title==title);if(d==null||started)return;started=true;try{await action(d);}catch(Exception ex){error=ex;d.Close();}};
  timer.Start();try{await Invoke(method,args);}finally{timer.Stop();}if(error!=null)throw error;if(!started)throw new Exception("Dialog not opened: "+title);
 }
 static async Task Account(string login,string password,bool register){await Dialog("Account","Вход и регистрация",async d=>{Controls<TextBox>(d)[0].Text=login;Controls<PasswordBox>(d)[0].Password=password;Controls<CheckBox>(d)[0].IsChecked=register;
  await Stage(register?"Регистрация пользователя":"Вход администратора",register?"Создадим отдельную учётную запись для демонстрации. Введём логин и пароль. Кнопка Показать позволяет проверить введённый пароль.":"Теперь войдём в учебную учётную запись администратора.");
  Click(Controls<Button>(d).Single(b=>(string)b.Content=="Продолжить"));});}
 [STAThread] static void Main(string[] args){
  CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo("ru-RU");folder=args[0];Directory.CreateDirectory(folder);
  var app=new Application();client=new Client();main=(Window)typeof(Client).GetField("w",P).GetValue(client);main.Width=1200;main.Height=750;main.Left=20;main.Top=20;
  var timer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(500)};timer.Tick+=(s,e)=>Capture();timer.Start();
  string login="video_"+Guid.NewGuid().ToString("N").Substring(0,8);
  app.Dispatcher.BeginInvoke(new Action(async()=>{try{
   await Task.Delay(2000);
   await Stage("Гостевой режим","Это приложение Сберегатель. В гостевом режиме видны три примера финансовых целей, общая сумма накоплений и прогресс. Для своих записей нужна учётная запись.");
   await Account(login,"Video!2026",true);
   await Stage("Личный кабинет","После регистрации открывается личный кабинет. Список целей пока пуст. Чужие финансовые записи в нём не отображаются.");
   await Dialog("Edit","Новая цель",async d=>{var t=Controls<TextBox>(d);t[0].Text="Поездка к морю";t[1].Text="Путешествия";t[2].Text="50000";Controls<DatePicker>(d)[0].SelectedDate=DateTime.Today.AddMonths(6);await Stage("Создание финансовой цели","Создадим цель Поездка к морю. Укажем категорию Путешествия, плановую сумму пятьдесят тысяч рублей и срок достижения. Сохраним цель.");Click(Controls<Button>(d)[0]);},new object[]{null});
   UI<DataGrid>("GoalsGrid").SelectedIndex=0;
   await Stage("Цель сохранена","Новая цель появилась в таблице. Начальная сумма накоплений равна нулю. Сводные показатели обновляются после сохранения.");
   await Dialog("Entries","Журнал накоплений",async d=>{var t=Controls<TextBox>(d);t[0].Text="10000";t[1].Text="Первый взнос";await Stage("Добавление взноса","Откроем журнал накоплений. Добавим первый взнос: десять тысяч рублей. Для записи можно указать дату и комментарий.");Click(Controls<Button>(d)[0]);await Task.Delay(1500);await Stage("История взносов","Взнос сохранился в журнале. Его можно выбрать и исправить. Изменим сумму с десяти до пятнадцати тысяч рублей.");Controls<ListBox>(d)[0].SelectedIndex=0;t[0].Text="15000";Click(Controls<Button>(d)[1]);await Task.Delay(1500);d.Close();});
   await Stage("Автоматический расчёт прогресса","После исправления взноса накоплено пятнадцать тысяч рублей из пятидесяти тысяч. Прогресс составляет тридцать процентов. Программа пересчитала результат по сохранённой истории.");
   UI<TextBox>("Search").Text="несуществующая цель";
   await Stage("Поиск и пустая выборка","Поиск применяется к названию и категории. Если совпадений нет, программа показывает понятное сообщение. При этом общая сводка сохраняет показатели всех личных целей.");
   Click(UI<Button>("Reset"));UI<ComboBox>("Category").SelectedIndex=1;UI<ComboBox>("Sort").SelectedIndex=3;
   await Stage("Фильтры и сортировка","Сбросим поиск. Теперь выберем категорию и сортировку по сумме. Фильтры можно применять совместно. Текущую выборку приложение также позволяет выгрузить в файл CSV.");
   await Invoke("Account");await Account("admin","Admin!2026",false);UI<TabItem>("AdminTab").IsSelected=true;
   await Stage("Права администратора","У администратора доступна вкладка Пользователи. Здесь можно блокировать и разблокировать обычные учётные записи. Личные финансовые цели других пользователей администратору не открываются.");
   await Invoke("Account");
   await Stage("Завершение демонстрации","После выхода приложение возвращается в гостевой режим. Мы показали регистрацию, создание цели, работу с накоплениями, пересчёт прогресса, поиск и роль администратора. Спасибо за внимание.");
  }catch(Exception ex){File.WriteAllText(Path.Combine(folder,"error.txt"),ex.ToString());Environment.ExitCode=1;}
  finally{timer.Stop();File.WriteAllLines(Path.Combine(folder,"stages.tsv"),stages);using(var c=new SqlConnection("Server=localhost;Database=SberegatelCourse2026;Integrated Security=true;TrustServerCertificate=true")){c.Open();var q=new SqlCommand("DELETE Entries WHERE GoalId IN(SELECT Id FROM Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login=@login)); DELETE Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login=@login); DELETE Users WHERE Login=@login",c);q.Parameters.AddWithValue("@login",login);q.ExecuteNonQuery();}app.Shutdown();}}));app.Run();
 }
}
