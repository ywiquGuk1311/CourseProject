using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.ServiceModel;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using Microsoft.Win32;

namespace Sberegatel
{
    public class Client
    {
        Window w; Session session; List<Goal> goals = new List<Goal>(); bool loading;
        T UI<T>(string name) where T : class { return w.FindName(name) as T; }
        string Token { get { return session == null ? null : session.Token; } }
        async Task<T> Call<T>(Func<IService, T> action)
        {
            return await Task.Run(() => { var f = new ChannelFactory<IService>(Connection.Binding(), new EndpointAddress(Environment.GetEnvironmentVariable("SBEREGATEL_ENDPOINT") ?? Connection.DefaultAddress)); var p = f.CreateChannel(); try { var result = action(p); ((IClientChannel)p).Close(); f.Close(); return result; } catch { ((IClientChannel)p).Abort(); f.Abort(); throw; } });
        }
        async Task Run(Func<Task> action) { if (loading) return; loading = true; w.IsEnabled = false; try { await action(); } catch (Exception e) { MessageBox.Show(w, e is FaultException ? e.Message : "Не удалось выполнить действие. Проверьте запуск сервера и подключение к базе данных.\n" + e.Message, "Сберегатель", MessageBoxButton.OK, MessageBoxImage.Warning); } finally { w.IsEnabled = true; loading = false; } }
        void Hook(string name, Func<Task> action) { UI<Button>(name).Click += async (s, e) => await Run(action); }
        public Client()
        {
            using (var stream = File.OpenRead(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "MainWindow.xaml"))) w = (Window)XamlReader.Load(stream);
            UI<ComboBox>("StatusFilter").SelectedIndex = 0; UI<ComboBox>("Sort").SelectedIndex = 0;
            UI<TextBox>("Search").TextChanged += (s, e) => Filter(); foreach (var n in new[] { "Category", "StatusFilter", "Sort" }) UI<ComboBox>(n).SelectionChanged += (s, e) => Filter();
            Hook("Refresh", Load); Hook("Reset", () => { UI<TextBox>("Search").Clear(); UI<ComboBox>("Category").SelectedIndex = 0; UI<ComboBox>("StatusFilter").SelectedIndex = 0; UI<ComboBox>("Sort").SelectedIndex = 0; return Task.CompletedTask; });
            Hook("Account", Account); Hook("NewGoal", () => Edit(null)); Hook("EditGoal", () => Edit(Selected())); Hook("DeleteGoal", Delete); Hook("OpenEntries", Entries); Hook("Export", Export);
            Hook("BlockUser", () => Block(true)); Hook("UnblockUser", () => Block(false));
            w.Loaded += async (s, e) => await Run(Load); w.Show();
        }
        Goal Selected() { var g = UI<DataGrid>("GoalsGrid").SelectedItem as Goal; if (g == null) throw new FaultException("Выберите цель в списке."); return g; }
        async Task Load()
        {
            goals = await Call(s => s.Goals(Token)); UI<TextBlock>("Identity").Text = session == null ? "Гостевой режим" : session.User.Login + (session.User.Role == "Admin" ? " · администратор" : " · пользователь"); UI<Button>("Account").Content = session == null ? "Войти / регистрация" : "Выйти"; UI<TextBlock>("Notice").Text = session == null ? "Демонстрационные данные. Войдите, чтобы создать свои цели." : "Создавайте цели и записывайте взносы. Суммы учитываются в рублях.";
            foreach (var n in new[] { "NewGoal", "EditGoal", "DeleteGoal", "OpenEntries" }) UI<Button>(n).IsEnabled = session != null;
            bool admin = session != null && session.User.Role == "Admin";
            var adminTab = UI<TabItem>("AdminTab");
            if (!admin && adminTab.IsSelected) ((TabControl)adminTab.Parent).SelectedIndex = 0;
            adminTab.Visibility = admin ? Visibility.Visible : Visibility.Collapsed;
            if (admin) UI<DataGrid>("UsersGrid").ItemsSource = await Call(s => s.Users(Token)); else UI<DataGrid>("UsersGrid").ItemsSource = null;
            UI<TextBlock>("Total").Text = goals.Sum(g => g.Saved).ToString("N2") + " ₽"; UI<TextBlock>("TargetTotal").Text = goals.Sum(g => g.Target).ToString("N2") + " ₽"; UI<TextBlock>("Completed").Text = goals.Count(g => g.Saved >= g.Target) + " / " + goals.Count;
            var cat = UI<ComboBox>("Category"); var previous = cat.SelectedItem as string; cat.ItemsSource = new[] { "Все категории" }.Concat(goals.Select(g => g.Category).Distinct().OrderBy(x => x)).ToList(); cat.SelectedItem = previous; if (cat.SelectedIndex < 0) cat.SelectedIndex = 0; Filter();
        }
        void Filter() { if (w == null) return; IEnumerable<Goal> q = goals; string text = UI<TextBox>("Search").Text.Trim(); q = q.Where(g => g.Title.IndexOf(text, StringComparison.CurrentCultureIgnoreCase) >= 0 || g.Category.IndexOf(text, StringComparison.CurrentCultureIgnoreCase) >= 0); var cat = UI<ComboBox>("Category"); if (cat.SelectedIndex > 0) q = q.Where(g => g.Category == (string)cat.SelectedItem); var st = UI<ComboBox>("StatusFilter"); if (st.SelectedIndex > 0) q = q.Where(g => g.Status == (string)((ComboBoxItem)st.SelectedItem).Content); switch (UI<ComboBox>("Sort").SelectedIndex) { case 1: q = q.OrderByDescending(g => g.Deadline); break; case 2: q = q.OrderBy(g => g.Target); break; case 3: q = q.OrderByDescending(g => g.Target); break; case 4: q = q.OrderBy(g => g.Title); break; default: q = q.OrderBy(g => g.Deadline); break; } var result = q.ToList(); UI<DataGrid>("GoalsGrid").ItemsSource = result; UI<TextBlock>("Count").Text = result.Count == 0 ? "Целей не найдено. Создайте цель или измените условия поиска." : "Показано целей: " + result.Count; }
        Window Dialog(string title, StackPanel content, int width = 430) { return new Window { Title = title, Owner = w, Width = width, SizeToContent = SizeToContent.Height, WindowStartupLocation = WindowStartupLocation.CenterOwner, ResizeMode = ResizeMode.NoResize, Background = w.Background, FontFamily = w.FontFamily, FontSize = 14, Content = content }; }
        StackPanel Form() { return new StackPanel { Margin = new Thickness(24) }; }
        TextBox Field(StackPanel p, string label, string value = "") { p.Children.Add(new TextBlock { Text = label, Margin = new Thickness(0, 8, 0, 4) }); var t = new TextBox { Text = value }; p.Children.Add(t); return t; }
        Button Submit(StackPanel p, string text) { var b = new Button { Content = text, Margin = new Thickness(0, 18, 0, 0), IsDefault = true }; p.Children.Add(b); return b; }
        async Task Account()
        {
            if (session != null) { await Call(s => { s.Logout(Token); return true; }); session = null; await Load(); return; }
            var p = Form();
            p.Children.Add(new TextBlock { Text = "Добро пожаловать", FontSize = 24, FontWeight = FontWeights.SemiBold });
            var login = Field(p, "Логин (3–40 символов)");
            p.Children.Add(new TextBlock { Text = "Пароль (8–128 символов)", Margin = new Thickness(0, 12, 0, 4) });
            var passwordRow = new Grid();
            passwordRow.ColumnDefinitions.Add(new ColumnDefinition());
            passwordRow.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            var password = new PasswordBox { Name = "MaskedPassword", Padding = new Thickness(10), MaxLength = 128 };
            var visiblePassword = new TextBox { Name = "VisiblePassword", Padding = new Thickness(10), MaxLength = 128, Visibility = Visibility.Collapsed };
            var togglePassword = new Button { Name = "TogglePassword", Content = "Показать", MinWidth = 100, Padding = new Thickness(8, 6, 8, 6), Margin = new Thickness(8, 0, 0, 0), ToolTip = "Показать пароль" };
            Grid.SetColumn(togglePassword, 1);
            passwordRow.Children.Add(password); passwordRow.Children.Add(visiblePassword); passwordRow.Children.Add(togglePassword);
            p.Children.Add(passwordRow);
            togglePassword.Click += (s, e) =>
            {
                bool show = visiblePassword.Visibility != Visibility.Visible;
                if (show) visiblePassword.Text = password.Password;
                else { password.Password = visiblePassword.Text; visiblePassword.Clear(); }
                password.Visibility = show ? Visibility.Collapsed : Visibility.Visible;
                visiblePassword.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
                togglePassword.Content = show ? "Скрыть" : "Показать";
                togglePassword.ToolTip = show ? "Скрыть пароль" : "Показать пароль";
                if (show) { visiblePassword.Focus(); visiblePassword.CaretIndex = visiblePassword.Text.Length; }
                else password.Focus();
            };
            var register = new CheckBox { Content = "Создать новую учетную запись", Margin = new Thickness(0, 14, 0, 0) };
            p.Children.Add(register);
            var error = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = System.Windows.Media.Brushes.Firebrick, Margin = new Thickness(0, 8, 0, 0) };
            p.Children.Add(error);
            var b = Submit(p, "Продолжить");
            var d = Dialog("Вход и регистрация", p);
            b.Click += async (s, e) =>
            {
                b.IsEnabled = false;
                try
                {
                    var loginValue = login.Text;
                    var passwordValue = visiblePassword.Visibility == Visibility.Visible ? visiblePassword.Text : password.Password;
                    var createAccount = register.IsChecked == true;
                    session = await Call(api => createAccount ? api.Register(loginValue, passwordValue) : api.Login(loginValue, passwordValue));
                    d.DialogResult = true;
                }
                catch (Exception ex) { error.Text = ex is FaultException ? ex.Message : ex is CommunicationException || ex is TimeoutException ? "Сервер недоступен. Проверьте его запуск." : "Не удалось выполнить вход: " + ex.Message; }
                finally { b.IsEnabled = true; }
            };
            d.ShowDialog(); await Load();
        }
        decimal ParseMoney(string s) { decimal n; if (!decimal.TryParse(s.Replace(" ", "").Replace('.', ','), NumberStyles.Number, CultureInfo.GetCultureInfo("ru-RU"), out n)) throw new FaultException("Введите сумму числом, например 1500,50."); return n; }
        async Task Edit(Goal g) { var p = Form(); var title = Field(p, "Название цели", g == null ? "" : g.Title); var cat = Field(p, "Категория", g == null ? "Личное" : g.Category); var amount = Field(p, "Нужно накопить, ₽", g == null ? "" : g.Target.ToString("0.00")); p.Children.Add(new TextBlock { Text = "Срок достижения", Margin = new Thickness(0, 12, 0, 4) }); var date = new DatePicker { SelectedDate = g == null ? DateTime.Today.AddMonths(3) : g.Deadline }; p.Children.Add(date); var error = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = System.Windows.Media.Brushes.Firebrick }; p.Children.Add(error); var b = Submit(p, "Сохранить цель"); var d = Dialog(g == null ? "Новая цель" : "Изменить цель", p); b.Click += async (s, e) => { b.IsEnabled = false; try { if (date.SelectedDate == null) throw new FaultException("Выберите срок."); var x = new Goal { Id = g == null ? 0 : g.Id, Version = g == null ? 0 : g.Version, Title = title.Text, Category = cat.Text, Target = ParseMoney(amount.Text), Deadline = date.SelectedDate.Value }; await Call(api => { api.SaveGoal(Token, x); return true; }); d.DialogResult = true; } catch (Exception ex) { error.Text = ex.Message; } finally { b.IsEnabled = true; } }; d.ShowDialog(); await Load(); }
        async Task Delete() { var g = Selected(); if (MessageBox.Show(w, "Удалить цель «" + g.Title + "» и все её взносы?", "Подтверждение", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return; await Call(s => { s.DeleteGoal(Token, g.Id, g.Version); return true; }); await Load(); }
        async Task Entries()
        {
            var g = Selected(); var p = Form(); p.Children.Add(new TextBlock { Text = g.Title, FontSize = 22, TextWrapping = TextWrapping.Wrap }); var list = new ListBox { Height = 180, Margin = new Thickness(0, 12, 0, 8), DisplayMemberPath = "Text" }; p.Children.Add(list); List<Entry> entries = null; Func<Task> reload = async () => { entries = await Call(api => api.Entries(Token, g.Id)); list.ItemsSource = entries.Select(x => new EntryRow { Value = x, Text = x.Date.ToString("dd.MM.yyyy") + "  ·  " + x.Amount.ToString("N2") + " ₽  ·  " + x.Note }).ToList(); }; await reload(); var amount = Field(p, "Сумма взноса, ₽"); p.Children.Add(new TextBlock { Text = "Дата", Margin = new Thickness(0, 10, 0, 4) }); var date = new DatePicker { SelectedDate = DateTime.Today }; p.Children.Add(date); var note = Field(p, "Комментарий"); var msg = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = System.Windows.Media.Brushes.Firebrick }; p.Children.Add(msg); var add = Submit(p, "Добавить взнос"); var update = Submit(p, "Сохранить выбранный взнос"); update.IsDefault = false; var del = Submit(p, "Удалить выбранный взнос"); del.IsDefault = false; var d = Dialog("Журнал накоплений", p, 600); list.SelectionChanged += (s, e) => { var row = list.SelectedItem as EntryRow; if (row != null) { amount.Text = row.Value.Amount.ToString("0.00"); date.SelectedDate = row.Value.Date; note.Text = row.Value.Note; } };
            Func<bool, Task> save = async edit => { try { var row = list.SelectedItem as EntryRow; if (edit && row == null) throw new FaultException("Выберите взнос."); if (date.SelectedDate == null) throw new FaultException("Выберите дату."); var entry = new Entry { Id = edit ? row.Value.Id : 0, GoalId = g.Id, Amount = ParseMoney(amount.Text), Date = date.SelectedDate.Value, Note = note.Text }; await Call(api => { api.SaveEntry(Token, entry); return true; }); await reload(); amount.Clear(); note.Clear(); msg.Text = "Взнос сохранён."; } catch (Exception ex) { msg.Text = ex.Message; } };
            bool busy = false; add.Click += async (s, e) => { if (busy) return; busy = true; try { await save(false); } finally { busy = false; } }; update.Click += async (s, e) => { if (busy) return; busy = true; try { await save(true); } finally { busy = false; } }; del.Click += async (s, e) => { if (busy) return; var row = list.SelectedItem as EntryRow; if (row == null) { msg.Text = "Выберите взнос."; return; } if (MessageBox.Show(d, "Удалить выбранный взнос?", "Подтверждение", MessageBoxButton.YesNo) != MessageBoxResult.Yes) return; busy = true; try { await Call(api => { api.DeleteEntry(Token, row.Value.Id); return true; }); await reload(); } catch (Exception ex) { msg.Text = ex.Message; } finally { busy = false; } }; d.ShowDialog(); await Load();
        }
        class EntryRow { public Entry Value { get; set; } public string Text { get; set; } }
        async Task Block(bool value) { var u = UI<DataGrid>("UsersGrid").SelectedItem as UserInfo; if (u == null) throw new FaultException("Выберите пользователя."); if (MessageBox.Show(w, (value ? "Заблокировать " : "Разблокировать ") + u.Login + "?", "Подтверждение", MessageBoxButton.YesNo) != MessageBoxResult.Yes) return; await Call(api => { api.SetBlocked(Token, u.Id, value); return true; }); await Load(); }
        Task Export() { var d = new SaveFileDialog { Filter = "CSV (*.csv)|*.csv", FileName = "Сберегатель-цели.csv" }; if (d.ShowDialog(w) == true) { Func<string, string> quote = s => "\"" + ((s ?? "").Length > 0 && "=+-@".Contains(s[0]) ? "'" : "") + (s ?? "").Replace("\"", "\"\"") + "\""; var lines = new List<string> { "Цель;Категория;Сумма цели;Накоплено;Срок;Статус" }; foreach (Goal g in UI<DataGrid>("GoalsGrid").ItemsSource) lines.Add(string.Join(";", new[] { quote(g.Title), quote(g.Category), g.Target.ToString("0.00"), g.Saved.ToString("0.00"), g.Deadline.ToString("dd.MM.yyyy"), quote(g.Status) })); File.WriteAllLines(d.FileName, lines, new UTF8Encoding(true)); MessageBox.Show(w, "Файл сохранён.", "Экспорт"); } return Task.CompletedTask; }
        [STAThread] public static void Main() { CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("ru-RU"); var app = new Application(); app.DispatcherUnhandledException += (s, e) => { MessageBox.Show(e.Exception.Message, "Ошибка приложения"); e.Handled = true; }; new Client(); app.Run(); }
    }
}
