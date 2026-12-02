using System;
using System.Collections.Generic;
using System.Collections.Concurrent;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Security.Cryptography;
using System.ServiceModel;
using System.Text.RegularExpressions;

namespace Sberegatel
{
    [ServiceBehavior(InstanceContextMode = InstanceContextMode.Single, ConcurrencyMode = ConcurrencyMode.Multiple)]
    public class Service : IService
    {
        public static string Database = Environment.GetEnvironmentVariable("SBEREGATEL_DB") ?? "Server=localhost;Database=SberegatelCourse2026;Integrated Security=True;TrustServerCertificate=True;Connect Timeout=5";
        class Ticket { public int UserId; public DateTime Expires; }
        readonly ConcurrentDictionary<string, Ticket> sessions = new ConcurrentDictionary<string, Ticket>();
        readonly ConcurrentDictionary<string, Tuple<int, DateTime>> attempts = new ConcurrentDictionary<string, Tuple<int, DateTime>>();
        public static void Require(bool condition, string message) { if (!condition) throw new FaultException(message); }
        SqlConnection Open() { var c = new SqlConnection(Database); c.Open(); return c; }
        static SqlCommand Cmd(SqlConnection c, string sql, params object[] args)
        {
            var cmd = new SqlCommand(sql, c); for (int i = 0; i < args.Length; i++) cmd.Parameters.AddWithValue("@p" + i, args[i] ?? DBNull.Value); return cmd;
        }
        static byte[] Hash(string password, byte[] salt) { using (var k = new Rfc2898DeriveBytes(password, salt, 150000, HashAlgorithmName.SHA256)) return k.GetBytes(32); }
        static bool Equal(byte[] a, byte[] b) { int d = a.Length ^ b.Length; for (int i = 0; i < Math.Min(a.Length, b.Length); i++) d |= a[i] ^ b[i]; return d == 0; }
        static string Clean(string s, int min, int max, string name) { s = (s ?? "").Trim(); Require(s.Length >= min && s.Length <= max, name + ": допустимая длина " + min + "–" + max + " символов."); return s; }
        public static void ValidateGoal(Goal g)
        {
            Require(g != null, "Не указана цель."); g.Title = Clean(g.Title, 1, 100, "Название"); g.Category = Clean(g.Category, 1, 40, "Категория");
            Money(g.Target); Require(g.Deadline.Date >= new DateTime(2000, 1, 1) && g.Deadline.Date <= new DateTime(2100, 12, 31), "Дата должна быть в диапазоне 2000–2100 годов.");
            if (g.Id == 0) Require(g.Deadline.Date >= DateTime.Today, "Для новой цели выберите сегодняшний или будущий день.");
        }
        static void Money(decimal value) { Require(value > 0 && value <= 999999999999.99m && decimal.Round(value, 2) == value, "Сумма должна быть положительной, до 999 999 999 999,99 ₽, с точностью до копеек."); }
        UserInfo Auth(string token, bool admin = false)
        {
            Ticket t; Require(token != null && sessions.TryGetValue(token, out t), "Войдите в учетную запись."); t = sessions[token];
            Require(t.Expires > DateTime.UtcNow, "Сеанс завершён. Войдите снова.");
            using (var c = Open()) using (var r = Cmd(c, "SELECT Id,Login,Role,Blocked FROM Users WHERE Id=@p0", t.UserId).ExecuteReader())
            {
                Require(r.Read() && !r.GetBoolean(3), "Учетная запись недоступна.");
                var u = new UserInfo { Id = r.GetInt32(0), Login = r.GetString(1), Role = r.GetString(2), Blocked = r.GetBoolean(3) };
                Require(!admin || u.Role == "Admin", "Недостаточно прав."); return u;
            }
        }
        Session Issue(UserInfo u)
        {
            foreach (var old in sessions.Where(p => p.Value.Expires < DateTime.UtcNow).ToArray()) { Ticket removed; sessions.TryRemove(old.Key, out removed); }
            var bytes = new byte[32]; using (var rng = RandomNumberGenerator.Create()) rng.GetBytes(bytes);
            string token = Convert.ToBase64String(bytes); sessions[token] = new Ticket { UserId = u.Id, Expires = DateTime.UtcNow.AddHours(8) };
            return new Session { Token = token, User = u };
        }
        public Session Register(string login, string password)
        {
            login = Clean(login, 3, 40, "Логин").ToLowerInvariant(); Require(Regex.IsMatch(login, "^[a-z0-9_.-]+$"), "Логин: латинские буквы, цифры, точка, дефис и подчёркивание.");
            Require(password != null && password.Length >= 8 && password.Length <= 128, "Пароль: от 8 до 128 символов.");
            var salt = new byte[16]; using (var rng = RandomNumberGenerator.Create()) rng.GetBytes(salt);
            using (var c = Open()) try
                {
                    int id = Convert.ToInt32(Cmd(c, "INSERT Users(Login,PasswordHash,Salt,Role) OUTPUT INSERTED.Id VALUES(@p0,@p1,@p2,'User')", login, Hash(password, salt), salt).ExecuteScalar());
                    return Issue(new UserInfo { Id = id, Login = login, Role = "User" });
                }
                catch (SqlException e) { if (e.Number == 2601 || e.Number == 2627) throw new FaultException("Этот логин уже занят."); throw; }
        }
        public Session Login(string login, string password)
        {
            login = (login ?? "").Trim().ToLowerInvariant(); Require(login.Length <= 40 && password != null && password.Length <= 128, "Неверный логин или пароль.");
            Tuple<int, DateTime> a; if (attempts.TryGetValue(login, out a)) Require(a.Item1 < 5 || a.Item2 < DateTime.UtcNow.AddMinutes(-1), "Слишком много попыток. Повторите через минуту.");
            using (var c = Open()) using (var r = Cmd(c, "SELECT Id,Login,Role,Blocked,Salt,PasswordHash FROM Users WHERE Login=@p0", login).ExecuteReader())
            {
                bool found = r.Read(); bool ok = found && Equal(Hash(password, (byte[])r[4]), (byte[])r[5]);
                if (!ok) { attempts.AddOrUpdate(login, Tuple.Create(1, DateTime.UtcNow), (k, v) => Tuple.Create(v.Item2 < DateTime.UtcNow.AddMinutes(-1) ? 1 : v.Item1 + 1, DateTime.UtcNow)); throw new FaultException("Неверный логин или пароль."); }
                Require(!r.GetBoolean(3), "Учетная запись заблокирована."); Tuple<int, DateTime> gone; attempts.TryRemove(login, out gone);
                return Issue(new UserInfo { Id = r.GetInt32(0), Login = r.GetString(1), Role = r.GetString(2) });
            }
        }
        public void Logout(string token) { Ticket t; if (token != null) sessions.TryRemove(token, out t); }
        public List<Goal> Goals(string token)
        {
            if (string.IsNullOrEmpty(token)) return new List<Goal> { new Goal { Id = -1, Title = "Подушка безопасности", Category = "Резерв", Target = 150000, Saved = 42000, Deadline = DateTime.Today.AddMonths(6) }, new Goal { Id = -2, Title = "Путешествие к морю", Category = "Путешествия", Target = 90000, Saved = 63000, Deadline = DateTime.Today.AddMonths(4) }, new Goal { Id = -3, Title = "Новый ноутбук", Category = "Техника", Target = 80000, Saved = 80000, Deadline = DateTime.Today.AddMonths(1) } };
            var u = Auth(token); var list = new List<Goal>(); using (var c = Open()) using (var r = Cmd(c, "SELECT g.Id,g.Title,g.Category,g.Target,g.Deadline,g.Version,COALESCE((SELECT SUM(e.Amount) FROM Entries e WHERE e.GoalId=g.Id),0) FROM Goals g WHERE g.UserId=@p0", u.Id).ExecuteReader()) while (r.Read()) list.Add(new Goal { Id = r.GetInt32(0), Title = r.GetString(1), Category = r.GetString(2), Target = r.GetDecimal(3), Deadline = r.GetDateTime(4), Version = r.GetInt64(5), Saved = r.GetDecimal(6) }); return list;
        }
        public void SaveGoal(string token, Goal g)
        {
            var u = Auth(token); ValidateGoal(g); using (var c = Open())
            {
                if (g.Id == 0) Cmd(c, "INSERT Goals(UserId,Title,Category,Target,Deadline) VALUES(@p0,@p1,@p2,@p3,@p4)", u.Id, g.Title, g.Category, g.Target, g.Deadline.Date).ExecuteNonQuery();
                else Require(Cmd(c, "UPDATE Goals SET Title=@p0,Category=@p1,Target=@p2,Deadline=@p3,Version=Version+1 WHERE Id=@p4 AND UserId=@p5 AND Version=@p6", g.Title, g.Category, g.Target, g.Deadline.Date, g.Id, u.Id, g.Version).ExecuteNonQuery() == 1, "Цель изменена в другом окне или недоступна. Обновите список.");
            }
        }
        public void DeleteGoal(string token, int id, long version) { var u = Auth(token); using (var c = Open()) Require(Cmd(c, "DELETE Goals WHERE Id=@p0 AND UserId=@p1 AND Version=@p2", id, u.Id, version).ExecuteNonQuery() == 1, "Цель изменена или недоступна. Обновите список."); }
        public List<Entry> Entries(string token, int goalId)
        {
            var u = Auth(token); var list = new List<Entry>(); using (var c = Open()) using (var r = Cmd(c, "SELECT e.Id,e.GoalId,e.Amount,e.EntryDate,e.Note FROM Entries e JOIN Goals g ON g.Id=e.GoalId WHERE g.Id=@p0 AND g.UserId=@p1 ORDER BY e.EntryDate DESC,e.Id DESC", goalId, u.Id).ExecuteReader()) while (r.Read()) list.Add(new Entry { Id = r.GetInt32(0), GoalId = r.GetInt32(1), Amount = r.GetDecimal(2), Date = r.GetDateTime(3), Note = r.GetString(4) }); return list;
        }
        public void SaveEntry(string token, Entry e)
        {
            var u = Auth(token); Require(e != null, "Не указан взнос."); Money(e.Amount); e.Note = Clean(e.Note, 0, 200, "Комментарий"); Require(e.Date.Date >= new DateTime(2000, 1, 1) && e.Date.Date <= DateTime.Today, "Дата взноса: с 01.01.2000 до сегодняшнего дня.");
            using (var c = Open()) using (var tx = c.BeginTransaction(IsolationLevel.Serializable))
            {
                var owner = Cmd(c, "SELECT Id FROM Goals WITH(UPDLOCK) WHERE Id=@p0 AND UserId=@p1", e.GoalId, u.Id); owner.Transaction = tx; Require(owner.ExecuteScalar() != null, "Цель недоступна.");
                var cmd = e.Id == 0 ? Cmd(c, "INSERT Entries(GoalId,Amount,EntryDate,Note) VALUES(@p0,@p1,@p2,@p3)", e.GoalId, e.Amount, e.Date.Date, e.Note) : Cmd(c, "UPDATE Entries SET Amount=@p0,EntryDate=@p1,Note=@p2 WHERE Id=@p3 AND GoalId=@p4", e.Amount, e.Date.Date, e.Note, e.Id, e.GoalId);
                cmd.Transaction = tx; Require(cmd.ExecuteNonQuery() == 1, "Взнос недоступен."); var bump = Cmd(c, "UPDATE Goals SET Version=Version+1 WHERE Id=@p0", e.GoalId); bump.Transaction = tx; bump.ExecuteNonQuery(); tx.Commit();
            }
        }
        public void DeleteEntry(string token, int id)
        {
            var u = Auth(token); using (var c = Open()) using (var tx = c.BeginTransaction())
            {
                var find = Cmd(c, "SELECT e.GoalId FROM Entries e JOIN Goals g ON g.Id=e.GoalId WHERE e.Id=@p0 AND g.UserId=@p1", id, u.Id); find.Transaction = tx; object gid = find.ExecuteScalar(); Require(gid != null, "Взнос недоступен.");
                var del = Cmd(c, "DELETE Entries WHERE Id=@p0; UPDATE Goals SET Version=Version+1 WHERE Id=@p1", id, gid); del.Transaction = tx; del.ExecuteNonQuery(); tx.Commit();
            }
        }
        public List<UserInfo> Users(string token) { Auth(token, true); var list = new List<UserInfo>(); using (var c = Open()) using (var r = Cmd(c, "SELECT Id,Login,Role,Blocked FROM Users ORDER BY Login").ExecuteReader()) while (r.Read()) list.Add(new UserInfo { Id = r.GetInt32(0), Login = r.GetString(1), Role = r.GetString(2), Blocked = r.GetBoolean(3) }); return list; }
        public void SetBlocked(string token, int id, bool blocked) { var u = Auth(token, true); Require(id != u.Id, "Нельзя заблокировать себя."); using (var c = Open()) Require(Cmd(c, "UPDATE Users SET Blocked=@p0 WHERE Id=@p1 AND Role='User'", blocked, id).ExecuteNonQuery() == 1, "Изменять можно только обычные учетные записи."); }
    }
    public static class ServerProgram
    {
        public static void Main(string[] args)
        {
            try { using (var host = new ServiceHost(new Service(), new Uri(Connection.DefaultAddress))) { host.AddServiceEndpoint(typeof(IService), Connection.Binding(), ""); host.Open(); Console.WriteLine("Сберегатель: сервер запущен. Для остановки нажмите Enter."); Console.ReadLine(); } }
            catch (Exception e) { Console.Error.WriteLine("Не удалось запустить сервер: " + e.Message); Environment.ExitCode = 1; }
        }
    }
}

