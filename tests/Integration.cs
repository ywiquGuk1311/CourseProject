using System;
using System.Linq;
using System.Data.SqlClient;
using System.ServiceModel;
using Sberegatel;
class Integration
{
    static int count; static void Check(bool ok, string name) { if (!ok) throw new Exception("FAIL: " + name); Console.WriteLine("PASS: " + name); count++; }
    static void Denied(Action f, string name) { try { f(); } catch (FaultException) { Check(true, name); return; } throw new Exception("FAIL: " + name); }
    static void Main()
    {
        string prefix = "test_" + Guid.NewGuid().ToString("N").Substring(0, 12); var s = new Service(); try
        {
            Check(s.Goals(null).Count == 3, "Guest demo"); Denied(() => s.SaveGoal(null, new Goal()), "Guest cannot write");
            Denied(() => s.Register("ab", "12345678"), "Short login"); Denied(() => s.Register(prefix, "short"), "Short password");
            var a = s.Register(prefix, "Test!12345"); var b = s.Register(prefix + "b", "Test!12345"); Check(a.User.Role == "User", "Registration never grants admin");
            Denied(() => s.Register(prefix.ToUpper(), "Test!12345"), "Duplicate normalized login"); Denied(() => s.Login(prefix, "wrong"), "Wrong password"); Check(s.Login(prefix.ToUpper(), "Test!12345").User.Id == a.User.Id, "Login normalization");
            var g = new Goal { Title = "Отпуск", Category = "Путешествия", Target = 1000.50m, Deadline = DateTime.Today.AddDays(10) }; s.SaveGoal(a.Token, g); g = s.Goals(a.Token).Single(); Check(g.Saved == 0, "New goal balance"); Check(s.Goals(b.Token).Count == 0, "Isolation between users");
            Denied(() => s.DeleteGoal(b.Token, g.Id, g.Version), "Cross-user goal delete"); Denied(() => s.SaveEntry(b.Token, new Entry { GoalId = g.Id, Amount = 1, Date = DateTime.Today }), "Cross-user deposit");
            s.SaveEntry(a.Token, new Entry { GoalId = g.Id, Amount = 500.25m, Date = DateTime.Today, Note = "Первый" }); var fresh = s.Goals(a.Token).Single(); Check(fresh.Saved == 500.25m && fresh.Percent == 50, "Exact decimal progress");
            Denied(() => s.SaveGoal(a.Token, g), "Stale goal version rejected"); var entry = s.Entries(a.Token, g.Id).Single(); entry.Amount = 1000.50m; s.SaveEntry(a.Token, entry); Check(s.Goals(a.Token).Single().Status == "Достигнута", "Goal completion");
            Denied(() => s.DeleteEntry(b.Token, entry.Id), "Cross-user entry delete"); Denied(() => s.SaveEntry(a.Token, new Entry { GoalId = g.Id, Amount = -1, Date = DateTime.Today }), "Negative amount"); Denied(() => s.SaveEntry(a.Token, new Entry { GoalId = g.Id, Amount = 0.001m, Date = DateTime.Today }), "Fractional kopecks"); Denied(() => s.SaveEntry(a.Token, new Entry { GoalId = g.Id, Amount = 1, Date = DateTime.Today.AddDays(1) }), "Future entry date");
            fresh = s.Goals(a.Token).Single(); fresh.Title = "Исправленная цель"; s.SaveGoal(a.Token, fresh); Check(s.Goals(a.Token).Single().Title == fresh.Title, "Goal update"); s.DeleteEntry(a.Token, entry.Id); Check(s.Goals(a.Token).Single().Saved == 0, "Balance after delete");
            Denied(() => s.Users(a.Token), "User cannot list accounts"); Denied(() => s.SetBlocked(a.Token, b.User.Id, true), "User cannot block accounts");
            using (var c = new SqlConnection(Service.Database)) { c.Open(); var cmd = new SqlCommand("UPDATE Users SET Role='Admin' WHERE Id=@id", c); cmd.Parameters.AddWithValue("@id", a.User.Id); cmd.ExecuteNonQuery(); }
            Check(s.Users(a.Token).Any(u => u.Id == b.User.Id), "Admin lists users"); Denied(() => s.SetBlocked(a.Token, a.User.Id, true), "Admin cannot block self"); s.SetBlocked(a.Token, b.User.Id, true); Denied(() => s.Goals(b.Token), "Blocking revokes active access"); Denied(() => s.Login(prefix + "b", "Test!12345"), "Blocked login"); s.SetBlocked(a.Token, b.User.Id, false); Check(s.Goals(b.Token).Count == 0, "Unblock restores access");
            fresh = s.Goals(a.Token).Single(); s.SaveEntry(a.Token, new Entry { GoalId = g.Id, Amount = 1, Date = DateTime.Today }); fresh = s.Goals(a.Token).Single(); s.DeleteGoal(a.Token, g.Id, fresh.Version); Check(s.Goals(a.Token).Count == 0, "Goal delete with cascade");
            s.Logout(a.Token); Denied(() => s.Goals(a.Token), "Logout invalidates token");
            var factory = new ChannelFactory<IService>(Connection.Binding(), new EndpointAddress(Connection.DefaultAddress)); var proxy = factory.CreateChannel(); Check(proxy.Goals(null).Count == 3, "Live WCF server roundtrip"); ((IClientChannel)proxy).Close(); factory.Close();
            Console.WriteLine("TOTAL PASSED: " + count);
        }
        finally { using (var c = new SqlConnection(Service.Database)) { c.Open(); var cmd = new SqlCommand("DELETE Entries WHERE GoalId IN(SELECT Id FROM Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login LIKE @p)); DELETE Goals WHERE UserId IN(SELECT Id FROM Users WHERE Login LIKE @p); DELETE Users WHERE Login LIKE @p", c); cmd.Parameters.AddWithValue("@p", prefix + "%"); cmd.ExecuteNonQuery(); } }
    }
}
