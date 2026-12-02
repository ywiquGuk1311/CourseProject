using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.ServiceModel;

namespace Sberegatel
{
    [DataContract]
    public class UserInfo
    {
        [DataMember] public int Id { get; set; }
        [DataMember] public string Login { get; set; }
        [DataMember] public string Role { get; set; }
        [DataMember] public bool Blocked { get; set; }
    }
    [DataContract]
    public class Session
    {
        [DataMember] public string Token { get; set; }
        [DataMember] public UserInfo User { get; set; }
    }
    [DataContract]
    public class Goal
    {
        [DataMember] public int Id { get; set; }
        [DataMember] public string Title { get; set; }
        [DataMember] public string Category { get; set; }
        [DataMember] public decimal Target { get; set; }
        [DataMember] public DateTime Deadline { get; set; }
        [DataMember] public decimal Saved { get; set; }
        [DataMember] public long Version { get; set; }
        public decimal Percent { get { return Target <= 0 ? 0 : Math.Min(100, Math.Round(Saved / Target * 100, 1)); } }
        public string Status { get { return Saved >= Target ? "Достигнута" : Deadline.Date < DateTime.Today ? "Срок истёк" : "В процессе"; } }
        public string AmountText { get { return Saved.ToString("N2") + " ₽ из " + Target.ToString("N2") + " ₽"; } }
        public string DeadlineText { get { return "До " + Deadline.ToString("dd.MM.yyyy"); } }
    }
    [DataContract]
    public class Entry
    {
        [DataMember] public int Id { get; set; }
        [DataMember] public int GoalId { get; set; }
        [DataMember] public decimal Amount { get; set; }
        [DataMember] public DateTime Date { get; set; }
        [DataMember] public string Note { get; set; }
    }
    [ServiceContract]
    public interface IService
    {
        [OperationContract] Session Register(string login, string password);
        [OperationContract] Session Login(string login, string password);
        [OperationContract] void Logout(string token);
        [OperationContract] List<Goal> Goals(string token);
        [OperationContract] void SaveGoal(string token, Goal goal);
        [OperationContract] void DeleteGoal(string token, int id, long version);
        [OperationContract] List<Entry> Entries(string token, int goalId);
        [OperationContract] void SaveEntry(string token, Entry entry);
        [OperationContract] void DeleteEntry(string token, int entryId);
        [OperationContract] List<UserInfo> Users(string token);
        [OperationContract] void SetBlocked(string token, int id, bool blocked);
    }
    public static class Connection
    {
        public const string DefaultAddress = "net.tcp://localhost:8739/Sberegatel";
        public static NetTcpBinding Binding() { return new NetTcpBinding(SecurityMode.Transport) { MaxReceivedMessageSize = 4 * 1024 * 1024, SendTimeout = TimeSpan.FromSeconds(15), ReceiveTimeout = TimeSpan.FromMinutes(20) }; }
    }
}

