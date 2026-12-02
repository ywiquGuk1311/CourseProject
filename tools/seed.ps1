$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
Add-Type -Path "$root/build/Sberegatel.Contracts.dll"
[void][System.Reflection.Assembly]::LoadFrom("$root/build/Sberegatel.Server.exe")
$service=New-Object Sberegatel.Service
function Ensure-Account($login,$password) {
 try {return $service.Register($login,$password)} catch {return $service.Login($login,$password)}
}
$admin=Ensure-Account 'admin' 'Admin!2026'
$demo=Ensure-Account 'demo' 'Demo!2026'
$conn=New-Object System.Data.SqlClient.SqlConnection([Sberegatel.Service]::Database)
$conn.Open()
$cmd=$conn.CreateCommand()
$cmd.CommandText="UPDATE dbo.Users SET Role='Admin' WHERE Id=@id"
[void]$cmd.Parameters.AddWithValue('@id',$admin.User.Id)
[void]$cmd.ExecuteNonQuery()
$conn.Dispose()
if($service.Goals($demo.Token).Count -eq 0) {
 foreach($data in @(@('Подушка безопасности','Резерв',150000,42000,180),@('Путешествие к морю','Путешествия',90000,63000,120),@('Новый ноутбук','Техника',80000,80000,30))) {
  $goal=New-Object Sberegatel.Goal
  $goal.Title=$data[0];$goal.Category=$data[1];$goal.Target=$data[2];$goal.Deadline=[DateTime]::Today.AddDays($data[4])
  $service.SaveGoal($demo.Token,$goal)
  $saved=$service.Goals($demo.Token) | Where-Object Title -eq $goal.Title
  $entry=New-Object Sberegatel.Entry
  $entry.GoalId=$saved.Id;$entry.Amount=$data[3];$entry.Date=[DateTime]::Today;$entry.Note='Демонстрационное пополнение'
  $service.SaveEntry($demo.Token,$entry)
 }
}
Write-Output 'Демонстрационные записи подготовлены: admin / Admin!2026; demo / Demo!2026'

