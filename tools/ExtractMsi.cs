using System;using System.IO;using System.Runtime.InteropServices;using System.Text;
class ExtractMsi {
 [DllImport("msi.dll",CharSet=CharSet.Unicode)]static extern uint MsiOpenDatabase(string p,IntPtr mode,out uint db);
 [DllImport("msi.dll",CharSet=CharSet.Unicode)]static extern uint MsiDatabaseOpenView(uint db,string query,out uint view);
 [DllImport("msi.dll")]static extern uint MsiViewExecute(uint view,uint record);
 [DllImport("msi.dll")]static extern uint MsiViewFetch(uint view,out uint record);
 [DllImport("msi.dll")]static extern uint MsiRecordReadStream(uint record,uint field,byte[] buf,ref uint size);
 static void Main(string[] a){uint db,v,r;MsiOpenDatabase(a[0],IntPtr.Zero,out db);MsiDatabaseOpenView(db,"SELECT `Data` FROM `_Streams` WHERE `Name`='libreoffice1.cab'",out v);MsiViewExecute(v,0);if(MsiViewFetch(v,out r)!=0)throw new Exception("Cabinet missing");using(var f=File.Create(a[1])){var b=new byte[1048576];while(true){uint n=(uint)b.Length;if(MsiRecordReadStream(r,1,b,ref n)!=0)throw new Exception("Read failed");if(n==0)break;f.Write(b,0,(int)n);}}}
}
