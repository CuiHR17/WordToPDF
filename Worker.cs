using System;
using System.IO;
using System.Linq;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Windows.Storage;
using Windows.Data.Pdf;
using System.Reflection;

[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyInformationalVersion("1.1")]
[assembly: AssemblyTitle("WordToPDF")]
[assembly: AssemblyProduct("WordToPDF")]
class Worker {
    [DllImport("user32.dll",CharSet=CharSet.Unicode)]
    static extern IntPtr FindWindow(string cls,string title);
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr h,out int pid);
    static void Send(string msg){Console.WriteLine(msg);Console.Out.Flush();}
    static void Release(object obj){if(obj!=null) Marshal.FinalReleaseComObject(obj);}
    static string ConvertOne(dynamic app,string input,string temp,bool headings){
        dynamic docs=null,doc=null;

        bool exported=false;
        try{
            Send("OPEN");
            docs=app.Documents;
            doc=docs.Open(input,ConfirmConversions:false,ReadOnly:true,AddToRecentFiles:false,Visible:false);

            Send("EXPORT");
            doc.ExportAsFixedFormat2(temp,17,false,CreateBookmarks: headings ? 1 : 0);
            exported=true;
        }finally{
            if(exported)Send("CLOSE");
            try{if((object)doc!=null)doc.Close(0);}
            finally{Release((object)doc); Release((object)docs);}
        }

        Send("VERIFY");
        var source=StorageFile.GetFileFromPathAsync(temp); while(source.Status==Windows.Foundation.AsyncStatus.Started) System.Threading.Thread.Sleep(10); var file=source.GetResults();
        var load=PdfDocument.LoadFromFileAsync(file); while(load.Status==Windows.Foundation.AsyncStatus.Started) System.Threading.Thread.Sleep(10); var pdf=load.GetResults();
        uint count=pdf.PageCount;
        if(count==0)throw new IOException("PDF 无页面");
        for(uint i=0;i<count;i++)using(var page=pdf.GetPage(i)){
            if(page.Size.Width<=0 || page.Size.Height<=0)throw new IOException("PDF 页面尺寸异常");
        }
        pdf=null;file=null;
        GC.Collect();GC.WaitForPendingFinalizers();
        return count+" 页";
    }
    public static void Run(){
        dynamic app=null;
        bool own=false;
        try{
            var old=Process.GetProcessesByName("WINWORD").Select(p=>p.Id).ToArray();
            app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application",true));
            string caption=app.Caption;
            string key="WordToPDF-"+Guid.NewGuid().ToString("N");
            app.Caption=key;
            int pid;
            GetWindowThreadProcessId(FindWindow("OpusApp",key),out pid);
            app.Caption=caption;
            if(pid==0 || old.Contains(pid) || Process.GetProcessById(pid).ProcessName.ToUpperInvariant()!="WINWORD")
                throw new Exception("无法确认独立 Word 进程，请检查 Microsoft Word 安装");
            own=true;
            Send("PID "+pid);
            app.AutomationSecurity=3;
            app.Visible=false;app.DisplayAlerts=0;app.ScreenUpdating=false;
            Send("READY");
            string line;
            while((line=Console.ReadLine())!=null && line!="QUIT"){
                var a=line.Split('\t');
                string result=ConvertOne(app,Decode(a[0]),Decode(a[1]),a[2]=="1");
                Send("OK "+Encode(result));
            }
        }catch(Exception ex){Send("ERR "+Encode(ex.Message));}
        finally{
            try{if(own && app.Documents.Count==0)app.Quit(0);}catch{}
            Release((object)app);
        }
    }
    public static string Encode(string s){return Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(s));}
    public static string Decode(string s){return System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(s));}
}
