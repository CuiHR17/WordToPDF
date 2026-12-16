using System;
using System.IO;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;

public class Job {
    public string Source {get;set;}
    public string Name {get{return Path.GetFileName(Source);}}
    public string Target {get;set;}
    public string DefaultTarget {get{return Path.ChangeExtension(Source,".pdf");}}
    public bool CustomTarget {get{return !String.Equals(Target,DefaultTarget,StringComparison.OrdinalIgnoreCase);}}
    public string Status {get;set;}
    public string Detail {get;set;}
    public Stopwatch Clock=new Stopwatch();
    public string Time {get{return Clock.IsRunning || Clock.ElapsedMilliseconds>0 ? Clock.Elapsed.TotalSeconds.ToString("0.0")+" s":"";}}
    public Job(string path){Source=path;Target=DefaultTarget;Status="等待";Detail="";}
}
class Slot:IDisposable {
    Process child,word;
    readonly CancellationToken token;
    public Slot(CancellationToken token){this.token=token;}
    static void Terminate(Process process){
        try{
            if(process!=null && !process.HasExited){
                process.Kill();
                process.WaitForExit(1500);
            }
        }catch(InvalidOperationException){}catch(System.ComponentModel.Win32Exception){}
    }
    string Read(Stopwatch clock,int seconds){
        var read=child.StandardOutput.ReadLineAsync();
        int wait=seconds==0 ? System.Threading.Timeout.Infinite : (int)Math.Max(0L,seconds*1000L-clock.ElapsedMilliseconds);
        if(!read.Wait(wait,token))throw new TimeoutException("处理超时");
        string line=read.Result;
        if(line==null)throw new IOException("转换进程意外退出");
        if(line.StartsWith("ERR "))throw new Exception(Worker.Decode(line.Substring(4)));
        return line;
    }
    public string ProcessJob(Job j,string tmp,int timeout,bool headings,Action<string> progress){
        var clock=Stopwatch.StartNew();
        if(child==null){
            progress("启动 Word");
            token.ThrowIfCancellationRequested();
            child=Process.Start(new ProcessStartInfo(typeof(Slot).Assembly.Location,"--worker"){
                UseShellExecute=false,RedirectStandardInput=true,RedirectStandardOutput=true,CreateNoWindow=true});
            string id=Read(clock,timeout);
            if(!id.StartsWith("PID "))throw new Exception("未识别进程");
            word=Process.GetProcessById(int.Parse(id.Substring(4)));
            var handle=word.Handle;
            if(Read(clock,timeout)!="READY")throw new Exception("Word 未就绪");
        }
        token.ThrowIfCancellationRequested();
        child.StandardInput.WriteLine(Worker.Encode(j.Source)+"\t"+Worker.Encode(tmp)+"\t"+(headings?"1":"0"));
        while(true){
            string s=Read(clock,timeout);
            if(s.StartsWith("OK "))return Worker.Decode(s.Substring(3));
            switch(s){
                case "OPEN":progress("打开中");break;
                case "EXPORT":progress("导出中");break;
                case "CLOSE":progress("关闭中");break;
                case "VERIFY":progress("校验中");break;
                default:throw new IOException("无法识别的转换步骤");
            }
        }
    }
    public void Dispose(){
        if(child==null)return;
        if(token.IsCancellationRequested && word==null){
            // Word activation may still be pending. Close the pipe so the worker
            // quits its own instance on startup without receiving a document.
            var starting=child;
            child=null;
            try{starting.StandardInput.Close();}catch(IOException){}
            Task.Run(()=>{
                using(starting){
                    if(!starting.WaitForExit(30000))Terminate(starting);
                }
            });
            return;
        }
        if(!token.IsCancellationRequested){
            try{child.StandardInput.WriteLine("QUIT");}catch{}
        }
        if(token.IsCancellationRequested || !child.WaitForExit(6000)){
            // Only the PID verified by Worker belongs to this slot.
            try{
                if(word!=null && !word.HasExited && word.MainWindowHandle==IntPtr.Zero)
                    Terminate(word);
            }catch(InvalidOperationException){}
            Terminate(child);
        }
        child.Dispose(); child=null;
        if(word!=null)word.Dispose();word=null;
    }
}
class Engine {
    CancellationTokenSource cancellation = new CancellationTokenSource();
    public bool Stop { get {return cancellation.IsCancellationRequested;} }
    public void Cancel(){cancellation.Cancel();}
    public void ResetStop(){
        if(!Stop)return;
        cancellation.Dispose();
        cancellation=new CancellationTokenSource();
    }
    void Phase(Job job,string phase){
        string message;
        switch(phase){
            case "打开中":message="打开 "+job.Name;break;
            case "导出中":message="导出 PDF";break;
            case "关闭中":message="关闭 "+job.Name;break;
            case "校验中":message="校验 PDF";break;
            case "保存":message="保存 PDF";break;
            default:message=phase;break;
        }
        Report(job,"转换中",message);
        job.Status=phase;
        cancellation.Token.ThrowIfCancellationRequested();
    }
    public bool Headings=true,Overwrite=false;

    public Action<Job> Notify;
    public int TimeoutSeconds=3600; // Zero waits until completion or manual cancellation.
    public void Plan(List<Job> jobs){
        foreach(var j in jobs){
            j.Clock.Reset(); j.Status="待转换"; j.Detail="";

            if(File.Exists(j.Target)){
                if(Overwrite)j.Detail="将替换已有 PDF";
                else{j.Status="将跳过";j.Detail="已有同名 PDF，保留原文件";}
            }
        }
        foreach(var g in jobs.GroupBy(j=>j.Target,StringComparer.OrdinalIgnoreCase).Where(g=>g.Count()>1))
            foreach(var j in g){j.Status="将跳过";j.Detail="输出重名，请移除同名项或更改保存位置";}
    }
    void Report(Job j,string status,string text){
        j.Status=status;j.Detail=text;
        if(Notify!=null)Notify(j);
    }
    static bool Busy(string path){
        try{using(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.None))return false;}
        catch(IOException e){if((e.HResult&65535)==32 || (e.HResult&65535)==33)return true;throw;}
    }
    static string Reason(Exception e,string phase){

        if(e is UnauthorizedAccessException)return "没有读写权限，请检查文档权限或更换保存位置";
        if(e is FileNotFoundException || e is DirectoryNotFoundException)return "找不到文件或文件夹，请检查路径是否可用";
        if(e is PathTooLongException)return "路径过长，请缩短文件名或选择更短的路径";
        if((e.HResult&65535)==112)return "磁盘空间不足，请清理空间后重试";
        switch(phase){
            case "启动 Word":return "无法启动 Word，请确认桌面版 Word 已激活并能正常打开";
            case "打开中":return "Word 无法打开文档，请检查密码、保护状态或文件是否损坏";
            case "校验中":return "无法读取生成的 PDF，请检查文档后重试";
            case "保存":return "无法保存 PDF，请检查目标文件是否被占用、目录权限和可用空间";
            default:return "转换未完成，请在 Word 中确认文档可以正常打开和导出";
        }
    }
    public int MaxWorkers=Environment.ProcessorCount>1?2:1;
    public Slot CreateSlot(){return new Slot(cancellation.Token);}
    public void ConvertJob(Job j,Slot slot){
        j.Clock.Restart();
        try{
            if(Stop){Report(j,"未转换","已停止，尚未开始");return;}
            if(File.Exists(j.Target)&&!Overwrite){Report(j,"跳过","已有同名 PDF，保留原文件");return;}
            if(Busy(j.Source)){Report(j,"失败","Word 文件正在使用，请保存并关闭后重试");return;}
            if(File.Exists(j.Target)&&Busy(j.Target)){Report(j,"失败","请关闭已打开的同名 PDF 后重试");return;}
            for(int attempt=0;attempt<2;attempt++){
                string tmp=Path.Combine(Path.GetDirectoryName(j.Target),"~wb-"+Guid.NewGuid().ToString("N")+".pdf");
                try{
                    Report(j,attempt==0?"转换中":"重试中",attempt==0?"":"首次转换未完成，正在自动重试");
                    string result=slot.ProcessJob(j,tmp,TimeoutSeconds,Headings,phase=>Phase(j,phase));
                    Phase(j,"保存");
                    var bytes=new FileInfo(tmp).Length;
                    var size=bytes<1048576 ? Math.Max(1,Math.Ceiling(bytes/1024.0))+" KB":(bytes/1048576.0).ToString("0.0")+" MB";
                    cancellation.Token.ThrowIfCancellationRequested();
                    if(Overwrite && File.Exists(j.Target))File.Replace(tmp,j.Target,null);
                    else File.Move(tmp,j.Target);
                    Report(j,"成功",result+"   ·   "+size);return;
                }catch(Exception e){
                    string phase=j.Status;
                    if(phase=="保存"&&!Overwrite&&File.Exists(j.Target)){Report(j,"跳过","已出现同名 PDF，保留原文件");return;}
                    slot.Dispose();
                    if(Stop){Report(j,"未转换","已中断，未写入目标 PDF");return;}
                    if(e.GetBaseException() is TimeoutException){
                        string step=phase=="导出中"?"导出 PDF":phase=="打开中"?"打开文档":phase=="关闭中"?"关闭文档":phase=="校验中"?"校验 PDF":"启动 Word";
                        Report(j,"失败",step+"时已达到单份 "+(TimeoutSeconds/60)+" 分钟限时。请点击右上角齿轮，延长限时或减少并行数，再重试。");
                        return;
                    }
                    if(attempt==0 && phase!="保存")Report(j,"重试中",Reason(e.GetBaseException(),phase));
                    if(attempt>0||phase=="保存"){Report(j,"失败",Reason(e.GetBaseException(),phase));return;}
                }finally{try{File.Delete(tmp);}catch{}}
            }
        }catch(Exception e){Report(j,"失败",Reason(e,"保存"));}
        finally{j.Clock.Stop();}
    }
    public void Run(List<Job> jobs){
        var queue=new ConcurrentQueue<Job>();
        foreach(var j in jobs){
            if(j.Status=="将跳过")Report(j,"跳过",j.Detail);
            else queue.Enqueue(j);
        }
        Parallel.For(0,Math.Min(MaxWorkers,queue.Count),i=>{
            using(var slot=new Slot(cancellation.Token)){
                Job j;
                while(!Stop && queue.TryDequeue(out j))ConvertJob(j,slot);
            }
        });
        foreach(var j in queue)Report(j,"未转换","已停止，尚未开始");
    }
}
