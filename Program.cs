using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Diagnostics;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;

using System.Windows.Media;
using System.Windows.Media.Imaging;



class Program{
    [STAThread] static void Main(string[] args){
        if(args.Length==1&&args[0]=="--worker"){Worker.Run();return;}
        try{
            var app=new Application();
            var ui=new Program();
            ui.Init();
            if(args.Length>0)ui.Add(args);
            app.Run(ui.win);
        }catch(Exception e){MessageBox.Show(e.Message,"WordToPDF");}
    }
    Window win;
    Button Button(string name){return Get<Button>(name);}
    T Get<T>(string name){return (T)win.FindName(name);}
    bool Checked(string name){return Get<System.Windows.Controls.Primitives.ToggleButton>(name).IsChecked==true;}
    void Show(string name,bool yes){Get<FrameworkElement>(name).Visibility=yes?Visibility.Visible:Visibility.Collapsed;}
    void Text(string name,string value){Get<TextBlock>(name).Text=value;}
    void Note(string s){Text("Notice",s);Show("Notice",s!="");}
    List<Job> jobs=new List<Job>();
    class FileRow {
        public TextBlock Title,Detail,PathLine,Log,Target;
        public StackPanel Actions;
    }
    readonly Dictionary<Job,FileRow> fileRows=new Dictionary<Job,FileRow>();
    HashSet<Job> active=new HashSet<Job>();
    Dictionary<Job,string> state=new Dictionary<Job,string>();
    Job editing;
    Engine engine;

    bool busy,results;
    readonly LinkedList<Job> pendingJobs=new LinkedList<Job>();
    int lanes;
    StackPanel rows;
    static readonly int DefaultWorkers=Environment.ProcessorCount>1?2:1;
    int workers=DefaultWorkers,DurationMinutes=60;
    string submenu="";
    bool syncing;
    static string LimitLabel(int n){return n==0?"不限时":n+" 分钟";}
    void DisplayLimits(){
        Text("WorkersValue",workers+" 份");
        Text("MinutesValue",LimitLabel(DurationMinutes));
        Text("FineValue",DurationMinutes==0?"":LimitLabel(DurationMinutes));
        foreach(Button b in Get<StackPanel>("Choices").Children){
            bool selected=(int)b.Tag==(submenu=="Workers"?workers:DurationMinutes);
            var row=(DockPanel)b.Content;
            ((TextBlock)row.Children[0]).Visibility=selected?Visibility.Visible:Visibility.Hidden;
            b.Foreground=Ink(selected?"#175EAF":"#23354A");
        }
    }
    void HideChoices(){
        submenu="";
        Show("ChoiceCard",false);
        foreach(string name in new[]{"Workers","Minutes"})Button(name).Background=Brushes.Transparent;
    }
    void CloseMenu(){
        HideChoices();Show("SettingsOverlay",false);
    }
    void Choices(string name){
        if(submenu==name || busy)return;
        HideChoices();submenu=name;
        bool count=name=="Workers";
        Button(name).Background=Ink("#EAF0F7");
        var panel=Get<StackPanel>("Choices");
        panel.Children.Clear();
        foreach(int n in count?new[]{1,2,3,4}:new[]{10,30,60,90,120,180,0}){
            var row=new DockPanel();
            var mark=new TextBlock{Text="✓",FontSize=15};
            DockPanel.SetDock(mark,Dock.Right);row.Children.Add(mark);
            row.Children.Add(new TextBlock{Text=count?n+" 份":LimitLabel(n)});
            var item=new Button{Content=row,Tag=n,Style=(Style)panel.FindResource("Entry")};
            item.Click+=delegate{
                if(count)workers=n;else DurationMinutes=n;
                DisplayLimits();CloseMenu();Button("Gear").Focus();
            };
            panel.Children.Add(item);
        }
        Show("FineTune",!count);
        syncing=true;Get<Slider>("Fine").Value=DurationMinutes==0?180:DurationMinutes;syncing=false;
        Get<Border>("ChoiceCard").Margin=new Thickness(0,count?49:83,222,0);
        DisplayLimits();Show("ChoiceCard",true);
    }
    void InitLimits(){
        foreach(string name in new[]{"Workers","Minutes"}){
            Button(name).MouseEnter+=delegate{Choices(name);};
            Button(name).Click+=delegate{Choices(name);};
        }
        Get<Slider>("Fine").ValueChanged+=delegate{
            if(syncing)return;
            DurationMinutes=(int)Get<Slider>("Fine").Value;DisplayLimits();
        };
        Button("Defaults").MouseEnter+=delegate{HideChoices();};
        Button("Defaults").Click+=delegate{workers=DefaultWorkers;DurationMinutes=60;DisplayLimits();CloseMenu();};
        Button("Gear").Click+=delegate{Show("SettingsOverlay",true);};
        Get<Border>("Dismiss").MouseLeftButtonDown+=(s,e)=>{e.Handled=true;CloseMenu();};
        win.Deactivated+=delegate{CloseMenu();};
        win.PreviewKeyDown+=(s,e)=>{
            if(!Get<Grid>("SettingsOverlay").IsVisible)return;
            if(e.Key==System.Windows.Input.Key.Escape){
                e.Handled=true;CloseMenu();Button("Gear").Focus();
            }
        };
        DisplayLimits();
    }
    void Init(){
        using(var stream=typeof(Program).Assembly.GetManifestResourceStream("Main.xaml"))win=(Window)XamlReader.Load(stream);
        using(var icon=typeof(Program).Assembly.GetManifestResourceStream("App.ico")){
            var img=new IconBitmapDecoder(icon,BitmapCreateOptions.None,BitmapCacheOption.OnLoad).Frames.OrderByDescending(i=>i.PixelWidth).First();
            RenderOptions.SetBitmapScalingMode(Get<Image>("Logo"),BitmapScalingMode.HighQuality);Get<Image>("Logo").Source=img;win.Icon=img;
        }
        rows=Get<StackPanel>("Rows");
        InitLimits();
        Get<RadioButton>("Skip").Checked+=delegate{Preview();};
        Get<RadioButton>("Overwrite").Checked+=delegate{Preview();};
        RoutedEventHandler selectFiles=delegate{
            var dialog=new Microsoft.Win32.OpenFileDialog{Title="选择一份或多份 Word 文档",Multiselect=true,Filter="Word 文档|*.doc;*.docx"};
            if(dialog.ShowDialog(win)==true)Add(dialog.FileNames);
        };
        Button("Files").Click+=selectFiles;
        Button("AppendFiles").Click+=selectFiles;
        Button("Clear").Click+=delegate{jobs.Clear();Note("");Preview();};
        Button("Start").Click+=delegate{Begin(false);};
        Button("Retry").Click+=delegate{Begin(true);};
        Button("Stop").Click+=delegate{engine.Cancel();Schedule();};
        Button("Back").Click+=delegate{Reset();};
        win.Drop+=(s,e)=>{if(e.Data.GetDataPresent(DataFormats.FileDrop))Add((string[])e.Data.GetData(DataFormats.FileDrop));};
        win.Closing+=(s,e)=>{if(busy){e.Cancel=true;Note("请点击“立即停止”，任务中断后即可关闭。");}};
        Preview();
    }
    void EditTarget(Job job,bool restore){
        if(results && !pendingJobs.Contains(job))return;
        editing=job;
        try{
            string target=job.DefaultTarget;
            if(!restore){
                var dialog=new Microsoft.Win32.SaveFileDialog{
                    Title="修改 PDF 保存位置",Filter="PDF 文件|*.pdf",DefaultExt=".pdf",
                    AddExtension=true,CheckPathExists=true,OverwritePrompt=false,
                    InitialDirectory=Path.GetDirectoryName(job.Target),FileName=Path.GetFileName(job.Target)
                };
                if(dialog.ShowDialog(win)!=true)return;
                target=dialog.FileName;
            }
            SetTarget(job,target);
        }finally{
            editing=null;
            if(results)Schedule();
        }
    }
    void SetTarget(Job job,string path){
        if(results && !pendingJobs.Contains(job))return;
        string target=Path.GetFullPath(path);
        if(!String.Equals(Path.GetExtension(target),".pdf",StringComparison.OrdinalIgnoreCase)
            || String.IsNullOrWhiteSpace(Path.GetFileNameWithoutExtension(target)) || Directory.Exists(target)){
            Note("请选择有效的 PDF 文件名。");
            return;
        }
        if(jobs.Any(j=>j!=job && String.Equals(j.Target,target,StringComparison.OrdinalIgnoreCase))){
            Note("该 PDF 路径已被其他任务使用，请改用另一个文件名或目录。");
            return;
        }
        bool exists=File.Exists(target);
        if(results && exists && engine.Overwrite &&
            MessageBox.Show(win,"确认覆盖已有 PDF？"+Environment.NewLine+target,"确认覆盖",
                MessageBoxButton.YesNo,MessageBoxImage.Warning,MessageBoxResult.No)!=MessageBoxResult.Yes)return;
        job.Target=target;
        Note("");
        if(!results){Preview();return;}
        var row=fileRows[job];
        row.Target.Text="目标    "+target;
        string detail=exists?(engine.Overwrite?"将替换已有 PDF":"已有同名 PDF，将跳过"):"";
        UpdateRow(job,"排队中",detail,DateTime.Now.ToString("HH:mm:ss"));
        row.Log.Text+="    保存位置已更新    "+target;
    }
    void PathActions(Job job,StackPanel actions){
        var edit=ActionButton("\uE70F",()=>EditTarget(job,false));
        edit.FontFamily=new FontFamily("Segoe MDL2 Assets");
        edit.FontSize=15;
        edit.ToolTip="修改 PDF 保存位置和文件名";
        System.Windows.Automation.AutomationProperties.SetName(edit,"修改保存位置");
        actions.Children.Add(edit);
        if(job.CustomTarget)actions.Children.Add(ActionButton("恢复默认",()=>EditTarget(job,true)));
    }
    void Add(string[] paths){
        var seen=new HashSet<string>(jobs.Select(j=>j.Source),StringComparer.OrdinalIgnoreCase);
        var pending=new Queue<string>(paths);
        var errors=new List<string>();
        if(busy && engine.Stop)return;
        var added=new List<Job>();
        while(pending.Count>0){
            string p=pending.Dequeue();
            try{
                p=Path.GetFullPath(p);
                if(Directory.Exists(p)){
                    foreach(string f in Directory.GetFiles(p))pending.Enqueue(f);
                }else if(File.Exists(p)&&!Path.GetFileName(p).StartsWith("~$")&&new[]{".doc",".docx"}.Contains(Path.GetExtension(p).ToLowerInvariant())&&seen.Add(p))
                    added.Add(new Job(p));
            }catch(Exception ex){errors.Add(ex.Message);}
        }
        Note(errors.Count>0?errors[0]:added.Count==0?"没有新增文件。请检查文件格式、重复项或子文件夹。":"");
        if(added.Count==0)return;
        if(!results){
            jobs.AddRange(added);
            Preview();
            return;
        }
        engine.Plan(added);
        var reserved=new HashSet<string>(jobs.Select(j=>j.Target),StringComparer.OrdinalIgnoreCase);
        foreach(var j in added.Where(j=>reserved.Contains(j.Target))){
            j.Status="将跳过";
            j.Detail="与列表中的 PDF 保存路径相同，已保留原任务";
        }
        if(!ConfirmOverwrite(added))return;
        jobs.AddRange(added);
        Enqueue(added,false);
        Get<ScrollViewer>("Scroll").ScrollToEnd();
    }
    void Reset(){
        fileRows.Clear();state.Clear();results=false; win.AllowDrop=true;Note("");
        Preview();
    }
    void Preview(){
        if(results)return;
        Show("Settings",true);Show("Progress",false);Show("Hint",jobs.Count==0);
        Show("Start",true);Show("Clear",jobs.Count!=0);Show("Back",false);Show("Retry",false);Show("Stop",false);
        Text("Title","WordToPDF · Word 批量转 PDF");
        Text("Subtitle","PDF 默认保存在各自的 Word 文档旁，可逐份修改保存位置。");
        engine=new Engine{Overwrite=Checked("Overwrite"),Headings=Checked("Headings")};
        engine.Plan(jobs);
        rows.Children.Clear();
        foreach(var j in jobs)PreviewRow(j);
        int n=jobs.Count(j=>j.Status=="待转换");
        Button("Start").IsEnabled=n>0;
        Button("Start").Content=n>0?"开始转换  ("+n+")":"开始转换";
        Text("Summary",jobs.Count==0?"请选择文件或直接拖入此窗口":"共 "+jobs.Count+" 份    待转换 "+n+(n<jobs.Count?"    将跳过 "+(jobs.Count-n):""));
    }
    static Brush Ink(string color){return (Brush)new BrushConverter().ConvertFromString(color);}
    static TextBlock Label(string s,string color,int size){
        return new TextBlock{Text=s,Foreground=Ink(color),FontSize=size,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,2,0,2)};
    }
    Button ActionButton(string text,Action click){
        var b=new Button{Content=text,Padding=new Thickness(10,6,10,6),Margin=new Thickness(5,0,0,0),VerticalAlignment=VerticalAlignment.Center};
        b.Click+=delegate{try{click();}catch(Exception ex){Note(ex.Message);}};return b;
    }
    void PreviewRow(Job j){
        var panel=new DockPanel();
        var remove=ActionButton("移除",()=>{jobs.Remove(j);Note("");Preview();});
        var actions=new StackPanel{Orientation=Orientation.Horizontal};
        PathActions(j,actions);
        actions.Children.Add(remove);
        DockPanel.SetDock(actions,Dock.Right);
        panel.Children.Add(actions);
        var content=new StackPanel();
        var title=Label(j.Name,"#21334C",14);
        title.FontWeight=FontWeights.SemiBold;
        title.ToolTip=j.Source;
        content.Children.Add(title);
        if(j.CustomTarget)content.Children.Add(Label("来源    "+j.Source,"#64748B",12));
        content.Children.Add(Label((j.Status=="将跳过"?"将跳过":"将保存到")+"    "+j.Target,"#405570",13));
        if(j.Detail!="")content.Children.Add(Label(j.Detail,"#A04A12",13));
        panel.Children.Add(content);
        AddPanel(panel);
    }
    void AddPanel(UIElement panel){
        rows.Children.Add(new Border{Child=panel,Padding=new Thickness(12,10,12,10),
            BorderThickness=new Thickness(0,0,0,1),BorderBrush=Ink("#E3EAF2")});
    }
    void CreateFileRow(Job j){
        var row=new FileRow{
            Title=Label(j.Name,"#21334C",14),Detail=Label("","#526783",13),
            PathLine=Label("","#526783",12),Log=Label("","#405570",13),
            Actions=new StackPanel{Orientation=Orientation.Horizontal,VerticalAlignment=VerticalAlignment.Center}
        };
        fileRows.Add(j,row);
        var panel=new DockPanel();
        DockPanel.SetDock(row.Actions,Dock.Right);
        panel.Children.Add(row.Actions);
        var content=new StackPanel{Margin=new Thickness(0,0,8,0)};
        row.Title.FontWeight=FontWeights.SemiBold;
        row.Title.ToolTip=j.Source;

        var logPanel=new StackPanel{Background=Ink("#F4F7FB"),Margin=new Thickness(0,5,0,0)};
        logPanel.Children.Add(Label("来源    "+j.Source,"#526783",12));
        row.Target=Label("目标    "+j.Target,"#526783",12);
        logPanel.Children.Add(row.Target);
        row.Log.LineHeight=22;
        logPanel.Children.Add(row.Log);
        content.Children.Add(new Expander{Header=row.Title,Content=logPanel,
            HorizontalContentAlignment=HorizontalAlignment.Stretch,ToolTip="展开或收起处理日志"});
        content.Children.Add(row.PathLine);
        content.Children.Add(row.Detail);
        panel.Children.Add(content);
        AddPanel(panel);
    }
    void UpdateRow(Job j,string status,string detail,string stamp){
        var row=fileRows[j];
        state[j]=status;
        bool running=status=="转换中"||status=="重试中";
        if(running)active.Add(j);else active.Remove(j);
        string color=status=="成功"?"#00715C":status=="失败"?"#BC3126":
            status=="跳过"||status=="未转换"?"#974408":status=="排队中"?"#64748B":"#185CA7";
        string label=running?"转换中":status;
        if(status=="未转换" && detail.StartsWith("已中断"))label="已中断";
        row.Title.Text=label+"     "+j.Name;
        row.Title.Foreground=Ink(color);
        row.Detail.Text=running?"":detail;
        row.Detail.Visibility=row.Detail.Text==""?Visibility.Collapsed:Visibility.Visible;
        row.PathLine.Text=(status=="成功"?"已保存    ":"目标    ")+j.Target;
        row.PathLine.Visibility=status=="成功" || (status=="排队中" && j.CustomTarget)
            ?Visibility.Visible:Visibility.Collapsed;
        row.Actions.Children.Clear();
        if(status=="排队中")PathActions(j,row.Actions);
        if((status=="成功"||status=="跳过")&&File.Exists(j.Target)){
            row.Actions.Children.Add(ActionButton(status=="成功"?"打开 PDF":"打开已有 PDF",()=>Process.Start(j.Target)));
            row.Actions.Children.Add(ActionButton("定位文件",()=>Process.Start("explorer.exe","/select,\""+j.Target+"\"")));
        }
        string message=running&&detail!=""?detail:status+(detail==""?"":"    "+detail);
        row.Log.Text+=(row.Log.Text.Length==0?"":Environment.NewLine)+stamp+"    "+message;
    }
    void Event(Job j){
        string status=j.Status,detail=j.Detail,stamp=DateTime.Now.ToString("HH:mm:ss");
        win.Dispatcher.Invoke(()=>{
            UpdateRow(j,status,detail,stamp);
            Stats();
        });
    }
    bool ConfirmOverwrite(List<Job> batch){
        if(!engine.Overwrite || !batch.Any(j=>j.Status!="将跳过"))return true;
        return MessageBox.Show(win,"将替换保存位置中已有的同名 PDF。确认继续？",
            "确认覆盖",MessageBoxButton.YesNo,MessageBoxImage.Warning,MessageBoxResult.No)==MessageBoxResult.Yes;
    }
    void Begin(bool retry){
        if(busy)return;
        if(!retry)Preview();
        var batch=jobs.Where(j=>!retry||state[j]=="失败"||state[j]=="未转换").ToList();
        if(batch.Count==0)return;
        if(!ConfirmOverwrite(batch))return;
        if(!retry){
            rows.Children.Clear();
            fileRows.Clear();
            state.Clear();
            Get<ScrollViewer>("Scroll").ScrollToTop();
        }
        Note("");
        results=true;
        Show("Settings",false);
        Show("Progress",true);
        Show("Start",false);
        Show("Hint",false);
        Enqueue(batch,retry);
    }
    // All queue changes and worker allocation run on the window dispatcher.
    void Enqueue(List<Job> batch,bool retry){
        if(!busy){
            engine.MaxWorkers=workers;
            engine.TimeoutSeconds=DurationMinutes*60;
            engine.ResetStop();
            engine.Notify=Event;
        }
        foreach(var j in batch){
            if(!retry)CreateFileRow(j);
            if(!retry && j.Status=="将跳过"){
                UpdateRow(j,"跳过",j.Detail,DateTime.Now.ToString("HH:mm:ss"));
                continue;
            }
            j.Status="排队中";
            UpdateRow(j,j.Status,retry?"重新排队":"",DateTime.Now.ToString("HH:mm:ss"));
            pendingJobs.AddLast(j);
        }
        Schedule();
    }
    Job NextJob(){
        var node=pendingJobs.First;
        if(node!=null && node.Value==editing)node=node.Next;
        return node==null?null:node.Value;
    }
    void Schedule(){
        if(engine.Stop){
            foreach(var job in pendingJobs)
                UpdateRow(job,"未转换","已停止，尚未开始",DateTime.Now.ToString("HH:mm:ss"));
            pendingJobs.Clear();
        }
        while(lanes<engine.MaxWorkers && NextJob()!=null){
            lanes++;
            RunLane();
        }
        busy=lanes>0 || pendingJobs.Count>0;
        Stats();
    }
    async void RunLane(){
        var slot=engine.CreateSlot();
        while(!engine.Stop && NextJob()!=null){
            var job=NextJob();
            pendingJobs.Remove(job);
            fileRows[job].Actions.Children.Clear();
            try{await Task.Run(()=>engine.ConvertJob(job,slot));}
            catch(Exception ex){
                UpdateRow(job,"失败",ex.GetBaseException().Message,DateTime.Now.ToString("HH:mm:ss"));
            }
        }
        try{await Task.Run(()=>slot.Dispose());}
        catch(Exception ex){Note("释放 Word 资源时出现问题。"+ex.GetBaseException().Message);}
        finally{
            lanes--;
            Schedule();
        }
    }
    void Stats(){
        int ok=state.Values.Count(s=>s=="成功"),fail=state.Values.Count(s=>s=="失败"),skip=state.Values.Count(s=>s=="跳过"),left=state.Values.Count(s=>s=="未转换");
        int done=ok+fail+skip;
        Button("Gear").IsEnabled=!busy;
        if(busy)CloseMenu();
        win.AllowDrop=!busy || !engine.Stop;
        Button("AppendFiles").IsEnabled=win.AllowDrop;

        Show("Stop",busy);Button("Stop").IsEnabled=!engine.Stop;
        Show("Retry",!busy&&fail+left>0);Show("Back",!busy);
        Text("Title",busy?(engine.Stop?"正在停止":"正在转换"):(left>0?"转换已停止":fail>0?"处理结束，有文件未转换":"处理完成"));
        Text("Subtitle","已处理 "+done+" / "+jobs.Count+" 份");
        Text("Summary","成功 "+ok+"     失败 "+fail+"     跳过 "+skip+(left==0?"":"     未转换 "+left));

        int queued=state.Values.Count(s=>s=="排队中");
        Text("Current",busy?(engine.Stop?"正在中断任务并清理临时文件…":
            "转换中 "+active.Count+" 份     排队中 "+queued+" 份"):
            fail+left>0?"可重试未完成项，展开文件查看处理日志。":"展开文件查看处理日志。");
        Get<ProgressBar>("Bar").Value=100.0*done/Math.Max(1,jobs.Count);
    }
}
