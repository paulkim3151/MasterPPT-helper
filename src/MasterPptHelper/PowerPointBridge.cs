using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal enum UpdateState { Unknown, Loading, Presenting, Syncing, Ready }

    internal sealed class SyncProgress
    {
        public readonly int Key,Done,Total;
        public readonly bool Ordering;
        public SyncProgress(int key,int done,int total,bool ordering)
        {
            Key=key;Done=done;Total=total;Ordering=ordering;
        }
        public string Text(bool english)
        {
            string label=Ordering ? (english?"Checking order":"순서 확인 중") : (english?"Syncing":"동기화 중");
            return label+"  "+Done+"/"+Total+"  ("+(100L*Done/Total)+"%)";
        }
    }

    // All COM references live on one background STA with a message pump. Only
    // snapshots cross into WPF. No COM work is performed by a control's getter.
    internal sealed class PowerPointBridge : IDisposable
    {
        public event Action<List<Document>> Documents;
        public event Action<int,LoadTrace> Loading;
        public event Action<int,List<Slide>> Preview;
        public event Action<int,List<Slide>> Loaded;
        public event Action<int,Slide> Changed;
        public event Action<int,LiveState> Playback;
        public event Action<int,string> Notice;
        public event Action<string> VersionKnown;
        internal readonly DiscoveryTrace Discovery;
        readonly Action<string> logDiscovery;
        readonly Dispatcher ui;
        readonly Func<object> getApplication;
        readonly Func<string,CancellationToken,List<Slide>> readFile;
        Task<List<Slide>> pendingRead;
        CancellationTokenSource cancelRead;
        LoadTrace load,layout;
        bool startingRead;
        Dispatcher worker;
        sealed class Work
        {
            public Action Run;
            public bool DuringRead;
        }
        readonly ConcurrentQueue<Work> workQueue=new ConcurrentQueue<Work>();
        DispatcherTimer transitionTimer;
        readonly System.Diagnostics.Stopwatch transition=new System.Diagnostics.Stopwatch();
        const int TransitionInterval=12;
        long nextTransitionCheck;
        readonly ManualResetEvent ready=new ManualResetEvent(false);
        readonly Dictionary<int,object> docs=new Dictionary<int,object>();
        readonly Dictionary<int,PresentationProbe> probes=new Dictionary<int,PresentationProbe>();
        bool firstConnection=true,checking;
        int discoveryAttempts;
        Dictionary<int,Document> labels=new Dictionary<int,Document>();
        readonly OfficeReader reader;
        readonly List<Slide> pages=new List<Slide>();
        readonly Queue<int> urgent=new Queue<int>();
        // Only automatic show reads follow the latest slide. Explicit requests
        // and edits keep their place in the FIFO, including for past slides.
        bool liveReadPending;
        dynamic app,doc,show;
        int serial,selected,session,scan,edit,version,failures;
        string cachedVersion;
        DateTime nextVersion;
        bool saved,localLoaded,sorting;
        bool manualRefresh,masterView,backgroundCheck;
        volatile bool disposed;
        // A stale poll (blocked COM getter) must never authorize a file swap.
        sealed class ShowPoll
        {
            public UpdateState State;
            public DateTime Expires=DateTime.UtcNow.AddSeconds(1);
        }
        volatile ShowPoll latestPoll;
        internal volatile SyncProgress Progress;
        internal UpdateState UpdateAvailability {
            get {
                var poll=latestPoll;
                return disposed || poll==null || poll.Expires<=DateTime.UtcNow ? UpdateState.Unknown : poll.State;
            }
        }
        internal bool CanUpdate {get {return UpdateAvailability==UpdateState.Ready;}}
        void InvalidateIdle() { latestPoll=null; }
        string lastList, status="";
        LiveState last=new LiveState();
        DateTime nextDocs,nextLive,nextEdit,nextSections,nextScan;
        int[] order;
        int orderPos;
        DateTime nextOrder;

        public PowerPointBridge(Dispatcher dispatcher) : this(dispatcher,
            ()=>Marshal.GetActiveObject("PowerPoint.Application")) { }

        internal PowerPointBridge(Dispatcher dispatcher, Func<object> getApplication,
            Func<string,CancellationToken,List<Slide>> readFile=null,Action<string> discoveryLog=null)
        {
            ui=dispatcher;
            reader=new OfficeReader(ServicePlayback);
            LoadLog.Startup("bridge");
            logDiscovery=discoveryLog??LoadLog.Startup;
            Discovery=new DiscoveryTrace(logDiscovery);
            this.getApplication=getApplication;
            this.readFile=readFile ?? PptxReader.Read;
            var thread=new Thread(Run) { IsBackground=true, Name="PowerPoint STA" };
            thread.SetApartmentState(ApartmentState.STA);thread.Start();ready.WaitOne();
        }

        void Run()
        {
            worker=Dispatcher.CurrentDispatcher;
            transitionTimer=new DispatcherTimer(DispatcherPriority.Normal,worker) {
                Interval=TimeSpan.FromMilliseconds(TransitionInterval)
            };
            transitionTimer.Tick+=delegate { Safe(CheckTransition); };
            var timer=new DispatcherTimer(DispatcherPriority.Background,worker);
            timer.Interval=TimeSpan.FromMilliseconds(45);
            Action tick=null;
            tick=delegate {
                Safe(Poll);
                if(disposed)return;
                // Let higher-priority operator commands run between batches without
                // accumulating a Windows timer delay for each batch of slide IDs.
                if(!transitionTimer.IsEnabled && ((sorting && status=="sync") || (checking && status=="")))
                    worker.BeginInvoke(tick,DispatcherPriority.Background);
                else timer.Start();
            };
            timer.Tick+=delegate {timer.Stop();tick();};
            timer.Start();ready.Set();Dispatcher.Run();
            transitionTimer.Stop();timer.Stop();CancelRead();docs.Clear();app=doc=show=null;
        }
        void Send(Action work)
        {
            if(!disposed) ui.BeginInvoke(new Action(()=>{if(!disposed) work();}));
        }
        void Queue(Action work,bool duringRead=false)
        {
            if(disposed)return;
            workQueue.Enqueue(new Work{Run=work,DuringRead=duringRead});
            worker.BeginInvoke(new Action(RunNext),DispatcherPriority.Normal);
        }
        void RunNext()
        {
            Work work;
            if(!disposed && workQueue.TryDequeue(out work))Safe(work.Run);
        }
        // Only the Office STA consumes the FIFO. Never pump the dispatcher here:
        // selection and reload must not replace the deck in the middle of a read.
        void ServicePlayback()
        {
            if(disposed)return;
            Work next;
            while(!disposed && workQueue.TryPeek(out next) && next.DuringRead)RunNext();
            // A long read can also delay the normal timer after an accepted step.
            if(transitionTimer.IsEnabled && transition.ElapsedMilliseconds>=nextTransitionCheck)
                Safe(CheckTransition);
        }
        void Report(string code)
        {
            int key=selected;
            Send(()=>{if(Notice!=null) Notice(key,code);});
        }
        void Status(string value) {
            if(value!=status || value=="busy" || value=="retry")InvalidateIdle();
            if(value!="sync")Progress=null;
            else PublishProgress();
            if(value!=status) {status=value; Report(value);}
        }
        void PublishProgress()
        {
            int total=sorting ? order.Length : pages.Count;
            int done=sorting ? orderPos : scan;
            Progress=total>0 && done<=total ? new SyncProgress(selected,done,total,sorting) : null;
        }
        void Safe(Action work)
        {
            try { work(); }
            catch(Exception ex) {
                if(load!=null)load.Error(ex);
                System.Diagnostics.Debug.WriteLine(ex);
                var com=ex as COMException;
                Status(com!=null && OfficeReader.IsBusy(com) ? "busy" : "retry");
                nextDocs=DateTime.MinValue;
            }
        }
        public void Dispose()
        {
            if(disposed)return;
            Discovery.Dispose();
            disposed=true;worker.BeginInvokeShutdown(DispatcherPriority.Send);
            ready.Dispose();
        }
        public void Select(int key)
        {
            SelectWithPreview(key,null);
        }
        internal void SelectWithPreview(int key,StartupPreview preview)
        {
            Queue(delegate {
                object target;
                if(key!=0) {
                    Discovery.Dispose();
                    firstConnection=false;checking=false;probes.Clear();
                }
                Clear();
                if(key==0 || !docs.TryGetValue(key,out target)) return;
                selected=key;doc=target;
                Load(preview);
            });
        }
        public void Refresh()
        {
            Queue(delegate { probes.Clear(); Discover(); if(doc!=null) Load(force:true); });
        }
        public void Prioritize(int number)
        {
            // A card click queues this hint alongside the move. It only changes
            // the pending list and must not block a subsequent step.
            Queue(delegate { if(number>0 && number<=pages.Count && !urgent.Contains(number)) urgent.Enqueue(number); },
                duringRead:true);
        }
        void Clear()
        {
            transitionTimer.Stop();
            InvalidateIdle();
            CancelRead();
            selected=session=scan=edit=0;doc=show=null;Progress=null;
            last=new LiveState();pages.Clear();urgent.Clear();liveReadPending=false;order=null;sorting=false;
            status="";nextOrder=nextSections=nextLive=nextEdit=nextScan=DateTime.MinValue;
        }
        static bool Same(object a,object b)
        {
            if(a==null || b==null) return false;
            if(ReferenceEquals(a,b)) return true;
            IntPtr ap=Marshal.GetIUnknownForObject(a);
            try {
                IntPtr bp=Marshal.GetIUnknownForObject(b);
                try {return ap==bp;} finally {Marshal.Release(bp);}
            } finally {Marshal.Release(ap);}
        }
        void Discover()
        {
            if(Discovery.Active)Discovery.Begin();
            bool opening=firstConnection && labels.Count==0;
            if(opening)discoveryAttempts++;
            nextDocs=DateTime.UtcNow.AddMilliseconds(opening && discoveryAttempts<=8 ? 200 : 1300);
            if(app==null) {
                try {
                    app=Discovery.Call("GetActiveObject",getApplication);
                    if(opening)LoadLog.Startup("connected attempt="+discoveryAttempts);
                }
                catch(COMException ex) {
                    if(opening && discoveryAttempts==1)LoadLog.Startup("waiting for Office 0x"+ex.HResult.ToString("X8"));
                    PublishDocs(new List<Document>());return;
                }
            }
            var current=new List<Document>();
            try {
                dynamic all=Discovery.Call<object>("Application.Presentations",()=>app.Presentations);
                int count=Discovery.Call<int>("Presentations.Count",()=>all.Count);
                for(int i=1;i<=count;i++) {
                    try {
                        dynamic p=Discovery.Call<object>("Presentations.Item",()=>all[i],i,count);
                        string name=Discovery.Call<string>("Presentation.Name",()=>p.Name,i,count);
                        string path=Discovery.Call<string>("Presentation.FullName",()=>p.FullName,i,count);
                        int key=0;
                        foreach(var pair in docs) if(Same(pair.Value,(object)p)) {key=pair.Key;break;}
                        if(key==0) { key=++serial;docs[key]=p; }
                        current.Add(new Document{Key=key,Name=name,Path=path,Version=cachedVersion});
                    } catch(UnauthorizedAccessException) {
                        // An inaccessible presentation must not hide the other documents.
                        continue;
                    } catch(COMException ex) {
                        if(ex.ErrorCode!=unchecked((int)0x80070005)) throw;
                    }
                }
                failures=0;
            } catch(COMException ex) {
                if(load!=null)load.Error(ex,"Discover");
                if(OfficeReader.IsBusy(ex)) {Status("busy");return;}
                if(++failures<2) {Status("retry");return;}
                app=null;current.Clear();
                cachedVersion=null;version=0;nextVersion=DateTime.MinValue;
            }
            if(opening && (current.Count>0 || discoveryAttempts==1))
                LoadLog.Startup("names read count="+current.Count+" attempt="+discoveryAttempts);
            if(opening && current.Count>0)nextDocs=DateTime.UtcNow.AddMilliseconds(1300);
            PublishDocs(current);
        }
        // Version belongs to the current Office connection, not the selected file.
        // A failed optional lookup must not invalidate an otherwise usable deck.
        bool TryReadVersion()
        {
            if(cachedVersion!=null)return true;
            if(DateTime.UtcNow<nextVersion)return false;
            using(var trace=new DiscoveryTrace(logDiscovery)) {
                trace.Begin();
                try {
                    string value=trace.Call<string>("Application.Version",()=>app.Version);
                    int major=Words.Number((value??"").Split('.')[0]);
                    if(major>0) {
                        cachedVersion=value;
                        version=major;
                        Send(()=>{if(VersionKnown!=null)VersionKnown(value);});
                        return true;
                    }
                } catch(COMException) { }
                catch(UnauthorizedAccessException) { }
                catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            }
            nextVersion=DateTime.UtcNow.AddSeconds(5);
            return false;
        }
        void CheckCandidates(List<Document> current)
        {
            checking=false;
            if(!firstConnection || current.Count==0)return;
            // A single filename match already satisfies AutoPick. The first
            // Slides.Count on a cold PowerPoint instance can block for seconds.
            // Load checks Saved and the live count before publishing any cards.
            if(current.Count==1 && current[0].Candidate)return;
            // Recheck the show even if no file was opened, closed or renamed.
            if(current.Count>1) {
                dynamic windows=Discovery.Call<object>("Application.SlideShowWindows",()=>app.SlideShowWindows);
                int count=Discovery.Call<int>("SlideShowWindows.Count",()=>windows.Count);
                for(int i=1;i<=count;i++) {
                    dynamic window=Discovery.Call<object>("SlideShowWindows.Item",()=>windows[i],i,count);
                    object owner=Discovery.Call<object>("SlideShowWindow.Presentation",()=>window.Presentation,i,count);
                    foreach(var item in current)
                        if(Same(owner,docs[item.Key])) {item.InShow=true;break;}
                }
            }
            for(int i=0;i<current.Count;i++) {
                var item=current[i];
                dynamic source=docs[item.Key];
                try {
                    dynamic slides=Discovery.Call<object>("Presentation.Slides",()=>source.Slides,i+1,current.Count);
                    int size=Discovery.Call<int>("Slides.Count",()=>slides.Count,i+1,current.Count);
                    bool clean=Discovery.Call<int>("Presentation.Saved",()=>(int)source.Saved,i+1,current.Count)==-1;
                    PresentationProbe probe;
                    if(!probes.TryGetValue(item.Key,out probe) || !probe.Current(item.Path,size,clean))
                        probes[item.Key]=probe=new PresentationProbe(item.Path,size,clean);
                    item.Match=probe.Match;
                    item.Checking=!probe.Complete && !((item.InShow || current.Count==1) && item.Candidate);
                    checking|=item.Checking;
                } catch(COMException ex) {
                    if(OfficeReader.IsBusy(ex))throw;
                } catch(UnauthorizedAccessException) { }
                catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            }
        }
        void CheckNextBatch()
        {
            var limit=DateTime.UtcNow.AddMilliseconds(32);
            foreach(var item in labels.Values.Where(x=>x.Checking).OrderByDescending(x=>x.InShow)) {
                var probe=probes[item.Key];
                while(!probe.Complete) {
                    probe.Advance(docs[item.Key]);
                    if((item.InShow || labels.Count==1) && probe.Match!=MasterMatch.None) {
                        nextDocs=DateTime.MinValue;
                        return;
                    }
                    if(DateTime.UtcNow>=limit)return;
                }
            }
            // Publish only after checking the open documents and running shows again.
            checking=false;nextDocs=DateTime.MinValue;
        }
        void PublishDocs(List<Document> current)
        {
            if(Discovery.Active)Discovery.Documents(current.Count);
            var next=current.ToDictionary(p=>p.Key);
            foreach(var key in docs.Keys.Where(k=>!next.ContainsKey(k)).ToList()) {
                docs.Remove(key);probes.Remove(key);
            }
            if(selected!=0 && !next.ContainsKey(selected)) Clear();
            bool renamed=selected!=0 && labels.ContainsKey(selected) && next[selected].Path!=labels[selected].Path;
            CheckCandidates(current);
            if(current.Count>0 && !checking && Discovery.Active)Discovery.Dispose();
            labels=next;
            string signature=string.Join("\n",current.Select(x=>x.Key+"|"+x.Path+"|"+x.Name+"|"+x.InShow+"|"+x.Checking+"|"+x.Match));
            if(lastList!=signature) {
                lastList=signature;
                bool initial=firstConnection && current.Count>0;
                Send(()=>{
                    if(initial)LoadLog.Startup("list count="+current.Count+" checking="+current.Any(x=>x.Checking));
                    if(Documents!=null) Documents(current);
                });
            }
            if(renamed) Load();
        }
        void CancelRead()
        {
            if(load!=null)load.End("cancelled");
            if(layout!=null)layout.End("cancelled");
            layout=null;
            load=null;startingRead=false;
            if(cancelRead==null)return;
            cancelRead.Cancel();
            cancelRead.Dispose();
            cancelRead=null;pendingRead=null;
        }
        void Load(StartupPreview preview=null,bool force=false)
        {
            CancelRead();
            manualRefresh=force;
            masterView=backgroundCheck=liveReadPending=false;
            int key=selected;
            var trace=load=new LoadTrace(LoadLog.Write);
            Send(()=>{if(Loading!=null)Loading(key,trace);});
            Status("loading");
            order=null;sorting=false;nextLive=DateTime.MinValue;
            startingRead=true;
            StartRead(preview);
        }
        void StartRead(StartupPreview preview=null)
        {
            // Reading Saved can block while PowerPoint initializes the deck.
            // Start the ZIP reader first. Retry only the rejected Office call.
            if(pendingRead==null) {
                load.Operation="FullName";
                string file=doc.FullName;
                BeginFileRead(file,preview);
            }
            load.Operation="Saved";
            saved=(int)doc.Saved==-1;
            load.Note("saved="+saved);
            load.Operation="waiting-file";
            startingRead=false;
        }
        void BeginFileRead(string file,StartupPreview preview)
        {
            var trace=load;
            trace.Step("file");
            // Only the ZIP reader leaves the STA. Poll keeps servicing the live
            // show and only consumes the current selection's most recent task.
            cancelRead=new CancellationTokenSource();
            var token=cancelRead.Token;
            pendingRead=Task.Run(delegate {
                try {
                    if(Path.IsPathRooted(file) && File.Exists(file)) {
                        if(preview!=null && preview.Current(file)) {
                            trace.Step("preload reused"," count="+preview.Pages.Count);
                            return preview.Pages;
                        }
                        var result=readFile(file,token);
                        trace.Step("file complete"," count="+result.Count+" pending="+result.Count(s=>s.Pending));
                        return result;
                    }
                    trace.Step("no local file");
                } catch(Exception ex) {
                    token.ThrowIfCancellationRequested();
                    trace.Error(ex,"file");
                    trace.Step("file unavailable");
                    System.Diagnostics.Debug.WriteLine(ex.Message);
                }
                return new List<Slide>();
            },token);
        }
        void FinishLoad()
        {
            load.Operation="Slides.Count";
            int count=doc.Slides.Count;
            load.Step("live"," count="+count+" saved="+saved);
            var initial=pendingRead.Result;
            pendingRead=null;
            cancelRead.Dispose();cancelRead=null;
            localLoaded=initial.Count==count && initial.All(s=>s.Id>0);
            pages.Clear();
            if(localLoaded) pages.AddRange(initial);
            else {
                // Reuse any existing ID-to-layout maps when a file has unsaved insertions.
                for(int n=1;n<=count;n++) pages.Add(n<=initial.Count?initial[n-1]:new Slide{Number=n,Pending=true});
            }
            reader.Seed(pages);
            urgent.Clear();edit=scan=0;order=null;sorting=false;
            if(!saved || !localLoaded) {
                BeginOrder(true,count);
                // The disk copy can be searched while COM checks the live order.
                // Never expose a partial index or assume equal counts imply equal IDs.
                if(localLoaded && count>0 && !initial.Any(s=>s.Pending)) {
                    var trace=load;
                    int key=selected;
                    Send(()=>{
                        if(trace.Active && Preview!=null) {
                            trace.Note("saved preview count="+count);
                            Preview(key,initial);
                        }
                    });
                }
            }
            else {
                PublishPages();
                if(pages.Any(s=>s.Pending)) {localLoaded=false;Status("sync");}
                else Status("ready");
            }
            nextEdit=nextLive=nextScan=DateTime.MinValue;
            nextSections=DateTime.UtcNow.AddSeconds(4);
            nextOrder=DateTime.UtcNow.AddSeconds(8);
        }
        void PublishPages()
        {
            int key=selected;var snapshot=pages.ToList();
            var trace=load;
            load=null;
            if(trace!=null) {
                layout=trace;
                trace.Operation="Dispatcher";
                trace.Step("UI"," queued count="+snapshot.Count);
            }
            Send(()=>{
                if(trace!=null && !trace.Active)return;
                if(trace!=null)trace.Step("UI"," build");
                if(Loaded!=null) Loaded(key,snapshot);
                if(trace!=null) {
                    trace.Step("UI"," layout queued");
                    ui.BeginInvoke(new Action(()=>trace.End("UI ready")),DispatcherPriority.Loaded);
                }
            });
        }
        void BeginOrder(bool structural,int count=-1)
        {
            if(count<0)count=doc.Slides.Count;
            order=new int[count];orderPos=0;
            if(structural) { sorting=true; Status("sync"); }
            if(load!=null)load.Order(0,order.Length);
        }

        bool InMasterView()
        {
            try {
                if((int)doc.Windows.Count!=1)return false;
                int view=doc.Windows[1].ViewType;
                return view==2 || view==12; // ppViewSlideMaster / ppViewMasterThumbnails
            } catch(COMException) {return false;}
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) {return false;}
        }
        void CheckLayout(bool inMaster)
        {
            masterView=inMaster;
            // Continue normal low-priority checks even if the master stays open.
            // When it closes only a verified displacement can skip the fast pass.
            backgroundCheck=inMaster || reader.HasMovedPlaceholders((object)doc,pages);
            liveReadPending=backgroundCheck && last.On && last.Index>0;
            nextEdit=DateTime.MinValue;
            if(!backgroundCheck)scan=0;
            if(backgroundCheck) {
                if(nextScan<DateTime.UtcNow)nextScan=DateTime.UtcNow.AddMilliseconds(480);
            }
        }
        string ContentStatus()
        {
            if(sorting)return "sync";
            if(masterView)return "master";
            if((saved && localLoaded) || scan>=pages.Count)return "ready";
            return backgroundCheck ? "watch" : "sync";
        }

        // Bound work between commands even for long decks. Revalidate a target
        // with FindBySlideID at dispatch time, independently of this background scan.
        void ReadOrder()
        {
            if(load!=null)load.Operation="SlideID";
            dynamic slides=doc.Slides;
            var end=DateTime.UtcNow.AddMilliseconds(32);
            while(orderPos<order.Length && DateTime.UtcNow<end) {
                if(!workQueue.IsEmpty)return;
                order[orderPos]=(int)slides[orderPos+1].SlideID;orderPos++;
                if(load!=null)load.Order(orderPos,order.Length);
            }
            if(orderPos<order.Length) {
                if(sorting)PublishProgress();
                return;
            }
            if(order.Length!=(int)slides.Count || order.Distinct().Count()!=order.Length) {BeginOrder(true);return;}
            if(load!=null) {
                load.Operation="SectionProperties";
                load.Step("sections");
            }
            var checkedOrder=order;
            reader.RefreshSections(doc,load);
            if(order!=checkedOrder)return; // A command detected a moved slide.
            if(load!=null)load.Step("sections complete");
            var old=pages.Where(s=>s.Id!=0).GroupBy(s=>s.Id).ToDictionary(g=>g.Key,g=>g.First());
            bool checkLayout=load!=null && !manualRefresh && !saved && localLoaded &&
                pages.Select(s=>s.Id).SequenceEqual(order) && !pages.Any(s=>s.Pending);
            bool rebuild=sorting || pages.Count!=order.Length;
            var next=new List<Slide>();
            for(int i=0;i<order.Length;i++) {
                int id=order[i];
                Slide prev;
                if(!old.TryGetValue(id,out prev)) {
                    prev=new Slide{Id=id,Pending=true};urgent.Enqueue(i+1);
                }
                var location=reader.Location(i+1);
                if(prev.Number!=i+1 || prev.Section!=location.Name || prev.SectionKey!=location.Key) rebuild=true;
                next.Add(prev.At(i+1,location.Key,location.Name));
            }
            order=null;sorting=false;
            nextOrder=DateTime.UtcNow.AddSeconds(12);
            if(rebuild) {
                pages.Clear();pages.AddRange(next);PublishPages();
                scan=edit=0;
                masterView=backgroundCheck=liveReadPending=false;
                if(checkLayout)CheckLayout(InMasterView());
            }
            Status(ContentStatus());
        }

        public void Command(Request command)
        {
            if(command==null) return;
            InvalidateIdle();
            Queue(delegate {
                if(command.Document!=selected || doc==null) return;
                transitionTimer.Stop();
                try { Execute(command); }
                catch(Exception ex) {
                    System.Diagnostics.Debug.WriteLine(ex);
                    Report(command.Kind==ActionKind.Start?"startFailed":"failed");nextDocs=DateTime.MinValue;
                }
                nextLive=DateTime.MinValue;
            },duringRead:true);
        }
        LiveState ReadShow()
        {
            dynamic windows=app.SlideShowWindows;
            int count=windows.Count;
            latestPoll=new ShowPoll { State=count>0 ? UpdateState.Presenting :
                pendingRead!=null || startingRead ? UpdateState.Loading :
                (status=="ready" || status=="watch" || status=="master") && !sorting ? UpdateState.Ready :
                status=="sync" ? UpdateState.Syncing : UpdateState.Unknown };
            object match=null;
            for(int i=1;i<=count;i++) {
                dynamic w=windows[i];
                if(Same((object)w.Presentation,(object)doc)) {
                    if(match!=null) throw new InvalidOperationException("Multiple shows for target");
                    match=w;
                }
            }
            if(match==null) {show=null;session=0;return new LiveState();}
            if(!Same((object)show,match)) {show=match;session=++serial;}
            dynamic view=show.View;
            int state=(int)view.State;
            if(state==5) return new LiveState{Session=session,State=state};
            dynamic slide=view.Slide;
            return new LiveState{Session=session,SlideId=slide.SlideID,Index=slide.SlideIndex,State=state};
        }
        void PublishShow(LiveState state)
        {
            if(state.Same(last))return;
            transitionTimer.Stop();
            if(last.On && !state.On)nextScan=DateTime.MinValue;
            if(state.Session!=last.Session || state.SlideId!=last.SlideId || state.Index!=last.Index)
                liveReadPending=backgroundCheck && state.On && state.Index>0;
            int key=selected;last=state;
            Send(()=>{if(Playback!=null)Playback(key,state);});
        }
        // A build can leave the slide unchanged. Only retry the read, never Next/Previous.
        void CheckTransition()
        {
            if(transition.ElapsedMilliseconds>=150) {transitionTimer.Stop();return;}
            if(transition.ElapsedMilliseconds<nextTransitionCheck)return;
            nextTransitionCheck=transition.ElapsedMilliseconds+TransitionInterval;
            try { PublishShow(ReadShow()); }
            catch(COMException) { } // A transition can temporarily reject reads.
        }
        bool InShowRange(Request c)
        {
            // PowerPoint can silently show the first slide of the range if the
            // requested slide is outside it, even with SlideShowFromCurrent.
            dynamic settings=doc.SlideShowSettings;
            switch((int)settings.RangeType) {
                case 1: return true; // ppShowAll
                case 2: return c.ExpectedNumber>=(int)settings.StartingSlide && c.ExpectedNumber<=(int)settings.EndingSlide;
                case 3: // ppShowNamedSlideShow
                    dynamic custom=settings.NamedSlideShows[(string)settings.SlideShowName];
                    foreach(var id in (Array)custom.SlideIDs) if(Convert.ToInt32(id)==c.Id)return true;
                    return false;
                default: return false;
            }
        }
        void StartFromSelection(Request c)
        {
            int number=c.ExpectedNumber;
            dynamic slides=doc.Slides;
            if(number<1 || number>(int)slides.Count || (int)slides[number].SlideID!=c.Id) {
                OrderMismatch();return;
            }
            if(!InShowRange(c)) {Report("outsideShow");return;}
            // Use PowerPoint's native start command without rewriting the show range
            // or briefly presenting the configured first slide before jumping.
            if((int)doc.Windows.Count==0) {Report("startFailed");return;}
            dynamic window=doc.Windows[1];
            window.Activate();
            window.View.GotoSlide(number);
            const string command="SlideShowFromCurrent";
            dynamic bars=app.CommandBars;
            if(!(bool)bars.GetEnabledMso(command)) {Report("startFailed");return;}

            // ExecuteMso acts on the active window, and slide IDs repeat across files.
            var latest=ReadShow();
            if(latest.On) {PublishShow(latest);return;}
            dynamic active=app.ActiveWindow;
            if(active==null || !Same((object)active.Presentation,(object)doc)) {Report("stale");return;}
            dynamic slide=active.View.Slide;
            if((int)slide.SlideID!=c.Id || (int)slide.SlideIndex!=number || c.Expired) {Report("stale");return;}
            bars.ExecuteMso(command);
        }
        void OrderMismatch()
        {
            Report("stale");
            // Repeated clicks on a moved preview card must not restart the scan.
            if(!sorting && pendingRead==null && !startingRead)BeginOrder(true);
        }
        void Execute(Request c)
        {
            // A black-screen restore can be requested before the first layout.
            // Resolve the version only for a same-slide restore, then recheck
            // the session and expiry after any wait on PowerPoint.
            if(c.Kind==ActionKind.Resume && c.Id==c.FromId && !c.Expired && !TryReadVersion()) {
                Report("failed");return;
            }
            var now=ReadShow();
            PublishShow(now);
            if(c.Session!=now.Session || c.Expired) {Report("stale");return;}
            if(c.Kind==ActionKind.Start) {
                if(!now.On) StartFromSelection(c);
            } else if(now.On) {
                dynamic view=show.View;
                if(c.Kind==ActionKind.Stop) view.Exit();
                else if(c.Kind==ActionKind.Resume || c.Kind==ActionKind.Move) {
                    bool resume=c.Kind==ActionKind.Resume;
                    if(now.Black!=resume || (resume && now.SlideId!=c.FromId)) {Report("stale");return;}
                    dynamic slide=doc.Slides.FindBySlideID(c.Id);
                    int number=slide.SlideIndex;
                    if(c.ExpectedNumber!=0 && number!=c.ExpectedNumber) { OrderMismatch();return; }
                    if((int)doc.Slides[number].SlideID!=c.Id || c.Expired) {
                        Report("stale");return;
                    }
                    if(resume && now.SlideId==c.Id && version>=16) view.State=1;
                    else view.GotoSlide(number,0);
                } else if(!now.Black) {
                    if(c.Kind==ActionKind.Next) view.Next();
                    if(c.Kind==ActionKind.Previous) view.Previous();
                    if(c.Kind==ActionKind.Black) view.State=3;
                }
            }
            // Query the actual window first. Polling then catches late transitions.
            nextLive=DateTime.MinValue;
            if(c.Kind!=ActionKind.Stop) {
                bool step=now.On && !now.Black && (c.Kind==ActionKind.Next || c.Kind==ActionKind.Previous);
                try { PublishShow(ReadShow()); }
                catch(COMException) { } // A transition can temporarily reject reads.
                if(step && now.Same(last)) {
                    nextTransitionCheck=TransitionInterval;
                    transition.Restart();
                    transitionTimer.Start();
                }
            }
        }

        void UpdateSlide(int index)
        {
            // Reading shapes can service another move. Consume the pending
            // request before that happens so the next slide stays pending.
            if(index==last.Index)liveReadPending=false;
            if(index<1 || index>pages.Count) return;
            dynamic source=doc.Slides[index];
            int id=source.SlideID;
            var old=pages[index-1];
            if(id!=old.Id) {if(order==null) BeginOrder(true);return;}
            Slide updated=reader.Read(source,index,id,old);
            if(sorting || updated.SameContent(old)) return;
            if((int)source.SlideIndex!=index) {BeginOrder(true);return;}
            pages[index-1]=updated;
            int key=selected;
            Send(()=>{if(Changed!=null) Changed(key,updated);});
        }
        int EditingSlide()
        {
            try {
                if((int)doc.Windows.Count==0) return 0;
                dynamic window=doc.Windows[1];
                return (int)window.View.Slide.SlideIndex;
            } catch(COMException) { return 0; }
        }
        void Poll()
        {
            // Leave the STA free for confirmation instead of starting a slow document scan.
            if(transitionTimer.IsEnabled && transition.ElapsedMilliseconds<150)return;
            var time=DateTime.UtcNow;
            if(time>=nextDocs) {
                if(load!=null)load.Operation="Discover";
                Discover();
                if(sorting)nextDocs=DateTime.UtcNow.AddMilliseconds(1300);
            }
            if(doc==null) {if(checking)CheckNextBatch();return;}
            if(startingRead) {StartRead();return;}
            if(time>=nextLive || (pendingRead!=null && pendingRead.IsCompleted)) {
                nextLive=time.AddMilliseconds(135);
                if(load!=null)load.Operation="ReadShow";
                PublishShow(ReadShow());
                if(load!=null)load.Operation="Saved";
                bool clean=(int)doc.Saved==-1;
                if(clean && !saved) {Load();return;}
                if(pendingRead!=null) {
                    saved=clean;
                    if(pendingRead.IsCompleted)FinishLoad();
                    else {load.Operation="waiting-file";Status("loading");}
                    return;
                }
                if(load!=null)load.Operation="Slides.Count";
                int size=doc.Slides.Count;
                bool dirtyTransition=!clean && saved;
                if(dirtyTransition) {
                    scan=0;nextOrder=time.AddMilliseconds(550);
                }
                saved=clean;
                if((order==null?pages.Count:order.Length)!=size) BeginOrder(true,size);
                if(!saved && !sorting && localLoaded && (dirtyTransition || backgroundCheck)) {
                    bool inMaster=InMasterView();
                    if(dirtyTransition || masterView!=inMaster) {
                        CheckLayout(inMaster);
                        Status(ContentStatus());
                    }
                } else if(dirtyTransition)Status(ContentStatus());
                if(status=="retry" || status=="busy")Status(ContentStatus());
                // Slow Office calls may already have consumed the entire polling
                // interval. Leave time for slide IDs between successive polls.
                if(sorting)nextLive=DateTime.UtcNow.AddMilliseconds(135);
            }
            if(pendingRead!=null || !workQueue.IsEmpty)return;
            if(sorting) { ReadOrder();return; }
            if(cachedVersion==null && layout!=null && !layout.Active && time>=nextVersion)
                TryReadVersion();
            if(!masterView && time>=nextEdit && (!saved || !localLoaded)) {
                int index=EditingSlide();
                if(index!=edit && edit>0) urgent.Enqueue(edit);
                edit=index;
                // A large table can take longer than the polling interval. Leave time
                // after the read for new slides, reordering and the background scan.
                try { if(index>0) UpdateSlide(index); }
                finally { nextEdit=DateTime.UtcNow.AddMilliseconds(160); }
                if(last.On && last.Index>0 && last.Index!=index && last.Index<=pages.Count &&
                    pages[last.Index-1].Id!=last.SlideId && order==null) BeginOrder(true);
                if(index>0) return;
            }
            if(urgent.Count>0 && !sorting) {UpdateSlide(urgent.Dequeue());return;}
            if(liveReadPending) {UpdateSlide(last.Index);return;}
            if(order!=null) {ReadOrder();return;}
            if((!saved || !localLoaded) && time>=nextOrder) { BeginOrder(false);return; }
            if((!saved || !localLoaded) && time>=nextSections) {
                nextSections=time.AddSeconds(5);
                reader.RefreshSections(doc);
                if(sorting)return;
                bool changed=false;
                for(int i=0;i<pages.Count;i++) {
                    var loc=reader.Location(i+1);
                    var s=pages[i];
                    if(loc.Name==s.Section && loc.Key==s.SectionKey)continue;
                    pages[i]=s.At(i+1,loc.Key,loc.Name);changed=true;
                }
                if(changed)PublishPages();
            }
            if((!saved || !localLoaded) && time>=nextScan && pages.Count!=0) {
                // Slow only the background sweep during a show. Editing, explicit
                // requests and initial COM-only loading keep their usual cadence.
                bool firstPass=!backgroundCheck && scan<pages.Count;
                nextScan=time.AddMilliseconds(last.On && localLoaded
                    ? (firstPass?500:1500) : (firstPass?100:480));
                int n=(scan % pages.Count)+1;
                if(masterView || n!=edit) UpdateSlide(n);
                if(!sorting) {
                    scan++;
                    if(scan==pages.Count) Status(ContentStatus());
                    else if(status=="sync")PublishProgress();
                }
            }
        }
    }
}
