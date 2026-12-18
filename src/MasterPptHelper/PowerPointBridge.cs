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
            string label=Ordering ? (english?"Checking slide order":"슬라이드 구성 확인 중") : (english?"Syncing":"동기화 중");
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
        // Reuse the selected presentation's live Slides collection, never a
        // cached position or range. Both can change without a save.
        object startSlides,editorWindow,showWindows,commandBars;
        object startSettings,firstSlide,firstTransition,editorWindows;
        bool startPrepared,initialEditorChecked;
        const string FromCurrent="SlideShowFromCurrent";
        int serial,selected,session,scan,edit,version,failures;
        string cachedVersion;
        DateTime nextVersion;
        bool saved,sorting,fullScan,masterView;
        volatile bool helperActive;
        bool editing;
        int focusVersion,checkedFocus;
        internal void SetHelperActive(bool active)
        {
            helperActive=active;
            if(active)Interlocked.Increment(ref focusVersion);
        }
        volatile bool disposed;
        // A stale poll (blocked COM getter) must never authorize a file swap.
        sealed class ShowPoll
        {
            public UpdateState State;
            public DateTime Expires=DateTime.UtcNow.AddSeconds(1);
        }
        volatile ShowPoll latestPoll;
        DateTime nextBackgroundShow;
        // Reserve the slot through ExecuteMso. Once claimed, another keypress
        // must neither enqueue a duplicate nor appear to cancel a sent command.
        static readonly Request dispatching=new Request();
        Request pendingStart;
        internal bool SendingStart {get {return Volatile.Read(ref pendingStart)==dispatching;}}
        internal Request PendingStart {
            get {
                var start=Volatile.Read(ref pendingStart);
                return start==dispatching?null:start;
            }
        }
        internal bool CancelStart()
        {
            var start=PendingStart;
            return start!=null && Interlocked.CompareExchange(ref pendingStart,null,start)==start;
        }
        internal volatile SyncProgress Progress;
        internal UpdateState UpdateAvailability {
            get {
                var poll=latestPoll;
                return disposed || Volatile.Read(ref pendingStart)!=null || poll==null || poll.Expires<=DateTime.UtcNow ? UpdateState.Unknown : poll.State;
            }
        }
        internal bool CanUpdate {get {return UpdateAvailability==UpdateState.Ready;}}
        void InvalidateIdle() { latestPoll=null; }
        string lastList, status="";
        LiveState last=new LiveState();
        DateTime nextDocs,nextLive,nextEdit,nextDocument,nextScan;
        int[] order;
        int orderPos;

        public PowerPointBridge(Dispatcher dispatcher) : this(dispatcher,
            ()=>Marshal.GetActiveObject("PowerPoint.Application")) { }

        internal PowerPointBridge(Dispatcher dispatcher, Func<object> getApplication,
            Func<string,CancellationToken,List<Slide>> readFile=null,Action<string> discoveryLog=null)
        {
            ui=dispatcher;
            reader=new OfficeReader(ReadCheckpoint);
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
        void ReadCheckpoint()
        {
            ServicePlayback();
            // A single lyric or section read can span many polling intervals.
            // Keep checking the actual show without extending the idle lease.
            if(!disposed && DateTime.UtcNow>=nextBackgroundShow) {
                try { PublishShow(ReadShow()); }
                catch(COMException) {
                    InvalidateIdle();
                    nextBackgroundShow=DateTime.UtcNow.AddMilliseconds(500);
                }
            }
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
                if(com!=null)editorWindows=null;
                Status(com!=null && OfficeReader.IsBusy(com) ? "busy" : "retry");
                nextDocs=DateTime.MinValue;
            }
        }
        public void Dispose()
        {
            if(disposed)return;
            Discovery.Dispose();
            disposed=true;CancelStart();worker.BeginInvokeShutdown(DispatcherPriority.Send);
            ready.Dispose();
        }
        public void Select(int key)
        {
            SelectWithPreview(key,null);
        }
        internal void SelectWithPreview(int key,StartupPreview preview)
        {
            CancelStart();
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
            CancelStart();
            Queue(delegate { probes.Clear(); Discover(); if(doc!=null) Load(force:true); });
        }
        public void Prioritize(int number)
        {
            // A card click queues this hint alongside the move. It only changes
            // the pending list and must not block a subsequent step.
            Queue(()=>QueueSlide(number),duringRead:true);
        }
        void QueueSlide(int number)
        {
            if(number>0 && !urgent.Contains(number))urgent.Enqueue(number);
        }
        void Clear()
        {
            transitionTimer.Stop();
            InvalidateIdle();
            CancelRead();
            selected=session=scan=edit=0;doc=show=null;startSlides=editorWindow=showWindows=commandBars=null;
            startSettings=firstSlide=firstTransition=editorWindows=null;Progress=null;
            initialEditorChecked=false;
            last=new LiveState();pages.Clear();urgent.Clear();liveReadPending=false;order=null;sorting=false;
            status="";nextDocument=nextLive=nextEdit=nextScan=DateTime.MinValue;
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
            if(PendingStart!=null && doc!=null)return;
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
                    // Never publish a partial list. Resume discovery after F5.
                    if(PendingStart!=null && doc!=null) {nextDocs=DateTime.MinValue;return;}
                    try {
                        dynamic p=Discovery.Call<object>("Presentations.Item",()=>all[i],i,count);
                        string name=Discovery.Call<string>("Presentation.Name",()=>p.Name,i,count);
                        if(PendingStart!=null && doc!=null) {nextDocs=DateTime.MinValue;return;}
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
            startSlides=editorWindow=showWindows=commandBars=null;
            startSettings=firstSlide=firstTransition=editorWindows=null;
            CancelRead();
            startPrepared=false;
            fullScan=force;
            checkedFocus=Volatile.Read(ref focusVersion)-1;
            masterView=liveReadPending=false;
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
            dynamic slides=doc.Slides;
            int count=slides.Count;
            startSlides=slides;
            load.Step("live"," count="+count+" saved="+saved);
            var initial=pendingRead.Result;
            pendingRead=null;
            cancelRead.Dispose();cancelRead=null;
            bool usable=initial.Count>0 && initial.All(s=>s.Id>0 && !s.Pending);
            bool localLoaded=initial.Count==count && (usable || count==0);
            // A dirty file may have insertions or deletions. Match every available
            // saved slide by ID, even those beyond the new end of the deck.
            fullScan=count>0 && (!usable || (!saved && fullScan) || (saved && !localLoaded));
            pages.Clear();
            pages.AddRange(initial);
            reader.Seed(pages);
            urgent.Clear();edit=scan=0;order=null;sorting=false;
            if(!saved || !localLoaded) {
                // On first connection the deck could already have been reordered.
                BeginOrder(count);
                // The disk copy can be searched while COM checks the live order.
                // Never expose a partial index or assume equal counts imply equal IDs.
                if(localLoaded && count>0) {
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
                Status("ready");
            }
            nextDocument=nextEdit=nextLive=nextScan=DateTime.MinValue;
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
        void BeginOrder(int count=-1)
        {
            if(count<0)count=doc.Slides.Count;
            firstSlide=firstTransition=null;
            order=new int[count];orderPos=0;
            sorting=true;Status("sync");
            if(load!=null)load.Order(0,order.Length);
        }

        string ContentStatus()
        {
            if(sorting || fullScan)return "sync";
            if(masterView)return "master";
            return saved ? "ready" : "dirty";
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
                PublishProgress();
                return;
            }
            if(order.Length!=(int)slides.Count || order.Distinct().Count()!=order.Length) {BeginOrder();return;}
            if(load!=null) {
                load.Operation="SectionProperties";
                load.Step("sections");
            }
            var checkedOrder=order;
            reader.RefreshSections(doc,load);
            if(order!=checkedOrder)return; // A command detected a moved slide.
            if(load!=null)load.Step("sections complete");
            var old=pages.Where(s=>s.Id!=0).GroupBy(s=>s.Id).ToDictionary(g=>g.Key,g=>g.First());
            var next=new List<Slide>();
            for(int i=0;i<order.Length;i++) {
                int id=order[i];
                Slide prev;
                if(!old.TryGetValue(id,out prev)) {
                    prev=new Slide{Id=id,Pending=true};
                }
                var location=reader.Location(i+1);
                if(prev.Pending && !fullScan)QueueSlide(i+1);
                next.Add(prev.At(i+1,location.Key,location.Name));
            }
            order=null;sorting=false;
            pages.Clear();pages.AddRange(next);PublishPages();
            scan=edit=0;
            if(pages.Count==0)fullScan=false;
            nextEdit=nextDocument=DateTime.MinValue;
            liveReadPending=last.On && last.Index>0;
            Status(ContentStatus());
        }

        public void Command(Request command)
        {
            if(command==null || disposed) return;
            bool start=command.Kind==ActionKind.Start;
            if(start && Interlocked.CompareExchange(ref pendingStart,command,null)!=null)return;
            InvalidateIdle();
            Queue(delegate {
                try {
                    if(command.Document!=selected || doc==null || (start && !Preparing(command)))return;
                    transitionTimer.Stop();
                    Execute(command);
                }
                catch(Exception ex) {
                    System.Diagnostics.Debug.WriteLine(ex);
                    if(start)startSettings=firstSlide=firstTransition=commandBars=null;
                    if(!start || PendingStart==command || SendingStart)Report(start?"startFailed":"failed");
                    nextDocs=DateTime.MinValue;
                } finally {
                    if(start) {
                        Interlocked.CompareExchange(ref pendingStart,null,SendingStart?dispatching:command);
                        Report("startDone");
                    }
                    nextLive=DateTime.MinValue;
                }
            },duringRead:true);
        }
        LiveState ReadShow(bool starting=false)
        {
            // The live collection is refreshed on every ordinary poll. Read
            // Count again for every start, even if no show was seen last time.
            dynamic windows=starting && showWindows!=null ? showWindows : (object)app.SlideShowWindows;
            int count=windows.Count;
            if(Marshal.IsComObject((object)windows))showWindows=windows;
            nextBackgroundShow=DateTime.UtcNow.AddMilliseconds(500);
            latestPoll=new ShowPoll { State=count>0 ? UpdateState.Presenting :
                pendingRead!=null || startingRead ? UpdateState.Loading :
                (status=="ready" || status=="dirty" || status=="master") && !sorting ? UpdateState.Ready :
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
            if(state.Session!=last.Session)editorWindow=null;
            if(state.Session!=last.Session || state.SlideId!=last.SlideId || state.Index!=last.Index)
                liveReadPending=state.On && state.Index>0 && (!saved || fullScan ||
                    state.Index>pages.Count || pages[state.Index-1].Id!=state.SlideId);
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
        bool InShowRange(Request c,object config,int range)
        {
            // PowerPoint can silently show the first slide of the range if the
            // requested slide is outside it, even with SlideShowFromCurrent.
            dynamic settings=config;
            switch(range) {
                case 1: return true; // ppShowAll
                case 2: return c.ExpectedNumber>=(int)settings.StartingSlide && c.ExpectedNumber<=(int)settings.EndingSlide;
                case 3: // ppShowNamedSlideShow
                    dynamic custom=settings.NamedSlideShows[(string)settings.SlideShowName];
                    foreach(var id in (Array)custom.SlideIDs) if(Convert.ToInt32(id)==c.Id)return true;
                    return false;
                default: return false;
            }
        }
        bool Preparing(Request c)
        {
            if(disposed || PendingStart!=c)return false;
            if(!c.Expired)return true;
            Report("startTimeout");return false;
        }
        bool ClaimStart(Request c)
        {
            // Esc or a new selection may cancel even during the final COM read.
            if(!Preparing(c) || Interlocked.CompareExchange(ref pendingStart,dispatching,c)!=c)return false;
            InvalidateIdle();
            Report("startSent");
            return true;
        }
        bool VisibleSlide(object target)
        {
            // Never reuse visibility or assume that slide 1 has not moved.
            dynamic transition=firstTransition!=null && Same(firstSlide,target)
                ? firstTransition : (object)((dynamic)target).SlideShowTransition;
            return (int)transition.Hidden==0;
        }
        static bool CanStartHere(dynamic bars)
        {
            return (bool)bars.GetEnabledMso(FromCurrent);
        }
        // Late-bound Office objects resolve their type information on first
        // use. Do this once while the saved deck is idle. Discard the answers:
        // the range, hidden flag and enabled state must all be live at F5.
        void PrepareStart()
        {
            try {
                commandBars=app.CommandBars;
                if(!workQueue.IsEmpty)return;
                CanStartHere(commandBars);
                if(!workQueue.IsEmpty)return;
                startSettings=doc.SlideShowSettings;
                if(!workQueue.IsEmpty || pages.Count==0)return;
                if((int)((dynamic)startSettings).RangeType==1) {
                    dynamic slides=startSlides;
                    firstSlide=slides[1];
                    if(!workQueue.IsEmpty)return;
                    firstTransition=((dynamic)firstSlide).SlideShowTransition;
                    VisibleSlide(firstSlide);
                }
                if(!workQueue.IsEmpty)return;
                // Keep only the live collection. Changing master views may replace
                // the active editor and its View, so never reuse a slide selection.
                dynamic windows=doc.Windows;
                editorWindows=windows;
                if(!workQueue.IsEmpty || (int)windows.Count==0)return;
                dynamic editor=windows[1];
                if(!workQueue.IsEmpty || (int)editor.ViewType!=9)return;
                dynamic view=editor.View;
                if(!workQueue.IsEmpty)return;
                dynamic current=view.Slide;
                if(current==null)return;
                editorWindow=editor;
                // Prime the ordinary edit path once at attachment. Otherwise the
                // first tag/shape access can block the STA for seconds after a
                // master edit. Explicit card reads already perform this work.
                if(!initialEditorChecked && urgent.Count==0 && workQueue.IsEmpty) {
                    int index=current.SlideIndex;
                    if(index>0 && index<=pages.Count)QueueSlide(index);
                }
            } catch(COMException) { }
            catch(UnauthorizedAccessException) { }
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            finally {
                // A queued command interrupted preparation. Allow a later idle
                // poll to finish it without delaying the operator.
                startPrepared=workQueue.IsEmpty;
            }
        }
        void StartFromSelection(Request c)
        {
            int number=c.ExpectedNumber;
            dynamic settings=startSettings ?? (object)doc.SlideShowSettings;
            int range=settings.RangeType;
            if(!InShowRange(c,(object)settings,range)) {Report("outsideShow");return;}
            dynamic window=app.ActiveWindow;
            bool activeTarget=window!=null && (Same((object)window,editorWindow) || Same((object)window.Presentation,(object)doc));
            if(!activeTarget)window=doc.Windows[1];
            editorWindow=window;
            int view=window.ViewType;
            if(view==2 || view==12) {Report("closeMaster");return;}
            if(!Preparing(c))return;
            dynamic slides=startSlides ?? (object)doc.Slides;
            if(number<1 || c.Id<=0) {OrderMismatch();return;}
            dynamic target;
            try {target=slides.FindBySlideID(c.Id);}
            catch(COMException ex) {
                if(OfficeReader.IsBusy(ex))throw;
                OrderMismatch();return;
            }
            // Run belongs to this presentation and leaves the editing position
            // alone. A hidden first slide, range or named show can start elsewhere.
            bool first=number==1 && range==1 && VisibleSlide((object)target);
            var now=ReadShow(true);
            PublishShow(now);
            if(now.On || !Preparing(c))return;
            // The ID lookup is scoped to doc. Check its current position, even
            // when the operator chose a card from a saved preview.
            if((int)target.SlideIndex!=number) {OrderMismatch();return;}
            if(first) {
                if(ClaimStart(c))settings.Run();
                return;
            }
            if(!Preparing(c))return;
            if(!activeTarget)window.Activate();
            if(!Preparing(c))return;
            if(view==9) {target.Select();}
            else {window.View.GotoSlide(number);}
            if(!Preparing(c))return;
            dynamic bars=commandBars ?? (object)app.CommandBars;
            if(!CanStartHere((object)bars)) {Report("startFailed");return;}

            // ExecuteMso acts on the active window, and slide IDs repeat across files.
            var latest=ReadShow(true);
            if(latest.On) {PublishShow(latest);return;}
            dynamic active=app.ActiveWindow;
            if(active==null || (!Same((object)active,(object)window) && !Same((object)active.Presentation,(object)doc))) {
                Report("stale");return;
            }
            dynamic slide=active.View.Slide;
            if((!Same((object)slide,(object)target) && (int)slide.SlideID!=c.Id) ||
                (int)slide.SlideIndex!=number) {Report("stale");return;}
            // Never retry a dispatch: it may already have reached PowerPoint.
            if(ClaimStart(c))bars.ExecuteMso(FromCurrent);
        }
        void OrderMismatch()
        {
            Report("stale");
            // Repeated clicks on a moved preview card must not restart the scan.
            if(!sorting && pendingRead==null && !startingRead)BeginOrder();
        }
        void Execute(Request c)
        {
            // A black-screen restore can be requested before the first layout.
            // Resolve the version only for a same-slide restore, then recheck
            // the session and expiry after any wait on PowerPoint.
            if(c.Kind==ActionKind.Resume && c.Id==c.FromId && !c.Expired && !TryReadVersion()) {
                Report("failed");return;
            }
            LiveState now=last;
            if(c.Kind==ActionKind.Start) {
                if(c.Session!=0 || now.On) {Report("stale");return;}
                StartFromSelection(c);
            } else {
                now=ReadShow();
                PublishShow(now);
                if(c.Session!=now.Session || c.Expired) {Report("stale");return;}
            }
            if(c.Kind!=ActionKind.Start && now.On) {
                dynamic view=show.View;
                if(c.Kind==ActionKind.Stop) view.Exit();
                else if(c.Kind==ActionKind.Resume || c.Kind==ActionKind.Move) {
                    bool resume=c.Kind==ActionKind.Resume;
                    if(now.Black!=resume || (resume && now.SlideId!=c.FromId)) {Report("stale");return;}
                    dynamic slide;
                    try {slide=doc.Slides.FindBySlideID(c.Id);}
                    catch(COMException ex) {
                        if(OfficeReader.IsBusy(ex))throw;
                        OrderMismatch();return;
                    }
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
            if(PendingStart!=null)ServicePlayback();
            int id=source.SlideID;
            if(PendingStart!=null)ServicePlayback();
            var old=pages[index-1];
            if(id!=old.Id) {BeginOrder();return;}
            Slide updated=reader.Read(source,index,id,old);
            initialEditorChecked=true;
            if(sorting || updated.SameContent(old)) return;
            if((int)source.SlideIndex!=index) {BeginOrder();return;}
            pages[index-1]=updated;
            int key=selected;
            Send(()=>{if(Changed!=null) Changed(key,updated);});
        }
        void CheckEditor()
        {
            int focus=Volatile.Read(ref focusVersion);
            // Losing Helper focus need not mean that a PowerPoint edit is in
            // progress. Another app or a slide show can be in the foreground.
            bool active=!helperActive && (!Marshal.IsComObject((object)app) || StartupPreview.EditorForeground());
            if(!active && !editing && !masterView && checkedFocus==focus)return;
            dynamic windows=editorWindows ?? (object)doc.Windows;
            if(PendingStart!=null)return;
            if((int)windows.Count==0) {checkedFocus=focus;return;}
            if(PendingStart!=null)return;
            dynamic window=windows[1];
            if(PendingStart!=null)return;
            editorWindow=window;
            int view=window.ViewType;
            masterView=view==2 || view==12;
            Status(ContentStatus());
            if(saved && !fullScan) {checkedFocus=focus;editing=active;return;}
            if(PendingStart!=null)return;
            int index=0;
            if(!masterView) {
                // Sorter, notes and transient view switches can have no current slide.
                try {
                    dynamic currentView=window.View;
                    if(PendingStart!=null)return;
                    dynamic current=currentView.Slide;
                    if(PendingStart!=null)return;
                    index=current.SlideIndex;
                }
                catch(COMException ex) {if(OfficeReader.IsBusy(ex))throw;}
            }
            if(edit!=index)QueueSlide(edit);
            edit=index;
            QueueSlide(index);
            editing=active;
            checkedFocus=focus;
        }
        void Poll()
        {
            if(!workQueue.IsEmpty)return;
            // Give slide transitions priority over document and content reads.
            if(transitionTimer.IsEnabled && transition.ElapsedMilliseconds<150)return;
            var time=DateTime.UtcNow;
            if(time>=nextDocs) {
                if(load!=null)load.Operation="Discover";
                Discover();
                if(!workQueue.IsEmpty)return;
                if(sorting)nextDocs=DateTime.UtcNow.AddMilliseconds(1300);
            }
            if(doc==null) {if(checking)CheckNextBatch();return;}
            if(startingRead) {StartRead();return;}
            if(time>=nextLive || (pendingRead!=null && pendingRead.IsCompleted)) {
                if(load!=null)load.Operation="ReadShow";
                PublishShow(ReadShow());
                nextLive=DateTime.UtcNow.AddMilliseconds(135);
                if(!workQueue.IsEmpty)return;
            }
            if(time>=nextDocument || (pendingRead!=null && pendingRead.IsCompleted)) {
                if(load!=null)load.Operation="Saved";
                bool clean=(int)doc.Saved==-1;
                if(PendingStart!=null)return;
                if(clean && !saved) {Load();return;}
                if(pendingRead!=null) {
                    saved=clean;
                    if(pendingRead.IsCompleted)FinishLoad();
                    else {load.Operation="waiting-file";Status("loading");}
                    return;
                }
                dynamic slides=doc.Slides;
                if(PendingStart!=null)return;
                int size=slides.Count;
                if(!workQueue.IsEmpty)return;
                if(!clean && saved) {
                    checkedFocus=Volatile.Read(ref focusVersion)-1;
                    nextEdit=DateTime.MinValue;
                    liveReadPending=last.On && last.Index>0;
                }
                saved=clean;
                if((sorting?order.Length:pages.Count)!=size)BeginOrder(size);
                nextDocument=DateTime.UtcNow.AddMilliseconds(400);
                Status(ContentStatus());
            }
            if(pendingRead!=null || !workQueue.IsEmpty)return;
            if(sorting) { ReadOrder();return; }
            if(cachedVersion==null && layout!=null && !layout.Active && time>=nextVersion)
                TryReadVersion();
            if(!startPrepared && saved && !last.On && !fullScan && urgent.Count==0 && cachedVersion!=null &&
                Marshal.IsComObject((object)app)) {
                PrepareStart();
                if(!workQueue.IsEmpty)return;
            }
            // A failed read stays queued. A newly published live slide supersedes
            // an older automatic read, but never an explicit operator selection.
            if(urgent.Count>0) {
                UpdateSlide(urgent.Peek());
                if(!sorting) {
                    int completed=urgent.Dequeue();
                    if(completed==edit)nextEdit=DateTime.UtcNow.AddMilliseconds(650);
                }
                return;
            }
            if(liveReadPending) {
                try {UpdateSlide(last.Index);}
                catch {liveReadPending=last.On;throw;}
                return;
            }
            // When focus returns, finish the last edit once. Pointer activity in
            // Helper never schedules Office work. Recheck an open master until exit.
            if(time>=nextEdit) {
                CheckEditor();
                nextEdit=DateTime.UtcNow.AddMilliseconds(650);
                if(!workQueue.IsEmpty || urgent.Count>0)return;
            }
            if(fullScan && time>=nextScan) {
                UpdateSlide(scan+1);
                if(sorting)return;
                nextScan=time.AddMilliseconds(last.On?500:100);
                if(++scan>=pages.Count)fullScan=false;
                Status(ContentStatus());
            }
        }
    }
}
