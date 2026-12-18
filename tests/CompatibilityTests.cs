using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        // In-memory, 1-based stand-ins for the late-bound Office members used here.
        // This checks the client's decisions, not the behavior of an Office release.
        internal sealed class OneBased
        {
            readonly object[] data;
            public OneBased(params object[] data) { this.data=data; }
            public int Count { get {return data.Length;} }
            public OneBased Placeholders {get {return new OneBased(data.Cast<dynamic>().Where(s=>s.Type==14).ToArray());}}
            public object this[int index] {get {return data[index-1];}}
            public object FindBySlideID(int id) {return data.Cast<dynamic>().Single(s=>s.SlideID==id);}
        }
        internal sealed class Unavailable
        {
            public string Name {get {throw new UnauthorizedAccessException("fixture");}}
        }
        internal sealed class UnavailablePath
        {
            public string Name {get {return "restricted";}}
            public string FullName {get {throw new COMException("fixture",unchecked((int)0x80070005));}}
        }
        internal sealed class ShowView
        {
            public int State {get;set;}
            public object Slide {get;set;}
            public int Jumps {get;private set;}
            public void GotoSlide(int n,int reset) {
                if(n!=1 || reset!=0)throw new InvalidOperationException("Incorrect resume target");
                Jumps++;State=1;
            }
        }
        static void SimulateOffice(string version,bool restricted)
        {
            var page=new {SlideIndex=1,SlideID=301,Tags=new OneBased(),Shapes=new OneBased(
                new {Id=11,Type=17,HasTable=0,HasTextFrame=-1,TextFrame=new {TextRange=new {Text="로컬\r저장\v없이\r\nLive"}}})};
            var doc=new {Name="예배.pptx",FullName="https://example.invalid/예배.pptx",Saved=-1,
                Slides=new OneBased(page),Windows=new OneBased()};
            var view=new ShowView{State=3,Slide=page};
            var host=new {Version=version,
                Presentations=restricted ? new OneBased(new Unavailable(),doc,new UnavailablePath()) : new OneBased(doc),
                SlideShowWindows=new OneBased(new {Presentation=doc,View=view})};
            var model=new OperatorModel(new Preferences());
            var documents=new List<Document>();
            using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,()=>host)) {
                bridge.Documents+=items=>documents=items;
                bridge.Loaded+=(key,slides)=>model.Replace(new Deck(slides));
                bridge.Changed+=(key,s)=>model.Replace(new Deck(new[]{s}));
                bridge.Playback+=(key,state)=>model.Confirm(state);
                Await(()=>documents.Count==1 && documents[0].Name==doc.Name,"model "+version+" discover accessible file",1600);
                model.Reset(documents[0]);
                bridge.Select(model.Target.Key);
                Await(()=>model.Live.Black && model.Deck.Search("로컬 저장 없이 LIVE").Count()==1,"model "+version+" COM-only text",2000);
                bridge.Command(model.Toggle());
                Await(()=>model.Live.On && model.Live.State==1,"model "+version+" resume",1500);
                Check(view.Jumps==(version=="16.0"?0:1),"model "+version+" resume command");
            }
        }
        static void LateOffice()
        {
            int attempts=0;
            var doc=new {Name="Demo",FullName="Demo"};
            var host=new {Version="16.0",Presentations=new OneBased(doc)};
            var count=-1;
            using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,delegate {
                if(Interlocked.Increment(ref attempts)==1) throw new COMException("not running",unchecked((int)0x800401E3));
                return host;
            })) {
                bridge.Documents+=items=>count=items.Count;
                Await(()=>count==0,"model no initial active object");
                Await(()=>count==1,"startup reconnects without a manual refresh",1100);
            }
        }
        internal sealed class SlowDocument
        {
            public ManualResetEventSlim Release;
            public string Name {get {return "Private-MasterPPT.pptx";}}
            public string FullName {
                get {
                    if(!Release.Wait(20000))throw new TimeoutException();
                    return @"D:\private-folder\"+Name;
                }
            }
        }
        static bool Spinners(MainWindow v,params string[] visible)
        {
            return new[]{"Start","Empty","Live","Connection"}.All(name=>
                ((UIElement)v.Window.FindName(name+"Spinner")).Visibility==
                    (visible.Contains(name)?Visibility.Visible:Visibility.Collapsed));
        }
        static bool DiscoveryProgress()
        {
            var log=new System.Collections.Concurrent.ConcurrentQueue<string>();
            using(var release=new ManualResetEventSlim()) {
                var host=new SelectionHost {Presentations=new OneBased(new SlowDocument{Release=release})};
                var v=new MainWindow(new Preferences(),false);
                using(var bridge=new PowerPointBridge(v.Window.Dispatcher,()=>host,null,log.Enqueue)) {
                    try {
                        v.TrackDiscovery(bridge.Discovery);
                        bridge.Documents+=v.ShowDocuments;
                        var detail=(TextBlock)v.Window.FindName("EmptyDetail");
                        var bar=(ProgressBar)v.Window.FindName("DiscoveryBar");
                        Await(()=>detail.Text.Contains("파일 경로 확인 중") && detail.Text.Contains("1 / 1"),
                            "identify blocked FullName before document list arrives");
                        Check(bar.Visibility==Visibility.Visible && ((Button)v.Window.FindName("Retry")).Visibility==Visibility.Collapsed,
                            "show discovery progress without premature reconnect warning");
                        Check(Spinners(v,"Start","Empty","Connection"),"show discovery spinners");
                        Await(()=>log.Any(x=>x.Contains("Presentation.FullName") && x.Contains("waiting elapsedMs=")) &&
                            !detail.Text.EndsWith(" 0초"),"independent discovery heartbeat and elapsed time");
                        Render(v,"discovery-ko",853,392);
                        Click(v,"UiLang");
                        Check(detail.Text.Contains("Reading file path") && detail.Text.Contains("1 / 1") &&
                            Spinners(v,"Start","Empty","Connection"),"localize discovery during blocked call");
                        Render(v,"discovery-en",1000,540);
                        release.Set();
                        Await(()=>v.Model.Target!=null && !bridge.Discovery.Active,"finish discovery and select document");
                        Check(bar.Visibility==Visibility.Collapsed && !detail.Text.Contains("Reading file path"),
                            "clear discovery progress on selection");
                        Check(!log.Any(x=>x.Contains("Application.Version")),"no version query during discovery");
                        foreach(string name in new[]{"GetActiveObject","Application.Presentations",
                            "Presentations.Count","Presentations.Item","Presentation.Name","Presentation.FullName"}) {
                            var calls=log.Where(x=>x.Contains("operation="+name+" ")).ToList();
                            Check(calls.First().EndsWith("begin") && calls.Last().Contains("end durationMs="),
                                "separate timing for "+name);
                        }
                        return !log.Any(x=>x.Contains("Private-MasterPPT") || x.Contains("private-folder"));
                    } finally {release.Set();v.Window.Close();}
                }
            }
        }
        static bool StartupCards()
        {
            string file=typeof(Tests).Assembly.Location;
            string path=@"C:\one\예배 MasterPPT.pptx";
            string other=@"D:\two\예배 MasterPPT.pptx";
            string caption="예배 MasterPPT.pptx - PowerPoint";
            Check(string.Equals(StartupPreview.Candidate(caption,new[]{path,path.ToUpperInvariant()}),path,StringComparison.OrdinalIgnoreCase) &&
                StartupPreview.Candidate("예배 MasterPPT - PowerPoint",new[]{path})==path,"match window name with or without extension");
            Check(StartupPreview.Candidate(null,new[]{path})==null &&
                StartupPreview.Candidate(caption,new[]{path,other})==null &&
                StartupPreview.Candidate("예배 MasterPPT - next.pptx - PowerPoint",new[]{path})==null &&
                StartupPreview.Candidate("Other MasterPPT.pptx - PowerPoint",new[]{path})==null &&
                StartupPreview.Candidate(caption,new[]{@"\\server\share\예배 MasterPPT.pptx"})==null,
                "require a unique local presentation matching the open window");
            var pages=new List<Slide>{SampleSlide(1),SampleSlide(2)};
            string copy=Path.Combine(work,"test-preview-change.dat");
            File.WriteAllText(copy,"a");
            var changed=new StartupPreview(new FileInfo(copy),pages);
            File.AppendAllText(copy,"b");
            Check(!changed.Current(copy),"reject changed file");
            var preview=new StartupPreview(new FileInfo(file),pages);
            var target=new Document{Key=1,Name="MasterPPT.pptx",Path=file};
            var v=new MainWindow(new Preferences(),false);
            try {
                Check(Spinners(v),"no spinner on idle disabled buttons");
                v.ShowEarly(preview);
                Check(Spinners(v,"Start","Live","Connection"),"checking preview locks F5 and shows spinners");
                var start=(Button)v.Window.FindName("StartStop");
                var search=(TextBox)v.Window.FindName("Search");
                Check(v.Model.Target==null && !start.IsEnabled && v.Model.Make(ActionKind.Start)==null &&
                    ((ListBox)v.Window.FindName("Board")).Items.Count>0,"cards before discovery with control locked");
                Render(v,"early-preview",960,540);
                search.Text="한글";Click(v,"SearchGo");
                v.Choose(pages[1]);
                v.ShowDocuments(new List<Document>{target});
                Check(!start.IsEnabled && Spinners(v,"Start","Live","Connection") && v.Model.FocusNumber==2 && v.Model.Query=="한글","keep preview and search while verifying");
                v.LoadPages(1,pages);
                Check(start.IsEnabled && Spinners(v) && v.Model.FocusNumber==2 && search.Text=="한글" && !v.Model.Previewing,
                    "unlock after confirmation without losing search or focus");
                v.ShowEarly(null);
                Check(v.Model.Deck.Slides.Count==2,"ignore late preview callback");
            } finally {v.Window.Close();}
            v=new MainWindow(new Preferences(),false);
            try {
                v.ShowEarly(preview);
                v.ShowDocuments(new List<Document>{new Document{Key=2,Name=target.Name,Path=other}});
                Check(v.Model.Target.Key==2 && v.Model.Deck.Slides.Count==0 && !v.Model.Previewing,
                    "discard mismatched startup file even for same name");
            } finally {v.Window.Close();}
            var doc=new {Name=target.Name,FullName=file,Saved=-1,Slides=new OneBased(new {SlideID=301},new {SlideID=302})};
            var host=new {Version="16.0",Presentations=new OneBased(doc),SlideShowWindows=new OneBased()};
            int reads=0,loads=0,key=0;
            using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,()=>host,
                (p,t)=>{Interlocked.Increment(ref reads);return pages;})) {
                bridge.Documents+=items=>key=items[0].Key;
                bridge.Loaded+=(k,slides)=>loads++;
                Await(()=>key>0,"discover preloaded file");
                bridge.SelectWithPreview(key,preview);
                Await(()=>loads==1,"promote matching saved copy");
                Check(reads==0,"avoid duplicate ZIP read");
                bridge.SelectWithPreview(key,new StartupPreview(new FileInfo(Path.Combine(work,"early-preview.png")),pages));
                Await(()=>loads==2,"reject unrelated preload");
                Check(reads==1,"read actual file when paths differ");
                bridge.Refresh();
                Await(()=>loads==3,"refresh reads file again");
                return reads==2;
            }
        }
        internal sealed class VersionHost
        {
            public string Value;
            public int Reads;
            public volatile bool Disconnected;
            public ManualResetEventSlim Release;
            public OneBased Files;
            public OneBased Presentations {
                get {
                    if(Disconnected)throw new COMException("disconnected",unchecked((int)0x80010108));
                    return Files;
                }
            }
            public OneBased SlideShowWindows {get {return new OneBased();}}
            public string Version {
                get {
                    Interlocked.Increment(ref Reads);
                    if(Release!=null && !Release.Wait(5000))throw new TimeoutException();
                    return Value;
                }
            }
        }
        static bool DeferredVersion()
        {
            var file=typeof(Tests).Assembly.Location;
            var a=new {Name="MasterPPT.pptx",FullName=file,Saved=-1,Slides=new OneBased(new {SlideID=301})};
            var b=new {Name="B.pptx",FullName=file,Saved=-1,Slides=a.Slides};
            var log=new System.Collections.Concurrent.ConcurrentQueue<string>();
            using(var release=new ManualResetEventSlim()) {
                var first=new VersionHost{Value="16.0",Files=new OneBased(a),Release=release};
                var second=new VersionHost{Value="14.0",Files=new OneBased(b)};
                int connections=0,loads=0;
                var docs=new List<Document>();
                var versions=new List<string>();
                LoadTrace trace=null;
                using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,
                    ()=>++connections==1?first:second,(path,token)=>new List<Slide>{SampleSlide(1)},log.Enqueue)) {
                    try {
                        bridge.Documents+=items=>docs=items;
                        bridge.Loading+=(key,t)=>trace=t;
                        bridge.Loaded+=(key,pages)=>loads++;
                        bridge.VersionKnown+=versions.Add;
                        Await(()=>docs.Count==1,"list arrives without version");
                        Check(first.Reads==0 && string.IsNullOrEmpty(docs[0].Version),"no eager version");
                        bridge.Select(docs[0].Key);
                        Await(()=>Volatile.Read(ref first.Reads)==1,"deferred version starts");
                        Check(loads==1 && !trace.Active && versions.Count==0,"layout complete while version getter blocked");
                        release.Set();
                        Await(()=>versions.SequenceEqual(new[]{"16.0"}),"publish deferred version");
                        first.Files=new OneBased(a,b);
                        bridge.Refresh();
                        Await(()=>loads==2 && docs.Count==2 && docs.All(d=>d.Version=="16.0"),"cached version on refreshed list");
                        bridge.Select(docs[1].Key);
                        Await(()=>loads==3 && !trace.Active,"same application, new document");
                        Pump(200);
                        Check(first.Reads==1,"refresh and selection reuse version");
                        first.Disconnected=true;
                        bridge.Refresh();bridge.Refresh();
                        Await(()=>docs.Count==0,"old connection released");
                        bridge.Refresh();
                        Await(()=>docs.Count==1 && docs[0].Name==b.Name,"new PowerPoint instance");
                        Check(string.IsNullOrEmpty(docs[0].Version) && second.Reads==0,"no cached version from old instance");
                        bridge.Select(docs[0].Key);
                        Await(()=>versions.SequenceEqual(new[]{"16.0","14.0"}),"read replacement version");
                        return first.Reads==1 && second.Reads==1 &&
                            log.Count(x=>x.Contains("Application.Version end durationMs="))==2;
                    } finally {release.Set();}
                }
            }
        }
        internal sealed class LoadingShow
        {
            public SelectionHost Host;
            public OneBased Slides;
            public int State {get;set;}
            public int Index=1;
            public int Steps,PendingReads;
            int direction;
            public object Slide {
                get {
                    if(PendingReads>0) {
                        PendingReads--;
                        if(PendingReads==1)throw new COMException("transition",unchecked((int)0x80010001));
                        if(PendingReads==0)Index+=direction;
                    }
                    return Slides[Index];
                }
            }
            public void Next() {Steps++;direction=1;PendingReads=3;}
            public void Previous() {Steps++;direction=-1;PendingReads=3;}
            public void GotoSlide(int n,int reset) {Index=n;State=1;}
            public void Exit() {Host.SlideShowWindows=new OneBased();}
        }
        internal sealed class PausedTable
        {
            public ManualResetEventSlim Entered,Resume;
            public LoadingShow View;
            public bool MovedBetweenCells;
            public OneBased Rows {get {return new OneBased(1);}}
            public OneBased Columns {get {return new OneBased(1,2);}}
            public object Cell(int row,int column)
            {
                if(column==1) {
                    Entered.Set();
                    if(!Resume.Wait(5000))throw new TimeoutException();
                } else MovedBetweenCells=View.Steps==1;
                return new {Shape=new {TextFrame=new {TextRange=new {Text="cell"+column}}}};
            }
        }
        static bool PlaybackDuringScan()
        {
            using(var entered=new ManualResetEventSlim())
            using(var resume=new ManualResetEventSlim()) {
                var host=new SelectionHost();
                var view=new LoadingShow{Host=host,State=1};
                var table=new PausedTable{Entered=entered,Resume=resume,View=view};
                var first=new {SlideID=301,SlideIndex=1,Tags=new OneBased(),
                    Shapes=new OneBased(new {Id=1,Type=19,HasTable=-1,Table=table})};
                var second=new {SlideID=302,SlideIndex=2,Tags=new OneBased(),Shapes=new OneBased()};
                view.Slides=new OneBased(first,second);
                var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,Saved=0,
                    Slides=view.Slides,Windows=new OneBased(),SectionProperties=new OneBased()};
                host.Presentations=new OneBased(doc);
                host.SlideShowWindows=new OneBased(new {Presentation=doc,View=view});
                using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,()=>host,
                    (path,token)=>new List<Slide>{SampleSlide(1),SampleSlide(2)})) {
                    var model=new OperatorModel(new Preferences());
                    Slide updated=null;
                    bridge.Documents+=items=>{model.Reset(items.Single());bridge.Select(model.Target.Key);};
                    bridge.Playback+=(key,state)=>model.Confirm(state);
                    bridge.Changed+=(key,page)=>{if(page.Number==1 && updated==null)updated=page;};
                    try {
                        Await(()=>entered.IsSet && model.Live.Index==1,"scan entered first cell");
                        bridge.Prioritize(2);
                        bridge.Command(model.Step(1));
                        resume.Set();
                        Await(()=>updated!=null && model.Live.Index==2,"confirmed move and resumed table scan");
                        return table.MovedBetweenCells && view.Steps==1 && updated.SearchText=="cell1\ncell2";
                    } finally {resume.Set();}
                }
            }
        }
        static bool MergeShowReads()
        {
            using(var entered=new ManualResetEventSlim())
            using(var resume=new ManualResetEventSlim()) {
                var host=new SelectionHost();
                var view=new LoadingShow{Host=host,State=1};
                var table=new PausedTable{Entered=entered,Resume=resume,View=view};
                var slides=Enumerable.Range(1,4).Select(n=>new {
                    SlideID=300+n,SlideIndex=n,Tags=new OneBased(),
                    Shapes=n==1 ? new OneBased(new {Id=1,Type=19,HasTable=-1,Table=table}) : new OneBased()
                }).ToArray();
                view.Slides=new OneBased(slides);
                var doc=new MasterDocument{Saved=0,Slides=view.Slides,Windows=new OneBased(new Editor{ViewType=2})};
                host.Presentations=new OneBased(doc);
                host.SlideShowWindows=new OneBased(new {Presentation=doc,View=view});
                using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,()=>host,
                    (path,token)=>Enumerable.Range(1,4).Select(SampleSlide).ToList())) {
                    int document=0,session=0;
                    var shown=new List<int>();
                    var changed=new List<int>();
                    bridge.Documents+=items=>{document=items.Single().Key;bridge.Select(document);};
                    bridge.Playback+=(key,state)=>{session=state.Session;shown.Add(state.Index);};
                    bridge.Changed+=(key,page)=>changed.Add(page.Number);
                    try {
                        Await(()=>entered.IsSet && session!=0,"first live read in progress");
                        // Queue moves during the table read. The explicit request for
                        // slide 3 must survive even after the show reaches slide 4.
                        for(int n=2;n<=4;n++) {
                            bridge.Command(new Request{Document=document,Session=session,Kind=ActionKind.Move,
                                Id=300+n,ExpectedNumber=n});
                            if(n==3)bridge.Prioritize(n);
                        }
                        resume.Set();
                        Await(()=>changed.Contains(4),"latest slide checked after nested moves");
                        Check(shown.SequenceEqual(new[]{1,2,3,4}),"all three moves reach the show");
                        return changed.SequenceEqual(new[]{1,3,4});
                    } finally {resume.Set();}
                }
            }
        }
        static bool LiveDuringLoad()
        {
            var slides=new OneBased(new {SlideID=301,SlideIndex=1},new {SlideID=302,SlideIndex=2});
            var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,Slides=slides,Saved=-1};
            var host=new SelectionHost{Presentations=new OneBased(doc)};
            var view=new LoadingShow{Host=host,Slides=slides,State=1};
            host.SlideShowWindows=new OneBased(new {Presentation=doc,View=view});
            var v=new MainWindow(new Preferences(),false);
            var m=v.Model;
            Func<string,bool> enabled=name=>((Button)v.Window.FindName(name)).IsEnabled;
            int reads=0,canceled=0,loads=0;
            using(var release=new ManualResetEventSlim())
            using(var bridge=new PowerPointBridge(v.Window.Dispatcher,()=>host,(path,token)=>{
                Interlocked.Increment(ref reads);
                try {release.Wait(token);}
                catch(OperationCanceledException) {
                    Interlocked.Increment(ref canceled);
                    // Simulate a late result from the superseded reader.
                    return new List<Slide>{SampleSlide(2),SampleSlide(1)};
                }
                return new List<Slide>{SampleSlide(1),SampleSlide(2)};
            })) {
                try {
                    Document target=null;
                    LoadTrace trace=null;
                    bridge.Documents+=items=>target=items.SingleOrDefault();
                    bridge.Loading+=(key,t)=>{trace=t;v.ShowLoading(key,t);};
                    bridge.Playback+=v.ShowPlayback;
                    bridge.Loaded+=(key,pages)=>{loads++;v.LoadPages(key,pages);};
                    Await(()=>target!=null,"find presentation for slow load");
                    v.Select(target);
                    Check(!enabled("Next") && !enabled("StartStop"),"no controls before show confirmation");
                    bridge.Select(target.Key);
                    Await(()=>Volatile.Read(ref reads)==1 && m.Live.Index==1,"show reported before file read completes");
                    var first=trace;
                    var detail=(TextBlock)v.Window.FindName("EmptyDetail");
                    Await(()=>detail.Text.Contains("파일 읽는 중") && detail.Text.Contains("쇼를 제어"),
                        "file progress alongside live controls");
                    Check(m.Deck.Slides.Count==0 && enabled("Prev") && enabled("Next") &&
                        enabled("Black") && enabled("StartStop") && !enabled("SearchGo"),"live controls without cards");
                    Check(Spinners(v,"Empty","Connection"),"no spinner on active end show button");
                    Check(!((TextBlock)v.Window.FindName("Connection")).Text.Contains("0장") &&
                        ((Button)v.Window.FindName("Retry")).Visibility==Visibility.Collapsed,"no empty-deck warning during load");
                    bridge.Command(m.Step(1));Await(()=>m.Live.Index==2,"next while reading");
                    bridge.Command(m.Step(-1));Await(()=>m.Live.Index==1,"previous while reading");
                    Check(view.Steps==2 && view.PendingReads==0,"stale and rejected reads retry without repeating movement");
                    bridge.Command(m.Toggle());Await(()=>m.Live.Black,"black while reading");
                    Check(!enabled("Next") && enabled("Black") && enabled("StartStop") &&
                        m.Step(1)==null && m.CueId==0,"black cannot reveal an unverified slide");
                    bridge.Command(m.Toggle());Await(()=>!m.Live.Black && m.Live.Index==1,"restore while reading");
                    bridge.Refresh();
                    Await(()=>Volatile.Read(ref reads)==2 && Volatile.Read(ref canceled)==1,"refresh supersedes pending read");
                    Await(()=>!first.Active && trace!=first && trace.Active,"new progress replaces cancelled read");
                    Check(m.Live.Index==1 && enabled("StartStop") && loads==0,"refresh preserves live controls");
                    bridge.Command(m.Make(ActionKind.Stop));Await(()=>!m.Live.On,"exit while reading");
                    Check(!enabled("Next") && !enabled("Black") && !enabled("StartStop"),"controls follow show exit");
                    release.Set();
                    Await(()=>m.Deck.Slides.Count==2 && enabled("SearchGo"),"finish loading after exit");
                    Await(()=>!trace.Active,"trace stops after UI layout");
                    return enabled("Next") && enabled("StartStop") && !m.Live.On && loads==1 && m.Deck.At(1).Id==301;
                } finally {release.Set();v.Window.Close();}
            }
        }
        internal sealed class BusyPresentation
        {
            public string Name {get {return "MasterPPT.pptx";}}
            public string FullName {get {return typeof(Tests).Assembly.Location;}}
            public int Reject,MetadataReads;
            public ManualResetEventSlim FileStarted;
            public int Saved {
                get {
                    Interlocked.Increment(ref MetadataReads);
                    if(FileStarted!=null && !FileStarted.Wait(2000))throw new TimeoutException();
                    if(Interlocked.Exchange(ref Reject,0)==1)
                        throw new COMException("private.pptx",unchecked((int)0x80010001));
                    return 0;
                }
            }
            OneBased slides;
            public OneBased Slides {
                get {Interlocked.Increment(ref MetadataReads);return slides;}
                set {slides=value;}
            }
            public OneBased Windows {get {return new OneBased();}}
            public OneBased SectionProperties {get {return new OneBased();}}
        }
        internal sealed class DelayedSlide
        {
            public ManualResetEventSlim Release;
            public int SlideID {get {Release.Wait(6000);return 301;}}
        }
        static bool RetryLoad()
        {
            using(var started=new ManualResetEventSlim())
            using(var release=new ManualResetEventSlim()) {
                var doc=new BusyPresentation{FileStarted=started,Slides=new OneBased(new {SlideID=302},new DelayedSlide{Release=release})};
                var host=new SelectionHost{Presentations=new OneBased(doc),SlideShowWindows=new OneBased()};
                var v=new MainWindow(new Preferences(),false);
                int reads=0;
                using(var bridge=new PowerPointBridge(v.Window.Dispatcher,()=>host,(path,token)=>{
                    Interlocked.Increment(ref reads);
                    started.Set();
                    return new List<Slide>{SampleSlide(1),SampleSlide(2)};
                })) {
                    try {
                        int starts=0;
                        bool busy=false;
                        bridge.Documents+=v.ShowDocuments;
                        bridge.Notice+=(key,code)=>{if(code=="busy")busy=true;};
                        bridge.Loading+=(key,t)=>{starts++;v.ShowLoading(key,t);};
                        bridge.Preview+=v.ShowPreview;
                        bridge.Loaded+=v.LoadPages;
                        Await(()=>v.Model.Target!=null,"find document before busy response");
                        Check(Volatile.Read(ref doc.MetadataReads)==0,"single filename match before Slides or Saved");
                        Interlocked.Exchange(ref doc.Reject,1);
                        bridge.Select(v.Model.Target.Key);
                        var detail=(TextBlock)v.Window.FindName("Connection");
                        Await(()=>busy && detail.Text.Contains("1 / 2"),"retry Saved and report progress while SlideID blocks");
                        Check(Volatile.Read(ref reads)==1,"read file once across Saved retries");
                        Check(v.Model.Previewing && detail.Text.Contains("저장본") && v.Model.Deck.At(1).Id==301 &&
                            ((Button)v.Window.FindName("SearchGo")).IsEnabled,"show saved cards during blocked order read");
                        ((TextBox)v.Window.FindName("Search")).Text="choir";
                        Click(v,"SearchGo");
                        Check(((ListBox)v.Window.FindName("Nav")).Items.Count==2,"search before order is ready");
                        v.Choose(v.Model.Deck.At(2));
                        release.Set();
                        Await(()=>!v.Model.Previewing && v.Model.Deck.At(1).Id==302,"replace preview with live order");
                        return starts==1 && v.Model.FocusNumber==1 && v.Model.Query=="choir" &&
                            !detail.Text.Contains("저장본");
                    } finally {release.Set();v.Window.Close();}
                }
            }
        }
        static bool PreviewTargets()
        {
            var m=new OperatorModel(new Preferences());
            m.Reset(new Document{Key=3});
            var slides=new Deck(new[]{SampleSlide(1),SampleSlide(2)});
            m.Replace(slides,true);
            m.Choose(slides.At(2));
            var start=m.Make(ActionKind.Start);
            Check(start.Id==302 && start.ExpectedNumber==2,"preview start checks ID and position");
            m.Confirm(new LiveState{Session=1,SlideId=301,Index=1,State=1});
            var move=m.Choose(slides.At(2));
            Check(move.Id==302 && move.ExpectedNumber==2 && m.Step(1).Kind==ActionKind.Next,
                "preview clicks require matching position, live next remains native");
            m.Confirm(new LiveState{Session=1,SlideId=301,Index=1,State=3});
            Check(m.Step(1)==null && m.CueId==0,"no relative cue in unverified order");
            m.Choose(slides.At(2));
            var resume=m.Toggle();
            Check(resume.Id==302 && resume.ExpectedNumber==2,"preview cue checks ID and position on resume");
            m.Replace(new Deck(new[]{slides.At(2).At(1,"song",""),slides.At(1).At(2,"song","")}));
            return !m.Previewing && m.CueId==0 && m.Toggle().Id==301;
        }
        static bool LoadProgress()
        {
            var lines=new System.Collections.Concurrent.ConcurrentQueue<string>();
            var trace=new LoadTrace(lines.Enqueue);
            var v=new MainWindow(new Preferences(),false);
            try {
                v.Select(new Document{Key=1,Name="private.pptx"});
                v.ShowLoading(1,trace);
                trace.Operation="SlideID";
                trace.Order(1250,1975);
                var detail=(TextBlock)v.Window.FindName("EmptyDetail");
                Await(()=>detail.Text.Contains("슬라이드 순서 확인 중") && detail.Text.Contains("1250 / 1975"),
                    "timer reports completed IDs without further Office calls");
                Check(Spinners(v,"Start","Empty","Connection"),"spinners during slide order check");
                Click(v,"UiLang");
                Check(detail.Text.Contains("Checking slide order") && detail.Text.Contains("1250 / 1975"),"localize active load");
                Await(()=>lines.Any(s=>s.Contains("waiting phase=order operation=SlideID slides=1250/1975")) &&
                    !detail.Text.EndsWith(" 0 s"),"elapsed time and independent heartbeat");
                trace.Error(new COMException("private.pptx",unchecked((int)0x80010001)));
                trace.Step("sections");
                Await(()=>detail.Text.Contains("Checking sections"),"section progress");
                v.LoadPages(1,new List<Slide>{SampleSlide(1)});
                v.ShowLoading(1,trace);
                Check(((TextBlock)v.Window.FindName("Connection")).Text.Contains("Checking sections") &&
                    ((Button)v.Window.FindName("SearchGo")).IsEnabled && Spinners(v,"Connection"),"refresh progress keeps existing cards");
                v.Select(new Document{Key=2,Name="other.pptx"});
                v.ShowLoading(1,trace);
                Check(!detail.Text.Contains("Checking sections"),"old document progress ignored");
                trace.End("cancelled");
                int count=lines.Count;
                trace.Step("late result");trace.End("UI ready");
                return lines.Count==count && lines.Any(s=>s.Contains("COMException 0x80010001")) &&
                    lines.All(s=>!s.Contains("private.pptx")) && lines.Last().Contains("cancelled errors=1");
            } finally {trace.End("cancelled");v.Window.Close();}
        }
        static Slide SampleSlide(int i)
        {
            var s=new Slide{Id=300+i,Number=i,Section="여러 언어 예시\nSample multilingual title",SectionKey="song"};
            s.Lyrics[10]="한글 가사";s.Lyrics[11]="Hello from the choir";s.Lyrics[23]="مرحبا";
            s.SetSearchFields(s.Lyrics.Values);
            s.Tags["PART"]="C1";s.Tags["PART_PAGE"]="1";s.Tags["PART_TOTAL"]="1";s.Tags["OCCURRENCE"]=i.ToString();
            return s;
        }
        static bool ReadLanguageLayout(int count)
        {
            int[] legacy={10,11,12,13,14,18,19,21,22,23,31,32,33,41,44,53,55,47};
            var slots=count==53?Slot.All:legacy.Select(id=>Slot.All.Single(s=>s.Id==id))
                .Concat(Slot.All.Where(s=>s.Id==20 && count==19)).ToArray();
            var names=slots.Select(s=>s.English).Concat(new[]{"Title"}).ToArray();
            var prompts=names.Select(n=>(object)new {Type=14,PlaceholderFormat=new {Type=n=="Title"?3:2},
                TextFrame=new {TextRange=new {Text=n}}}).ToList();
            if(count==53) {
                prompts.Insert(50,new {Type=17});
                prompts.Insert(51,new {Type=17});
            }
            var shapes=names.Select((n,i)=>(object)new {Id=100+i,Type=14,PlaceholderFormat=new {Type=2},
                HasTable=0,HasTextFrame=-1,TextFrame=new {TextRange=new {Text=n=="Vietnamese"?"O\u031b":n}}}).ToArray();
            var page=new {Tags=new OneBased(),Shapes=new OneBased(shapes),
                CustomLayout=new {Name="Master",Index=1,Shapes=new OneBased(prompts.ToArray())}};
            var slide=new OfficeReader().Read(page,1,1,null);
            return slide.Lyrics.Count==count && slots.All(s=>slide.Lyric(s.Id)==(s.Id==18?"Ơ":s.English));
        }
        static bool InFrame(Grid root,FrameworkElement e)
        {
            if(e.Visibility!=Visibility.Visible || e.ActualWidth<8 || e.ActualHeight<8)return false;
            Rect b=e.TransformToAncestor(root).TransformBounds(new Rect(e.RenderSize));
            for(DependencyObject node=e;node!=root;node=VisualTreeHelper.GetParent(node)) {
                var item=(FrameworkElement)node;
                var clip=VisualTreeHelper.GetClip(item);
                if(clip==null)continue;
                var bounds=item.TransformToAncestor(root).TransformBounds(clip.Bounds);
                bounds.Inflate(2,2);
                if(!bounds.Contains(b))return false;
            }
            return b.Left>=-1 && b.Top>=-1 && b.Right<=root.ActualWidth+1 && b.Bottom<=root.ActualHeight+1;
        }
        static bool Layout(int width,int height,bool english)
        {
            var v=new MainWindow(new Preferences{English=english,Language=english?23:10},false);
            try {
                // Deliberately skip Pretendard for one series. No system fonts or DPI settings are changed.
                if(english)v.Window.FontFamily=new FontFamily("Segoe UI, Malgun Gothic");
                var doc=new Document{Key=1,Name="테스트 파일 ★ multilingual and long file name.pptx",Path="Test",Version="16.0"};
                var picker=(ComboBox)v.Window.FindName("Documents");
                picker.ItemsSource=new[]{doc};picker.SelectedIndex=0;
                var slides=Enumerable.Range(1,6).Select(SampleSlide).ToList();
                slides[0].SearchText="";slides[0].Lyrics.Clear();slides[0].Tags.Clear();slides[0].Tags["SLIDE_TYPE"]="BLANK";
                v.LoadPages(1,slides);
                v.ShowPlayback(1,new LiveState{Session=4,SlideId=303,Index=3,State=3});
                v.Choose(slides[4]);
                var root=(Grid)v.Window.Content;
                root.Width=width;root.Height=height;
                for(int i=0;i<3;i++) {
                    root.Measure(new Size(width,height));root.Arrange(new Rect(0,0,width,height));root.UpdateLayout();
                    Pump(i==0?120:12);
                }
                var issues=new List<string>();
                if(v.Window.MinWidth>width || v.Window.MinHeight>height)issues.Add("window minimum");
                foreach(var name in new[]{"Documents","StartStop","Search","SearchGo","UiLang","SidebarSplitter","Black","Next","Prev",
                    "Add","First","Opening","LanguageLabel","LanguageMenu","ZoomIn","ZoomOut","CancelCue","ReturnLive","Board","LiveBox"}) {
                    if(!InFrame(root,(FrameworkElement)v.Window.FindName(name)))issues.Add(name);
                }
                var board=(ListBox)v.Window.FindName("Board");
                var cards=Descendants<Button>(board).Where(b=>b.Tag is Card).Take(5).ToList();
                if(cards.Count!=5 || cards.Any(b=>!InFrame(root,b)))issues.Add("first row");
                if(english && !cards.Any(b=>((Card)b.Tag).Typeface.Direction==FlowDirection.RightToLeft))issues.Add("RTL");
                if(width==853 || width==1000) Render(v,"screen-"+width+(english?"-en":"-ko"),width,height);
                if(issues.Count>0)Console.WriteLine("Layout: "+string.Join(", ",issues));
                return issues.Count==0;
            } finally {v.Window.Close();}
        }
        static bool LockedSettings()
        {
            var path=Path.Combine(work,"설정 ★ "+Guid.NewGuid().ToString("N")+".json");
            try {
                JsonFile.Write(path,new Preferences{Columns=6});
                bool rejected=false;
                using(File.Open(path,FileMode.Open,FileAccess.Read,FileShare.None)) {
                    try { JsonFile.Write(path,new Preferences{Columns=7}); }
                    catch(IOException) {rejected=true;}
                    catch(UnauthorizedAccessException) {rejected=true;}
                }
                return rejected && JsonFile.Read<Preferences>(path).Columns==6 &&
                    Directory.GetFiles(work,Path.GetFileName(path)+".*.tmp").Length==0;
            } finally {if(File.Exists(path))File.Delete(path);}
        }
        static void Compatibility()
        {
            Edge("Office layouts with 18, 19 and 53 languages, NFC",()=>new[]{18,19,53}.All(ReadLanguageLayout));
            var current=Thread.CurrentThread.CurrentCulture;
            var ui=Thread.CurrentThread.CurrentUICulture;
            try {
                foreach(string name in new[]{"ko-KR","en-US","zh-CN","ja-JP","de-DE","tr-TR","ar-SA"}) {
                    var local=CultureInfo.GetCultureInfo(name);
                    Thread.CurrentThread.CurrentCulture=Thread.CurrentThread.CurrentUICulture=local;
                    Edge("culture "+name,()=>{
                        var deck=new Deck(new[]{SampleSlide(1)});
                        var model=new OperatorModel(new Preferences{Language=23});
                        model.Replace(deck);
                        return Words.Number("0042")==42 && model.Caption(deck.At(1))=="مرحبا" &&
                            deck.Search("CHOIR").Any() && deck.Search("한글 가사").Any() && deck.At(1).PartStart;
                    });
                }
            } finally {Thread.CurrentThread.CurrentCulture=current;Thread.CurrentThread.CurrentUICulture=ui;}
            Edge("locked settings on Unicode path preserve prior values",LockedSettings);
            Edge("sidebar resizing, preferences and live state",Sidebar);
            Edge("models Office busy HRESULTs",()=>OfficeReader.IsBusy(new COMException("",unchecked((int)0x80010001))) &&
                OfficeReader.IsBusy(new COMException("",unchecked((int)0x8001010A))) &&
                !OfficeReader.IsBusy(new COMException("",unchecked((int)0x80070005))));
            Edge("application starts later",()=>{LateOffice();return true;});
            Edge("first discovery timing, privacy and responsive UI",DiscoveryProgress);
            Edge("preload before PowerPoint discovery and verify before control",StartupCards);
            Edge("defer and cache version per Office connection",DeferredVersion);
            Edge("control a running show during initial file read",LiveDuringLoad);
            Edge("playback between cells preserves the complete slide",PlaybackDuringScan);
            Edge("only pending live reads merge, explicit priority survives",MergeShowReads);
            Edge("master placement and mixed edits",MasterPlacement);
            Edge("dirty order changes and stale move protection",DirtyOrder);
            Edge("slow F5 after master edit, deduplication and cancellation",SlowStart);
            Edge("first and selected start paths preserve the target and range",StartPaths);
            Edge("load progress, heartbeat, errors and cancellation",LoadProgress);
            Edge("retry an initial PowerPoint busy response",RetryLoad);
            Edge("protect preview targets when live slides moved",PreviewTargets);
            foreach(var version in new[]{"14.0","15.0","16.0"})
                Edge("simulated version "+version,()=>{SimulateOffice(version,false);return true;});
            Edge("isolate access denied in one document",()=>{SimulateOffice("16.0",true);return true;});
            // Client areas in logical pixels. These are not physical monitor tests.
            foreach(bool english in new[]{false,true}) {
                foreach(var r in new[]{new Size(1600,900),new Size(1366,680),new Size(1280,632),
                       new Size(1093,526),new Size(1024,680),new Size(1000,540),new Size(960,452),
                       new Size(911,424),new Size(853,392)}) {
                    Edge("layout "+r.Width+"x"+r.Height+(english?" EN fallback":" KO"),
                         ()=>Layout((int)r.Width,(int)r.Height,english));
                }
            }
            Console.WriteLine("Compatibility scenarios "+(runs-errors)+"/"+runs);
            if(errors!=0)throw new Exception(errors+" compatibility scenarios failed");
        }
    }
}
