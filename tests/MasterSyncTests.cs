using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Input;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        internal sealed class MasterDocument
        {
            public string Name {get {return "MasterPPT.pptx";}}
            public string FullName {get {return typeof(Tests).Assembly.Location;}}
            public volatile int Saved=-1;
            public OneBased Slides,Windows,SectionProperties=new OneBased();
        }
        internal sealed class Editor
        {
            public volatile int ViewType=9;
            public object View;
        }
        internal sealed class LyricText
        {
            string value;
            public int Reads;
            public string Text {
                get {Interlocked.Increment(ref Reads);return Volatile.Read(ref value);}
                set {Volatile.Write(ref this.value,value);}
            }
        }
        internal sealed class StartEditor
        {
            public object Presentation,Slide;
            public StartEditor View {get {return this;}}
            public volatile int ViewType=9;
            public int Activations,Moves;
            public void Activate() {Activations++;}
            public void GotoSlide(int number) {Moves++;Slide=((dynamic)Presentation).Slides[number];}
        }
        internal sealed class StartSlide
        {
            public int SlideID,SlideIndex;
            public StartEditor Editor;
            public object SlideShowTransition;
            public OneBased Tags=new OneBased(),Shapes=new OneBased();
            public void Select() {Editor.Moves++;Editor.Slide=this;}
        }
        internal sealed class StartSettings
        {
            public volatile int RangeType=1,StartingSlide=1,EndingSlide=2,Runs;
            public void Run() {Runs++;}
        }
        internal sealed class StartBars
        {
            public ManualResetEventSlim Release;
            public volatile int Checks,Starts;
            public bool GetEnabledMso(string command)
            {
                Checks++;
                return command=="SlideShowFromCurrent" && Release.Wait(6000);
            }
            public void ExecuteMso(string command) {Starts++;}
        }
        static bool StartPaths()
        {
            var editor=new StartEditor();
            var slides=Enumerable.Range(1,2).Select(n=>new StartSlide{SlideID=300+n,SlideIndex=n,
                SlideShowTransition=new {Hidden=0},Editor=editor}).ToArray();
            editor.Slide=slides[1];
            var settings=new StartSettings();
            var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,Saved=-1,
                Slides=new OneBased(slides),Windows=new OneBased(editor),SlideShowSettings=settings};
            editor.Presentation=doc;
            using(var release=new ManualResetEventSlim(true)) {
                var bars=new StartBars{Release=release};
                var host=new {Version="16.0",Presentations=new OneBased(doc),SlideShowWindows=new OneBased(),
                    CommandBars=bars,ActiveWindow=editor};
                using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>host,(path,token)=>
                    slides.Select(s=>new Slide{Id=s.SlideID,Number=s.SlideIndex}).ToList())) {
                    int key=0,done=0;
                    var notices=new List<string>();
                    bridge.Documents+=items=>{key=items.Single().Key;bridge.Select(key);};
                    bridge.Notice+=(k,code)=>{notices.Add(code);if(code=="startDone")done++;};
                    Await(()=>bridge.CanUpdate,"ready before starting");
                    Action<int,int> start=(number,id)=>{
                        int previous=done;
                        bridge.Command(new Request{Document=key,Kind=ActionKind.Start,Id=id,ExpectedNumber=number});
                        Await(()=>done>previous,"start completed");
                    };
                    start(1,301);
                    Check(settings.Runs==1 && bars.Starts==0 && editor.Activations==0 && editor.Moves==0 &&
                        editor.Slide==slides[1],"visible first slide starts without moving the editor");
                    settings.RangeType=2;settings.StartingSlide=2;
                    start(1,301);
                    Check(notices.Contains("outsideShow") && settings.Runs==1 && editor.Moves==0,"changed show range enforced");
                    start(2,302);
                    Check(bars.Starts==1 && settings.Runs==1 && editor.Activations==0 && editor.Moves==1 && editor.Slide==slides[1],
                        "selected start uses the active target and preserves the range");
                    settings.RangeType=1;
                    start(1,302);
                    return notices.Contains("stale") && settings.Runs==1 && bars.Starts==1;
                }
            }
        }
        static bool SlowStart()
        {
            var editor=new StartEditor();
            var slides=Enumerable.Range(1,2).Select(n=>new StartSlide{SlideID=300+n,SlideIndex=n,
                SlideShowTransition=new {Hidden=-1},Editor=editor}).ToArray();
            editor.Slide=slides[0];
            var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,Saved=-1,
                Slides=new OneBased(slides),Windows=new OneBased(editor),SlideShowSettings=new {RangeType=1}};
            editor.Presentation=doc;
            using(var release=new ManualResetEventSlim()) {
                var bars=new StartBars{Release=release};
                var host=new {Version="16.0",Presentations=new OneBased(doc),SlideShowWindows=new OneBased(),
                    CommandBars=bars,ActiveWindow=editor};
                PowerPointBridge bridge=null;
                var v=new MainWindow(new Preferences{DisableUpdateChecks=true},true,
                    d=>bridge=new PowerPointBridge(d,()=>host,(path,token)=>
                        slides.Select(s=>new Slide{Id=s.SlideID,Number=s.SlideIndex}).ToList()));
                try {
                    v.Window.ShowActivated=false;
                    v.Window.ShowInTaskbar=false;
                    v.Window.Opacity=0;
                    v.Window.Show();
                    int finished=0;
                    bridge.Notice+=(k,code)=>{if(code=="startDone")finished++;};
                    Await(()=>bridge.CanUpdate && v.Model.Deck.Slides.Count==2,"ready before slow F5");
                    editor.ViewType=2;
                    KeyPress(v,Key.F5);
                    Await(()=>finished==1,"master view blocks start");
                    Check(bars.Checks==0 && bars.Starts==0,"no start while editing master");
                    editor.ViewType=9;
                    KeyPress(v,Key.F5);
                    Await(()=>bars.Checks==1,"PowerPoint checking start");
                    var spinner=(System.Windows.Shapes.Path)v.Window.FindName("StartSpinner");
                    Await(()=>spinner.IsVisible && spinner.RenderTransform.HasAnimatedProperties,
                        "pending F5 animates the visible start spinner");
                    Check(Spinners(v,"Start","Connection") && ((System.Windows.Controls.Button)v.Window.FindName("StartStop")).IsEnabled,
                        "show progress without disabling cancellation");
                    var step=new Request{Kind=ActionKind.Next};
                    Pump(1200);
                    v.ShowAbout();
                    Check(v.UpdateHint.Contains("쇼 시작") && !v.InstallButton.IsEnabled,"show pending start in About and block installation");
                    v.Window.OwnedWindows.Cast<System.Windows.Window>().Single().Close();
                    KeyPress(v,Key.F5);
                    Check(step.Expired && bridge.PendingStart!=null && !bridge.PendingStart.Expired &&
                        !bridge.CanUpdate,"only the pending start survives the live command deadline");
                    release.Set();
                    Await(()=>finished==2 && bridge.CanUpdate,"start completes and idle is confirmed again");
                    Check(Spinners(v),"start completion clears spinners");
                    Check(bars.Starts==1 && bars.Checks==1,"single dispatch despite repeated F5");
                    for(int i=0;i<3;i++) {
                        release.Reset();
                        KeyPress(v,Key.F5);
                        Await(()=>bars.Checks==i+2,"pause start before dispatch");
                        if(i==0)KeyPress(v,Key.Escape);
                        else if(i==1)v.Choose(v.Model.Deck.At(2));
                        else Click(v,"StartStop");
                        Check(bridge.PendingStart==null && Spinners(v),"cancel and clear spinners while PowerPoint is blocked");
                        release.Set();
                        Await(()=>finished==i+3,"cancelled command returned");
                    }
                    return bars.Starts==1;
                } finally {release.Set();v.Window.Close();}
            }
        }
        static bool MasterPlacement()
        {
            var lines=Enumerable.Range(1,6).Select(n=>new LyricText{Text="original"+n}).ToArray();
            var slides=lines.Select((line,i)=>new {SlideID=301+i,SlideIndex=i+1,
                Tags=new OneBased(),Shapes=new OneBased(new {Id=41,Type=14,PlaceholderFormat=new {Type=2},
                    TextFrame=new {TextRange=line}})}).ToArray();
            var window=new Editor{View=new {Slide=slides[5]}};
            var doc=new MasterDocument{Slides=new OneBased(slides),Windows=new OneBased(window)};
            var host=new SelectionHost{Presentations=new OneBased(doc),SlideShowWindows=new OneBased()};
            var disk=slides.Select(s=>new Slide{Id=s.SlideID,Number=s.SlideIndex,
                SearchText="original"+s.SlideIndex,ShapeSlots={{41,10}},Lyrics={{10,"original"+s.SlideIndex}}}).ToList();
            using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>host,(file,token)=>disk)) {
                var notices=new List<string>();
                var pages=new List<Slide>();
                int loads=0;
                bridge.Documents+=items=>bridge.Select(items.Single().Key);
                bridge.Loaded+=(key,items)=>{pages=items;loads++;};
                bridge.Changed+=(key,page)=>pages[page.Number-1]=page;
                bridge.Notice+=(key,state)=>notices.Add(state);
                Await(()=>notices.Contains("ready"),"clean baseline");
                window.ViewType=2;doc.Saved=0;
                Await(()=>notices.Contains("master"),"pause editor reads in master view");
                lines[1].Text="unselected";
                lines[5].Text="beforeExit";
                window.ViewType=9;
                Await(()=>notices.Contains("dirty") && pages[5].Lyric(10)=="beforeExit","check editor after master exit");
                lines[5].Text="afterExit";
                Await(()=>pages[5].Lyric(10)=="afterExit","active edit while already dirty");
                lines[5].Text="lastEdit";
                window.View=new {Slide=slides[3]};
                lines[3].Text="current";
                bridge.SetHelperActive(true);
                Await(()=>pages[5].Lyric(10)=="lastEdit" && pages[3].Lyric(10)=="current","last and current edit on focus");
                int reads=lines.Sum(line=>line.Reads);
                Pump(1450);
                Check(lines.Sum(line=>line.Reads)==reads && !notices.Contains("sync") &&
                    bridge.Progress==null && loads==1 && pages[1].Lyric(10)=="original2","no idle reads or background sync");
                lines[0].Text="explicit";
                bridge.Prioritize(1);
                bridge.Prioritize(1);
                Await(()=>pages[0].Lyric(10)=="explicit","read selected slide once");
                Check(lines[0].Reads==1,"merge duplicate selection");
                bool showing=false;
                bridge.Playback+=(key,state)=>showing=state.On;
                lines[2].Text="live";
                host.SlideShowWindows=new OneBased(new {Presentation=doc,View=new {State=1,Slide=slides[2]}});
                Await(()=>showing && pages[2].Lyric(10)=="live","external show updates live slide");
                host.SlideShowWindows=new OneBased();
                Await(()=>!showing,"detect show exit");
                bridge.SetHelperActive(false);
                notices.Clear();window.ViewType=2;
                Await(()=>notices.Contains("master"),"second master edit before saving");
                window.ViewType=9;
                Await(()=>notices.Contains("dirty"),"second master edit still skips sync");
                bridge.SetHelperActive(true);
                bridge.Refresh();
                Await(()=>loads==2 && bridge.Progress!=null && !bridge.Progress.Ordering,"manual refresh forces content pass");
                Await(()=>pages[1].Lyric(10)=="unselected" && notices.Last()=="dirty" && bridge.Progress==null,
                    "refresh covers unselected slides and finishes");
                reads=lines.Sum(line=>line.Reads);
                Pump(1100);
                Check(lines.Sum(line=>line.Reads)==reads && !new Deck(pages).Search("original2").Any() &&
                    new Deck(pages).Search("unselected").Count()==1,"no restart after full pass, search updated");
                doc.Saved=-1;
                Await(()=>loads==3 && notices.Last()=="ready" && pages[1].Lyric(10)=="original2","save reloads disk");
            }
            return true;
        }

        static bool DirtyOrder()
        {
            var a=new StartSlide{SlideID=301,SlideIndex=1};
            var b=new StartSlide{SlideID=302,SlideIndex=2};
            var doc=new MasterDocument{Saved=0,Slides=new OneBased(a,b),Windows=new OneBased()};
            var host=new SelectionHost{Presentations=new OneBased(doc),SlideShowWindows=new OneBased()};
            using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>host,(file,token)=>
                new List<Slide>{SampleSlide(1),SampleSlide(2)})) {
                var model=new OperatorModel(new Preferences());
                int loads=0,stale=0;
                bridge.SetHelperActive(true);
                bridge.Documents+=items=>{model.Reset(items.Single());bridge.Select(model.Target.Key);};
                bridge.Loaded+=(key,pages)=>{model.Replace(new Deck(pages));loads++;};
                bridge.Notice+=(key,code)=>{if(code=="stale")stale++;};
                bridge.Playback+=(key,state)=>model.Confirm(state);
                Await(()=>loads==1 && bridge.CanUpdate,"dirty baseline with one order check");
                var view=new LoadingShow{Host=host,Slides=doc.Slides,State=1};
                host.SlideShowWindows=new OneBased(new {Presentation=doc,View=view});
                Await(()=>model.Live.Index==1,"live show during dirty session");
                var c=new StartSlide{SlideID=303,SlideIndex=3};
                view.Slides=doc.Slides=new OneBased(a,b,c);
                Await(()=>loads==2 && model.Deck.At(3).Id==303,"detect inserted ID");
                var move=model.Choose(model.Deck.At(2));
                Check(move.ExpectedNumber==2,"ordinary card retains expected position");
                c.SlideIndex=2;b.SlideIndex=3;
                view.Slides=doc.Slides=new OneBased(a,c,b);
                bridge.Command(move);
                Await(()=>loads==3 && stale==1 && model.Deck.At(2).Id==303,"rebuild after same-count move");
                Check(view.Index==1,"stale click never moves the show");
                b.SlideIndex=2;
                view.Slides=doc.Slides=new OneBased(a,b);
                Await(()=>loads==4 && model.Deck.Slides.Count==2,"detect deletion");
                return model.Deck.At(2).Id==302 && view.Index==1;
            }
        }

        // Opt-in real Office test. Only the private, hidden, read-only copy is edited.
        static void OfficeMaster(string source)
        {
            string file=Path.Combine(work,"MasterPPT-"+Guid.NewGuid().ToString("N")+".pptx");
            File.Copy(source,file);
            dynamic copy=null;
            try {
                object office=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
                dynamic app=office;
                if(app.SlideShowWindows.Count!=0)throw new InvalidOperationException("Show already running");
                copy=app.Presentations.Open(file,-1,0,0);
                Check(copy.ReadOnly==-1 && (string)copy.FullName==file && copy.Slides.Count==620,"isolated 620-slide copy");
                dynamic shape=copy.Slides[1].CustomLayout.Shapes[2];
                using(var connected=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>office)) {
                    var notices=new List<string>();
                    connected.Documents+=items=>connected.Select(items.Single(d=>d.Path==file).Key);
                    connected.Notice+=(key,state)=>notices.Add(state);
                    Await(()=>notices.Contains("ready"),"connected to clean copy",15000);
                    shape.IncrementTop(9f);
                    Await(()=>notices.Contains("dirty"),"placement-only change on connected presentation");
                    Pump(1200);
                    Check(!notices.Contains("sync") && connected.Progress==null,"no full sync after layout move");
                }
                Pump(250);
                Check(copy.Saved==0,"master displacement marked unsaved");
                const string marker="MasterEditQ814";
                copy.Slides[2].Shapes[2].TextFrame.TextRange.Text=marker;
                using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>office)) {
                    bool watching=false,full=false;
                    Slide update=null;
                    bridge.Documents+=items=>bridge.Select(items.Single(d=>d.Path==file).Key);
                    bridge.Notice+=(key,state)=>{if(state=="dirty"){watching=true;bridge.Prioritize(2);}};
                    bridge.Changed+=(key,page)=>{if(page.Number==2)update=page;};
                    Await(()=>{
                        var progress=bridge.Progress;
                        if(progress!=null && !progress.Ordering)full=true;
                        return watching && update!=null && update.Lyric(10)==marker;
                    },"selecting an unsaved Korean lyric after dirty startup",30000);
                    Check(!full && update.SearchText.Contains(marker),"no content pass, search updated");
                }
                Pump(250);
            } finally {
                if(copy!=null)copy.Close();
                File.Delete(file);
            }
        }
    }
}
