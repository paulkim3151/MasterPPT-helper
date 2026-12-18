using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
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
            public volatile string Text;
        }
        static bool MasterPlacement()
        {
            var layout=new SavedLayout{PlaceholderCount=2};
            layout.Bodies.Add(14,new SavedLayout.Body{Slot=10,Left=-1,Top=20});
            var korean=new LyricText{Text="Korean\r한국어"};
            var moved=new {Id=14,PlaceholderFormat=new {Type=2},Left=-1f,Top=29f,TextFrame=new {TextRange=korean}};
            var placeholders=new OneBased(moved,new {Id=2,PlaceholderFormat=new {Type=3}});
            var liveLayout=new {Shapes=new {Placeholders=placeholders}};
            var lines=Enumerable.Range(1,6).Select(n=>new LyricText{Text="original"+n}).ToArray();
            var slides=lines.Select((line,i)=>new {SlideID=301+i,SlideIndex=i+1,CustomLayout=liveLayout,
                Tags=new OneBased(),Shapes=new OneBased(new {Id=41,Type=14,PlaceholderFormat=new {Type=2},
                    TextFrame=new {TextRange=line}})}).ToArray();
            var window=new Editor{View=new {Slide=slides[5]}};
            var doc=new MasterDocument{Slides=new OneBased(slides),Windows=new OneBased(window)};
            var host=new SelectionHost{Presentations=new OneBased(doc),SlideShowWindows=new OneBased()};
            var disk=slides.Select(s=>new Slide{Id=s.SlideID,Number=s.SlideIndex,Layout=layout,
                SearchText="original"+s.SlideIndex,ShapeSlots={{41,10}},Lyrics={{10,"original"+s.SlideIndex}}}).ToList();
            var reader=new OfficeReader();
            Check(reader.HasMovedPlaceholders(doc,disk),"layout IDs independent of slide IDs");
            layout.Bodies[14].Top=29.001;
            Check(!reader.HasMovedPlaceholders(doc,disk),"rounding noise alone cannot bypass sync");
            layout.Bodies[14].Top=20;
            korean.Text="English";
            Check(!reader.HasMovedPlaceholders(doc,disk),"changed language blocks placement shortcut");
            korean.Text="Korean";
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
                Await(()=>notices.Contains("master"),"defer fast scan in master view");
                lines[1].Text="beforeExit";
                Await(()=>pages[1].Lyric(10)=="beforeExit","inactive edit found with master still open");
                window.ViewType=9;
                Await(()=>notices.Contains("watch"),"moved placeholder bypasses initial sweep");
                lines[5].Text="afterExit";
                lines[3].Text="offscreen";
                Await(()=>pages[5].Lyric(10)=="afterExit","active edit while already dirty");
                Await(()=>pages[3].Lyric(10)=="offscreen","inactive edit found by background check");
                Check(!notices.Contains("sync") && bridge.Progress==null && loads==1 &&
                    !new Deck(pages).Search("original2").Any() && new Deck(pages).Search("beforeExit").Count()==1,
                    "no full sync, stale search removed");
                notices.Clear();window.ViewType=2;
                Await(()=>notices.Contains("master"),"second master edit before saving");
                window.ViewType=9;
                Await(()=>notices.Contains("watch") || notices.Contains("ready"),"second displacement still skips sync");
                bridge.Refresh();
                Await(()=>loads==2 && bridge.Progress!=null && !bridge.Progress.Ordering,"manual refresh forces content pass");
                doc.Saved=-1;
                Await(()=>loads==3 && notices.Last()=="ready","saved document reloads from disk");
                korean.Text="English";
                notices.Clear();doc.Saved=0;
                Await(()=>notices.Contains("sync"),"changed mapping falls back to normal sync");
            }
            return true;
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
                var disk=PptxReader.Read(file);
                var reader=new OfficeReader();
                Check(!reader.HasMovedPlaceholders((object)copy,disk),"saved and live layout positions match");
                dynamic shape=copy.Slides[1].CustomLayout.Shapes[2];
                using(var connected=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>office)) {
                    var notices=new List<string>();
                    connected.Documents+=items=>connected.Select(items.Single(d=>d.Path==file).Key);
                    connected.Notice+=(key,state)=>notices.Add(state);
                    Await(()=>notices.Contains("ready"),"connected to clean copy",15000);
                    shape.IncrementTop(9f);
                    Await(()=>notices.Contains("watch"),"placement-only change on connected presentation");
                    Pump(1200);
                    Check(!notices.Contains("sync") && connected.Progress==null,"no full sync after layout move");
                }
                Pump(250);
                Check(copy.Saved==0 && reader.HasMovedPlaceholders((object)copy,disk),"9pt master displacement recognized");
                const string marker="MasterEditQ814";
                copy.Slides[2].Shapes[2].TextFrame.TextRange.Text=marker;
                using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>office)) {
                    bool watching=false,full=false;
                    Slide update=null;
                    bridge.Documents+=items=>bridge.Select(items.Single(d=>d.Path==file).Key);
                    bridge.Notice+=(key,state)=>{if(state=="watch")watching=true;};
                    bridge.Changed+=(key,page)=>{if(page.Number==2)update=page;};
                    Await(()=>{
                        var progress=bridge.Progress;
                        if(progress!=null && !progress.Ordering)full=true;
                        return watching && update!=null && update.Lyric(10)==marker;
                    },"dirty startup uses layout and finds unsaved Korean lyric",30000);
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
