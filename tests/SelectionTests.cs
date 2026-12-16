using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        internal sealed class SelectionHost
        {
            public string Version {get {return "14.0";}}
            public OneBased Presentations {get;set;}
            public OneBased SlideShowWindows {get;set;}
        }
        internal sealed class SelectionTags
        {
            public int Count {get {return 1;}}
            public string Item(string key) {return key=="WSONG_VERSION"?"1":"";}
        }
        static Document Candidate(int id,string name,MasterMatch match=MasterMatch.None,bool show=false)
        {
            return new Document{Key=id,Name=name,Path="D:\\MasterPPT\\"+name,Match=match,InShow=show};
        }
        static void OfficeSelection(string tagged,string legacy)
        {
            dynamic app=Marshal.GetActiveObject("PowerPoint.Application");
            int before=app.Presentations.Count;
            if(app.SlideShowWindows.Count!=0)throw new InvalidOperationException("Show already running");
            Console.WriteLine("Office "+app.Version+" original presentations="+before);
            var copies=new List<string>();
            MainWindow v=null;
            try {
                foreach(string source in new[]{tagged,tagged,legacy}) {
                    string file=Path.Combine(work,"Select-"+Guid.NewGuid().ToString("N")+".pptx");
                    File.Copy(source,file);
                    copies.Add(file);
                    dynamic p=app.Presentations.Open(file,-1,0,-1);
                    Check(p.ReadOnly==-1 && (string)p.FullName==file,"isolated read-only presentation");
                }
                v=new MainWindow(new Preferences(),true);
                var picker=(ComboBox)v.Window.FindName("Documents");
                var m=v.Model;
                Await(()=>picker.Items.Count==before+3 && picker.Items.OfType<Document>().All(p=>!p.Checking),
                    "all open decks inspected",18000);
                Check(m.Target==null && picker.Items.OfType<Document>().Count(p=>copies.Contains(p.Path) && p.Match==MasterMatch.Metadata)==2,
                    "two tagged copies stay unselected");
                Check(picker.Items.OfType<Document>().Single(p=>p.Path==copies[2]).Match==MasterMatch.LanguageLayout,
                    "untagged legacy layout recognized");
                dynamic target=app.Presentations[Path.GetFileName(copies[2])];
                Check((string)target.FullName==copies[2] && target.ReadOnly==-1,"verify show owner");
                target.SlideShowSettings.ShowType=2;
                Check(target.SlideShowSettings.ShowType==2 && app.SlideShowWindows.Count==0,"windowed only");
                target.SlideShowSettings.Run();
                Await(()=>m.Target!=null && m.Target.Path==copies[2] && m.Live.On && m.Live.Index==1,
                    "running legacy show outranks all tagged decks",30000);
                Await(()=>m.Deck.Slides.Count==620 && !picker.IsEnabled,"auto-attached to correct document",15000);
                target.SlideShowWindow.View.Exit();
                Await(()=>!m.Live.On && m.Target!=null && m.Target.Path==copies[2],"show exit keeps chosen target");
                target.Close();
                Await(()=>m.Target==null && picker.Items.Count==before+2,"closing selected deck clears target");
                Pump(1600);
                Check(m.Target==null && picker.SelectedIndex==-1,"no automatic reconnection after selection");
            } finally {
                if(v!=null)v.Window.Close();
                Pump(350);
                foreach(string copy in copies) CloseFixture(app,copy);
            }
            Check(app.Presentations.Count==before && app.SlideShowWindows.Count==0,"original Office state");
        }
        static void SelectionTests(string tagged,string legacy)
        {
            var plain=Candidate(1,"Slides.pptx");
            var file=Candidate(2,"예배 MaStErPpT-42.pptx");
            var layout=Candidate(3,"Lyrics.pptx",MasterMatch.LanguageLayout);
            var tags=Candidate(4,"Songs.pptx",MasterMatch.Metadata);
            var show=Candidate(5,"Other.pptx",MasterMatch.LanguageLayout,true);
            Check(Document.AutoPick(new Document[0])==null,"no presentations");
            Check(Document.AutoPick(new[]{plain})==null,"ordinary only, ignore folder name");
            plain.InShow=true;
            Check(Document.AutoPick(new[]{plain})==null,"ordinary show never qualifies");
            Check(Document.AutoPick(new[]{plain,file})==file,"case-insensitive filename above ordinary show");
            Check(Document.AutoPick(new[]{plain,file,layout})==layout,"language layout above filename");
            Check(Document.AutoPick(new[]{file,tags,layout})==tags,"metadata above language layout");
            Check(Document.AutoPick(new[]{tags,show,file,layout})==show,"eligible show first");
            Check(Document.AutoPick(new[]{file,Candidate(6,"MasterPPT.ppt")})==null,"filename tie");
            Check(Document.AutoPick(new[]{file,layout,Candidate(6,"masterppt.ppt",MasterMatch.LanguageLayout)})==null,"layout tie despite filename");
            Check(Document.AutoPick(new[]{layout,tags,Candidate(6,"MasterPPT.pptx",MasterMatch.Metadata)})==null,"metadata tie despite lower priorities");
            Check(Document.AutoPick(new[]{tags,show,Candidate(6,"MasterPPT.pptx",MasterMatch.Metadata,true)})==null,"show tie");
            plain.Checking=true;
            Check(Document.AutoPick(new[]{tags,plain})==null,"wait for all candidates");
            Check(Document.AutoPick(new[]{tags,plain,show})==null,"wait for other pending show");
            plain.InShow=false;
            Check(Document.AutoPick(new[]{tags,plain,show})==show,"confirmed show need not wait for non-running documents");
            plain.Checking=plain.InShow=false;
            var v=new MainWindow(new Preferences(),false);
            try {
                v.ShowDocuments(new List<Document>{plain});
                var picker=(ComboBox)v.Window.FindName("Documents");
                var title=(TextBlock)v.Window.FindName("EmptyTitle");
                Check(v.Model.Target==null && picker.IsEnabled && title.Text.Contains("찾지"),"no match guidance with manual selection");
                Render(v,"selection-none",853,392);
                Check(InFrame((Grid)v.Window.Content,title) && InFrame((Grid)v.Window.Content,(Button)v.Window.FindName("Retry")),
                    "small screen guidance fits");
                v.ShowDocuments(new List<Document>{plain,file});
                Check(v.Model.Target.Key==file.Key,"later eligible document selected");
                v.ShowDocuments(new List<Document>{show,tags,file});
                Check(v.Model.Target.Key==file.Key,"new show cannot override target");
                v.ShowDocuments(new List<Document>{show,tags});
                Check(v.Model.Target==null && !title.Text.Contains("여러"),"target close leaves manual selection");
                v.ShowDocuments(new List<Document>{tags});
                Check(v.Model.Target==null,"no reconnect in same session");
            } finally {v.Window.Close();}
            v=new MainWindow(new Preferences{English=true},false);
            try {
                v.ShowDocuments(new List<Document>{plain});
                Check(((TextBlock)v.Window.FindName("EmptyTitle")).Text=="No MasterPPT found","English guidance");
                var picker=(ComboBox)v.Window.FindName("Documents");
                picker.SelectedItem=plain;
                v.ShowDocuments(new List<Document>{plain,show});
                Check(v.Model.Target.Key==plain.Key,"manually selected ordinary file stays selected");
            } finally {v.Window.Close();}

            var a=new {Name="A.pptx",FullName=Path.GetFullPath(tagged),Saved=-1,Slides=new {Count=686}};
            var b=new {Name="B.pptx",FullName=Path.GetFullPath(legacy),Saved=-1,Slides=new {Count=620}};
            var c=new {Name="MasterPPT.ppt",FullName="memory",Saved=0,Slides=new OneBased()};
            var bodyA=new {Type=14,PlaceholderFormat=new {Type=2},TextFrame=new {TextRange=new {Text="Korean"}}};
            var bodyB=new {Type=14,PlaceholderFormat=new {Type=2},TextFrame=new {TextRange=new {Text="English"}}};
            var slide=new {Tags=new OneBased(),CustomLayout=new {Shapes=new OneBased(bodyA,bodyB)}};
            var d=new {Name="D.ppt",FullName="memory2",Saved=0,Slides=new OneBased(slide)};
            var e=new {Name="E.ppt",FullName="memory3",Saved=0,Slides=new OneBased(slide,new {Tags=new SelectionTags()})};
            var ordinary=new {Name="Ordinary.pptx",FullName="demo",Saved=0,Slides=new OneBased(
                new {Tags=new OneBased(),CustomLayout=new {Shapes=new OneBased(bodyA,bodyA)}})};
            var genericHost=new SelectionHost {
                Presentations=new OneBased(ordinary),SlideShowWindows=new OneBased(new {Presentation=ordinary})
            };
            using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>genericHost)) {
                var seen=new List<Document>();
                bridge.Documents+=items=>seen=items;
                Await(()=>seen.Count==1 && !seen[0].Checking,"ordinary presentation inspected");
                Check(!seen[0].Candidate && Document.AutoPick(seen)==null,"repeated placeholder for one language is not a language layout");
                genericHost.Presentations=new OneBased(ordinary,b);
                bridge.Refresh();
                Await(()=>seen.Count==2 && seen[0].InShow && seen.All(x=>!x.Checking),"non-candidate show plus legacy layout");
                Check(Document.AutoPick(seen)==seen[1],"ignore ordinary show in favor of real legacy layout");
            }
            var host=new SelectionHost{Presentations=new OneBased(c,d,b,e,a),SlideShowWindows=new OneBased()};
            using(var bridge=new PowerPointBridge(Dispatcher.CurrentDispatcher,()=>host)) {
                var seen=new List<Document>();
                bridge.Documents+=items=>seen=items;
                Await(()=>seen.Count==5 && seen.All(x=>!x.Checking),"all saved and unsaved candidates identified",10000);
                Check(seen.Single(x=>x.Name==a.Name).Match==MasterMatch.Metadata &&
                      seen.Single(x=>x.Name==b.Name).Match==MasterMatch.LanguageLayout,"sample decks recognized without filename hints");
                Check(seen.Single(x=>x.Name==d.Name).Match==MasterMatch.LanguageLayout &&
                      seen.Single(x=>x.Name==e.Name).Match==MasterMatch.Metadata,"live layout and later slide tags");
                v=new MainWindow(new Preferences(),false);
                try {
                    v.ShowDocuments(seen);
                    Check(v.Model.Target==null && ((TextBlock)v.Window.FindName("EmptyTitle")).Text.Contains("여러"),"ambiguous guidance");
                    host.SlideShowWindows=new OneBased(new {Presentation=b});
                    Await(()=>seen.Any(x=>x.InShow),"new show detected with same file list",4000);
                    v.ShowDocuments(seen);
                    Check(v.Model.Target.Name==b.Name,"show breaks unresolved tie");
                } finally {v.Window.Close();}
            }
        }
    }
}
