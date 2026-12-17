using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static void SelectFixture(MainWindow v,string path,int count)
        {
            var docs=(ComboBox)v.Window.FindName("Documents");
            Await(()=>docs.Items.OfType<Document>().Count(p=>p.Path==path)==1,"discover unique target");
            docs.SelectedItem=docs.Items.OfType<Document>().Single(p=>p.Path==path);
            Await(()=>v.Model.Target!=null && v.Model.Target.Path==path && !v.Model.Previewing && v.Model.Deck.Slides.Count==count,
                  "target has "+count+" slides",15000);
        }
        static void ScratchEdges(dynamic app)
        {
            Console.WriteLine("NEW unsaved presentation");
            int before=app.Presentations.Count;
            dynamic scratch=app.Presentations.Add(-1);
            Check((string)scratch.Path=="" && scratch.Slides.Count==0 && app.Presentations.Count==before+1,"own blank presentation");
            MainWindow v=null;
            try {
                string path=scratch.FullName;
                v=new MainWindow(new Preferences(),true);
                SelectFixture(v,path,0);
                var m=v.Model;
                Pump(700);
                Check(!((Button)v.Window.FindName("StartStop")).IsEnabled && m.FocusSong==null,"empty deck safe");
                dynamic first=scratch.Slides.Add(1,12);
                int firstId=first.SlideID;
                Await(()=>m.Deck.At(1)!=null && !m.Deck.At(1).Pending,"insert first blank");
                Check(m.Deck.At(1).SearchText=="" && !m.FocusSong.Known &&
                    ((ComboBox)v.Window.FindName("Language")).Visibility==Visibility.Collapsed &&
                    ((Button)v.Window.FindName("Add")).Visibility==Visibility.Collapsed,"no metadata hides dependent controls");
                dynamic left=first.Shapes.AddTextbox(1,20f,20f,210f,40f);
                left.Name="EdgeLeft";left.TextFrame.TextRange.Text="그룹왼쪽";
                dynamic right=first.Shapes.AddTextbox(1,260f,20f,210f,40f);
                right.Name="EdgeRight";right.TextFrame.TextRange.Text="그룹오른쪽";
                first.Shapes.Range(new object[]{"EdgeLeft","EdgeRight"}).Group();
                dynamic table=first.Shapes.AddTable(2,2,20f,80f,470f,130f).Table;
                table.Cell(2,2).Shape.TextFrame.TextRange.Text="표아래  abC";
                Await(()=>m.Deck.Search("그룹왼쪽").Any() && m.Deck.Search("그룹오른쪽").Any() &&
                    m.Deck.Search("표아래 ABC").Any(),"group members and last table cell searchable");
                var nav=(ListBox)v.Window.FindName("Nav");
                ((TextBox)v.Window.FindName("Search")).Text="표아래";
                Click(v,"SearchGo");
                Check(nav.Items.Count==1,"search result visible");
                table.Cell(2,2).Shape.TextFrame.TextRange.Text="변경됨";
                Await(()=>nav.Items.Count==0 && m.Deck.Search("변경됨").Any(),"live removal of stale search result");
                Click(v,"CloseSearch");
                dynamic second=scratch.Slides.Add(2,12);
                int secondId=second.SlideID;
                Render(v,"test-picture",1000,670);
                second.Shapes.AddPicture(Path.Combine(work,"test-picture.png"),0,-1,0f,0f,200f,134f);
                second.SlideShowTransition.Hidden=-1;
                dynamic third=scratch.Slides.Add(3,12);
                int thirdId=third.SlideID;
                dynamic box=third.Shapes.AddTextbox(1,40f,40f,490f,50f);
                box.TextFrame.TextRange.Text="마지막장 Q723";
                scratch.Windows[1].View.GotoSlide(3);
                Await(()=>m.Deck.Slides.Count==3 && m.Deck.Slides.All(s=>!s.Pending) && m.Deck.Search("Q723").Any(),"insert hidden image and text slides");
                Check(m.Deck.At(2).Id==secondId && m.Caption(m.Deck.At(2))=="표시할 텍스트 없음","image-only slide retains position");
                scratch.SlideShowSettings.ShowType=2;
                Check(scratch.SlideShowSettings.ShowType==2 && app.SlideShowWindows.Count==0 && m.Target.Path==path,"windowed scratch only");
                KeyPress(v,Key.F5);
                Await(()=>m.Live.On && m.Live.Index==1,"no metadata start");
                KeyPress(v,Key.Right);
                Await(()=>m.Live.Index==3 && m.Live.SlideId==thirdId,"next skips hidden slide");
                KeyPress(v,Key.D2);KeyPress(v,Key.Enter);
                Await(()=>m.Live.Index==2 && m.Live.SlideId==secondId,"number directly targets hidden slide");
                KeyPress(v,Key.Escape);
                Await(()=>!m.Live.On && app.SlideShowWindows.Count==0,"no metadata stop");
                v.Choose(m.Deck.At(2));
                KeyPress(v,Key.F5);
                Await(()=>m.Live.On && m.Live.SlideId==secondId,"F5 starts at explicitly selected hidden slide");
                KeyPress(v,Key.Escape);
                Await(()=>!m.Live.On && app.SlideShowWindows.Count==0,"exit hidden slide");
                v.Choose(m.Deck.At(3));
                third.MoveTo(1);
                scratch.Windows[1].View.GotoSlide(1);
                Await(()=>m.Deck.At(1).Id==thirdId && m.Deck.At(2).Id==firstId && m.FocusNumber==1,"reorder with unchanged count follows ID");
                box.TextFrame.TextRange.Text="새검색어";
                Await(()=>m.Deck.Search("새검색어").Any() && !m.Deck.Search("Q723").Any(),"text after reorder");
                scratch.Slides[1].Delete();
                Await(()=>m.Deck.Slides.Count==2 && m.Deck.Find(thirdId)==null && !m.Deck.Search("새검색어").Any(),"delete focused slide and index");
                scratch.Slides[2].Delete();scratch.Slides[1].Delete();
                Await(()=>m.Deck.Slides.Count==0 && m.FocusSong==null && !((Button)v.Window.FindName("StartStop")).IsEnabled,"delete all slides");
                scratch.Slides.Add(1,12).Shapes.AddTextbox(1,10f,10f,400f,40f).TextFrame.TextRange.Text="복원123";
                Await(()=>m.Deck.Search("복원123").Any(),"add again after empty");
                string legacy=Path.Combine(work,"Binary-"+Guid.NewGuid().ToString("N")+".ppt");
                try {
                    scratch.SaveCopyAs(legacy,1,0);
                    dynamic binary=app.Presentations.Open(legacy,-1,0,-1);
                    Check(binary.ReadOnly==-1 && (string)binary.FullName==legacy && File.ReadAllBytes(legacy)[0]==0xd0,"isolated .ppt binary file");
                    SelectFixture(v,legacy,1);
                    Await(()=>m.Deck.Search("복원123").Count()==1,"binary .ppt COM fallback");
                    binary.Slides[1].Shapes[1].TextFrame.TextRange.Text="평문PPT";
                    Await(()=>m.Deck.Search("평문PPT").Count()==1 && !m.Deck.Search("복원123").Any(),"binary .ppt unsaved edits");
                    binary.Close();
                    Await(()=>m.Target==null,"binary .ppt disconnect");
                } finally { if(File.Exists(legacy))CloseFixture(app,legacy); }
                SelectFixture(v,path,1);
                scratch.Slides[1].Shapes.AddTable(16,12,20f,80f,650f,380f).Table.Cell(16,12).Shape.TextFrame.TextRange.Text="큰표마지막";
                scratch.Windows[1].View.GotoSlide(1);
                Await(()=>m.Deck.Search("큰표마지막").Any(),"192-cell table last cell");
                scratch.Slides.Add(2,12).Shapes.AddTextbox(1,20f,20f,400f,40f).TextFrame.TextRange.Text="추가된장567";
                scratch.Windows[1].View.GotoSlide(1);
                Await(()=>m.Deck.Search("추가된장567").Any(),"background sync while editing large table");
            } finally {
                if(v!=null) v.Window.Close();
                Pump(300);
                if((string)scratch.Path=="") {
                    for(int i=app.SlideShowWindows.Count;i>0;i--)
                        if((string)app.SlideShowWindows[i].Presentation.FullName==(string)scratch.FullName)app.SlideShowWindows[i].View.Exit();
                    scratch.Close();
                }
            }
        }
        static void CloseFixture(dynamic app,string path)
        {
            for(int i=app.SlideShowWindows.Count;i>=1;i--) {
                dynamic show=app.SlideShowWindows[i];
                if((string)show.Presentation.FullName==path)show.View.Exit();
            }
            for(int i=app.Presentations.Count;i>=1;i--) {
                dynamic p=app.Presentations[i];
                if((string)p.FullName==path)p.Close();
            }
            File.Delete(path);
        }
        static void CopyEdges(dynamic app,string tagged,string untagged)
        {
            Console.WriteLine("TWO isolated read-only files");
            string token=Guid.NewGuid().ToString("N");
            string a=Path.Combine(work,"A-"+token+".pptx"),b=Path.Combine(work,"B-"+token+".pptx");
            MainWindow v=null;
            File.Copy(tagged,a);
            try {
                File.Copy(untagged,b);
                dynamic one=app.Presentations.Open(a,-1,0,-1);
                dynamic two=app.Presentations.Open(b,-1,0,-1);
                Check(one.ReadOnly==-1 && two.ReadOnly==-1 && (string)one.FullName==a && (string)two.FullName==b &&
                    one.Slides.Count==686 && two.Slides.Count==620 && one.Slides[42].SlideID==two.Slides[42].SlideID,
                    "verified two copies with colliding IDs");
                v=new MainWindow(new Preferences(),true);
                var m=v.Model;
                SelectFixture(v,a,686);
                string text=m.Deck.At(42).Lyric(10);
                int id=m.Deck.At(42).Id;
                KeyPress(v,Key.D4);
                SelectFixture(v,b,620);
                Check(m.Digits=="" && m.Deck.At(42).Id==id && m.Deck.At(42).Lyric(10)!=text && m.Deck.At(42).Part==""
                     && m.Deck.Search("아바 아바 아바").Select(s=>s.Number).SequenceEqual(new[]{46,50}),"no state leaks between presentations");
                two.SlideShowSettings.ShowType=2;
                Check(app.SlideShowWindows.Count==0 && two.SlideShowSettings.ShowType==2 && m.Target.Path==b,"windowed test only");
                two.SlideShowSettings.Run();
                Await(()=>m.Live.On && m.Live.Index==1,"attach to externally started show");
                Check(!((ComboBox)v.Window.FindName("Documents")).IsEnabled,"target locked while live");
                KeyPress(v,Key.D0);KeyPress(v,Key.Enter);
                KeyPress(v,Key.D6);KeyPress(v,Key.D2);KeyPress(v,Key.D1);KeyPress(v,Key.Enter);
                Pump(400);
                Check(two.SlideShowWindow.View.Slide.SlideIndex==1 && m.Digits=="","zero and out-of-bounds numbers ignored");
                KeyPress(v,Key.D0);KeyPress(v,Key.NumPad4);KeyPress(v,Key.NumPad2);KeyPress(v,Key.Enter);
                Await(()=>m.Live.Index==42 && two.SlideShowWindow.View.Slide.SlideIndex==42,"zero-padded number on tagless deck");
                two.SlideShowWindow.View.State=3;
                Await(()=>m.Live.Black,"external black");
                v.Choose(m.Deck.At(50));
                KeyPress(v,Key.Right);
                Pump(260);
                Check(m.CueId==m.Deck.At(51).Id && two.SlideShowWindow.View.State==3 && m.Live.Index==42,"step queue without releasing black");
                two.SlideShowWindow.View.GotoSlide(46,0);
                Await(()=>m.Live.Index==46 && !m.Live.Black && m.CueId==0,"external jump cancels cue");
                v.Choose(m.Deck.At(620));
                Await(()=>m.Live.Index==620,"jump to last slide");
                for(int round=1;round<=3;round++) {
                    int oldSession=m.Live.Session;
                    two.SlideShowWindow.View.Exit();
                    Await(()=>!m.Live.On && m.Target!=null && m.Target.Path==b,"external end retains selection");
                    Check(two.SlideShowSettings.ShowType==2 && app.SlideShowWindows.Count==0 && m.Target.Path==b,"restart guard");
                    int expected=round==1?620:round==2?1:46;
                    if(round>1)v.Choose(m.Deck.At(expected));
                    if(round==3) {
                        one.Windows[1].Activate();
                        Check((string)app.ActiveWindow.Presentation.FullName==a,"other file active before F5");
                    }
                    Check(m.FocusNumber==expected,"standby selection "+expected);
                    if(round==2)Click(v,"StartStop");else KeyPress(v,Key.F5);
                    try {
                        Await(()=>m.Live.On && m.Live.Session!=oldSession && m.Live.Index==expected && two.SlideShowWindow.View.Slide.SlideIndex==expected,
                            "restart "+round+" fresh session at slide "+expected);
                    } finally {
                        Console.WriteLine("After start windows="+app.SlideShowWindows.Count+" session="+m.Live.Session+
                            " index="+m.Live.Index+" message="+((TextBlock)v.Window.FindName("Help")).Text);
                    }
                }
                KeyPress(v,Key.B);
                Await(()=>m.Live.Black,"black for disconnect");
                v.Choose(m.Deck.At(50));
                Check(m.CueId!=0 && (string)two.FullName==b,"queued before close");
                two.Close();
                Await(()=>m.Target==null && !m.Live.On && m.Deck.Slides.Count==0 && m.CueId==0 && app.SlideShowWindows.Count==0,
                    "close during black clears state without switching");
                SelectFixture(v,a,686);
                Check(m.Deck.At(42).Lyric(10)==text && m.Deck.At(42).Part=="V1","manual reconnect to same ID different file");
                var original=m.Deck.At(40);
                int oldNext=m.Deck.At(41).Id;
                one.Windows[1].View.GotoSlide(40);
                dynamic clone=one.Slides[40].Duplicate()[1];
                int cloneId=clone.SlideID;
                Check(cloneId!=original.Id && clone.SlideIndex==41 && (string)clone.Tags.Item("PART")=="V1","PowerPoint duplicate retains part tags");
                one.Windows[1].View.GotoSlide(41);
                Await(()=>m.Deck.Slides.Count==687 && m.Deck.At(41).Id==cloneId && !m.Deck.At(41).Pending,"unsaved duplicate indexed");
                Check(m.Deck.At(41).Lyrics.Count==18 && m.Deck.At(41).Lyric(10)==original.Lyric(10) &&
                    m.Deck.At(41).Part=="V1","new MasterPPT slide language map");
                Check(m.Deck.Group(40).Parts.All(p=>p.Part!="V1"),"ambiguous copied part hidden");
                clone.Shapes[2].Delete();
                Await(()=>m.Deck.At(41).Lyrics.Count==17 && m.Deck.At(41).Lyric(10)=="" &&
                    m.Deck.At(41).Lyric(11)==original.Lyric(11),"deleting one placeholder keeps other languages");
                clone.Delete();
                Await(()=>m.Deck.Slides.Count==686 && m.Deck.At(41).Id==oldNext && m.Deck.Find(cloneId)==null &&
                    m.Deck.Group(40).Parts.Count(p=>p.Part=="V1")==1,"removing duplicate restores only original shortcut");
                one.SlideShowSettings.ShowType=2;
                one.SlideShowSettings.RangeType=2;
                one.SlideShowSettings.StartingSlide=40;
                one.SlideShowSettings.EndingSlide=43;
                Check(one.SlideShowSettings.ShowType==2 && app.SlideShowWindows.Count==0 && m.Target.Path==a,"final window guard");
                var help=(TextBlock)v.Window.FindName("Help");
                v.Choose(m.Deck.At(59));
                KeyPress(v,Key.F5);
                Await(()=>help.Text.Contains("쇼 범위") && app.SlideShowWindows.Count==0,"cancel F5 outside 40-43 without showing slide 40");
                v.Choose(m.Deck.At(42));
                KeyPress(v,Key.F5);
                Await(()=>m.Live.On && m.Live.Index==42 && m.Live.SlideId==m.Deck.At(42).Id,"F5 starts at 42 inside custom range");
                Check(one.SlideShowSettings.RangeType==2 && one.SlideShowSettings.StartingSlide==40 &&
                    one.SlideShowSettings.EndingSlide==43,"F5 preserves presentation 40-43 range");
                KeyPress(v,Key.Escape);
                Await(()=>!m.Live.On && app.SlideShowWindows.Count==0 && !help.Text.Contains("쇼 범위"),"end ranged show");
                dynamic settings=one.SlideShowSettings;
                settings.NamedSlideShows.Add("F5 test",new[]{m.Deck.At(50).Id,m.Deck.At(42).Id,m.Deck.At(45).Id});
                settings.RangeType=3;
                settings.SlideShowName="F5 test";
                v.Choose(m.Deck.At(43));
                KeyPress(v,Key.F5);
                Await(()=>help.Text.Contains("쇼 범위") && app.SlideShowWindows.Count==0,"cancel F5 outside named show");
                v.Choose(m.Deck.At(42));
                Click(v,"StartStop");
                Await(()=>m.Live.On && m.Live.SlideId==m.Deck.At(42).Id,"button starts on the second member of named show");
                Check(settings.RangeType==3 && settings.SlideShowName=="F5 test","named show selection preserved");
                v.Window.Close();v=null;Pump(500);
                Check(app.SlideShowWindows.Count==1 && (string)app.SlideShowWindows[1].Presentation.FullName==a,"helper exit preserves show");
            } finally {
                if(v!=null)v.Window.Close();
                Pump(350);
                if(File.Exists(b)) CloseFixture(app,b);
                CloseFixture(app,a);
            }
        }
        static void OfficeEdges(string a,string b)
        {
            dynamic app=Marshal.GetActiveObject("PowerPoint.Application");
            int before=app.Presentations.Count;
            Console.WriteLine("Office "+app.Version+" build "+app.Build+", original docs "+before);
            if(app.SlideShowWindows.Count!=0)throw new Exception("Show already running");
            int failed=0;
            try { ScratchEdges(app); }
            catch(Exception e) {failed++;Console.WriteLine("ERROR scratch "+e);}
            Check(app.Presentations.Count==before && app.SlideShowWindows.Count==0,"scratch closed");
            try { CopyEdges(app,a,b); }
            catch(Exception e) {failed++;Console.WriteLine("ERROR copies "+e);}
            Check(app.Presentations.Count==before && app.SlideShowWindows.Count==0,"only original presentations remain");
            if(failed!=0) throw new Exception(failed+" failed Office scenarios");
        }
    }
}
