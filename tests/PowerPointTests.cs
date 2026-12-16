using System;
using System.Collections.Generic;
using System.Diagnostics;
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
        static void Await(Func<bool> condition,string message,int timeout=6000)
        {
            var timer=Stopwatch.StartNew();
            while(!condition() && timer.ElapsedMilliseconds<timeout) Pump(30);
            Check(condition(),message+" ("+timer.ElapsedMilliseconds+"ms)");
        }
        // Opt-in live tests use an explicitly prepared disposable copy only.
        static void OfficeTest()
        {
            var path=Path.Combine(work,"Helper-Disposable-Test.pptx");
            dynamic app=Marshal.GetActiveObject("PowerPoint.Application");
            Console.WriteLine("Running Office "+app.Version);
            if(app.SlideShowWindows.Count!=0 || !File.Exists(path)) throw new Exception("No test copy or show already running.");
            int before=app.Presentations.Count;
            for(int i=1;i<=before;i++)
                if(string.Equals((string)app.Presentations[i].Name,Path.GetFileName(path),StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Fixture already open");
            dynamic copy=null;
            MainWindow v=null;
            try {
                copy=app.Presentations.Open(path,-1,0,-1);
                Check(copy.Slides.Count==686 && copy.Slides[42].SlideID==304 && copy.ReadOnly==-1 &&
                    string.Equals((string)copy.FullName,path,StringComparison.OrdinalIgnoreCase),"isolated read-only test copy");
                v=new MainWindow(new Preferences(),true);
                var combo=(ComboBox)v.Window.FindName("Documents");
                var m=v.Model;
                Await(()=>combo.Items.OfType<Document>().Any(x=>x.Path==path),"discover running presentation");
                var tested=combo.Items.OfType<Document>().Single(x=>x.Path==path);
                combo.SelectedItem=tested;
                Await(()=>m.Deck.Slides.Count==686,"load slides",15000);
                Check(m.Target.Path==path && m.Deck.Languages.Count==18,"pin target / languages");
                Check(m.Deck.Search("아바 아바 아바").Count()==2,"search");
                copy.Windows[1].View.GotoSlide(42);
                copy.SlideShowSettings.ShowType=2;
                Check((int)copy.SlideShowSettings.ShowType==2 && app.SlideShowWindows.Count==0,"windowed only");
                if(!((string)copy.Slides[42].Shapes[2].TextFrame.TextRange.Text).Contains("세상이")) throw new Exception("Wrong fixture");
                const string marker="라이브변경검증Q814";
                copy.Slides[42].Shapes[2].TextFrame.TextRange.Text=marker;
                Await(()=>m.Deck.At(42).Lyric(10)==marker && m.Deck.Search(marker).Count()==1,"unsaved edit visible, indexed",12000);
                Check(m.Deck.At(42).Lyrics.Count==18,"retain 18 slots");
                copy.Slides[42].Tags.Delete("PART");
                Await(()=>m.Deck.At(42).Part=="" && m.Deck.At(42).Lyric(10)==marker,"missing part, lyrics retained");
                copy.Slides[42].Tags.Add("PART","V1");
                Await(()=>m.Deck.At(42).Part=="V1","recovered part");
                KeyPress(v,Key.D5);KeyPress(v,Key.NumPad9);KeyPress(v,Key.Enter);
                Check(m.FocusNumber==59 && !m.Live.On && copy.Windows[1].View.Slide.SlideIndex==42,
                    "standby selection stays local to Helper until F5");
                var standby=(TextBlock)v.Window.FindName("LiveDetail");
                Check(standby.Visibility==Visibility.Visible && standby.Text.Contains("59"),"standby shows start number");
                dynamic settings=copy.SlideShowSettings;
                int range=settings.RangeType,from=settings.StartingSlide,to=settings.EndingSlide,saved=copy.Saved;
                KeyPress(v,Key.F5);
                Await(()=>m.Live.On && m.Live.Index>0,"start");
                Check(m.Live.Index==59 && copy.SlideShowWindow.View.Slide.SlideID==m.Deck.At(59).Id,
                    "first reported slide is Helper selection 59");
                Check(settings.RangeType==range && settings.StartingSlide==from && settings.EndingSlide==to &&
                    settings.ShowType==2 && copy.Saved==saved,"start preserves show settings and saved state");
                KeyPress(v,Key.Left);Await(()=>m.Live.Index==58,"can go before the starting slide");
                KeyPress(v,Key.NumPad4);KeyPress(v,Key.D2);KeyPress(v,Key.Enter);
                Await(()=>m.Live.Index==42,"numbered jump");
                KeyPress(v,Key.Right);Await(()=>m.Live.Index==43,"next");
                KeyPress(v,Key.Left);Await(()=>m.Live.Index==42,"previous");
                KeyPress(v,Key.B);Await(()=>m.Live.Black,"black");
                KeyPress(v,Key.B);Await(()=>!m.Live.Black && m.Live.Index==42,"restore same");
                Click(v,"Black");Await(()=>m.Live.Black,"black again");
                v.Choose(m.Deck.At(660));Pump(320);
                Check(m.CueId==m.Deck.At(660).Id && copy.SlideShowWindow.View.State==3 && m.Live.Index==42,"cue cannot release black");
                Click(v,"Black");Await(()=>!m.Live.Black && m.Live.Index==660,"restore to 660");
                copy.SlideShowWindow.View.GotoSlide(664);
                Await(()=>m.Live.Index==664,"external change");
                v.Choose(m.Deck.At(53));
                Await(()=>m.Live.Index==53 && m.LiveContext.Number==53,"last lyric before song boundary");
                KeyPress(v,Key.Right);
                Await(()=>m.Live.Index==54 && m.LiveContext.Number==53 && m.FocusSong.Start==39,
                    "blank is live but previous song remains selected");
                Check(copy.SlideShowWindow.View.Slide.SlideIndex==54 && !m.Live.Black,"blank slide is distinct from B");
                KeyPress(v,Key.Right);
                Await(()=>m.Live.Index==55 && m.FocusSong.Start==54,"next lyric changes song");
                copy.SlideShowWindow.View.Previous();
                Await(()=>m.Live.Index==54 && m.LiveContext.Number==55 && m.FocusSong.Start==54,
                    "external reverse into blank retains later song");
                Render(v,"office-before-jump",1300,800);
                var nav=(ListBox)v.Window.FindName("Nav");
                var board=(ListBox)v.Window.FindName("Board");
                var scroll=Descendants<ScrollViewer>(nav).First();
                foreach(int n in new[]{660,42}) {
                    int pick=m.Deck.Songs.IndexOf(m.Deck.Group(n));
                    nav.ScrollIntoView(nav.Items[pick]);Pump(100);
                    nav.SelectedIndex=pick;Pump(150);
                    var picked=nav.SelectedItem;
                    double offset=scroll.VerticalOffset;
                    int changed=0;
                    SelectionChangedEventHandler handler=delegate {changed++;};
                    nav.SelectionChanged+=handler;
                    ClickBoardCard(board,n);
                    Await(()=>m.Live.Index==n && m.Follow && copy.SlideShowWindow.View.Slide.SlideIndex==n,
                        "PowerPoint confirmed card "+n);
                    Pump(120);
                    nav.SelectionChanged-=handler;
                    Check(changed==0 && nav.SelectedItem==picked && Math.Abs(scroll.VerticalOffset-offset)<1 &&
                        nav.Items.Cast<NavItem>().Single(i=>i.Description.Contains("송출 중"))==picked,
                        "sidebar stable through live jump to "+n);
                }
                KeyPress(v,Key.Escape);Await(()=>!m.Live.On && app.SlideShowWindows.Count==0,"exit");
                copy.Close();copy=null;
                Await(()=>m.Target==null && m.Deck.Slides.Count==0,"disconnect, no automatic target change");
            } finally {
                if(v!=null)v.Window.Close();
                Pump(350);
                if(copy!=null) {
                    for(int i=app.SlideShowWindows.Count;i>=1;i--) {
                        dynamic show=app.SlideShowWindows[i];
                        if((string)show.Presentation.FullName==path)show.View.Exit();
                    }
                    for(int i=app.Presentations.Count;i>=1;i--) {
                        dynamic p=app.Presentations[i];
                        if((string)p.FullName==path)p.Close();
                    }
                }
                Console.WriteLine("counts before="+before+" after="+app.Presentations.Count+" shows="+app.SlideShowWindows.Count);
            }
        }
    }
}
