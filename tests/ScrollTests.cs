using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static LiveState OnAir(Deck d,int number,int session=1,int state=1)
        {
            return new LiveState{Session=session,State=state,Index=number,SlideId=d.At(number).Id};
        }
        static void VerifyBoundaries(Deck d)
        {
            var m=new OperatorModel(new Preferences());
            m.Reset(new Document{Key=1});m.Replace(d);
            int count=0;
            foreach(var song in d.Songs.Skip(1)) {
                int n=song.Start;
                m.Confirm(OnAir(d,n-1));
                var last=m.LiveSong;
                m.Confirm(OnAir(d,n));
                if(!d.At(n).Blank || last==song || m.LiveSong!=last || m.FocusSong!=last ||
                    m.LiveContext.Number!=n-1 || m.FocusNumber!=n || m.Live.Index!=n)
                    throw new Exception("Wrong blank boundary at "+n);
                m.Confirm(OnAir(d,song.FirstLyric));
                if(m.LiveSong!=song || m.FocusSong!=song)throw new Exception("Wrong song after blank at "+n);
                m.Confirm(OnAir(d,n));
                if(m.LiveSong!=song)throw new Exception("Wrong reverse boundary at "+n);
                count++;
            }
            Check(count==d.Songs.Count-1,"forward and reverse blank boundaries "+count);
            m.Confirm(OnAir(d,53));
            m.Confirm(OnAir(d,54,2));
            Check(m.LiveSong==d.Group(54),"new session on blank uses its own section");
            m.Confirm(OnAir(d,53,2));
            m.Confirm(OnAir(d,53,2,3));
            m.Choose(d.At(55));
            Check(m.FocusSong==d.Group(55) && m.LiveSong==d.Group(53),"black cue is not a confirmed lyric");
            m.Confirm(OnAir(d,54,2));
            Check(m.LiveSong==d.Group(53),"cue does not replace last confirmed lyric");
            m.Confirm(OnAir(d,53,3));
            m.Confirm(OnAir(d,54,3));
            m.Confirm(new LiveState());
            Check(m.LiveSong==null && m.Make(ActionKind.Start).ExpectedNumber==54,"restart uses actual blank number");
        }

        static void ScrollTests(List<Slide> slides)
        {
            Check(CardRow.TopRow(8,10,10,3)==8 && CardRow.TopRow(8,15,12,1)==12 &&
                CardRow.TopRow(8,15,12,2)==11 && CardRow.TopRow(8,15,12,3)==11 &&
                CardRow.TopRow(8,15,12,4)==11 && CardRow.TopRow(8,15,12,5)==10 &&
                CardRow.TopRow(8,15,15,4)==12,"short songs stay fixed and long songs show previous rows");
            var v=new MainWindow(new Preferences(),false);
            try {
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT-48songs-Tags.pptx",Path="scroll",Version="14.0"}});
                v.LoadPages(1,slides);
                var board=(ListBox)v.Window.FindName("Board");
                var nav=(ListBox)v.Window.FindName("Nav");
                var parts=(WrapPanel)v.Window.FindName("Parts");
                var m=v.Model;
                Func<IEnumerable<CardRow>> rows=()=>board.Items.Cast<CardRow>();
                Func<int,Card> card=n=>rows().SelectMany(r=>r.Cards).Single(c=>c.Number==n);
                Func<bool> aligned=()=>rows().SelectMany(r=>r.Cards).Select(c=>c.Number).SequenceEqual(Enumerable.Range(1,slides.Count)) &&
                    rows().All(r=>r.Cards.Select(c=>m.Deck.Group(c.Number)).Distinct().Count()==1 && r.Cards.Count<=r.Columns);
                Check(aligned(),"all slides exactly once without mixed songs");
                Func<bool> separated=()=>rows().Where(r=>r.Divider).Select(r=>r.Cards.Last().Number)
                    .SequenceEqual(m.Deck.Songs.Skip(1).Select(s=>s.Start-1));
                Check(separated(),"one divider between songs with no trailing line");
                v.ShowPlayback(1,OnAir(m.Deck,40));
                Render(v,"song-start",1300,800);
                var viewer=Descendants<ScrollViewer>(board).First();
                double start=viewer.VerticalOffset;
                var group=m.Deck.Group(40);
                int buttons=parts.Children.Count;
                Action<int> show=n=>{v.ShowPlayback(1,OnAir(m.Deck,n));Pump(90);board.UpdateLayout();};
                int first=rows().TakeWhile(r=>r.Cards[0].Number!=39).Count();
                double h=viewer.ExtentHeight/board.Items.Count;
                Console.WriteLine("Board offset="+start+" rowHeight="+h+" viewport="+viewer.ViewportHeight+" row="+first);
                Check(start>0 && Math.Abs(start-first*h)<1 && viewer.ViewportHeight>=3*h,"song starts at top with three rows visible");
                var selected=nav.SelectedItem;
                KeyPress(v,Key.D4);
                Check(card(4).Kind=="cue","typed destination before live step");
                Click(v,"Next");
                Check(m.Live.Index==40 && card(40).Kind=="live" && card(4).Kind=="" && m.Digits=="",
                    "clear input without predicting the next slide");
                v.ShowPlayback(1,OnAir(m.Deck,41));
                v.ShowPlayback(1,OnAir(m.Deck,42));
                Check(card(40).Kind=="" && card(41).Kind=="" && card(42).Kind=="live" &&
                    nav.SelectedItem==selected,"consecutive confirmations move only the live highlight");
                var search=(TextBox)v.Window.FindName("Search");
                search.Text="아바";Click(v,"SearchGo");
                var hits=nav.ItemsSource;
                Click(v,"Prev");show(41);
                Check(nav.Items.Count>0 && nav.ItemsSource==hits && card(41).Kind=="live" && card(42).Kind=="",
                    "previous keeps search results while moving the confirmed highlight");
                Click(v,"CloseSearch");
                show(53);
                Check(viewer.VerticalOffset==start && card(53).Kind=="live","no scroll on final lyric");
                show(54);
                Check(viewer.VerticalOffset==start && m.FocusSong==group && m.Live.Index==54 && card(54).Kind=="live" &&
                    ((TextBlock)v.Window.FindName("LiveText")).Text.Contains("54") &&
                    ((TextBlock)v.Window.FindName("Heading")).Text==group.Display(false) &&
                    buttons>0 && parts.Children.Count==buttons && ((NavItem)nav.SelectedItem).Number==39,
                    "blank keeps title, parts, sidebar and scroll while reporting actual slide");
                Render(v,"song-blank",1300,800);
                show(55);
                Check(viewer.VerticalOffset>start && m.FocusSong.Start==54,"next lyric switches song");
                show(54);
                Check(m.LiveSong.Start==54,"blank reached backwards keeps recent song");
                show(53);
                Render(v,"song-two-rows",1300,630);
                double compact=viewer.VerticalOffset;
                Check(viewer.ViewportHeight>=2*h && viewer.ViewportHeight<3*h && Math.Abs(compact-(first+1)*h)<1,
                    "two rows show slides 44-48 above the final lyric row");
                show(54);
                Check(viewer.VerticalOffset==compact && m.LiveContext.Number==53,"two rows remain fixed on boundary blank");
                board.RaiseEvent(new MouseWheelEventArgs(Mouse.PrimaryDevice,Environment.TickCount,120) {
                    RoutedEvent=Mouse.PreviewMouseWheelEvent,Source=board});
                viewer.ScrollToVerticalOffset(0);Pump(70);
                show(55);
                Check(viewer.VerticalOffset==0 && m.Live.Index==55,"manual scroll pauses following without pausing playback");
                Click(v,"ReturnLive");Pump(80);
                Check(viewer.VerticalOffset>0,"return to live resumes scrolling");
                Click(v,"ZoomIn");Pump(80);
                Check(aligned() && m.Settings.Columns==4 && card(55).Kind=="live","zoom reflows without duplicates");
                Check(separated(),"dividers follow song boundaries after zoom");
                var edit=slides[54].At(55,slides[54].SectionKey,slides[54].Section);
                edit.Lyrics=new Dictionary<int,string>(edit.Lyrics);edit.Lyrics[m.Language]="changed";
                v.ApplyChange(1,edit);
                Check(card(55).Text=="changed" && aligned(),"edit updates correct card after padding and zoom");
                VerifySidebarJumps(v);
                v.LoadPages(1,Enumerable.Range(1,11).Select(i=>new Slide{Id=1000+i,Number=i}).ToList());
                Check(rows().Select(r=>r.Cards.Count).SequenceEqual(new[]{4,4,3}),"ordinary slides remain continuous");
                Check(rows().All(r=>!r.Divider),"no song dividers on ordinary slides");
            } finally {v.Window.Close();}
        }

        static void ClickBoardCard(ListBox board,int number)
        {
            var button=Descendants<Button>(board).Single(b=>b.Tag is Card && ((Card)b.Tag).Number==number);
            button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent,button));
        }

        static void VerifySidebarJumps(MainWindow v)
        {
            var nav=(ListBox)v.Window.FindName("Nav");
            var board=(ListBox)v.Window.FindName("Board");
            var scroll=Descendants<ScrollViewer>(nav).First();
            var m=v.Model;
            var changes=new List<int>();
            int resets=0;
            nav.SelectionChanged+=delegate {changes.Add(nav.SelectedIndex);};
            ((INotifyCollectionChanged)nav.Items).CollectionChanged+=(sender,e)=>{
                if(e.Action==NotifyCollectionChangedAction.Reset)resets++;
            };
            foreach(int number in new[]{660,42,649,55,664,40}) {
                if(number==664) {
                    foreach(var song in m.Deck.Songs)
                        m.Settings.Setlist.Add(SetEntry.Capture(song,m.Deck,m.Target.Path));
                    Click(v,"Setlist");Pump(80);
                }
                int index=m.Deck.Songs.IndexOf(m.Deck.Group(number));
                nav.ScrollIntoView(nav.Items[index]);
                Pump(75);
                nav.SelectedIndex=index;
                Pump(90);
                board.ScrollIntoView(board.Items.Cast<CardRow>().Single(r=>r.Cards.Any(c=>c.Number==number)));
                Pump(75);
                var previous=m.LiveSong;
                var offset=scroll.VerticalOffset;
                changes.Clear();resets=0;
                ClickBoardCard(board,number);
                var slide=m.Deck.At(number);
                var edit=slide.At(number,slide.SectionKey,slide.Section);
                edit.SearchText+=" updated";
                v.ApplyChange(1,edit);
                Pump(110); // PowerPoint has not confirmed the destination yet.
                int pending=nav.SelectedIndex;
                double waiting=scroll.VerticalOffset;
                bool keptTitle=((TextBlock)v.Window.FindName("Heading")).Text==m.Deck.Group(number).Display(false);
                bool stillLive=m.LiveSong.Start==previous.Start;
                v.ShowPlayback(1,OnAir(m.Deck,number));
                Pump(100);
                Console.WriteLine("Click "+number+" selection "+index+" -> "+pending+" -> "+nav.SelectedIndex+
                    ", events ["+string.Join(",",changes)+"], resets "+resets+", offset "+offset+" -> "+waiting+" -> "+scroll.VerticalOffset);
                Check(pending==index && stillLive && Math.Abs(offset-waiting)<1,"keep preview during jump to "+number);
                Check(keptTitle,"background sync preserves preview title during jump");
                Check(changes.Count==0 && resets==0 && nav.SelectedIndex==index && Math.Abs(offset-scroll.VerticalOffset)<1,
                    "no sidebar rebuild or reselection on confirmation "+number);
                var live=nav.Items.Cast<NavItem>().Single(item=>item.Description.Contains("송출 중"));
                Check(live==nav.SelectedItem && live.Number==m.Deck.Group(number).Start,"only confirmed song marked live "+number);
            }
            Click(v,"Songs");Pump(90);
            var distant=board.Items.Cast<CardRow>().Single(r=>r.Cards.Any(c=>c.Number==660));
            board.ScrollIntoView(distant);Pump(120);
            changes.Clear();resets=0;
            ClickBoardCard(board,660);Pump(90);
            Check(changes.Count==0 && resets==0,"direct card click waits for PowerPoint before changing sidebar");
            v.ShowPlayback(1,OnAir(m.Deck,660));Pump(100);
            Check(changes.SequenceEqual(new[]{m.Deck.Songs.IndexOf(m.Deck.Group(660))}) && resets==0,
                "direct card jump selects destination once without clearing the list");
            nav.SelectedIndex=3;Pump(100);
            ClickBoardCard(board,42);
            nav.SelectedIndex=4;Pump(80);
            v.ShowPlayback(1,OnAir(m.Deck,42));Pump(100);
            Check(nav.SelectedIndex==4 && m.Live.Index==42 && !m.Follow,
                "new preview survives confirmation of an earlier click");
        }
    }
}
