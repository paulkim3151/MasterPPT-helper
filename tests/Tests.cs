using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static string work=AppDomain.CurrentDomain.BaseDirectory;
        static void Check(bool condition,string label) {
            if(!condition)throw new InvalidOperationException("FAIL "+label);
            Console.WriteLine("PASS "+label);
        }
        static void Pump(int ms) {
            var frame=new DispatcherFrame();
            var timer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(ms)};
            timer.Tick+=delegate {timer.Stop();frame.Continue=false;};
            timer.Start();Dispatcher.PushFrame(frame);
        }
        static void Render(MainWindow main,string name,int w,int h)
        {
            var root=(Grid)main.Window.Content;
            root.Width=w;root.Height=h;
            var bounds=new Size(w,h);
            for(int i=0;i<3;i++) {
                root.Measure(bounds);root.Arrange(new Rect(bounds));root.UpdateLayout();
                Pump(125);
            }
            var image=new RenderTargetBitmap(w,h,96,96,PixelFormats.Pbgra32);
            image.Render(root);
            var encoder=new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(image));
            using(var f=File.Create(Path.Combine(work,name+".png")))encoder.Save(f);
            Console.WriteLine("RENDER "+name);
        }
        static void Click(MainWindow v,string name) {
            var b=(Button)v.Window.FindName(name);
            Check(b.IsEnabled && b.Visibility==Visibility.Visible,"button "+name);
            b.RaiseEvent(new RoutedEventArgs(Button.ClickEvent,b));
        }
        static void KeyPress(MainWindow v,Key key)
        {
            var handle=new WindowInteropHelper(v.Window).EnsureHandle();
            var e=new KeyEventArgs(Keyboard.PrimaryDevice,HwndSource.FromHwnd(handle),Environment.TickCount,key)
                {RoutedEvent=Keyboard.PreviewKeyDownEvent};
            v.Window.RaiseEvent(e);
            Check(e.Handled,"key "+key);
        }
        static IEnumerable<T> Descendants<T>(DependencyObject parent) where T:DependencyObject
        {
            for(int i=0;i<VisualTreeHelper.GetChildrenCount(parent);i++){
                var child=VisualTreeHelper.GetChild(parent,i);
                if(child is T)yield return (T)child;
                foreach(var item in Descendants<T>(child))yield return item;
            }
        }
        static void DegradedMode()
        {
            var first=new Slide{Number=1,Id=501,SearchText="야외 집회\nOutdoor"};
            var second=new Slide{Number=2,Id=502};
            var m=new OperatorModel(new Preferences());
            m.Reset(new Document{Key=3,Name="Test"});
            Check(m.Make(ActionKind.Start)==null,"empty deck cannot start");
            m.Replace(new Deck(new[]{first,second}));
            Check(m.Make(ActionKind.Start).Id==first.Id,"first slide by default without metadata");
            Check(!m.FocusSong.Known && m.Deck.Languages.Count==0 && !second.Blank && m.Caption(first)=="언어 정보 없음","no metadata or language map");
            Check(m.Deck.Search("outdoor").Single()==first && m.Caption(second)=="표시할 텍스트 없음","plain text and images");
            Check(m.Deck.Search("집회 Outdoor").Single()==first,"line feed in plain text matches one space");
            m.Confirm(new LiveState{Session=3,SlideId=501,Index=1,State=1});
            Check(m.Choose(second,true).Id==502 && m.Step(1).Kind==ActionKind.Next,"metadata-independent controls");
            m.Confirm(new LiveState{Session=3,SlideId=501,Index=1,State=3});
            m.Choose(second);m.Digits="2";
            m.Replace(new Deck(new[]{first}));
            Check(m.CueId==0 && m.Digits=="","removing destination cancels cue and input");
            m.Choose(first);
            m.Confirm(new LiveState{Session=4,SlideId=501,Index=1,State=3});
            Check(m.CueId==0,"cue cannot cross shows");
        }
        static void PartButtons()
        {
            var slides=new[]{"BA1","BB1","BA2","BA1","B1","T1","T2","T1","T1"}.Select((part,i)=>{
                var slide=SampleSlide(i+1);
                slide.Tags["PART"]=part;
                slide.Tags["OCCURRENCE"]=i==3 || i>=7?"2":"1";
                if(i>=7)slide.Tags["PART_TOTAL"]="2";
                if(i==8)slide.Tags["PART_PAGE"]="2";
                return slide;
            }).ToList();
            var v=new MainWindow(new Preferences(),false);
            try {
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT.pptx",Path="sample"}});
                v.LoadPages(1,slides);
                var buttons=((WrapPanel)v.Window.FindName("Parts")).Children.Cast<Button>().ToArray();
                Check(buttons.Select(b=>b.Content.ToString()).SequenceEqual(new[]{
                    "Bridge A1","Bridge B1","Bridge A2","Bridge A1","B1","Tag 1","Tag 2","Tag 1"
                }),"part shortcuts show only names and keep repeated destinations");
                Render(v,"part-bands",1300,800);
                var board=(ListBox)v.Window.FindName("Board");
                Func<int,Card> card=n=>board.Items.Cast<CardRow>().SelectMany(r=>r.Cards).Single(c=>c.Number==n);
                Check(buttons.Select(b=>b.Foreground.ToString()).Distinct().Count()==1 &&
                    buttons.Select(b=>b.Background.ToString()).Distinct().Count()==1,
                    "idle shortcuts share neutral colors");
                Check(card(8).StartsPart && !card(9).StartsPart && card(8).Part=="Tag 1" && card(9).Part=="Tag 1" &&
                    slides[8].Occurrence==2 && slides[8].PartPage==2,"start marker only on first card, counters kept for navigation");
                Func<int,Button> visible=n=>Descendants<Button>(board).Single(b=>b.Tag==card(n));
                Func<int,Border> band=n=>(Border)visible(n).Template.FindName("band",visible(n));
                Func<int,System.Windows.Shapes.Path> icon=n=>(System.Windows.Shapes.Path)visible(n).Template.FindName("startIcon",visible(n));
                Check(icon(1).Fill.ToString()==icon(3).Fill.ToString() && icon(1).Fill.ToString()!=icon(2).Fill.ToString() &&
                    band(1).Background.ToString()==band(2).Background.ToString(),
                    "Bridge A and B have distinct start icons on the same neutral band");
                Check(icon(8).Visibility==Visibility.Visible && icon(9).Visibility==Visibility.Collapsed &&
                    band(8).Background.ToString()==band(1).Background.ToString() && band(9).Background==Brushes.Transparent,
                    "only the first slide has a band and icon");
                foreach(var button in buttons) {
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent,button));
                    Check(v.Model.Deck.At(v.Model.FocusNumber).Id==(int)button.Tag,"part jump "+button.Content);
                }
                v.ShowPlayback(1,OnAir(v.Model.Deck,9));
                Check(buttons.Take(7).All(b=>b.Foreground.ToString()!=buttons[7].Foreground.ToString()) &&
                    buttons[7].FontWeight==FontWeights.Bold,"only the live occurrence is highlighted");
                Check(((TextBlock)v.Window.FindName("LiveDetail")).Text=="Tag 1   "+v.Model.LiveSong.Display(false),
                    "live label omits counters");
                var copy=SampleSlide(6);
                copy.Tags["PART"]="BA1";copy.Tags["OCCURRENCE"]="1";
                v.ApplyChange(1,copy);
                Check(!card(1).StartsPart && !card(6).StartsPart && card(4).StartsPart,
                    "ambiguous edit removes markers across rows without affecting another occurrence");
                v.ApplyChange(1,slides[5]);
                Check(card(1).StartsPart && card(6).StartsPart,"restored start markers after edit");

                var codes=new[]{"V1","PC1","C12","PC12","B1","BA1","BB2","T1","Coda","PC"};
                var names=new[]{"Verse 1","Pre-Chorus 1","Chorus 12","Pre-Chorus 12","Bridge 1","Bridge A1","Bridge B2","Tag 1","Coda","Pre-Chorus"};
                v.LoadPages(1,codes.Select((code,i)=>{
                    var slide=SampleSlide(i+1);
                    slide.Tags["PART"]=code;
                    return slide;
                }).ToList());
                Check(board.Items.Cast<CardRow>().SelectMany(r=>r.Cards).Select(c=>c.Part).SequenceEqual(names),
                    "card footers expand numbered parts and preserve custom names");
                Check(card(2).StartColor==card(4).StartColor && card(2).StartColor!=card(3).StartColor &&
                    card(2).StartColor!=card(9).StartColor,"pre-chorus has a distinct start icon");
                var narrow=CardRow.Build(v.Model,1,10,900).Cards;
                Check(narrow.All(c=>c.StackBand) && narrow.Select(c=>c.Part).SequenceEqual(names),
                    "narrow cards keep full part names on a separate line");
                buttons=((WrapPanel)v.Window.FindName("Parts")).Children.Cast<Button>().ToArray();
                Check(buttons.Select(b=>b.Content.ToString())
                    .SequenceEqual(new[]{"V1","PC1","C12","PC12","B1","Bridge A1","Bridge B2","Tag 1","Coda","PC"}),
                    "pre-chorus shortcuts keep the original PC codes");
                v.ShowPlayback(1,OnAir(v.Model.Deck,2));
                Check(buttons[1].Content.ToString()=="PC1" && buttons[1].FontWeight==FontWeights.Bold &&
                    buttons[2].FontWeight!=FontWeights.Bold && card(2).TipHeading.EndsWith("Pre-Chorus 1") &&
                    ((TextBlock)v.Window.FindName("LiveDetail")).Text=="Pre-Chorus 1   "+v.Model.LiveSong.Display(false),
                    "active PC shortcut stays short while the tooltip and live label show Pre-Chorus");
            } finally {v.Window.Close();}
        }
        static void PunctuationSearch()
        {
            var slides=new List<Slide>();
            foreach(string line in new[]{"안녕,\n하세요","안녕 하세요","안녕，하세요","안녕!\n하세요","안녕, 하세요 안녕 하세요"}) {
                var s=SampleSlide(slides.Count+1);
                s.SectionKey=s.Number.ToString();
                s.Section=s.Number==1?"찬양, 제목":"찬양 제목";
                s.Lyrics[10]=line;
                s.SetSearchFields(s.Lyrics.Values);
                slides.Add(s);
            }
            var deck=new Deck(slides);
            Check(deck.Search("안녕 하세요").SequenceEqual(slides),"literal and punctuation variants once per slide");
            Check(deck.Search("안녕, 하세요").Select(s=>s.Number).SequenceEqual(new[]{1,5}) &&
                deck.Search("안녕! 하세요").Single().Number==4 && deck.Search(",").Count()==2,
                "typed punctuation is literal including punctuation-only queries");
            Check(new SearchQuery("dont stop").IndexIn("Don’t—stop")==0 &&
                new SearchQuery("찬양 예배").IndexIn("찬양 ♪ 예배")==0 &&
                new SearchQuery("찬양 + 예배").IndexIn("찬양 ♪ 예배")==-1 &&
                new SearchQuery("안녕 하세요").IndexIn("안녕하세요")==-1,"symbols, apostrophes and word boundaries");
            var fields=new Slide{SearchText=new string('가',150)+" 안녕, 하세요"};
            int slot;
            Check(Deck.Match(fields,new SearchQuery("안녕 하세요"),false,out slot).Contains("안녕, 하세요") &&
                slot==0 && !deck.Search("하세요 Hello").Any(),"original excerpt offset and separate language fields");
            var v=new MainWindow(new Preferences{Language=11},false);
            try {
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT.pptx",Path="sample"}});
                v.LoadPages(1,slides);
                var search=(TextBox)v.Window.FindName("Search");
                var nav=(ListBox)v.Window.FindName("Nav");
                search.Text="안녕 하세요";Click(v,"SearchGo");
                Check(nav.Items.Count==5 && ((NavItem)nav.Items[0]).Description.Contains("한국어  ·  안녕, 하세요"),
                    "relaxed UI results keep original punctuation and matched language");
                search.Text="안녕, 하세요";Click(v,"SearchGo");
                Check(nav.Items.Count==2,"explicit comma restricts UI results");
                search.Text="찬양 제목";Click(v,"SearchGo");
                Check(nav.Items.Count==5,"song titles accept omitted comma");
                search.Text="찬양, 제목";Click(v,"SearchGo");
                Check(nav.Items.Count==1 && ((NavItem)nav.Items[0]).Badge=="♪","explicit comma restricts song titles");
            } finally {v.Window.Close();}
        }
        static void VerifyModel(Deck d,bool tags)
        {
            int count=tags?686:620;
            VerifyBoundaries(d);
            Check(d.Slides.Count==count && d.Songs.Count==(tags?48:42),"slide and song counts");
            Console.WriteLine("Languages: "+string.Join(",",d.Languages.Select(s=>s.Id)));
            Check(d.Languages.Count==18 && d.Slides.All(s=>s.Lyrics.Count==18),"layout language maps");
            Check(d.Slides.Count(s=>s.Blank)==(tags?79:72),"blanks remain numbered");
            Check(d.Slides.Count(s=>s.Part!="")== (tags?79:0),"partial / missing tags");
            Check(d.Search("아바 아바 아바").Select(x=>x.Number).SequenceEqual(tags?new[]{59,63}:new[]{46,50}),"Korean search");
            Check(d.Search("Abba   aBba Abba").Count()==2,"case and whitespace normalized");
            Check(new[]{" ","\n","\r\n","\r","\v"," \n\t "}.All(separator=>
                d.Search("아바"+separator+"온 세상의 왕").Select(s=>s.Number).SequenceEqual(tags?new[]{59,63}:new[]{46,50})),
                "two-line Korean lyric matches space, line breaks and mixed whitespace");
            Check(d.At(Words.Number("0"))==null && d.At(count+1)==null && Words.Number("100000000000")==0,"invalid numbers");
            var m=new OperatorModel(new Preferences());
            m.Reset(new Document{Key=1,Name="file",Path="file",Version="14.0"});
            m.Replace(d);
            Check(m.Choose(d.At(42))==null && m.FocusNumber==42,"preview only");
            var start=m.Make(ActionKind.Start);
            m.Step(1);
            Check(start.ExpectedNumber==42 && start.Id==d.At(42).Id && m.Make(ActionKind.Start).Id==d.At(43).Id,
                "start captures the selected slide at keypress");
            m.Confirm(new LiveState{SlideId=d.At(42).Id,Index=42,Session=3,State=1});
            Check(m.Make(ActionKind.Start)==null,"cannot restart a live show");
            Check(m.Choose(d.At(43),true).ExpectedNumber==43 && m.Live.Index==42,"navigate by number without guessing current slide");
            m.Confirm(new LiveState{SlideId=d.At(42).Id,Index=42,Session=3,State=3});
            Check(m.Choose(d.At(50))==null && m.Step(1)==null && m.CueId==d.At(51).Id,"black preview and step");
            Check(m.Toggle().Id==m.CueId && m.Toggle().Kind==ActionKind.Resume,"queued resume");
            m.Confirm(new LiveState{SlideId=d.At(42).Id,Index=42,Session=3,State=1});
            Check(m.CueId==0,"external resume cancels cue");
            var item=SetEntry.Capture(d.Group(42),d,"file");
            Check(item.Resolve(d,"file")==d.Group(42) && (item.Resolve(d,"other")!=null)==tags,"setlist resolution");
            var path=Path.Combine(work,"setlist-test.json");
            JsonFile.Write(path,new List<SetEntry>{item,item});
            var stored=JsonFile.Read<List<SetEntry>>(path);
            Check(stored.Count==2 && stored[1].Resolve(d,"file")!=null,"duplicate song round trip");
        }
        static void Screens(List<Slide> tagged)
        {
            var v=new MainWindow(new Preferences(),false);
            Check(v.Window.FontFamily.Source.StartsWith("./fonts/#Pretendard"),"embedded Pretendard first in UI font family");
            Render(v,"empty",1260,730);
            var doc=new Document{Key=10,Name="MasterPPT-48songs-Tags.pptx",Path="sample",Version="14.0"};
            var combo=(ComboBox)v.Window.FindName("Documents");
            combo.ItemsSource=new[]{doc};combo.SelectedIndex=0;
            v.LoadPages(10,tagged);
            var board=(ListBox)v.Window.FindName("Board");
            Render(v,"first",1400,830);
            Check(((TextBlock)v.Window.FindName("Heading")).FontFamily==v.Window.FontFamily &&
                ((Button)v.Window.FindName("StartStop")).FontFamily==v.Window.FontFamily &&
                ((TextBox)v.Window.FindName("Search")).FontFamily==v.Window.FontFamily,"heading, buttons, search inherit Pretendard");
            Check(board.Items.Count==v.Model.Deck.Songs.Sum(s=>(s.End-s.Start+5)/5),"songs start on new rows");
            var cards=Descendants<Button>(board).Where(b=>b.Tag is Card).ToList();
            Check(cards.Count>3 && cards.Count<100,"virtualized board");
            var card=cards.Single(b=>((Card)b.Tag).Number==3);
            card.RaiseEvent(new RoutedEventArgs(Button.ClickEvent,card));
            Check(v.Model.FocusNumber==3 && !v.Model.Live.On,"click a card while show is stopped");
            var help=(TextBlock)v.Window.FindName("Help");
            const string warning="유효한 슬라이드 번호를 입력하세요.";
            KeyPress(v,Key.D0);KeyPress(v,Key.Enter);
            Check(help.Text==warning && v.Model.FocusNumber==3,"invalid number warns without moving");
            KeyPress(v,Key.NumPad4);KeyPress(v,Key.D2);
            Check(help.Text!=warning && v.Model.FocusNumber==3,"valid digits immediately clear warning before Enter");
            KeyPress(v,Key.Enter);
            Check(v.Model.FocusNumber==42 && v.Model.Digits=="","number pad and regular enter");
            var standby=(TextBlock)v.Window.FindName("LiveDetail");
            Check(standby.Visibility==Visibility.Visible && standby.Text=="42번부터 시작","visible standby start number");
            KeyPress(v,Key.D7);KeyPress(v,Key.D5);KeyPress(v,Key.Back);KeyPress(v,Key.Escape);
            Check(v.Model.FocusNumber==42 && v.Model.Digits=="","cancel numeric input");
            SetLanguage(v,11);
            Check(v.Model.Caption(tagged[41])==tagged[41].Lyric(11),"operator language change");
            SetLanguage(v,10);
            foreach(var n in new[]{1,39,648,54,667}) {
                v.Model.FocusNumber=n;
                Click(v,"Add");
            }
            Click(v,"Setlist");
            Click(v,"Up");Click(v,"Down");
            Check(v.Model.Settings.Setlist.Last().StartId==tagged[666].Id,"set order");
            string added=help.Text;
            KeyPress(v,Key.D4);
            Check(added.Contains("셋리스트에 추가") && help.Text==added,"digits preserve unrelated messages");
            v.ShowPlayback(10,new LiveState{Session=3,SlideId=tagged[659].Id,Index=660,State=1});
            KeyPress(v,Key.D6);KeyPress(v,Key.D8);KeyPress(v,Key.D7);KeyPress(v,Key.Enter);
            Check(help.Text==warning,"out of range warning during playback");
            KeyPress(v,Key.NumPad0);
            Check(help.Text==warning,"zero alone does not dismiss the warning");
            KeyPress(v,Key.D4);KeyPress(v,Key.D2);KeyPress(v,Key.Enter);
            Check(help.Text!=warning && v.Model.Live.Index==660,"corrected number clears warning before PowerPoint responds");
            v.Model.Digits="664";
            Click(v,"ZoomIn");Click(v,"ZoomOut");
            v.ShowPlayback(10,v.Model.Live);
            Pump(4100);
            Render(v,"live",1512,905);
            SetLanguage(v,11);
            var search=(TextBox)v.Window.FindName("Search");
            var paste=new DataObjectPastingEventArgs(new DataObject(DataFormats.UnicodeText,"아바 아바 아바\r\n온 세상의 왕"),false,DataFormats.UnicodeText);
            search.RaiseEvent(paste);
            search.Text=(string)paste.DataObject.GetData(paste.FormatToApply);
            Check(search.Text=="아바 아바 아바 온 세상의 왕" && v.Model.Query=="","multiline paste keeps both lines and waits for search");
            Click(v,"SearchGo");
            var hits=((ListBox)v.Window.FindName("Nav")).Items.Cast<NavItem>().ToList();
            Check(v.Model.Language==11 && hits.Select(h=>h.Number).SequenceEqual(new[]{59,63}) &&
                hits.All(h=>h.Description.Contains("한국어") && h.Description.Contains(search.Text)),
                "Korean multiline results and excerpts while English lyrics selected");
            ((ListBox)v.Window.FindName("Nav")).SelectedIndex=0;
            Check(v.Model.FocusNumber==59 && v.Model.Live.Index==660,"search browsing keeps live state");
            v.Model.Digits="";
            Click(v,"UiLang");
            Render(v,"search",1040,655);
            v.Window.Close();
        }
        [STAThread] public static int Main(string[] args)
        {
            try {
                var app=new Application{ShutdownMode=ShutdownMode.OnExplicitShutdown};
                Console.WriteLine("Client "+(IntPtr.Size*8)+"-bit CLR "+Environment.Version+" "+System.Globalization.CultureInfo.CurrentCulture.Name);
                if(args.Length==1 && args[0]=="--compat") { Compatibility();app.Shutdown();return 0; }
                if(args.Length==1 && args[0]=="--parts") { PartButtons();app.Shutdown();return 0; }
                if(args.Length==2 && args[0]=="--office-master") { OfficeMaster(args[1]);app.Shutdown();return 0; }
                if(args.Length==1 && args[0]=="--updates") { UpdateTests();app.Shutdown();return 0; }
                if(args.Length==2 && args[0]=="--package") { VerifyPackage(args[1]);app.Shutdown();return 0; }
                if(args.Length==2 && args[0]=="--upgrade") { UpgradeFixture(args[1]);app.Shutdown();return 0; }
                if(args.Length==3 && args[0]=="--fixture-worker") {
                    string dir=Path.Combine(work,"fixture-"+Guid.Parse(args[1]).ToString("N"));
                    UpdateInstaller.Apply(Path.Combine(dir,"installed.exe"),dir,args[2],false,()=>true);
                    app.Shutdown();return 0;
                }
                if(args.Length==2 && args[0]=="--dual") { DualLyrics(PptxReader.Read(args[1]));app.Shutdown();return 0; }
                if(args.Length==2 && args[0]=="--languages") { FullLanguageSample(args[1]);app.Shutdown();return 0; }
                if(args.Length==3 && args[0]=="--selection") { SelectionTests(args[1],args[2]);app.Shutdown();return 0; }
                if(args.Length==3 && args[0]=="--office-selection") { OfficeSelection(args[1],args[2]);app.Shutdown();return 0; }
                if(args.Length==3 && args[0]=="--edges") { EdgeSuite(args[1],args[2]);app.Shutdown();return 0; }
                if(args.Length==3 && args[0]=="--office-edges") { OfficeEdges(args[1],args[2]);app.Shutdown();return 0; }
                if(args.Length==1 && args[0]=="--office") { OfficeTest();app.Shutdown();return 0; }
                if(args.Length<2)throw new Exception("Provide tagged and untagged MasterPPT paths.");
                var timer=Stopwatch.StartNew();
                var a=PptxReader.Read(args[0]);
                Console.WriteLine("Read 48 songs in "+timer.ElapsedMilliseconds+"ms");
                VerifyModel(new Deck(a),true);
                var legacy=PptxReader.Read(args[1]);
                VerifyModel(new Deck(legacy),false);
                DualLyrics(legacy);
                DegradedMode();
                PartButtons();
                PunctuationSearch();
                FontTests();
                TooltipTests(a);
                ScrollTests(a);
                Screens(a);
                app.Shutdown();
                return 0;
            } catch(Exception ex){Console.Error.WriteLine(ex);return 1;}
        }
    }
}
