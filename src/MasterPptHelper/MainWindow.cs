using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace MasterPptHelper
{
    internal sealed partial class MainWindow
    {
        public readonly Window Window;
        internal readonly OperatorModel Model;
        readonly PowerPointBridge bridge;
        readonly ComboBox docs, language;
        readonly ListBox nav,board;
        readonly TextBox search;
        readonly ObservableCollection<CardRow> rows=new ObservableCollection<CardRow>();
        int[] rowByNumber=new int[1];
        int scrollVersion;
        bool scrollPaused;
        readonly DispatcherTimer resize,toast,progressTimer;
        LoadTrace progress;
        bool rendering,listing,wasConnected,settingDocs,composing,saving;
        int tab,setIndex=-1,columns=5;
        string status="ready",toastText="";
        bool numberWarning;
        bool En {get {return Model.Settings.English;}}
        string T(string ko,string en) {return Model.T(ko,en);}
        TControl Get<TControl>(string name) where TControl:class {return (TControl)Window.FindName(name);}
        Button Btn(string n) {return Get<Button>(n);}
        TextBlock Txt(string n) {return Get<TextBlock>(n);}
        void Visible(string n,bool yes) {Get<UIElement>(n).Visibility=yes?Visibility.Visible:Visibility.Collapsed;}
        void ButtonText(string n,string value) {Btn(n).Content=value;}
        void Click(string name,Action f)
        {
            Btn(name).Click+=delegate {if(name!="SearchGo") FocusBoard(); f();};
        }
        static Brush Color(string hex) {return (Brush)new BrushConverter().ConvertFromString(hex);}
        void Paint(string name,bool chosen) {
            var b=Btn(name);
            b.Foreground=Color(chosen?"#89F3CD":"#D7E1EF");
            b.Background=Color(chosen?"#133A33":"#232F40");
            b.BorderBrush=Color(chosen?"#307363":"#334157");
        }

        public MainWindow(Preferences settings,bool connect=true)
        {
            Model=new OperatorModel(settings);
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("Window.xaml"))
                Window=(Window)XamlReader.Load(stream);
            Window.FontFamily=LyricFont.Default.Family;
            Window.Width=Math.Max(Window.MinWidth,Math.Min(Window.Width,SystemParameters.WorkArea.Width-26));
            Window.Height=Math.Max(Window.MinHeight,Math.Min(Window.Height,SystemParameters.WorkArea.Height-28));
            if(SystemParameters.WorkArea.Width<1130 || SystemParameters.WorkArea.Height<700) Window.WindowState=WindowState.Maximized;
            docs=Get<ComboBox>("Documents");language=Get<ComboBox>("Language");
            nav=Get<ListBox>("Nav");board=Get<ListBox>("Board");search=Get<TextBox>("Search");
            board.ItemsSource=rows;
            resize=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(90)};
            resize.Tick+=delegate {resize.Stop();BuildRows();Scroll();};
            toast=new DispatcherTimer{Interval=TimeSpan.FromSeconds(4)};
            toast.Tick+=delegate {ClearMessage();Footer();};
            progressTimer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(500)};
            progressTimer.Tick+=delegate {
                if(progress==null || !progress.Active) {StopProgress();return;}
                if(WaitingForSlides)Txt("EmptyDetail").Text=LoadingHint();
                else Footer();
            };
            Get<Grid>("Root").SizeChanged+=delegate(object sender,SizeChangedEventArgs args) {
                double width=args.NewSize.Width;
                bool compact=args.NewSize.Height<520;
                if(args.WidthChanged) ApplySidebarWidth(width);
                Get<RowDefinition>("HeaderRow").Height=new GridLength(compact?50:64);
                Get<RowDefinition>("FooterRow").Height=new GridLength(compact?35:42);
                Get<ScrollViewer>("PartStrip").MaxHeight=compact?40:110;
                Get<StackPanel>("Empty").Margin=new Thickness(0,0,0,compact?0:80);
                Visible("Brand",width>=950);
            };
            Get<DockPanel>("BoardToolbar").SizeChanged+=delegate(object sender,SizeChangedEventArgs args) {
                // Reserve space for the song actions, localized label and zoom controls.
                language.Width=Math.Min(156,Math.Max(100,args.NewSize.Width-480));
            };
            board.SizeChanged+=delegate(object sender,SizeChangedEventArgs args) {
                if(args.WidthChanged){resize.Stop();resize.Start();}
                else if(args.HeightChanged && !scrollPaused)Scroll();
            };
            if(connect) {
                bridge=new PowerPointBridge(Window.Dispatcher);
                bridge.Documents+=ShowDocuments;
                bridge.Loading+=ShowLoading;
                bridge.Preview+=ShowPreview;
                bridge.Loaded+=LoadPages;
                bridge.Changed+=ApplyChange;
                bridge.Playback+=ShowPlayback;
                bridge.Notice+=Notify;
            }
            docs.SelectionChanged+=delegate {if(!settingDocs) Select(docs.SelectedItem as Document);};
            language.SelectionChanged+=delegate {
                var choice=language.SelectedItem as LanguageOption;
                if(rendering || choice==null)return;
                Model.Settings.Language=choice.Id;
                BuildRows();UpdateParts();Scroll();SaveSettings();
            };
            docs.DropDownClosed+=delegate {FocusBoard();};
            language.DropDownClosed+=delegate {FocusBoard();};
            Window.Closed+=delegate {
                resize.Stop();toast.Stop();StopProgress();
                if(bridge!=null)bridge.Dispose();
            };
            Window.Deactivated+=delegate {if(Model.Digits!=""){Model.Digits="";UpdateStatus();}};
            BindCommands();
            Localize();
            ShowDocuments(new List<Document>());
            Render();
        }

        void ApplySidebarWidth(double width)
        {
            var sidebar=Get<ColumnDefinition>("SidebarWidth");
            // Keep the slide controls usable. Narrow windows only clamp the displayed width.
            sidebar.MaxWidth=Math.Max(sidebar.MinWidth,Math.Min(width/2,width-620));
            double preferred=Model.Settings.SidebarWidth;
            if(preferred<=0)preferred=width<980?184:width<1200?215:width>1510?278:244;
            sidebar.Width=new GridLength(Math.Max(sidebar.MinWidth,Math.Min(preferred,sidebar.MaxWidth)));
        }

        void Localize()
        {
            ButtonText("UiLang",T("EN","한국어"));
            Btn("UiLang").ToolTip=T("메뉴를 영어로 표시","Switch menu language to Korean");
            Txt("SearchHint").Text=T("전체 가사 검색   Ctrl+F","Search lyrics   Ctrl+F");
            ButtonText("Songs",T("곡 목록","Songs"));ButtonText("Setlist",T("셋리스트","Setlist"));
            ButtonText("Retry",T("다시 연결","Reconnect"));
            ButtonText("Add",T("＋ 셋리스트","＋ Add"));
            ButtonText("First",T("첫 가사","First lyric"));
            ButtonText("Opening",T("시작 빈 장","Blank"));
            ButtonText("Remove",T("삭제","Remove"));
            ButtonText("Import",T("불러오기","Import"));
            ButtonText("Export",T("내보내기","Export"));
            ButtonText("ReturnLive",T("현재 송출 위치로","Return to live"));
            Btn("Refresh").ToolTip=T("문서 및 가사 새로 고침","Refresh documents and lyrics");
            Btn("SearchGo").ToolTip=T("검색 실행 (Enter)","Run search (Enter)");
            Btn("Prev").ToolTip=T("이전 슬라이드 (←)","Previous slide (←)");
            Btn("Next").ToolTip=T("다음 슬라이드 (→)","Next slide (→)");
            Btn("ZoomIn").ToolTip=T("카드 확대","Larger cards");
            Btn("ZoomOut").ToolTip=T("카드 축소","Smaller cards");
            Btn("CancelCue").ToolTip=T("입력 또는 예약 취소","Cancel input or cue");
            Btn("Up").ToolTip=T("위로","Move up");Btn("Down").ToolTip=T("아래로","Move down");
            Txt("LanguageLabel").Text=T("가사 언어","Lyric language");
            language.ToolTip=T("운영 화면에 표시할 가사 언어를 선택합니다.\n송출 중인 PowerPoint 화면에는 영향을 주지 않습니다.",
                "Choose the lyric language for the operator view.\nThis does not change the PowerPoint slide show.");
            Get<GridSplitter>("SidebarSplitter").ToolTip=T("드래그로 사이드바 너비 조절 · 더블클릭으로 기본 너비 복원",
                "Drag to resize the sidebar. Double-click to restore the default width.");
            Txt("PickHint").Text=T("열린 PowerPoint 문서 선택","Select an open PowerPoint file");
        }

        internal void ShowDocuments(List<Document> list)
        {
            var selected=Model.Target==null ? null : list.FirstOrDefault(p=>p.Key==Model.Target.Key);
            if(!wasConnected && selected==null) selected=Document.AutoPick(list);
            settingDocs=true;
            docs.ItemsSource=list;docs.SelectedItem=selected;
            docs.IsEnabled=list.Count>0 && !Model.Live.On;
            docs.ToolTip=selected==null ? null : selected.Path;
            settingDocs=false;
            if(Model.Target!=null && selected!=null && Model.Target.Key==selected.Key) Model.Target=selected;
            else if(selected!=null || Model.Target!=null) Select(selected);
            else UpdateStatus();
        }
        internal void Select(Document target)
        {
            StopProgress();
            wasConnected|=target!=null;
            Model.Reset(target);
            scrollPaused=false;
            status=target==null?"offline":"loading";
            docs.ToolTip=target==null?null:target.Path;
            search.Clear();setIndex=-1;ClearMessage();
            Render();
            if(bridge!=null)bridge.Select(target==null?0:target.Key);
        }
        bool Current(int key) {return Model.Target!=null && Model.Target.Key==key;}
        internal void ShowLoading(int key,LoadTrace trace)
        {
            if(!Current(key) || !trace.Active)return;
            progress=trace;
            status="loading";
            progressTimer.Start();
            UpdateStatus();
        }
        void StopProgress()
        {
            progressTimer.Stop();
            progress=null;
        }
        internal void ShowPreview(int key,List<Slide> pages)
        {
            if(!Current(key) || progress==null || Model.Deck.Slides.Count!=0)return;
            Model.Replace(new Deck(pages),true);
            Render();
        }
        internal void LoadPages(int key,List<Slide> pages)
        {
            if(!Current(key))return;
            StopProgress();
            if(status=="loading") status=pages.Any(s=>s.Pending)?"sync":"ready";
            Model.Replace(new Deck(pages));Render();
        }
        internal void ApplyChange(int key,Slide s)
        {
            if(!Current(key))return;
            var prior=Model.Deck.At(s.Number);
            if(prior==null || prior.Id!=s.Id) return;
            var pages=Model.Deck.Slides.ToList();pages[s.Number-1]=s;
            int oldLang=Model.Language;
            var langs=Model.Deck.Languages;
            var context=Model.LiveContext;
            var before=Model.Deck.Group(s.Number);
            Model.Replace(new Deck(pages));
            var after=Model.Deck.Group(s.Number);
            if(before.Start!=after.Start || before.End!=after.End || before.Known!=after.Known ||
                before.Title!=after.Title || before.Subtitle!=after.Subtitle || before.Id!=after.Id ||
                oldLang!=Model.Language || !langs.SequenceEqual(Model.Deck.Languages)) Render();
            else {
                int row=rowByNumber[s.Number];
                rows[row]=CardRow.Build(Model,rows[row].Cards[0].Number,columns,board.ActualWidth);
                bool switched=context!=null && Model.LiveContext!=null && context.Id!=Model.LiveContext.Id;
                if(switched || Model.Query!="" || tab==1) UpdateNavigation();
                UpdateStatus();
                if(switched && Model.Follow && !scrollPaused)Scroll();
            }
        }
        internal void ShowPlayback(int key,LiveState state)
        {
            if(!Current(key))return;
            if(state.On && !Model.Live.On)ClearMessage();
            if(state.Session!=Model.Live.Session)scrollPaused=false;
            Model.Confirm(state);
            if(Model.Follow && tab==1 && Model.FocusSong!=null && Model.Settings.Setlist.Count>0) {
                var list=Model.Settings.Setlist;
                if(setIndex<0 || setIndex>=list.Count || list[setIndex].Resolve(Model.Deck,Model.Target.Path)!=Model.FocusSong)
                    setIndex=list.FindIndex(e=>e.Resolve(Model.Deck,Model.Target.Path)==Model.FocusSong);
            }
            UpdateStatus();UpdateNavigation();
            if(Model.Follow && state.On && !scrollPaused)Scroll();
        }
        void Notify(int key,string code)
        {
            if(!Current(key))return;
            if(code=="outsideShow") {
                Message(T("선택한 장이 PowerPoint 쇼 범위에 없습니다. 범위 안의 장을 선택하세요.",
                    "Slide outside the PowerPoint show range. Select a slide in the show."));
            } else if(code=="startFailed") {
                Message(T("선택한 장에서 시작할 수 없습니다. PowerPoint 편집 창을 확인하세요.",
                    "Cannot start from this slide. Check the PowerPoint editing window."));
            } else if(code=="failed" || code=="stale") {
                Model.CancelMove();
                Message(code=="failed"?T("PowerPoint 명령을 완료하지 못했습니다. 현재 쇼를 확인하세요.","Command failed. Check the current show."):
                    T("쇼 또는 슬라이드가 바뀌어 명령을 취소했습니다.","Show or slide changed. Command cancelled."));
            } else {status=code;UpdateStatus();}
        }
        void ClearMessage()
        {
            toast.Stop();toastText="";numberWarning=false;
        }
        void Message(string text,bool invalidNumber=false)
        {
            toast.Stop();toastText=text;numberWarning=invalidNumber;
            toast.Start();Footer();
        }
        bool WaitingForSlides {
            get {return Model.Target!=null && Model.Deck.Slides.Count==0 &&
                (progress!=null || status=="loading" || status=="sync");}
        }
        string LoadingHint()
        {
            string hint=progress==null?"":progress.Hint(En);
            if(!Model.Live.On)return hint;
            return (hint==""?"":hint+"\n")+(Model.Live.Black
                ? T("블랙을 해제하거나 쇼를 종료할 수 있습니다. 가사를 불러오면 다음 장을 예약할 수 있습니다.",
                    "Restore or end the show now. Cue slides once lyrics load.")
                : T("가사를 불러오는 동안에도 슬라이드 쇼를 제어할 수 있습니다.",
                    "You can control the slide show while lyrics load."));
        }
        string LoadingShortcuts()
        {
            if(!Model.Live.On)return "";
            return Model.Live.Black
                ? T("B  블랙 해제      Esc  쇼 종료","B  Restore      Esc  End show")
                : T("← →  이전·다음      B  블랙      Esc  쇼 종료","← →  Navigate      B  Black      Esc  End show");
        }
        void Footer()
        {
            var l=Model.Live;
            Txt("Help").Foreground=Color(toastText!=""?"#FFD38F":"#AAB9CB");
            Txt("Help").Text=toastText!=""?toastText:
                WaitingForSlides?LoadingShortcuts():
                T("← →  이전·다음      B  블랙      숫자 + Enter  이동      Ctrl+F  검색      ","← →  Navigate      B  Black      Number + Enter  Go      Ctrl+F  Search      ")+
                (Model.Digits!="" || Model.Query!="" || search.IsKeyboardFocusWithin ? T("Esc  취소","Esc  Cancel") :
                    l.On?T("Esc  쇼 종료","Esc  End show"):T("F5  쇼 시작","F5  Start show"));
            string state=status=="ready"?T("연결됨","Connected"):status=="loading"?T("불러오는 중","Loading"):
                status=="sync"?T("동기화 중","Syncing"):status=="busy"?T("응답 대기","Busy"):T("재연결 중","Reconnecting");
            if(progress!=null && !WaitingForSlides) {
                // Keep existing cards and controls available during refresh.
                Txt("Connection").Text=(Model.Previewing?T("저장본 미리보기   ·   ","Saved preview   ·   "):"")+progress.Hint(En);
                return;
            }
            Txt("Connection").Text=Model.Target==null?T("연결 대기","Disconnected"):
                "PowerPoint "+Model.Target.Version+"   ·   "+state+
                (WaitingForSlides?"":"   ·   "+Model.Deck.Slides.Count+T("장"," slides"));
        }

        void Render()
        {
            rendering=true;
            language.ItemsSource=LanguageOption.Build(Model.Deck.Languages,En);
            language.SelectedValue=Model.Language;
            Visible("Language",language.Items.Count>0);
            rendering=false;BuildRows();UpdateNavigation();UpdateStatus();
            Scroll();
        }
        void BuildRows()
        {
            columns=Model.Settings.Columns;
            Txt("ZoomLabel").Text=columns+T("열"," cols");
            scrollVersion++;
            rows.Clear();
            rowByNumber=new int[Model.Deck.Slides.Count+1];
            for(int n=1;n<rowByNumber.Length;) {
                var row=CardRow.Build(Model,n,columns,board.ActualWidth);
                foreach(var card in row.Cards)rowByNumber[card.Number]=rows.Count;
                rows.Add(row);
                n+=row.Cards.Count;
            }
        }
        void Scroll()
        {
            int number=Model.BoardNumber;
            if(number<1 || number>=rowByNumber.Length)return;
            int version=++scrollVersion;
            Window.Dispatcher.BeginInvoke(new Action(delegate {
                if(version!=scrollVersion)return;
                var viewer=FindScroll(board);
                if(viewer==null || viewer.ViewportHeight<=0)return;
                int index=rowByNumber[number];
                // All rows use the same card height, including partially filled rows.
                double h=viewer.ExtentHeight/rows.Count;
                if(h<=0)return;
                int room=Math.Max(1,(int)(viewer.ViewportHeight/h));
                var song=Model.Deck.Group(number);
                int top;
                if(song.Known)
                    top=CardRow.TopRow(rowByNumber[song.Start],rowByNumber[song.End],index,room);
                else {
                    if(index*h>=viewer.VerticalOffset && (index+1)*h<=viewer.VerticalOffset+viewer.ViewportHeight)return;
                    top=Math.Max(0,index-(room-1)/2);
                }
                viewer.ScrollToVerticalOffset(top*h);
            }),DispatcherPriority.Loaded);
        }
        static ScrollViewer FindScroll(DependencyObject element)
        {
            if(element is ScrollViewer) return (ScrollViewer)element;
            for(int i=0;i<VisualTreeHelper.GetChildrenCount(element);i++) {
                var viewer=FindScroll(VisualTreeHelper.GetChild(element,i));
                if(viewer!=null)return viewer;
            }
            return null;
        }
        void UpdateStatus()
        {
            var m=Model;var deck=m.Deck;var s=m.FocusSong;var live=m.Live;
            bool has=deck.Slides.Count>0,known=s!=null && s.Known;
            bool loaded=m.Target!=null;
            Visible("PickHint",!loaded);Visible("Empty",!has);
            docs.IsEnabled=docs.Items.Count>0 && !live.On;
            bool loading=WaitingForSlides;
            if(!has) {
                var items=docs.Items.OfType<Document>();
                bool initial=!loaded && !wasConnected && docs.Items.Count>0;
                bool checking=initial && items.Any(p=>p.Checking);
                bool missing=initial && !checking && !items.Any(p=>p.Candidate);
                Txt("EmptyTitle").Text=loading?T("가사를 불러오는 중입니다","Loading slides"):
                    loaded?T("표시할 슬라이드가 없습니다","No slides to display"):
                    checking?T("MasterPPT를 확인하고 있습니다","Checking open presentations"):
                    missing?T("MasterPPT를 찾지 못했습니다","No MasterPPT found"):
                    initial?T("자동 선택 후보가 여러 개입니다","Multiple presentations match"):
                    docs.Items.Count>0?T("대상 문서를 선택하세요","Choose a presentation"):
                    T("PowerPoint에서 문서를 열어 주세요","Open a presentation in PowerPoint");
                Txt("EmptyDetail").Text=loading?LoadingHint():
                    loaded?T("PowerPoint 문서 상태를 확인하고 새로 고침하세요.","Check the presentation and refresh."):
                    missing?T("MasterPPT 또는 언어별 가사 자리표시자가 있는 PPT를 열어 주세요.\n일반 PPT도 위 목록에서 직접 선택할 수 있습니다.",
                        "Open a MasterPPT or a presentation with language placeholders.\nYou can also select a regular presentation from the list above."):
                    docs.Items.Count>0?T("위 목록에서 사용할 문서를 직접 선택할 수 있습니다.","Select a presentation from the list above."):
                    T("열린 문서가 위 목록에 나타납니다.","Open presentations appear in the list above.");
                Visible("Retry",!loading && !checking);
            }
            Btn("StartStop").IsEnabled=loaded && (has || live.On);
            ButtonText("StartStop",live.On?T("쇼 종료   Esc","End show   Esc"):T("쇼 시작   F5","Start show   F5"));
            Btn("StartStop").Background=Color(live.On?"#432A33":"#61E3B5");
            Btn("StartStop").Foreground=Color(live.On?"#FFBFBE":"#0A2620");
            Btn("StartStop").BorderBrush=Color(live.On?"#774554":"#61E3B5");
            Btn("Black").IsEnabled=live.On;
            ButtonText("Black",live.Black?T("블랙 해제   B","Restore   B"):T("블랙   B","Black   B"));
            Btn("Black").Background=Color(live.Black?"#F9CB83":"#06090F");
            Btn("Black").Foreground=Color(live.Black?"#241909":"#F3F6FC");
            // In black, arrows cue a specific slide and need the verified order.
            Btn("Prev").IsEnabled=Btn("Next").IsEnabled=(has && !(Model.Previewing && live.Black)) || (live.On && !live.Black);
            Btn("ReturnLive").IsEnabled=has && live.On && live.SlideId>0;
            Btn("ZoomOut").IsEnabled=has && m.Settings.Columns<10;
            Btn("ZoomIn").IsEnabled=has && m.Settings.Columns>2;
            search.IsEnabled=Btn("SearchGo").IsEnabled=has;
            Txt("Heading").Text=known?s.Display(En):has?T("슬라이드","Slides"):T("운영 화면","Slide control");
            Txt("Heading").ToolTip=Txt("Heading").Text;
            string translated=known ? (En?s.Title:s.Subtitle) : "";
            Txt("Subheading").Text=has ? (translated!="" ? translated+"   /   " : "") + (known?s.Range:"1 – "+deck.Slides.Count)+T("장"," slides") :
                loading?T("가사 준비 중","Loading lyrics"):
                    T("문서 연결 후 가사 카드가 표시됩니다.","Lyric cards appear once connected.");
            var active=m.LiveSong;
            var current=deck.Find(live.SlideId);
            var badge=Get<Border>("LiveBox");
            badge.Background=Color(live.Black?"#382E22":live.On?"#11352D":"#1F2A3B");
            badge.BorderBrush=Color(live.Black?"#A47738":live.On?"#2F7863":"#374357");
            Txt("LiveText").Text=live.On?(live.Black?T("블랙","Black"):T("●  송출 중","●  Live"))+"   "+(live.Index>0?live.Index.ToString():"–"):T("쇼 대기","Standby");
            Txt("LiveText").Foreground=Color(live.Black?"#FFD28B":live.On?"#67EAB9":"#B3C4DA");
            string part=current==null?"":current.Blank?T("빈 장","Blank"):current.PartLabel(En,true);
            string detail=active==null?"":active.Display(En);
            Txt("LiveDetail").Text=!live.On && has ? T(m.FocusNumber+"번부터 시작","Start at slide "+m.FocusNumber) :
                (part!=""?part+"   ":"")+detail;
            Txt("LiveDetail").ToolTip=Txt("LiveDetail").Text;
            Visible("LiveDetail",Txt("LiveDetail").Text!="");
            Visible("Add",deck.Songs.Any(x=>x.Known));
            Btn("Add").IsEnabled=known;
            Visible("First",known && s.FirstLyric>0);
            Visible("Opening",known && deck.At(s.Start).Blank);
            UpdateParts();
            var cue=deck.Find(m.CueId);
            Visible("CueBox",m.Digits!="" || cue!=null);
            Txt("CueText").Text=m.Digits!=""?m.Digits+T("     Enter로 이동","     Enter to go"):
                cue!=null?T("대기  ","Cue  ")+cue.Number+T("    B로 송출","    B to show"):"";
            int typed=Words.Number(m.Digits);
            if(numberWarning && deck.At(typed)!=null)ClearMessage();
            foreach(var row in rows) foreach(var card in row.Cards)card.SetState(m,typed);
            Footer();
        }

        void UpdateParts()
        {
            var parts=Get<WrapPanel>("Parts");
            var song=Model.FocusSong;
            if(song==null || !song.Known) {parts.Children.Clear();return;}

            // Keep the hovered button alive across language, text and playback updates.
            if(!parts.Children.Cast<Button>().Select(b=>(int)b.Tag).SequenceEqual(song.Parts.Select(p=>p.Id))) {
                parts.Children.Clear();
                foreach(var slide in song.Parts) {
                    var button=new Button{Tag=slide.Id,Margin=new Thickness(0,2,6,5),
                        Padding=new Thickness(10,5,10,5),FontSize=13,ToolTip=new ToolTip()};
                    button.Click+=delegate {FocusBoard();Choose(Model.Deck.Find((int)button.Tag));};
                    parts.Children.Add(button);
                }
            }
            var live=Model.Live;
            bool active=live.On && Model.LiveSong==song;
            for(int i=0;i<song.Parts.Count;i++) {
                var p=song.Parts[i];
                var button=(Button)parts.Children[i];
                bool here=active && live.Index>=p.Number && live.Index<p.Number+p.PartTotal;
                button.Content=p.PartLabel(En,false)+"    "+p.Number;
                button.Foreground=Color(here?"#72EDC0":"#BED0EA");
                button.Background=Color(here?"#15382F":"#202A3B");
                var tip=(ToolTip)button.ToolTip;
                var font=p.Lyric(Model.Language)=="" ? LyricFont.Default : LyricFont.For(Model.Language);
                tip.FontFamily=font.Family;
                tip.FlowDirection=font.Direction;
                tip.FontSize=font.TipSize;
                tip.Content=Model.Caption(p);
            }
        }
    }
}
