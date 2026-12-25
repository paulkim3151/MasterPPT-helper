using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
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
        readonly ComboBox docs, language, secondary;
        readonly ListBox nav,board;
        readonly TextBox search;
        readonly ObservableCollection<CardRow> rows=new ObservableCollection<CardRow>();
        int[] rowByNumber=new int[1];
        int scrollVersion;
        bool scrollPaused;
        readonly DispatcherTimer resize,toast,progressTimer;
        LoadTrace progress;
        SyncProgress displayedProgress;
        DiscoveryTrace discovery;
        CancellationTokenSource preload;
        StartupPreview early;
        string discoveryHint;
        bool listing,wasConnected,settingDocs,composing,saving;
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

        public MainWindow(Preferences settings,bool connect=true,Func<Dispatcher,PowerPointBridge> createBridge=null)
        {
            Model=new OperatorModel(settings);
            using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("Window.xaml"))
                Window=(Window)XamlReader.Load(stream);
            Window.FontFamily=LyricFont.Default.Family;
            Window.Title="MasterPPT Helper v"+BuildInfo.Version;
            Window.Width=Math.Max(Window.MinWidth,Math.Min(Window.Width,SystemParameters.WorkArea.Width-26));
            Window.Height=Math.Max(Window.MinHeight,Math.Min(Window.Height,SystemParameters.WorkArea.Height-28));
            if(SystemParameters.WorkArea.Width<1130 || SystemParameters.WorkArea.Height<700) Window.WindowState=WindowState.Maximized;
            docs=Get<ComboBox>("Documents");language=Get<ComboBox>("Language");
            secondary=Get<ComboBox>("SecondaryLanguage");
            nav=Get<ListBox>("Nav");board=Get<ListBox>("Board");search=Get<TextBox>("Search");
            board.ItemsSource=rows;
            resize=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(90)};
            resize.Tick+=delegate {resize.Stop();BuildRows();Scroll();};
            toast=new DispatcherTimer{Interval=TimeSpan.FromSeconds(4)};
            toast.Tick+=delegate {ClearMessage();Footer();};
            progressTimer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(500)};
            progressTimer.Tick+=delegate {
                if(discovery!=null) {
                    if(discovery.Hint(En)!=discoveryHint)UpdateStatus();
                    if(!discovery.Active)StopProgress();
                    return;
                }
                if(progress==null || !progress.Active) {StopProgress();UpdateStatus();return;}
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
                Btn("LanguageMenu").Width=Math.Min(156,Math.Max(100,args.NewSize.Width-480));
            };
            board.SizeChanged+=delegate(object sender,SizeChangedEventArgs args) {
                if(args.WidthChanged){resize.Stop();resize.Start();}
                else if(args.HeightChanged && !scrollPaused)Scroll();
            };
            if(connect) {
                bridge=createBridge==null ? new PowerPointBridge(Window.Dispatcher) : createBridge(Window.Dispatcher);
                Window.Activated+=delegate {bridge.SetHelperActive(true);};
                Window.Deactivated+=delegate {bridge.SetHelperActive(false);};
                bridge.Documents+=ShowDocuments;
                bridge.Loading+=ShowLoading;
                bridge.Preview+=ShowPreview;
                bridge.Loaded+=LoadPages;
                bridge.Changed+=ApplyChange;
                bridge.Playback+=ShowPlayback;
                bridge.Notice+=Notify;
                bridge.VersionKnown+=value=>{
                    foreach(var item in docs.Items.OfType<Document>())item.Version=value;
                    Footer();
                };
                TrackDiscovery(bridge.Discovery);
                if(createBridge==null)StartPreload();
            }
            docs.SelectionChanged+=delegate {if(!settingDocs) Select(docs.SelectedItem as Document);};
            BindLanguageMenu();
            docs.DropDownClosed+=delegate {FocusBoard();};
            Window.Closed+=delegate {
                resize.Stop();toast.Stop();StopProgress();StopPreload();
                if(bridge!=null)bridge.Dispose();
            };
            Window.Deactivated+=delegate {if(Model.Digits!=""){Model.Digits="";UpdateStatus();}};
            BindCommands();
            BindUpdates();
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
            UpdateBadge();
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
            Txt("PrimaryLabel").Text=T("주 언어","Primary");
            Txt("SecondaryLabel").Text=T("보조 언어","Secondary");
            Btn("SwapLanguages").ToolTip=T("두 언어 순서 바꾸기","Swap languages");
            ButtonText("ApplyLanguages",T("적용","Apply"));
            ButtonText("CancelLanguages",T("취소","Cancel"));
            Get<GridSplitter>("SidebarSplitter").ToolTip=T("드래그로 사이드바 너비 조절 · 더블클릭으로 기본 너비 복원",
                "Drag to resize the sidebar. Double-click to restore the default width.");
        }

        void StartPreload()
        {
            preload=new CancellationTokenSource();
            var token=preload.Token;
            Task.Run(()=>StartupPreview.Watch(token,preview=>{
                if(!token.IsCancellationRequested)Window.Dispatcher.BeginInvoke(new Action(()=>{
                    if(!token.IsCancellationRequested && discovery!=null && discovery.Active)ShowEarly(preview);
                }));
            }));
        }
        void StopPreload()
        {
            if(preload==null)return;
            preload.Cancel();preload.Dispose();preload=null;
        }
        internal void ShowEarly(StartupPreview preview)
        {
            if(wasConnected || Model.Target!=null || docs.Items.Count!=0)return;
            early=preview;
            if(preview==null) {
                Model.Reset(null);search.Clear();setIndex=-1;
                LoadLog.Startup("preload discarded");
            } else {
                Model.Replace(new Deck(preview.Pages),true);
                Window.Dispatcher.BeginInvoke(new Action(()=>{
                    if(early==preview)LoadLog.Startup("preload UI ready count="+preview.Pages.Count);
                }),DispatcherPriority.Loaded);
            }
            Render();
        }
        internal void ShowDocuments(List<Document> list)
        {
            var selected=Model.Target==null ? null : list.FirstOrDefault(p=>p.Key==Model.Target.Key);
            if(!wasConnected && selected==null) selected=Document.AutoPick(list);
            if(list.Count>0)StopPreload();
            if(early!=null && Model.Target==null && list.Count>0 &&
               (selected==null || !early.Matches(selected.Path)))ShowEarly(null);
            settingDocs=true;
            docs.ItemsSource=list;docs.SelectedItem=selected;
            docs.IsEnabled=list.Count>0 && !Model.Live.On;
            docs.ToolTip=selected==null ? null : selected.Path;
            settingDocs=false;
            if(Model.Target!=null && selected!=null && Model.Target.Key==selected.Key &&
                (early==null || early.Matches(selected.Path))) Model.Target=selected;
            else if(selected!=null || Model.Target!=null) Select(selected);
            else UpdateStatus();
        }
        internal void Select(Document target)
        {
            StopProgress();StopPreload();
            wasConnected|=target!=null;
            if(target!=null && early!=null && early.Matches(target.Path)) {
                Model.Target=target;
                Model.Digits="";
            } else {
                early=null;
                Model.Reset(target);
                search.Clear();setIndex=-1;
            }
            scrollPaused=false;
            status=target==null?"offline":"loading";
            docs.ToolTip=target==null?null:target.Path;
            ClearMessage();
            if(early==null)Render();else UpdateStatus();
            if(bridge!=null)bridge.SelectWithPreview(target==null?0:target.Key,early);
        }
        bool Current(int key) {return Model.Target!=null && Model.Target.Key==key;}
        internal void TrackDiscovery(DiscoveryTrace trace)
        {
            discovery=trace;
            progressTimer.Start();
        }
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
            discovery=null;discoveryHint=null;
            progress=null;
        }
        internal void ShowPreview(int key,List<Slide> pages)
        {
            if(!Current(key) || progress==null || (early==null && Model.Deck.Slides.Count!=0))return;
            early=null;
            Model.Replace(new Deck(pages),true);
            Render();
        }
        internal void LoadPages(int key,List<Slide> pages)
        {
            if(!Current(key))return;
            bool reuse=early!=null && early.Pages.SequenceEqual(pages);
            early=null;
            StopProgress();
            if(status=="loading") status=pages.Any(s=>s.Pending)?"sync":"ready";
            if(reuse) {
                // Preserve the operator's scroll position and search results.
                Model.Replace(Model.Deck);
                UpdateNavigation();UpdateStatus();
            } else {
                Model.Replace(new Deck(pages));Render();
            }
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
                // Editing a duplicate start can also change a marker on another row.
                var changed=new HashSet<Slide>(before.Parts);
                changed.SymmetricExceptWith(after.Parts);
                changed.Add(s);
                foreach(int row in changed.Select(p=>rowByNumber[p.Number]).Distinct())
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
            var previous=Model.Live;
            var previousSong=Model.LiveSong;
            var previousFocus=Model.FocusSong;
            int focusNumber=Model.FocusNumber, priorSetIndex=setIndex;
            if(state.On && !Model.Live.On)ClearMessage();
            if(state.Session!=Model.Live.Session)scrollPaused=false;
            Model.Confirm(state);
            if(state.On!=previous.On)RefreshUpdates();
            var from=Model.Deck.Find(previous.SlideId);
            var to=Model.Deck.Find(state.SlideId);
            bool step=state.On && previous.Session==state.Session && !previous.Black && !state.Black &&
                early==null && from!=null && to!=null;
            if(step) {
                // Update confirmed indicators before sidebar work. Look up IDs in the
                // current deck, since a live index may already reflect a reorder.
                UpdateLiveText();
                int typed=Words.Number(Model.Digits);
                UpdateCard(from.Number,typed);
                UpdateCard(to.Number,typed);
                if(focusNumber!=from.Number && focusNumber!=Model.FocusNumber)UpdateCard(focusNumber,typed);
                if(previousFocus==Model.FocusSong)UpdateParts(highlightsOnly:true);
                else UpdateSong();
            } else UpdateStatus();
            if(Model.Follow && tab==1 && Model.FocusSong!=null && Model.Settings.Setlist.Count>0) {
                var list=Model.Settings.Setlist;
                if(setIndex<0 || setIndex>=list.Count || list[setIndex].Resolve(Model.Deck,Model.Target.Path)!=Model.FocusSong)
                    setIndex=list.FindIndex(e=>e.Resolve(Model.Deck,Model.Target.Path)==Model.FocusSong);
            }
            if(Model.Query!="") {
                // Search hits depend on deck content, not on the slide on air.
                var hit=nav.SelectedItem as NavItem;
                if(hit!=null && hit.Number!=Model.FocusNumber)nav.SelectedIndex=-1;
            } else if(!step || previousSong!=Model.LiveSong || previousFocus!=Model.FocusSong || priorSetIndex!=setIndex)
                UpdateNavigation();
            if(Model.Follow && state.On && !scrollPaused)Scroll();
        }
        void UpdateCard(int number,int typed)
        {
            if(number<1 || number>=rowByNumber.Length)return;
            var cards=rows[rowByNumber[number]].Cards;
            cards[number-cards[0].Number].SetState(Model,typed);
        }
        void Notify(int key,string code)
        {
            if(!Current(key))return;
            if(code=="outsideShow") {
                Message(T("선택한 장이 PowerPoint 쇼 범위에 없습니다. 범위 안의 장을 선택하세요.",
                    "Slide outside the PowerPoint show range. Select a slide in the show."));
            } else if(code=="startDone" || code=="startSent") {
                UpdateStatus();
            } else if(code=="startTimeout") {
                Message(T("PowerPoint 응답이 늦어 쇼 시작을 취소했습니다. 다시 시도하세요.",
                    "PowerPoint took too long. Start cancelled. Please try again."));
            } else if(code=="closeMaster") {
                Message(T("마스터 보기를 닫고 쇼를 시작하세요.","Close Master View before starting the show."));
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
        SyncProgress CurrentProgress()
        {
            var snapshot=bridge==null ? null : bridge.Progress;
            return status=="sync" && snapshot!=null && Current(snapshot.Key) ? snapshot : null;
        }
        void Footer()
        {
            displayedProgress=CurrentProgress();
            var l=Model.Live;
            Visible("ConnectionSpinner",(!l.On && bridge!=null && (bridge.PendingStart!=null || bridge.SendingStart)) || early!=null || discoveryHint!=null || progress!=null || WaitingForSlides);
            Txt("Help").Foreground=Color(toastText!=""?"#FFD38F":"#AAB9CB");
            if(early!=null) {
                Txt("Help").Text=T("저장본 미리보기   ·   검색 가능   ·   쇼 제어 대기","Saved preview   ·   Search available   ·   Show controls locked");
                Txt("Connection").Text=discoveryHint??(progress!=null?progress.Hint(En):T("문서 확인 중","Checking presentation"));
                return;
            }
            if(discoveryHint!=null) {
                Txt("Help").Text=toastText;
                Txt("Connection").Text=T("문서 확인 중","Checking presentations");
                return;
            }
            Txt("Help").Text=bridge!=null && bridge.PendingStart!=null ?
                T("PowerPoint에서 쇼 시작 준비 중   ·   Esc  취소","Preparing the show in PowerPoint   ·   Esc  Cancel") :
                toastText!=""?toastText:
                WaitingForSlides?LoadingShortcuts():
                T("← →  이전·다음      B  블랙      숫자 + Enter  이동      Ctrl+F  검색      ","← →  Navigate      B  Black      Number + Enter  Go      Ctrl+F  Search      ")+
                (Model.Digits!="" || Model.Query!="" || search.IsKeyboardFocusWithin ? T("Esc  취소","Esc  Cancel") :
                    l.On?T("Esc  쇼 종료","Esc  End show"):T("F5  쇼 시작","F5  Start show"));
            Txt("Connection").ToolTip=status=="dirty" ? T("편집·선택·송출한 장을 자동 반영합니다. 전체 가사는 저장하거나 새로 고침하면 반영됩니다.",
                "Edited, selected and live slides update automatically. Save or refresh to update all lyrics.") : null;
            string state=bridge!=null && (bridge.PendingStart!=null || bridge.SendingStart)?T("쇼 시작 중","Starting show"):
                status=="ready"?T("연결됨","Connected"):status=="loading"?T("불러오는 중","Loading"):
                status=="master"?T("연결됨 · 마스터 편집 중","Connected · Editing master"):
                status=="dirty"?T("연결됨 · 미저장","Connected · Unsaved"):
                status=="sync"?T("동기화 중","Syncing"):status=="busy"?T("응답 대기","Busy"):T("재연결 중","Reconnecting");
            if(progress!=null && !WaitingForSlides) {
                // Keep existing cards and controls available during refresh.
                Txt("Connection").Text=(Model.Previewing?T("저장본 미리보기   ·   ","Saved preview   ·   "):"")+progress.Hint(En);
                return;
            }
            Txt("Connection").Text=Model.Target==null?T("연결 대기","Disconnected"):
                "PowerPoint"+(string.IsNullOrEmpty(Model.Target.Version)?"":" "+Model.Target.Version)+"   ·   "+
                (displayedProgress!=null ? displayedProgress.Text(En) :
                    state+(WaitingForSlides?"":"   ·   "+Model.Deck.Slides.Count+T("장"," slides")));
        }

        void Render()
        {
            RefreshLanguages();
            BuildRows();UpdateNavigation();UpdateStatus();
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
                double offset=Math.Min(top*h,viewer.ScrollableHeight);
                if(Math.Abs(viewer.VerticalOffset-offset)>.5)viewer.ScrollToVerticalOffset(offset);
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
        void UpdateLiveText()
        {
            var m=Model;var live=m.Live;
            var active=m.LiveSong;
            var current=m.Deck.Find(live.SlideId);
            Txt("LiveText").Text=live.On?(live.Black?T("블랙","Black"):T("●  송출 중","●  Live"))+"   "+(live.Index>0?live.Index.ToString():"–"):T("쇼 대기","Standby");
            string part=current==null?"":current.Blank?T("빈 장","Blank"):current.PartLabel;
            string detail=active==null?"":active.Display(En);
            Txt("LiveDetail").Text=!live.On && m.Deck.Slides.Count>0 ? T(m.FocusNumber+"번부터 시작","Start at slide "+m.FocusNumber) :
                (part!=""?part+"   ":"")+detail;
            Txt("LiveDetail").ToolTip=Txt("LiveDetail").Text;
            Visible("LiveDetail",Txt("LiveDetail").Text!="");
        }
        void UpdateSong()
        {
            var deck=Model.Deck;var s=Model.FocusSong;
            bool has=deck.Slides.Count>0,known=s!=null && s.Known;
            Txt("Heading").Text=known?s.Display(En):has?T("슬라이드","Slides"):T("운영 화면","Slide control");
            Txt("Heading").ToolTip=Txt("Heading").Text;
            string translated=known ? (En?s.Title:s.Subtitle) : "";
            Txt("Subheading").Text=has ? (translated!="" ? translated+"   /   " : "") + (known?s.Range:"1 – "+deck.Slides.Count)+T("장"," slides") :
                WaitingForSlides?T("가사 준비 중","Loading lyrics"):
                    T("문서 연결 후 가사 카드가 표시됩니다.","Lyric cards appear once connected.");
            Btn("Add").IsEnabled=early==null && known;
            Visible("First",known && s.FirstLyric>0);
            Visible("Opening",known && deck.At(s.Start).Blank);
            UpdateParts();
        }
        void UpdateStatus()
        {
            var m=Model;var deck=m.Deck;var live=m.Live;
            var start=bridge==null?null:bridge.PendingStart;
            if(start!=null && (live.On || m.Target==null || m.Target.Key!=start.Document ||
                m.FocusNumber!=start.ExpectedNumber || deck.At(m.FocusNumber)==null || deck.At(m.FocusNumber).Id!=start.Id)) {
                bridge.CancelStart();start=null;
            }
            bool has=deck.Slides.Count>0;
            bool loaded=m.Target!=null;
            Txt("PickHint").Text=early!=null?Path.GetFileName(early.FileName):T("열린 PowerPoint 문서 선택","Select an open PowerPoint file");
            Visible("PickHint",!loaded);Visible("Empty",!has);
            docs.IsEnabled=docs.Items.Count>0 && !live.On;
            bool loading=WaitingForSlides;
            discoveryHint=discovery!=null && !loaded ? discovery.Hint(En) : null;
            bool finding=discoveryHint!=null;
            bool checking=!loaded && !wasConnected && docs.Items.OfType<Document>().Any(p=>p.Checking);
            Visible("DiscoveryBar",finding);
            Visible("EmptySpinner",!has && (finding || checking || loading));
            Visible("LiveSpinner",early!=null);
            if(!has) {
                var items=docs.Items.OfType<Document>();
                bool initial=!loaded && !wasConnected && docs.Items.Count>0;
                bool missing=initial && !checking && !items.Any(p=>p.Candidate);
                Txt("EmptyTitle").Text=finding?T("PowerPoint 문서를 확인하고 있습니다","Checking PowerPoint presentations"):
                    loading?T("가사를 불러오는 중입니다","Loading slides"):
                    loaded?T("표시할 슬라이드가 없습니다","No slides to display"):
                    checking?T("MasterPPT를 확인하고 있습니다","Checking open presentations"):
                    missing?T("MasterPPT를 찾지 못했습니다","No MasterPPT found"):
                    initial?T("자동 선택 후보가 여러 개입니다","Multiple presentations match"):
                    docs.Items.Count>0?T("대상 문서를 선택하세요","Choose a presentation"):
                    T("PowerPoint에서 문서를 열어 주세요","Open a presentation in PowerPoint");
                Txt("EmptyDetail").Text=finding?discoveryHint:loading?LoadingHint():
                    loaded?T("PowerPoint 문서 상태를 확인하고 새로 고침하세요.","Check the presentation and refresh."):
                    missing?T("MasterPPT 또는 언어별 가사 자리표시자가 있는 PPT를 열어 주세요.\n일반 PPT도 위 목록에서 직접 선택할 수 있습니다.",
                        "Open a MasterPPT or a presentation with language placeholders.\nYou can also select a regular presentation from the list above."):
                    docs.Items.Count>0?T("위 목록에서 사용할 문서를 직접 선택할 수 있습니다.","Select a presentation from the list above."):
                    T("열린 문서가 위 목록에 나타납니다.","Open presentations appear in the list above.");
                Visible("Retry",!finding && !loading && !checking);
            }
            bool sending=!live.On && bridge!=null && bridge.SendingStart;
            Btn("StartStop").IsEnabled=early==null && loaded && (has || live.On) && !sending;
            Get<System.Windows.Shapes.Path>("StartSpinner").Stroke=Color(start!=null?"#0A4236":"#ABFFE1");
            Visible("StartSpinner",!live.On && (start!=null || sending ||
                (!Btn("StartStop").IsEnabled && (finding || checking || loading || early!=null))));
            ButtonText("StartStop",live.On?T("쇼 종료   Esc","End show   Esc"):
                sending?T("쇼 시작 중","Starting show"):
                start!=null?T("시작 취소   Esc","Cancel   Esc"):T("쇼 시작   F5","Start show   F5"));
            Btn("StartStop").Background=Color(live.On?"#432A33":"#61E3B5");
            Btn("StartStop").Foreground=Color(live.On?"#FFBFBE":"#0A2620");
            Btn("StartStop").BorderBrush=Color(live.On?"#774554":"#61E3B5");
            Btn("Black").IsEnabled=early==null && live.On;
            ButtonText("Black",live.Black?T("블랙 해제   B","Restore   B"):T("블랙   B","Black   B"));
            Btn("Black").Background=Color(live.Black?"#F9CB83":"#06090F");
            Btn("Black").Foreground=Color(live.Black?"#241909":"#F3F6FC");
            // In black, arrows cue a specific slide and need the verified order.
            Btn("Prev").IsEnabled=Btn("Next").IsEnabled=(has && !(Model.Previewing && live.Black)) || (live.On && !live.Black);
            Btn("ReturnLive").IsEnabled=has && live.On && live.SlideId>0;
            Btn("ZoomOut").IsEnabled=has && m.Settings.Columns<10;
            Btn("ZoomIn").IsEnabled=has && m.Settings.Columns>2;
            search.IsEnabled=Btn("SearchGo").IsEnabled=has;
            UpdateSong();
            UpdateLiveText();
            var badge=Get<Border>("LiveBox");
            badge.Background=Color(live.Black?"#382E22":live.On?"#11352D":"#1F2A3B");
            badge.BorderBrush=Color(live.Black?"#A47738":live.On?"#2F7863":"#374357");
            Txt("LiveText").Foreground=Color(live.Black?"#FFD28B":live.On?"#67EAB9":"#B3C4DA");
            Visible("Add",deck.Songs.Any(x=>x.Known));
            if(early!=null) {
                Txt("LiveText").Text=T("저장본 미리보기","Saved preview");
                Txt("LiveDetail").Text=T("PowerPoint 확인 중","Verifying PowerPoint");
                Txt("LiveDetail").ToolTip=Txt("LiveDetail").Text;
                Visible("LiveDetail",true);
                Btn("Prev").IsEnabled=Btn("Next").IsEnabled=!live.On;
            }
            var cue=deck.Find(m.CueId);
            Visible("CueBox",m.Digits!="" || cue!=null);
            Txt("CueText").Text=m.Digits!=""?m.Digits+T("     Enter로 이동","     Enter to go"):
                cue!=null?T("대기  ","Cue  ")+cue.Number+T("    B로 송출","    B to show"):"";
            int typed=Words.Number(m.Digits);
            if(numberWarning && deck.At(typed)!=null)ClearMessage();
            foreach(var row in rows) foreach(var card in row.Cards)card.SetState(m,typed);
            Footer();
        }

        void UpdateParts(bool highlightsOnly=false)
        {
            var parts=Get<WrapPanel>("Parts");
            var song=Model.FocusSong;
            if(song==null || !song.Known) {parts.Children.Clear();return;}

            // Keep the hovered button alive across language, text and playback updates.
            if(!parts.Children.Cast<Button>().Select(b=>(int)b.Tag).SequenceEqual(song.Parts.Select(p=>p.Id))) {
                highlightsOnly=false;
                parts.Children.Clear();
                foreach(var slide in song.Parts) {
                    var button=new Button{Tag=slide.Id,Margin=new Thickness(0,2,6,5),
                        Padding=new Thickness(12,6,12,6),MinWidth=54,FontSize=16,
                        BorderThickness=new Thickness(2),ToolTip=new ToolTip()};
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
                if(highlightsOnly && (button.FontWeight==FontWeights.Bold)==here)continue;
                button.Content=p.PartButtonLabel;
                button.Foreground=Color(here?"#79F0C5":"#BBC8DB");
                button.Background=Color(here?"#123A30":"#1B2535");
                button.BorderBrush=Color(here?"#49CDA2":"#2C384A");
                button.FontWeight=here?FontWeights.Bold:FontWeights.SemiBold;
                if(highlightsOnly)continue;
                var tip=(ToolTip)button.ToolTip;
                var pair=LyricPair.Create(Model,p,Model.Language,Model.SecondaryLanguage);
                tip.ContentTemplate=pair==null?null:(DataTemplate)Window.Resources["PairTip"];
                if(pair!=null) {
                    tip.FontFamily=LyricFont.Default.Family;
                    tip.FlowDirection=FlowDirection.LeftToRight;
                    tip.Content=pair;
                    continue;
                }
                var font=p.Lyric(Model.Language)=="" ? LyricFont.Default : LyricFont.For(Model.Language);
                tip.FontFamily=font.Family;
                tip.FlowDirection=font.Direction;
                tip.FontSize=font.TipSize;
                tip.Content=Model.Caption(p);
            }
        }
    }
}
