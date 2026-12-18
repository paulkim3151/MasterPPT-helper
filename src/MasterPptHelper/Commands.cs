using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using Microsoft.Win32;

namespace MasterPptHelper
{
    internal sealed partial class MainWindow
    {
        void FocusBoard() { Keyboard.Focus(Get<Grid>("Root")); }
        readonly string settingsPath=Preferences.FilePath;
        void SaveSettings()
        {
            if(bridge==null || saving)return;
            try { saving=true; JsonFile.Write(settingsPath,Model.Settings); }
            catch(Exception) { Message(T("설정을 저장하지 못했습니다.","Could not save settings.")); }
            finally {saving=false;}
        }
        void BindCommands()
        {
            var sidebar=Get<ColumnDefinition>("SidebarWidth");
            var splitter=Get<GridSplitter>("SidebarSplitter");
            double initialWidth=0;
            splitter.DragStarted+=delegate {initialWidth=sidebar.Width.Value;};
            splitter.DragCompleted+=delegate(object sender,DragCompletedEventArgs e) {
                if(e.Canceled || sidebar.Width.Value==initialWidth)return;
                Model.Settings.SidebarWidth=(int)Math.Round(sidebar.Width.Value);
                SaveSettings();
            };
            splitter.PreviewMouseDoubleClick+=delegate(object sender,MouseButtonEventArgs e) {
                if(e.ChangedButton!=MouseButton.Left)return;
                e.Handled=true;
                Model.Settings.SidebarWidth=0;
                ApplySidebarWidth(Get<Grid>("Root").ActualWidth);
                SaveSettings();
            };
            Click("Refresh",Refresh);Click("Retry",Refresh);
            Click("UiLang",delegate {Model.Settings.English=!En;ClearMessage();Localize();Render();SaveSettings();});
            Click("StartStop",delegate {
                if(!Model.Live.On && CancelStart())return;
                Dispatch(Model.Make(Model.Live.On?ActionKind.Stop:ActionKind.Start));
            });
            Click("Prev",()=>Step(-1));Click("Next",()=>Step(1));Click("Black",()=>Dispatch(Model.Toggle()));
            Click("CancelCue",delegate {Model.Digits="";Model.ClearCue();UpdateStatus();});
            Click("ZoomIn",()=>Zoom(-1));Click("ZoomOut",()=>Zoom(1));
            Click("ReturnLive",delegate {
                scrollPaused=false;Model.Follow=true;Model.Digits="";
                var active=Model.Deck.Find(Model.Live.SlideId);
                if(active!=null) {Model.FocusNumber=active.Number;Scroll();}
                UpdateNavigation();UpdateStatus();
            });
            Click("First",delegate {if(Model.FocusSong!=null) Choose(Model.Deck.At(Model.FocusSong.FirstLyric));});
            Click("Opening",delegate {if(Model.FocusSong!=null) Choose(Model.Deck.At(Model.FocusSong.Start));});
            Click("Songs",()=>SwitchTab(0));Click("Setlist",()=>SwitchTab(1));
            Click("Add",AddSong);Click("Remove",()=>EditSet(0));Click("Up",()=>EditSet(-1));Click("Down",()=>EditSet(1));
            Click("Import",()=>FileSet(false));Click("Export",()=>FileSet(true));
            Click("SearchGo",RunSearch);Click("CloseSearch",CloseSearch);
            DataObject.AddPastingHandler(search,OnSearchPaste);
            search.TextChanged+=delegate {Visible("SearchHint",search.Text.Length==0);};
            search.GotKeyboardFocus+=delegate {Model.Digits="";UpdateStatus();};
            search.LostKeyboardFocus+=delegate {composing=false;Footer();};
            TextCompositionManager.AddPreviewTextInputStartHandler(search,delegate {composing=true;});
            TextCompositionManager.AddPreviewTextInputHandler(search,delegate {composing=false;});
            Window.PreviewKeyDown+=OnKey;
            Window.PreviewMouseWheel+=delegate(object sender,MouseWheelEventArgs e) {
                if(Keyboard.Modifiers==ModifierKeys.Control && board.IsMouseOver) {
                    Zoom(e.Delta>0?-1:1);e.Handled=true;
                }
            };
            board.PreviewMouseWheel+=delegate(object sender,MouseWheelEventArgs e) {
                if(Keyboard.Modifiers==ModifierKeys.None)PauseScroll();
            };
            board.AddHandler(ScrollBar.ScrollEvent,new ScrollEventHandler(delegate {PauseScroll();}),true);
            board.AddHandler(ButtonBase.ClickEvent,new RoutedEventHandler(delegate(object sender,RoutedEventArgs e) {
                var button=e.OriginalSource as Button;
                var card=button==null?null:button.Tag as Card;
                if(card==null)return;
                FocusBoard();
                var fresh=Model.Deck.Find(card.Source.Id);
                if(fresh!=null && fresh.Number==card.Number)Choose(fresh);
            }));
            nav.SelectionChanged+=delegate {if(!listing)Browse(nav.SelectedItem as NavItem);};
            nav.PreviewMouseLeftButtonUp+=delegate(object sender,MouseButtonEventArgs e) {
                var item=ItemsControl.ContainerFromElement(nav,e.OriginalSource as DependencyObject) as ListBoxItem;
                if(item!=null && item.IsSelected) Browse(item.Content as NavItem);
            };
        }
        void Refresh()
        {
            if(bridge!=null)bridge.Refresh();
            if(Model.Target==null) Message(T("열린 PowerPoint 문서를 확인하고 있습니다.","Checking open presentations."));
        }
        static void OnSearchPaste(object sender,DataObjectPastingEventArgs e)
        {
            // A single-line WPF TextBox can discard everything after the first line.
            string text;
            try { text=e.DataObject.GetData(DataFormats.UnicodeText) as string; }
            catch(System.Runtime.InteropServices.ExternalException) { e.CancelCommand();return; }
            if(text==null || text.IndexOfAny(new[]{'\r','\n','\v','\u2028','\u2029'})<0)return;
            e.DataObject=new DataObject(DataFormats.UnicodeText,Words.Clean(text));
            e.FormatToApply=DataFormats.UnicodeText;
        }
        void RunSearch()
        {
            Model.Query=Words.Clean(search.Text);
            Model.Follow=false;
            FocusBoard();UpdateNavigation();UpdateStatus();
            if(nav.Items.Count>0)nav.ScrollIntoView(nav.Items[0]);
        }
        void CloseSearch()
        {
            search.Clear();Model.Query="";FocusBoard();UpdateNavigation();UpdateStatus();
        }
        void SwitchTab(int value)
        {
            tab=value;
            CloseSearch();
        }
        void UpdateNavigation()
        {
            listing=true;
            var items=new List<NavItem>();
            bool searching=Model.Query!="";
            bool set=tab==1 && !searching;
            var deck=Model.Deck;
            var setlist=Model.Settings.Setlist;
            Visible("Tabs",!searching && (deck.Songs.Any(s=>s.Known) || setlist.Count>0 || set));
            Visible("CloseSearch",searching);Visible("SetActions",set);
            Paint("Songs",tab==0);Paint("Setlist",tab==1);
            int pick=-1;
            if(searching) {
                var query=new SearchQuery(Model.Query);
                foreach(var song in deck.Songs.Where(s=>s.Known && query.IndexIn(Words.Clean(s.Title+" "+s.Subtitle))>=0))
                    items.Add(new NavItem {Number=song.Start,Badge="♪",Title=song.Display(En),Description=song.Range,Accent="#6FDDC1"});
                foreach(var s in deck.Search(query)) {
                    var g=deck.Group(s.Number);
                    int slot;
                    string description=Deck.Match(s,query,En,out slot);
                    items.Add(new NavItem{Number=s.Number,Badge=s.Number.ToString(),Title=g.Known?g.Display(En):T("슬라이드 ","Slide ")+s.Number,
                        Description=description,Typeface=LyricFont.For(slot),Accent="#9BBEF8"});
                }
            } else {
                var list=set?setlist.Select(e=>e.Resolve(deck,Model.Target==null?"":Model.Target.Path)).ToList():deck.Songs.Where(g=>g.Known).ToList();
                for(int i=0;i<list.Count;i++) {
                    var g=list[i];
                    if(g==null) {
                        var entry=setlist[i];
                        items.Add(new NavItem{Order=i,Badge="!",Title=string.IsNullOrEmpty(entry.Title)?entry.SongId:entry.Title,
                            Description=T("연결 확인 필요","Check link"),Accent="#FFC187"});
                        continue;
                    }
                    bool live=Model.Live.On && g==Model.LiveSong;
                    if(!set && Model.FocusSong==g)pick=i;
                    items.Add(new NavItem{Order=i,Number=g.Start,Badge=(i+1).ToString("00"),Title=g.Display(En),
                        Description=g.Range+T("장"," slides")+(live?(Model.Live.Black?T("    블랙","    Black"):T("    송출 중","    Live")):""),
                        Accent=live?"#5DE9B4":"#96ABC6"});
                }
                if(set)pick=setIndex;
            }
            int before=nav.SelectedIndex;
            // Changing ItemsSource clears the selection and resets the virtualized
            // viewport. Playback usually changes only the old and new live labels.
            var current=nav.ItemsSource as List<NavItem>;
            if(current!=null && current.Count==items.Count && current.Zip(items,(a,b)=>
                a.Number==b.Number && a.Order==b.Order && a.Badge==b.Badge && a.Title==b.Title).All(same=>same)) {
                for(int i=0;i<items.Count;i++)current[i].UpdateStatus(items[i]);
            } else nav.ItemsSource=items;
            if(searching && before>=0 && before<items.Count && items[before].Number==Model.FocusNumber) pick=before;
            nav.SelectedIndex=pick>=0 && pick<items.Count?pick:-1;
            if(pick>=0 && nav.SelectedItem!=null && (!searching && Model.Follow || set))nav.ScrollIntoView(nav.SelectedItem);
            Btn("Up").IsEnabled=setIndex>0;
            Btn("Down").IsEnabled=setIndex>=0 && setIndex+1<setlist.Count;
            Btn("Remove").IsEnabled=setIndex>=0 && setIndex<setlist.Count;
            Btn("Export").IsEnabled=setlist.Count>0;
            Txt("NavTitle").Text=(searching?T("검색 결과","Results"):set?T("진행 순서","Order"):T("전체 곡","All songs"))+"   "+items.Count;
            Visible("NavEmpty",items.Count==0);
            Txt("NavEmpty").Text=searching?T("검색 결과가 없습니다.","No matches."):set?
                T("곡을 선택한 뒤 ‘＋ 셋리스트’를 눌러 추가하세요.","Select a song and choose ＋ Add."):
                T("곡 정보가 없습니다.","No song information.");
            listing=false;
        }
        void Browse(NavItem item)
        {
            if(item==null)return;
            if(tab==1 && Model.Query=="") {
                setIndex=item.Order;
                Btn("Up").IsEnabled=setIndex>0;
                Btn("Down").IsEnabled=setIndex+1<Model.Settings.Setlist.Count;
                Btn("Remove").IsEnabled=true;
            }
            if(item.Number<=0)return;
            scrollPaused=false;Model.FocusNumber=item.Number;Model.Follow=false;Model.Digits="";
            Scroll();UpdateStatus();
            if(bridge!=null && early==null)bridge.Prioritize(item.Number);
        }
        void AddSong()
        {
            var g=Model.FocusSong;
            if(g==null || !g.Known || Model.Target==null)return;
            var entries=Model.Settings.Setlist;
            if(entries.Count>=2000) {Message(T("셋리스트가 가득 찼습니다.","Setlist is full."));return;}
            entries.Add(SetEntry.Capture(g,Model.Deck,Model.Target.Path));
            setIndex=entries.Count-1; SaveSettings();
            Message(T("셋리스트에 추가했습니다.  ","Added to setlist.  ")+g.Display(En));
            UpdateNavigation();
        }
        void EditSet(int delta)
        {
            var list=Model.Settings.Setlist;
            if(setIndex<0 || setIndex>=list.Count)return;
            var e=list[setIndex];
            int pos=setIndex+delta;
            if(pos<0 || pos>=list.Count)return;
            list.RemoveAt(setIndex);
            if(delta==0)setIndex=Math.Min(setIndex,list.Count-1);
            else { list.Insert(pos,e);setIndex=pos; }
            UpdateNavigation();SaveSettings();
        }
        void FileSet(bool write)
        {
            try {
                const string filter="MasterPPT Setlist (*.json)|*.json";
                if(write) {
                    var save=new SaveFileDialog{Filter=filter,DefaultExt=".json",FileName="setlist.json"};
                    if(save.ShowDialog(Window)==true)JsonFile.Write(save.FileName,Model.Settings.Setlist);
                } else {
                    var open=new OpenFileDialog{Filter=filter};
                    if(open.ShowDialog(Window)!=true)return;
                    var entries=JsonFile.Read<List<SetEntry>>(open.FileName);
                    if(!Preferences.Valid(entries))throw new InvalidDataException();
                    if(Model.Settings.Setlist.Count>0 && MessageBox.Show(Window,T("현재 셋리스트를 불러온 목록으로 교체할까요?","Replace the current setlist?"),
                        Window.Title,MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
                    Model.Settings.Setlist=entries;setIndex=-1;UpdateNavigation();SaveSettings();
                }
            } catch(Exception) {Message(T("셋리스트 파일을 확인하세요.","Check the setlist file."));}
        }
        void Zoom(int delta)
        {
            int n=Math.Max(2,Math.Min(10,Model.Settings.Columns+delta));
            if(n==Model.Settings.Columns)return;
            Model.Settings.Columns=n;BuildRows();Scroll();UpdateStatus();SaveSettings();
        }
        internal void Choose(Slide s,bool numeric=false)
        {
            if(early!=null && Model.Live.On)return;
            if(s==null || s.Id==0) {Message(T("슬라이드 번호를 확인하세요.","Check the slide number."));return;}
            scrollPaused=false;
            if(Model.Live.On && !Model.Live.Black && Model.Digits!="") {
                Model.Digits="";UpdateStatus();
            }
            Dispatch(Model.Choose(s,numeric));
            if(Model.Live.On && Model.Follow && Model.Live.SlideId==s.Id)Scroll();
            if(bridge!=null && early==null)bridge.Prioritize(s.Number);
        }
        void Step(int delta)
        {
            if(early!=null && Model.Live.On)return;
            bool reset=Model.Digits!="" || !Model.Follow;
            scrollPaused=false;Model.Digits="";
            Dispatch(Model.Step(delta),reset);
            if(bridge!=null && early==null && (!Model.Live.On || Model.Live.Black))
                bridge.Prioritize(Model.FocusNumber);
        }
        void PauseScroll()
        {
            if(!Model.Live.On)return;
            scrollPaused=true;
            scrollVersion++;
        }
        bool CancelStart()
        {
            if(bridge==null || !bridge.CancelStart())return false;
            UpdateStatus();
            return true;
        }
        void Dispatch(Request request,bool reset=false)
        {
            if(request!=null && early!=null)return;
            if(request!=null && bridge!=null) bridge.Command(request);
            // A live step changes no cards until confirmation. Clear local input
            // or browsing even if an animation keeps PowerPoint on the same slide.
            if(request!=null && !reset && (request.Kind==ActionKind.Next || request.Kind==ActionKind.Previous))return;
            // A jump to a different slide will redraw on PowerPoint confirmation.
            // Scrolling now would bring the previous live song back into view.
            if(request!=null && request.Kind==ActionKind.Move && request.Id!=Model.Live.SlideId)return;
            if(request==null)Scroll();
            UpdateNavigation();UpdateStatus();
        }
        void OnKey(object sender,KeyEventArgs e)
        {
            if(e.Key==Key.Escape && !Model.Live.On && CancelStart()) {e.Handled=true;return;}
            if(docs.IsDropDownOpen || language.IsDropDownOpen || secondary.IsDropDownOpen)return;
            if(LanguageMenuOpen) {
                if(e.Key==Key.Escape) {CloseLanguageMenu();e.Handled=true;}
                return;
            }
            if(e.Key==Key.F && Keyboard.Modifiers==ModifierKeys.Control) {
                search.Focus();search.SelectAll();e.Handled=true;return;
            }
            if(e.Key==Key.F5 && Keyboard.Modifiers==ModifierKeys.None && !composing && !Model.Live.On) {
                if(!e.IsRepeat)Dispatch(Model.Make(ActionKind.Start));
                e.Handled=true;return;
            }
            if(search.IsKeyboardFocusWithin) {
                if(e.Key==Key.ImeProcessed || composing)return;
                if(e.Key==Key.Enter) {RunSearch();e.Handled=true;}
                else if(e.Key==Key.Escape) {CloseSearch();e.Handled=true;}
                return;
            }
            if(Keyboard.Modifiers!=ModifierKeys.None)return;
            var k=e.Key;
            int digit=k>=Key.D0 && k<=Key.D9?k-Key.D0:k>=Key.NumPad0 && k<=Key.NumPad9?k-Key.NumPad0:-1;
            if(digit>=0 && Model.Deck.Slides.Count>0) {
                if(!e.IsRepeat && Model.Digits.Length<9)Model.Digits+=digit;
                UpdateStatus();e.Handled=true;return;
            }
            if(e.IsRepeat && k!=Key.Back) {e.Handled=true;return;}
            if(k==Key.Escape) {
                if(Model.Digits!="") {Model.Digits="";UpdateStatus();}
                else if(Model.Query!="")CloseSearch();
                else if(Model.Live.On)Dispatch(Model.Make(ActionKind.Stop));
            } else if(k==Key.Back && Model.Digits!="") {
                Model.Digits=Model.Digits.Substring(0,Model.Digits.Length-1);UpdateStatus();
            } else if(k==Key.Enter && Model.Digits!="") {
                var target=Model.Deck.At(Words.Number(Model.Digits));
                Model.Digits="";UpdateStatus();
                if(target!=null)Choose(target,true);
                else Message(T("유효한 슬라이드 번호를 입력하세요.","Slide number out of range."),invalidNumber:true);
            } else if(k==Key.B && Model.Live.On) {Model.Digits="";Dispatch(Model.Toggle());}
            else if(k==Key.Left || k==Key.Up) Step(-1);
            else if(k==Key.Right || k==Key.Down) Step(1);
            else return;
            e.Handled=true;
        }
    }
}
