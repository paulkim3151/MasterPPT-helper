using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static void DragSidebar(GridSplitter splitter,double distance)
        {
            splitter.RaiseEvent(new DragStartedEventArgs(0,0){RoutedEvent=Thumb.DragStartedEvent});
            splitter.RaiseEvent(new DragDeltaEventArgs(distance,0){RoutedEvent=Thumb.DragDeltaEvent});
            splitter.UpdateLayout();
            splitter.RaiseEvent(new DragCompletedEventArgs(distance,0,false){RoutedEvent=Thumb.DragCompletedEvent});
        }

        static bool Sidebar()
        {
            var path=Path.Combine(work,Guid.NewGuid().ToString("N")+".json");
            var settings=new Preferences();
            var v=new MainWindow(settings,false);
            try {
                v.Select(new Document{Key=1,Name="Example.pptx",Path="test",Version="14.0"});
                var slides=Enumerable.Range(1,10).Select(SampleSlide).ToList();
                slides[0].SearchText="";slides[0].Lyrics.Clear();slides[0].Tags.Clear();slides[0].Tags["SLIDE_TYPE"]="BLANK";
                v.LoadPages(1,slides);
                v.ShowPlayback(1,new LiveState{Session=4,SlideId=303,Index=3,State=3});
                v.Choose(slides[4]);
                var root=(Grid)v.Window.Content;
                var splitter=(GridSplitter)v.Window.FindName("SidebarSplitter");
                var column=(ColumnDefinition)v.Window.FindName("SidebarWidth");
                var board=(ListBox)v.Window.FindName("Board");
                Render(v,"sidebar-default",1280,700);
                Check(column.ActualWidth==244 && settings.SidebarWidth==0,"responsive default");
                foreach(int x in new[]{-3,3}) {
                    // The test window is rendered off screen, so check the visual hit target.
                    var hit=VisualTreeHelper.HitTest(root,new Point(column.ActualWidth+x,180));
                    Check(hit!=null && (hit.VisualHit==splitter || splitter.IsAncestorOf(hit.VisualHit)),"draggable area beside divider "+x);
                }
                var initialBoard=board.ActualWidth;
                DragSidebar(splitter,100);
                Render(v,"sidebar-wide",1280,700);
                Check(column.ActualWidth==344 && settings.SidebarWidth==344 && board.ActualWidth==initialBoard-100,"drag transfers width from board");
                Check(v.Model.Live.Black && v.Model.Live.Index==3 && v.Model.CueId==305,"drag preserves show and cue");
                Click(v,"UiLang");
                Check(((string)splitter.ToolTip).Contains("Drag") && settings.SidebarWidth==344,"English tooltip and unchanged width");
                Click(v,"UiLang");
                JsonFile.Write(path,settings);
                Render(v,"sidebar-small",853,392);
                // Layout rounding can shift both the window and the sidebar by a fraction of a DIP.
                double scale=VisualTreeHelper.GetDpi(root).DpiScaleX;
                Check(Math.Round((root.ActualWidth-column.ActualWidth)*scale)==Math.Round(620*scale) &&
                    settings.SidebarWidth==344,"small window clamps without replacing preference");
                foreach(var name in new[]{"SidebarSplitter","Opening","LanguageLabel","LanguageMenu","ZoomIn","Black","Board"})
                    Check(InFrame(root,(FrameworkElement)v.Window.FindName(name)),name+" fits at small size");
                Click(v,"UiLang");
                Render(v,"sidebar-small-en",853,392);
                var opening=(Button)v.Window.FindName("Opening");
                var label=(TextBlock)v.Window.FindName("LanguageLabel");
                Check(InFrame(root,opening) && InFrame(root,label) &&
                    opening.TranslatePoint(new Point(opening.ActualWidth,0),label).X<=-5,
                    "English lyric language label clears song actions at maximum sidebar width");
                Click(v,"UiLang");
                Render(v,"sidebar-restored",1400,750);
                Check(column.ActualWidth==344,"custom width restored on expanding window");
                DragSidebar(splitter,-2000);
                Check(settings.SidebarWidth==168,"minimum sidebar width");
                DragSidebar(splitter,2000);
                Check(settings.SidebarWidth==700,"maximum sidebar width");
            } finally {v.Window.Close();}
            try {
                v=new MainWindow(JsonFile.Read<Preferences>(path),false);
                var column=(ColumnDefinition)v.Window.FindName("SidebarWidth");
                var splitter=(GridSplitter)v.Window.FindName("SidebarSplitter");
                Render(v,"sidebar-reopened",1280,700);
                Check(column.ActualWidth==344,"width restored from preferences");
                splitter.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice,Environment.TickCount,MouseButton.Left)
                    {RoutedEvent=Control.PreviewMouseDoubleClickEvent});
                Render(v,"sidebar-reset",1280,700);
                Check(column.ActualWidth==244 && v.Model.Settings.SidebarWidth==0,"double-click restores automatic width");
            } finally {v.Window.Close();File.Delete(path);}
            return true;
        }
    }
}
