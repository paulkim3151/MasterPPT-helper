using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static void DualLyrics(List<Slide> legacy)
        {
            var file=Path.Combine(work,"dual-settings.json");
            File.WriteAllText(file,"{\"Language\":10,\"Columns\":5,\"Setlist\":[]}");
            var settings=JsonFile.Read<Preferences>(file);
            Check(settings.SecondaryLanguage==0,"older settings use a single language");
            var v=new MainWindow(settings,false);
            try {
                var m=v.Model;
                var root=(Grid)v.Window.Content;
                var board=(ListBox)v.Window.FindName("Board");
                var primary=(ComboBox)v.Window.FindName("Language");
                var other=(ComboBox)v.Window.FindName("SecondaryLanguage");
                var overlay=(Grid)v.Window.FindName("LanguageOverlay");
                Func<string> summary=()=>AutomationProperties.GetName((Button)v.Window.FindName("LanguageMenu"));
                Func<int,Card> card=n=>board.Items.Cast<CardRow>().SelectMany(r=>r.Cards).Single(c=>c.Number==n);
                Func<int,Button> button=n=>Descendants<Button>(board).Single(b=>b.Tag is Card && ((Card)b.Tag).Number==n);
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT.pptx",Path="sample"}});
                v.LoadPages(1,legacy);
                v.ShowPlayback(1,OnAir(m.Deck,3));
                Render(v,"dual-before",1460,900);
                double original=card(3).Height;
                Click(v,"LanguageMenu");
                other.SelectedValue=10;
                Check(!((Button)v.Window.FindName("ApplyLanguages")).IsEnabled,"cannot apply duplicate language");
                other.SelectedValue=11;
                Render(v,"dual-menu",1460,900);
                Check(m.SecondaryLanguage==0 && overlay.Visibility==Visibility.Visible,"selection remains pending");
                KeyPress(v,Key.Escape);
                Check(overlay.Visibility==Visibility.Collapsed && m.Live.Index==3 && (int)other.SelectedValue==0,"Escape cancels language changes");
                SetLanguage(v,10,11);
                Render(v,"dual-lyrics",1460,900);
                Check(summary()=="한국어 + 영어" && card(3).Height==Math.Round(original*1.30) &&
                    card(1).Height==card(3).Height && !card(1).HasPair && card(1).Text=="빈 슬라이드","uniform paired height including blank slide");
                var live=button(3);
                var lines=Descendants<TextBlock>(live).ToList();
                Check(lines.Single(t=>t.Name=="primaryLyric").Text==legacy[2].Lyric(10) &&
                    lines.Single(t=>t.Name=="secondaryLyric").Text==legacy[2].Lyric(11) &&
                    lines.Single(t=>t.Name=="secondaryLyric").ActualHeight>0 &&
                    AutomationProperties.GetName(live)==card(3).Tip && card(3).Tip.Contains(legacy[2].Lyric(11)),"live card with both languages");
                var tip=(ToolTip)live.ToolTip;
                tip.PlacementTarget=live;
                tip.Measure(new Size(800,600));tip.Arrange(new Rect(tip.DesiredSize));tip.UpdateLayout();
                Check(Descendants<TextBlock>(tip).Select(t=>t.Text).SequenceEqual(new[]{
                    card(3).TipHeading,"한국어",legacy[2].Lyric(10),"영어",legacy[2].Lyric(11)}),"two language names and full lyrics in tooltip");
                JsonFile.Write(file,settings);
                Check(JsonFile.Read<Preferences>(file).SecondaryLanguage==11,"secondary preference round trip");
                foreach(int cols in Enumerable.Range(2,9)) {
                    var row=CardRow.Build(m,1,cols,1191);
                    double h=Math.Round(Math.Max(90,(1191-16.0)/cols-10)*9/16)+27;
                    Check(row.Cards.All(c=>c.Height==Math.Round(h*1.30)),"dual height at "+cols+" columns");
                }
                v.ShowPlayback(1,OnAir(m.Deck,439));
                Render(v,"dual-long",1460,900);
                for(int i=0;i<5;i++)Click(v,"ZoomOut");
                Render(v,"dual-compact",1460,900);
                Check(card(439).CompactPair && card(439).Tip.Contains(legacy[438].Lyric(11)),"ten columns keep full text in tooltip");
                for(int i=0;i<5;i++)Click(v,"ZoomIn");
                Pump(100);
                var viewer=Descendants<ScrollViewer>(board).First();
                board.RaiseEvent(new MouseWheelEventArgs(Mouse.PrimaryDevice,Environment.TickCount,120){
                    RoutedEvent=Mouse.PreviewMouseWheelEvent,Source=board});
                viewer.ScrollToVerticalOffset(1500);Pump(90);
                double position=viewer.VerticalOffset/viewer.ExtentHeight;
                SetLanguage(v,10);Pump(120);board.UpdateLayout();
                Check(Math.Abs(position-viewer.VerticalOffset/viewer.ExtentHeight)<.001 &&
                    card(3).Height==original && !card(3).HasPair,"manual scroll and original single height restored");

                var slides=Enumerable.Range(1,5).Select(SampleSlide).ToList();
                slides[1].Lyrics.Remove(11);slides[2].Lyrics.Remove(10);
                slides[3].Lyrics.Remove(10);slides[3].Lyrics.Remove(11);
                slides[4].Pending=true;
                v.LoadPages(1,slides);
                v.ShowPlayback(1,OnAir(m.Deck,1,1,3));
                v.Choose(slides[1]);m.Digits="3";
                SetLanguage(v,10,11);
                Check(card(2).Pair.Secondary=="영어 없음" && card(3).Pair.Primary=="한국어 없음" &&
                    card(3).Pair.Secondary==slides[2].Lyric(11) && card(4).Text=="선택한 두 언어 가사 없음" &&
                    !card(4).HasPair && !card(5).HasPair && card(5).Text=="동기화 중","missing and pending slide rules");
                var part=(Button)((WrapPanel)v.Window.FindName("Parts")).Children[0];
                var partTip=(ToolTip)part.ToolTip;
                var edited=SampleSlide(1);
                edited.Lyrics[11]="new second line";
                edited.SetSearchFields(edited.Lyrics.Values);
                v.ApplyChange(1,edited);
                Check(((LyricPair)partTip.Content).Secondary=="new second line" &&
                    card(1).Pair.Secondary=="new second line" && m.Deck.Search("مرحبا").Any(),"secondary edit updates part and card, search remains global");
                Click(v,"LanguageMenu");Click(v,"SwapLanguages");Click(v,"ApplyLanguages");
                Check(m.Language==11 && m.SecondaryLanguage==10 && m.Live.Black && m.Live.Index==1 &&
                    m.CueId==slides[1].Id && m.Digits=="3","swap preserves black, live ID, cue and digits");
                SetLanguage(v,10,23);Click(v,"UiLang");
                Render(v,"dual-rtl",853,392);
                Check(summary()=="Korean + Arabic" && card(1).Pair.PrimaryFont.Direction==FlowDirection.LeftToRight &&
                    card(1).Pair.SecondaryFont.Direction==FlowDirection.RightToLeft,"UI switch and independent text directions");
                Click(v,"LanguageMenu");
                Render(v,"dual-menu-small",853,392);
                Check(InFrame(root,(Border)v.Window.FindName("LanguagePanel")) && InFrame(root,other),"language controls fit minimum height");
                Click(v,"CancelLanguages");
                var one=SampleSlide(1);one.Lyrics.Remove(10);one.Lyrics.Remove(11);
                v.LoadPages(1,new List<Slide>{one});
                Check(m.Language==23 && m.SecondaryLanguage==0 && settings.Language==10 && settings.SecondaryLanguage==23 &&
                    !other.IsEnabled && !card(1).HasPair,"fallback language never displayed twice");
                v.LoadPages(1,slides);
                Check(m.Language==10 && m.SecondaryLanguage==23 && card(1).HasPair,"saved pair restored automatically");
                partTip=(ToolTip)((Button)((WrapPanel)v.Window.FindName("Parts")).Children[0]).ToolTip;
                SetLanguage(v,10);
                Check(!card(1).HasPair && partTip.ContentTemplate==null && (string)partTip.Content==slides[0].Lyric(10),"original part tooltip restored");
            } finally {v.Window.Close();}
        }
    }
}
