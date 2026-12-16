using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static string PartTip(Button button) { return (string)((ToolTip)button.ToolTip).Content; }

        // Supply the same placement target as WPF's popup service without showing a window.
        static TextBlock[] TipLines(FrameworkElement owner)
        {
            var tip=(ToolTip)owner.ToolTip;
            tip.PlacementTarget=owner;
            tip.Measure(new Size(800,600));
            tip.Arrange(new Rect(tip.DesiredSize));
            tip.UpdateLayout();
            var lines=Descendants<TextBlock>(tip).ToArray();
            if(lines.Length!=2 || lines[0].FontFamily!=LyricFont.Default.Family)
                throw new Exception("Missing tooltip header or incorrect operator font");
            return lines;
        }
        static string TipText(FrameworkElement owner)
        {
            return string.Join("\n",TipLines(owner).Select(t=>t.Text));
        }

        static IEnumerable<GlyphRun> Glyphs(Drawing drawing)
        {
            var text=drawing as GlyphRunDrawing;
            if(text!=null)yield return text.GlyphRun;
            var group=drawing as DrawingGroup;
            if(group!=null)foreach(var child in group.Children)foreach(var run in Glyphs(child))yield return run;
        }

        static void FontTests()
        {
            foreach(var weight in new[]{FontWeights.Normal,FontWeights.SemiBold,FontWeights.Bold}) {
                var text=new TextBlock {FontFamily=LyricFont.Default.Family,FontWeight=weight,Text="가사 Lyrics"};
                text.Measure(new Size(500,100));text.Arrange(new Rect(text.DesiredSize));
                var glyphs=Glyphs(VisualTreeHelper.GetDrawing(text)).ToList();
                Console.WriteLine("Font "+string.Join(", ",glyphs.Select(g=>g.GlyphTypeface.FontUri.AbsoluteUri)));
                Check(glyphs.Count>0 && glyphs.All(g=>g.GlyphTypeface.FontUri.Scheme=="pack" &&
                    g.GlyphTypeface.Weight==weight && !g.GlyphIndices.Contains(0)),
                    "EXE resource renders Pretendard "+weight);
            }
            Check(Words.Lines(" nhu\u031b\r\nxu\u031ba ")=="như\nxưa" &&
                Words.Lines("\uD800")=="\uD800","NFC preserves line breaks and tolerates invalid input");
            var v=new MainWindow(new Preferences(),false);
            try {
                var slide=SampleSlide(1);
                slide.Lyrics[20]="ယေရှု";slide.Lyrics[21]="یسوع";slide.Lyrics[22]="ພຣະ";
                slide.SearchText=string.Join("\n",slide.Lyrics.Values);
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT.pptx",Path="sample"}});
                v.LoadPages(1,new List<Slide>{slide});
                var board=(ListBox)v.Window.FindName("Board");
                var picker=(ComboBox)v.Window.FindName("Language");
                var part=(ToolTip)((Button)((WrapPanel)v.Window.FindName("Parts")).Children[0]).ToolTip;
                Render(v,"language-fonts",1100,700);
                foreach(var slot in v.Model.Deck.Languages) {
                    picker.SelectedIndex=v.Model.Deck.Languages.IndexOf(slot);
                    Pump(60);board.UpdateLayout();
                    var card=Descendants<Button>(board).Single(b=>b.Tag is Card);
                    var caption=Descendants<TextBlock>(card).Single(t=>t.Name=="lyric");
                    var tip=TipLines(card)[1];
                    var expected=LyricFont.For(slot.Id);
                    Check(caption.FontFamily==expected.Family && caption.FontWeight==expected.CardWeight &&
                        tip.FontFamily==expected.Family && part.FontFamily==expected.Family &&
                        caption.FlowDirection==expected.Direction && tip.FlowDirection==expected.Direction &&
                        part.FlowDirection==expected.Direction && tip.Text==slide.Lyric(slot.Id) && (string)part.Content==tip.Text,
                        slot.English+" card, card tooltip and reused part tooltip agree");
                }
                ((TextBox)v.Window.FindName("Search")).Text="ယေရှု";Click(v,"SearchGo");Pump(80);
                var result=Descendants<StackPanel>((ListBox)v.Window.FindName("Nav")).Single(p=>p.ToolTip is ToolTip);
                var match=TipLines(result)[1];
                Check(match.FontFamily.Source=="Pyidaungsu, Myanmar Text" && match.Text.Contains("ယေရှု"),
                    "search tooltip uses matched language even when viewing Arabic");
            } finally {v.Window.Close();}
        }

        static void TooltipTests(List<Slide> tagged)
        {
            var v=new MainWindow(new Preferences(),false);
            try {
                var doc=new Document{Key=1,Name="MasterPPT.pptx",Path="sample.pptx"};
                v.ShowDocuments(new List<Document>{doc});
                v.LoadPages(1,tagged);
                var picker=(ComboBox)v.Window.FindName("Language");
                var label=(TextBlock)v.Window.FindName("LanguageLabel");
                Check(label.Text=="가사 언어" && AutomationProperties.GetLabeledBy(picker)==label &&
                    ((string)picker.ToolTip).Contains("송출 중인 PowerPoint 화면에는 영향을 주지 않습니다."),
                    "Korean lyric language label and operator-only tooltip");
                var parts=(WrapPanel)v.Window.FindName("Parts");
                var board=(ListBox)v.Window.FindName("Board");
                var nav=(ListBox)v.Window.FindName("Nav");
                var docs=(ComboBox)v.Window.FindName("Documents");
                var m=v.Model;
                var starts=m.FocusSong.Parts;
                Func<bool> synced=()=>parts.Children.Cast<Button>().Select(PartTip)
                    .SequenceEqual(m.FocusSong.Parts.Select(p=>m.Caption(p)));
                Check(starts.Any(s=>s.Part=="V1") && starts.Any(s=>s.Part=="C1") && synced(),"initial V1 and C1 lyric tips");
                picker.SelectedIndex=1;
                Check(synced(),"part tooltips match English immediately after language change");
                foreach(var slot in m.Deck.Languages) {
                    picker.SelectedIndex=m.Deck.Languages.IndexOf(slot);
                    if(!synced())throw new Exception("Part tooltip mismatch for "+slot.English);
                }
                Check(m.Deck.Languages.Count==18,"all 18 lyric languages including empty translations");

                var verse=SampleSlide(1);
                verse.Tags["PART"]="V1";
                var chorus=SampleSlide(2);
                chorus.Lyrics.Remove(11);
                chorus.SearchText="한글 가사 مرحبا";
                picker.SelectedIndex=1;
                v.LoadPages(1,new List<Slide>{verse,chorus});
                Render(v,"tooltip-check",1240,760);
                Func<Button> first=()=>parts.Children.Cast<Button>().First();
                Func<Button> card=()=>Descendants<Button>(board).Single(b=>b.Tag is Card && ((Card)b.Tag).Number==1);
                Func<string> navTip=()=>TipText(Descendants<StackPanel>(nav).Single(p=>p.DataContext is NavItem && p.ToolTip!=null));
                Check(synced() && PartTip((Button)parts.Children[1])=="해당 언어 가사 없음","missing translation uses operator language fallback");
                var button=first();
                v.ShowPlayback(1,OnAir(m.Deck,1));Pump(60);
                Check(navTip().Contains("송출 중"),"sidebar tip follows playback");
                Check(first()==button,"playback does not replace hovered part button");
                var edit=SampleSlide(1);
                edit.Tags["PART"]="V1";
                edit.Lyrics[11]="Updated verse";
                edit.SearchText="한글 가사 Updated verse مرحبا";
                v.ApplyChange(1,edit);Pump(60);
                Check(first()==button && PartTip(button)=="Updated verse","unsaved edit refreshes same part tooltip");
                var tip=TipText(card());
                Check(tip.EndsWith("Updated verse") && tip==AutomationProperties.GetName(card()),"card tooltip and accessible name follow edit");
                Click(v,"UiLang");Pump(60);
                Check(PartTip(first())=="Updated verse" && PartTip((Button)parts.Children[1])=="Translation unavailable" &&
                    navTip().Contains("Live") && label.Text=="Lyric language" &&
                    ((string)picker.ToolTip).Contains("does not change the PowerPoint slide show"),
                    "UI translation independent of lyric language");
                v.ShowPlayback(1,OnAir(m.Deck,1,1,3));Pump(60);
                picker.SelectedIndex=0;Pump(60);
                Check(synced() && PartTip(first())=="한글 가사" && TipText(card()).EndsWith("한글 가사") &&
                    navTip().Contains("Black") && m.Live.Black,"black screen and lyric language change");
                var detail=(TextBlock)v.Window.FindName("LiveDetail");
                var heading=(TextBlock)v.Window.FindName("Heading");
                Check((string)detail.ToolTip==detail.Text && (string)heading.ToolTip==heading.Text,"live and heading tooltips match captions");
                Check((string)docs.ToolTip==doc.Path && ToolTipService.GetShowOnDisabled(docs),"document path available during playback");
                var renamed=new Document{Key=1,Name="Renamed.pptx",Path="renamed.pptx"};
                v.ShowDocuments(new List<Document>{renamed});
                Check((string)docs.ToolTip==renamed.Path,"file tooltip follows Save As");

                Click(v,"Add");Click(v,"Setlist");Pump(60);
                Check(navTip().Contains("Black"),"setlist tooltip reflects blackout");
                v.ShowPlayback(1,OnAir(m.Deck,1));Pump(60);
                Check(navTip().Contains("Live") && !navTip().Contains("Black"),"setlist tooltip refreshed on resume");
                ((TextBox)v.Window.FindName("Search")).Text="Updated";
                Click(v,"SearchGo");Pump(60);
                Check(navTip().Contains("Updated verse"),"search tip shows matching language");
                var revised=SampleSlide(1);
                revised.Tags["PART"]="V1";
                revised.Lyrics[11]="Updated again";
                revised.SearchText="한글 가사 Updated again مرحبا";
                v.ApplyChange(1,revised);Pump(60);
                Check(navTip().Contains("Updated again") && !navTip().Contains("Updated verse"),"search tooltip follows edited match");
                Click(v,"CloseSearch");
                picker.SelectedIndex=1;
                Check(first()==button && PartTip(button)=="Updated again","part tooltip uses latest edit after changing language back");
                v.ShowPlayback(1,OnAir(m.Deck,1,1,3));
                var second=(Button)parts.Children[1];
                second.RaiseEvent(new RoutedEventArgs(Button.ClickEvent,second));
                Check(m.CueId==chorus.Id && m.Live.Index==1,"reused part button still cues correct slide");
                var untagged=SampleSlide(2);
                untagged.Tags.Clear();
                v.ApplyChange(1,untagged);
                Check(parts.Children.Count==1 && synced(),"obsolete part tooltip removed after tag deletion");
                v.ShowDocuments(new List<Document>());
                Check(label.Visibility==Visibility.Collapsed && picker.Visibility==Visibility.Collapsed,
                    "lyric language label hidden with picker on disconnect");
                Check(docs.ToolTip==null && parts.Children.Count==0,"disconnect removes document and part tooltips");
            } finally {v.Window.Close();}
        }
    }
}
