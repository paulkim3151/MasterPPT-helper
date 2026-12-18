using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static void SetLanguage(MainWindow v,int primary,int secondary=0)
        {
            Click(v,"LanguageMenu");
            ((ComboBox)v.Window.FindName("Language")).SelectedValue=primary;
            ((ComboBox)v.Window.FindName("SecondaryLanguage")).SelectedValue=secondary;
            Click(v,"ApplyLanguages");
        }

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

        static void CheckLanguageMenu(ComboBox picker,bool english)
        {
            var menu=picker.Items.Cast<LanguageOption>().ToArray();
            var comparer=StringComparer.Create(CultureInfo.GetCultureInfo(english?"en-US":"ko-KR"),true);
            var labels=menu.Skip(2).Select(item=>item.Label);
            Check(menu.Length==53 && menu[0].Id==10 && menu[1].Id==11 &&
                menu[2].Divider && menu.Count(o=>o.Divider)==1 && labels.SequenceEqual(labels.OrderBy(t=>t,comparer)) &&
                menu.All(o=>o.Label==Slot.All.Single(s=>s.Id==o.Id).Label(english)),
                "Korean and English pinned above one divider, sorted "+(english?"en-US":"ko-KR"));
        }

        static void FullLanguageSample(string path)
        {
            var pages=PptxReader.Read(path);
            var deck=new Deck(pages);
            Check(deck.Languages.Select(l=>l.Id).SequenceEqual(Enumerable.Range(10,53)) &&
                pages.Count==686 && pages[0].Lyrics.Count==52 && pages.Skip(1).All(s=>s.Lyrics.Count==53) &&
                pages.Sum(s=>s.Lyrics.Values.Count(t=>t!=""))==26064,"53-slot sample, including first slide without Garo");
            Check(deck.Search("शक्ति").Count()==27 && deck.At(40).Lyric(36).Contains("शक्ति"),"Nepali index and placeholder");
            Check(deck.Search("예수 주님 같은").Any(s=>s.Number==2) &&
                deck.Search("King Who is like").Any(s=>s.Number==2) &&
                deck.At(2).Lyric(10).Contains("\n"),"search across lyric lines and preserve card line breaks");
            // The first text box contains both Korean and English. Chinese is in a separate field.
            Check(deck.Search("없네 My Savior").Any(s=>s.Number==2) &&
                !deck.Search("earth 耶稣基督").Any(s=>s.Number==2),"search within one text box, never across fields");
            Check(deck.Search("Jesus Christ My Glorious").Any(s=>s.Number==6) &&
                deck.Search("Jesus Christ, My Glorious").Any(s=>s.Number==6) &&
                !deck.Search("Jesus Christ! My Glorious").Any(s=>s.Number==6) &&
                deck.Search("ملكي ربي يسوع").Any(s=>s.Number==31),"comma before line break and Arabic comma in sample");
            var v=new MainWindow(new Preferences{Language=36},false);
            try {
                var probe=new PresentationProbe(System.IO.Path.GetFullPath(path),pages.Count,true);
                probe.Advance(new {Tags=new OneBased()});
                Check(probe.Match!=MasterMatch.None,"53-language sample recognized without filename hint");
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="test.pptx",Path=path,Match=probe.Match}});
                v.LoadPages(1,pages);
                var picker=(ComboBox)v.Window.FindName("Language");
                var board=(ListBox)v.Window.FindName("Board");
                v.ShowPlayback(1,OnAir(deck,40));
                Render(v,"sample-nepali",1300,800);
                CheckLanguageMenu(picker,false);
                Check(picker.Text=="네팔어" && v.Model.Language==36,"saved language selected by ID");
                foreach(var option in picker.Items.Cast<LanguageOption>()) {
                    SetLanguage(v,option.Id);
                    Pump(30);board.UpdateLayout();
                    var card=Descendants<Button>(board).Single(b=>b.Tag is Card && ((Card)b.Tag).Number==40);
                    var text=deck.At(40).Lyric(option.Id);
                    var expected=text==""?"해당 언어 가사 없음":text;
                    var body=Descendants<TextBlock>(card).Single(t=>t.Name=="lyric");
                    Check(v.Model.Language==option.Id && body.Text==expected && TipLines(card)[1].Text==expected &&
                        v.Model.Live.Index==40,"sample menu to card and tooltip "+option.Label);
                }
                SetLanguage(v,17);Click(v,"UiLang");Pump(100);
                CheckLanguageMenu(picker,true);
                Check(picker.Text=="Hebrew" && v.Model.Language==17 && v.Model.Live.Index==40,
                    "menu reorder preserves selected lyric and live slide");
                Render(v,"sample-hebrew",1300,800);
            } finally {v.Window.Close();}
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
                slide.Lyrics[17]="שלום";slide.Lyrics[24]="درود";slide.Lyrics[42]="سلام";
                slide.Lyrics[36]="शक्ति";slide.Lyrics[61]="क्योंकि";
                slide.Lyrics[57]="മലയാളം";slide.Lyrics[62]="Garo";
                foreach(var slot in Slot.All)if(!slide.Lyrics.ContainsKey(slot.Id))slide.Lyrics[slot.Id]=slot.English;
                slide.SetSearchFields(slide.Lyrics.Values);
                v.ShowDocuments(new List<Document>{new Document{Key=1,Name="MasterPPT.pptx",Path="sample"}});
                v.LoadPages(1,new List<Slide>{slide});
                var board=(ListBox)v.Window.FindName("Board");
                var picker=(ComboBox)v.Window.FindName("Language");
                var part=(ToolTip)((Button)((WrapPanel)v.Window.FindName("Parts")).Children[0]).ToolTip;
                Render(v,"language-fonts",1100,700);
                CheckLanguageMenu(picker,false);
                Check(Slot.All.Where(s=>LyricFont.For(s.Id).Direction==FlowDirection.RightToLeft)
                    .Select(s=>s.Id).SequenceEqual(new[]{17,21,23,24,42}),"only Hebrew, Urdu, Arabic, Farsi and Dari are RTL");
                Check(Slot.FromPrompt("Hebrew Transliteration\n히브리 독음").Id==55 && Slot.FromPrompt("Hebrew").Id==17 &&
                    Slot.FromPrompt("Hindi(Roman)").Id==27 && Slot.FromPrompt("Hindi(Devanagari)").Id==61 &&
                    Slot.FromPrompt("Nepalis\n네팔어").Id==36,"distinct script variants and template aliases");
                foreach(var slot in v.Model.Deck.Languages) {
                    SetLanguage(v,slot.Id);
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
                SetLanguage(v,23);Click(v,"UiLang");Pump(60);
                CheckLanguageMenu(picker,true);
                Check(v.Model.Language==23 && picker.Text=="Arabic","switching UI language preserves Arabic");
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
                var menu=(Button)v.Window.FindName("LanguageMenu");
                var label=(TextBlock)v.Window.FindName("LanguageLabel");
                Check(label.Text=="가사 언어" && AutomationProperties.GetLabeledBy(menu)==label &&
                    ((string)menu.ToolTip).Contains("송출 중인 PowerPoint 화면에는 영향을 주지 않습니다."),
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
                SetLanguage(v,11);
                Check(synced(),"part tooltips match English immediately after language change");
                foreach(var slot in m.Deck.Languages) {
                    SetLanguage(v,slot.Id);
                    if(m.Language!=slot.Id || !synced())throw new Exception("Part tooltip mismatch for "+slot.English);
                }
                Check(m.Deck.Languages.Count==18,"all 18 lyric languages including empty translations");

                var verse=SampleSlide(1);
                verse.Tags["PART"]="V1";
                var chorus=SampleSlide(2);
                chorus.Lyrics.Remove(11);
                chorus.SearchText="한글 가사 مرحبا";
                SetLanguage(v,11);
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
                    ((string)menu.ToolTip).Contains("does not change the PowerPoint slide show"),
                    "UI translation independent of lyric language");
                v.ShowPlayback(1,OnAir(m.Deck,1,1,3));Pump(60);
                SetLanguage(v,10);Pump(60);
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
                SetLanguage(v,11);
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
