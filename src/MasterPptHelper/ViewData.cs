using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Windows;

namespace MasterPptHelper
{
    internal sealed class LanguageOption
    {
        public int Id {get;private set;}
        public string Label {get;private set;}
        public bool Divider {get;private set;}
        public static LanguageOption Off(bool english) {return new LanguageOption{Label=english?"None":"없음"};}

        public static List<LanguageOption> Build(IEnumerable<Slot> languages,bool english)
        {
            var comparer=StringComparer.Create(CultureInfo.GetCultureInfo(english?"en-US":"ko-KR"),true);
            var options=languages.OrderBy(s=>s.Id==10?0:s.Id==11?1:2)
                .ThenBy(s=>s.Label(english),comparer)
                .Select(s=>new LanguageOption{Id=s.Id,Label=s.Label(english)}).ToList();
            int first=options.FindIndex(o=>o.Id!=10 && o.Id!=11);
            if(first>0)options[first].Divider=true;
            return options;
        }
    }

    internal sealed class NavItem : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        public int Number, Order;
        public string Badge {get;set;}
        public string Title {get;set;}
        public string Description {get;set;}
        public string Accent {get;set;}
        public string TipHeading {get {return Title;}}
        public string TipText {get {return Description;}}
        public LyricFont Typeface {get;set;}
        public NavItem() { Typeface=LyricFont.Default; }
        public void UpdateStatus(NavItem other)
        {
            if(Description==other.Description && Accent==other.Accent && Typeface==other.Typeface)return;
            Typeface=other.Typeface;
            Description=other.Description;
            Accent=other.Accent;
            if(PropertyChanged!=null)PropertyChanged(this,new PropertyChangedEventArgs(""));
        }
    }
    // Shared by the card, its accessible name and the first-slide tooltip of each part.
    internal sealed class LyricPair
    {
        public string PrimaryLabel {get;private set;}
        public string SecondaryLabel {get;private set;}
        public string Primary {get;private set;}
        public string Secondary {get;private set;}
        public LyricFont PrimaryFont {get;private set;}
        public LyricFont SecondaryFont {get;private set;}
        public bool MissingPrimary {get;private set;}
        public bool MissingSecondary {get;private set;}
        public string Description {get {return PrimaryLabel+"\n"+Primary+"\n"+SecondaryLabel+"\n"+Secondary;}}

        public static LyricPair Create(OperatorModel m,Slide slide,int first,int second)
        {
            if(second==0 || slide.Pending || slide.Blank)return null;
            string a=slide.Lyric(first), b=slide.Lyric(second);
            if(a=="" && b=="")return null; // One slide-wide status, including unknown languages.
            string name=m.Deck.Languages.First(s=>s.Id==first).Label(m.Settings.English);
            string other=m.Deck.Languages.First(s=>s.Id==second).Label(m.Settings.English);
            return new LyricPair {
                PrimaryLabel=name, SecondaryLabel=other,
                Primary=a==""?name+m.T(" 없음"," unavailable"):a,
                Secondary=b==""?other+m.T(" 없음"," unavailable"):b,
                MissingPrimary=a=="", MissingSecondary=b=="",
                PrimaryFont=a==""?LyricFont.Default:LyricFont.For(first),
                SecondaryFont=b==""?LyricFont.Default:LyricFont.For(second)
            };
        }
    }

    internal sealed class Card : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        public Slide Source;
        public int Number {get {return Source.Number;}}
        public string Text {get;set;}
        public string Part {get;set;}
        public string StartColor {get;set;}
        public bool StartsPart {get {return StartColor!=null;}}
        public double CardWidth {get;set;}
        public bool StackBand {get {return Part!="" && CardWidth<(Mark!=""?160:125);}}
        public string TipHeading {get;set;}
        public string TipText {get {return Text;}}
        public LyricPair Pair {get;set;}
        public bool HasPair {get {return Pair!=null;}}
        public bool CompactPair {get {return HasPair && CardWidth<140;}}
        public string Tip {get {return TipHeading+"\n"+(Pair==null?Text:Pair.Description);}}
        public double SecondarySize {get {return Math.Round(Font*.84);}}
        public bool Muted {get;set;}
        public double Height {get;set;}
        public double Font {get;set;}
        public LyricFont Typeface {get;set;}
        public string Kind {get;private set;}
        public string Mark {get;private set;}

        public void SetState(OperatorModel m,int typed)
        {
            string kind="",mark="";
            bool active=m.Live.On && m.Live.SlideId==Source.Id;
            if(active) {kind="live";mark=m.Live.Black?m.T("블랙","Black"):m.T("송출","Live");}
            if(!active && Number==m.FocusNumber) kind="focus";
            if((m.CueId>0 && Source.Id==m.CueId) || typed==Number) {
                kind="cue";mark=typed==Number?m.T("입력","Go"):m.T("대기","Cue");
            }
            if(Kind==kind && Mark==mark) return;
            bool changedKind=Kind!=kind,changedMark=Mark!=mark,stacked=StackBand;
            Kind=kind;Mark=mark;
            if(PropertyChanged==null)return;
            if(changedKind)PropertyChanged(this,new PropertyChangedEventArgs("Kind"));
            if(changedMark)PropertyChanged(this,new PropertyChangedEventArgs("Mark"));
            if(stacked!=StackBand)PropertyChanged(this,new PropertyChangedEventArgs("StackBand"));
        }
    }
    internal sealed class CardRow
    {
        static readonly Dictionary<string,string> startColors=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase) {
            {"V","#7BC5FF"},{"PC","#F5D76E"},{"C","#C5A7FF"},{"B","#FF9F8F"},
            {"BA","#FFBC79"},{"BB","#62DFE5"},{"T","#F899D2"}
        };
        static string StartColor(string code)
        {
            int end=code.Length;
            while(end>0 && char.IsDigit(code[end-1]))end--;
            string color;
            return startColors.TryGetValue(code.Substring(0,end),out color)?color:"#C3D1E4";
        }
        static string BandLabel(string label)
        {
            // Expand only single-letter codes. Keep full names and custom labels.
            if(label=="" || !label.Skip(1).All(char.IsDigit))return label;
            string suffix=label.Length>1?" "+label.Substring(1):"";
            switch(char.ToUpperInvariant(label[0])) {
                case 'V': return "Verse"+suffix;
                case 'C': return "Chorus"+suffix;
                case 'B': return "Bridge"+suffix;
                default: return label;
            }
        }

        public int Columns {get;set;}
        public Thickness CardMargin {get;private set;}
        public bool Divider {get;private set;}
        public List<Card> Cards {get;set;}
        public Card this[int column] {get {return column<Cards.Count ? Cards[column] : null;}}
        public static CardRow Build(OperatorModel m,int start,int cols,double width)
        {
            double cardWidth=(width-16)/cols-10;
            double size=Math.Max(90,cardWidth);
            var row=new CardRow {Columns=cols,Cards=new List<Card>()};
            int language=m.Language, secondary=m.SecondaryLanguage;
            double height=Math.Round(size*9/16)+27;
            if(secondary!=0)height=Math.Round(height*1.30);
            var first=m.Deck.Group(start);
            for(int i=start;i<start+cols && i<=m.Deck.Slides.Count;i++) {
                var slide=m.Deck.At(i);
                var song=m.Deck.Group(i);
                if(song!=first && (first.Known || song.Known))break;
                var pair=LyricPair.Create(m,slide,language,secondary);
                bool muted=pair==null && slide.Lyric(language)=="";
                string part=slide.Blank?"":slide.Part;
                string label=part==""?"":slide.PartLabel;
                var card=new Card {Source=slide,Pair=pair,Text=pair==null?m.Caption(slide):pair.Primary,CardWidth=cardWidth,Part=BandLabel(label),
                    StartColor=part!="" && song.Parts.Contains(slide)?StartColor(part):null,
                    Muted=muted, Height=height,Font=muted?14:Math.Max(16,Math.Min(34,size/12)),
                    Typeface=muted ? LyricFont.Default : LyricFont.For(language)};
                card.TipHeading=i+"   "+song.Display(m.Settings.English)+"   "+label;
                card.SetState(m,Words.Number(m.Digits));row.Cards.Add(card);
            }
            // Redistribute the existing 12 DIP gap so card size and scroll offsets stay fixed.
            int end=start+row.Cards.Count-1;
            bool afterSong=first.Known && start==first.Start && start>1 && m.Deck.Group(start-1).Known;
            row.Divider=first.Known && end==first.End && end<m.Deck.Slides.Count && m.Deck.Group(end+1).Known;
            int top=3+(afterSong?4:0)-(row.Divider?2:0);
            row.CardMargin=new Thickness(0,top,0,12-top);
            return row;
        }

        // Keep a short song still. On a longer song leave room for earlier lyrics,
        // then stop scrolling once the last row fits.
        public static int TopRow(int first,int last,int current,int room)
        {
            int previous=room==2?1:(room-1)/2;
            return Math.Max(first,Math.Min(current-previous,last-room+1));
        }
    }
}
