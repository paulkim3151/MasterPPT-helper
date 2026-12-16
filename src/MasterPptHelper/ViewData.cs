using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows;

namespace MasterPptHelper
{
    internal sealed class NavItem : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        public int Number, Order;
        public string Badge {get;set;}
        public string Title {get;set;}
        public string Description {get;set;}
        public string Accent {get;set;}
        public string Tip {get {return Title+"\n"+Description;}}
        public void UpdateStatus(NavItem other)
        {
            if(Description==other.Description && Accent==other.Accent)return;
            Description=other.Description;
            Accent=other.Accent;
            if(PropertyChanged!=null)PropertyChanged(this,new PropertyChangedEventArgs(""));
        }
    }
    internal sealed class Card : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        public Slide Source;
        public int Number {get {return Source.Number;}}
        public string Text {get;set;}
        public string Part {get;set;}
        public string Tip {get;set;}
        public bool Muted {get;set;}
        public double Height {get;set;}
        public double Font {get;set;}
        public FlowDirection Direction {get;set;}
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
            Kind=kind;Mark=mark;
            if(PropertyChanged!=null) PropertyChanged(this,new PropertyChangedEventArgs(""));
        }
    }
    internal sealed class CardRow
    {
        public int Columns {get;set;}
        public List<Card> Cards {get;set;}
        public static CardRow Build(OperatorModel m,int start,int cols,double width)
        {
            double size=Math.Max(90,(width-16)/cols-10);
            var row=new CardRow {Columns=cols,Cards=new List<Card>()};
            var lang=Slot.All.FirstOrDefault(l=>l.Id==m.Language);
            var first=m.Deck.Group(start);
            for(int i=start;i<start+cols && i<=m.Deck.Slides.Count;i++) {
                var slide=m.Deck.At(i);
                var song=m.Deck.Group(i);
                if(song!=first && (first.Known || song.Known))break;
                bool muted=slide.Lyric(m.Language)=="";
                var card=new Card {Source=slide,Text=m.Caption(slide),Part=slide.PartLabel(m.Settings.English,true),
                    Muted=muted, Height=Math.Round(size*9/16)+27,Font=muted?14:Math.Max(16,Math.Min(34,size/12)),
                    Direction=lang!=null && lang.Rtl && !muted ? FlowDirection.RightToLeft : FlowDirection.LeftToRight};
                card.Tip=i+"   "+song.Display(m.Settings.English)+"   "+card.Part+"\n"+card.Text;
                card.SetState(m,Words.Number(m.Digits));row.Cards.Add(card);
            }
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
