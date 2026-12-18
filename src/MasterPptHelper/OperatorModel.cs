using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace MasterPptHelper
{
    [DataContract]
    internal sealed class SetEntry
    {
        [DataMember] public string SongId, Title, FirstLine, Source;
        [DataMember] public int StartId;

        public static SetEntry Capture(Song song, Deck deck, string source)
        {
            return new SetEntry {SongId=song.Id, Title=song.Title, FirstLine=song.FirstLine,
                StartId=deck.At(song.Start).Id, Source=source};
        }
        public Song Resolve(Deck deck,string source)
        {
            if(deck==null) return null;
            var candidates=deck.Songs.Where(s=>s.Known && (!string.IsNullOrEmpty(SongId)
                ? s.Id==SongId
                : !string.IsNullOrEmpty(Source) && Source==source && s.Id=="" &&
                    s.Title==Title && deck.At(s.Start).Id==StartId)).Take(2).ToList();
            if(candidates.Count!=1) return null;
            Song song=candidates[0];
            if(!string.IsNullOrEmpty(Title) && song.Title!=Title) return null;
            if(!string.IsNullOrEmpty(FirstLine) && song.FirstLine!=FirstLine) return null;
            return song;
        }
    }

    [DataContract]
    internal sealed class Preferences
    {
        [DataMember] public bool English;
        [DataMember] public bool DisableUpdateChecks,DisableAutoDownload,PreviewUpdates;
        [DataMember] public long LastUpdateCheck;
        [DataMember] public string SkippedVersion;
        [DataMember] public int Language=10, Columns=5;
        [DataMember] public int SecondaryLanguage; // Zero keeps older settings in single-language mode.
        [DataMember] public int SidebarWidth; // Zero keeps the responsive default, including for older settings.
        [DataMember] public List<SetEntry> Setlist=new List<SetEntry>();
        public static string FilePath {
            get {return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "MasterPPT Helper","settings.json");}
        }
        public static Preferences Load()
        {
            try {
                var p=JsonFile.Read<Preferences>(FilePath);
                if(p==null || !Valid(p.Setlist)) return new Preferences();
                p.Columns=Math.Max(2,Math.Min(10,p.Columns));
                return p;
            } catch(Exception) { return new Preferences(); }
        }
        public static bool Valid(List<SetEntry> entries)
        {
            return entries!=null && entries.Count<=2000 && entries.All(s=>s!=null &&
                (!string.IsNullOrEmpty(s.Title) || !string.IsNullOrEmpty(s.SongId)));
        }
    }
    internal static class JsonFile
    {
        public static T Read<T>(string path)
        {
            using(var f=File.OpenRead(path)) {
                if(f.Length>4*1024*1024) throw new InvalidDataException();
                return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(f);
            }
        }
        public static void Write<T>(string path,T data)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
            try {
                using(var f=File.Open(tmp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                    new DataContractJsonSerializer(typeof(T)).WriteObject(f,data);
                if(File.Exists(path)) File.Replace(tmp,path,null);
                else File.Move(tmp,path);
            } finally {if(File.Exists(tmp)) File.Delete(tmp);}
        }
    }

    internal enum ActionKind { Start, Stop, Next, Previous, Move, Black, Resume }
    internal sealed class Request
    {
        public int Document, Session, Id, ExpectedNumber, FromId;
        public ActionKind Kind;
        public readonly DateTime Created=DateTime.UtcNow;
        // Only a visible, cancellable start may wait for PowerPoint to finish
        // reformatting a large deck. Live navigation must never be replayed late.
        public bool Expired {get {return (DateTime.UtcNow-Created).TotalMilliseconds>(Kind==ActionKind.Start?15000:1100);} }
    }
    internal sealed class LiveState
    {
        public int Session, SlideId, Index, State;
        public bool On { get {return Session!=0;} }
        public bool Black {get {return State==3;} }
        public bool Same(LiveState s) {
            return s!=null && Session==s.Session && SlideId==s.SlideId && Index==s.Index && State==s.State;
        }
    }
    internal sealed class Document
    {
        public int Key;
        public string Name {get;set;}
        public string Path {get;set;}
        public string Version;
        public bool Checking, InShow;
        public MasterMatch Match;
        public bool Candidate {
            get {return Match!=MasterMatch.None || (Name??"").IndexOf("MasterPPT",StringComparison.OrdinalIgnoreCase)>=0;}
        }
        public static Document AutoPick(IList<Document> items)
        {
            // A live candidate cannot be outranked by any non-running deck.
            if(items.Count==1 && items[0].Candidate)return items[0];
            var live=items.Where(p=>p.InShow && p.Candidate).ToList();
            if(live.Count!=0)
                return live.Count==1 && !items.Any(p=>p.InShow && !p.Candidate && p.Checking) ? live[0] : null;
            if(items.Any(p=>p.Checking))return null;
            var best=items.Where(p=>p.Candidate).GroupBy(p=>p.Match)
                .OrderByDescending(g=>g.Key).FirstOrDefault();
            return best!=null && best.Count()==1 ? best.First() : null;
        }
        public override string ToString() {return Name;}
    }

    // Separate the browsed slide, PowerPoint's confirmed slide, and a black-screen cue.
    internal sealed class OperatorModel
    {
        public readonly Preferences Settings;
        public Document Target;
        public Deck Deck=new Deck(new Slide[0]);
        public bool Previewing {get;private set;}
        public LiveState Live=new LiveState();
        public int FocusNumber=1;
        bool follow=true;
        int followOnSlideId;
        public bool Follow {
            get {return follow;}
            set {follow=value;followOnSlideId=0;}
        }
        public string Digits="", Query="";
        public int CueId {get;private set;}
        int lastLyricId;
        string cueProof;
        public OperatorModel(Preferences settings) { Settings=settings; }

        public string T(string ko,string en) { return Settings.English?en:ko; }
        // The slide ID on air always remains authoritative for navigation. A blank
        // may belong to the next section before the operator has finished this song.
        public Slide LiveContext {
            get {
                var current=Deck.Find(Live.SlideId);
                if(current!=null && (current.Blank || current.Pending || Live.Black))
                    return Deck.Find(lastLyricId) ?? current;
                return current;
            }
        }
        public Song LiveSong {get {var s=LiveContext;return s==null?null:Deck.Group(s.Number);} }
        public Song FocusSong {get {return Deck.Group(BoardNumber);} }
        public int BoardNumber {
            get {
                var anchor=Follow && Live.On ? LiveContext : null;
                return anchor!=null ? anchor.Number : FocusNumber;
            }
        }
        void TrackPlayback()
        {
            var previous=Deck.Find(lastLyricId);
            if(previous==null || previous.Blank || !Deck.Group(previous.Number).Known)lastLyricId=0;
            var current=Deck.Find(Live.SlideId);
            if(!Live.On || current==null)return;
            if(!Live.Black && !current.Pending && !current.Blank)
                lastLyricId=Deck.Group(current.Number).Known && current.SearchText!="" ? current.Id : 0;
            if(Follow)FocusNumber=current.Number;
        }
        public int Language {
            get {return Deck.Languages.Any(l=>l.Id==Settings.Language) ? Settings.Language :
                Deck.Languages.Count==0 ? 0 : Deck.Languages[0].Id;}
        }
        // A temporary fallback in another deck must never overwrite the saved pair.
        public int SecondaryLanguage {
            get {
                int id=Settings.SecondaryLanguage;
                return id!=0 && id!=Language && Deck.Languages.Any(l=>l.Id==id) ? id : 0;
            }
        }
        public string Caption(Slide s)
        {
            if(s.Pending) return T("동기화 중","Syncing");
            if(s.Blank) return T("빈 슬라이드","Blank slide");
            if(s.Lyric(Language)!="") return s.Lyric(Language);
            if(s.SearchText=="") return T("표시할 텍스트 없음","No text");
            if(SecondaryLanguage!=0 && s.Lyrics.Count!=0 && s.Lyric(SecondaryLanguage)=="")
                return T("선택한 두 언어 가사 없음","Both translations unavailable");
            return s.Lyrics.Count==0 ? T("언어 정보 없음","Language unknown") : T("해당 언어 가사 없음","Translation unavailable");
        }
        public void Reset(Document target)
        {
            Target=target; Deck=new Deck(new Slide[0]); Live=new LiveState();Previewing=false;
            FocusNumber=1; Follow=true; Digits=Query="";lastLyricId=0; ClearCue();
        }
        public void Replace(Deck deck,bool preview=false)
        {
            var focus=Previewing && Follow && !Live.On ? null : Deck.At(FocusNumber);
            var previousCue=Deck.Find(CueId);
            var prior=Deck.At(Words.Number(Digits));
            Deck=deck;
            var keep=focus==null?null:deck.Find(focus.Id);
            FocusNumber=keep!=null ? keep.Number : Math.Max(1,Math.Min(FocusNumber,deck.Slides.Count));
            var numeric=deck.At(Words.Number(Digits));
            if((prior==null)!=(numeric==null) || (prior!=null && numeric.Id!=prior.Id)) Digits="";
            var cue=deck.Find(CueId);
            if(cue==null || cueProof!=Proof(cue) ||
                (Previewing && previousCue!=null && previousCue.Number!=cue.Number)) ClearCue();
            Previewing=preview;
            TrackPlayback();
        }
        string Proof(Slide s) {
            return string.Join("\n",s.SongId,s.SectionKey,s.Part,s.Get("OCCURRENCE"),s.Get("PART_PAGE"),
                s.Get("PART_TOTAL"),s.Get("SLIDE_TYPE"),s.Blank.ToString(),s.Pending.ToString());
        }
        public void ClearCue() { CueId=0; cueProof=null; }
        public void CancelMove() {followOnSlideId=0;}
        public void Confirm(LiveState state)
        {
            if(!state.Black || state.Session!=Live.Session || state.SlideId!=Live.SlideId) ClearCue();
            if(state.Session!=Live.Session) {Digits="";Follow=true;lastLyricId=0;}
            if(followOnSlideId!=0 && state.SlideId==followOnSlideId)Follow=true;
            Live=state;
            TrackPlayback();
        }
        public Request Make(ActionKind kind,int id=0,int number=0)
        {
            if(Target==null) return null;
            if(kind==ActionKind.Start ? Live.On : !Live.On) return null;
            if(kind==ActionKind.Start) {
                var focus=Deck.At(FocusNumber);
                if(focus==null || focus.Id<=0) return null;
                id=focus.Id;
                number=focus.Number;
            }
            // A reorder can happen between any two selections, even at equal count.
            if(kind==ActionKind.Move || (kind==ActionKind.Resume && CueId!=0)) {
                var target=Deck.Find(id);
                if(target==null)return null;
                number=target.Number;
            }
            return new Request {Kind=kind,Id=id,ExpectedNumber=number,Document=Target.Key,
                Session=Live.Session,FromId=Live.SlideId};
        }
        public Request Choose(Slide s,bool numeric=false)
        {
            if(s==null || s.Id<=0) return null;
            Digits="";
            if(!Live.On || Live.Black) {
                FocusNumber=s.Number;Follow=false;
                if(Live.Black) {CueId=s.Id;cueProof=Proof(s);}
                return null;
            }
            // A metadata refresh while the command is in flight must not replace
            // the operator's preview with the previous on-air song.
            if(s.Id==Live.SlideId) {Follow=true;FocusNumber=s.Number;}
            else if(!Follow)followOnSlideId=s.Id;
            return Make(ActionKind.Move,s.Id,numeric?s.Number:0);
        }
        public Request Step(int delta)
        {
            if(Previewing && Live.Black)return null;
            if(!Live.On || Live.Black) {
                var cue=Deck.Find(CueId);
                int from=cue!=null ? cue.Number : Live.On ? Live.Index : FocusNumber;
                return Choose(Deck.At(from+delta));
            }
            Follow=true;
            return Make(delta>0 ? ActionKind.Next : ActionKind.Previous);
        }
        public Request Toggle()
        {
            Follow=true;
            return Live.Black ? Make(ActionKind.Resume,CueId==0?Live.SlideId:CueId) : Make(ActionKind.Black);
        }
    }
}
