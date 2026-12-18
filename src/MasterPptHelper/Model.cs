using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace MasterPptHelper
{
    internal static class Words
    {
        private static readonly Regex Spaces = new Regex(@"\s+", RegexOptions.Compiled);
        static string Nfc(string text)
        {
            try { return text.Normalize(System.Text.NormalizationForm.FormC); }
            catch(ArgumentException) { return text; }
        }
        public static string Clean(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            return Spaces.Replace(Nfc(s), " ").Trim();
        }

        public static string Lines(string s)
        {
            return Nfc(s ?? "").Replace("\r\n", "\n").Replace('\r','\n').Replace('\v','\n').Trim();
        }

        public static int Number(string s)
        {
            int n;
            return int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out n) && n > 0 ? n : 0;
        }
    }

    internal sealed class SearchQuery
    {
        readonly string text,first;
        static bool IsMark(string s,int i)
        {
            return char.IsPunctuation(s,i) || char.IsSymbol(s,i);
        }
        public SearchQuery(string query)
        {
            text=Words.Clean(query);
            // Explicit punctuation or symbols make the entire phrase literal.
            if(text.Length<2)return;
            for(int i=0;i<text.Length;i++)if(IsMark(text,i))return;
            first=text.Substring(0,1);
        }

        // Return an offset into the original text so previews retain punctuation.
        public int IndexIn(string content)
        {
            if(text.Length==0 || text.Length>content.Length)return -1;
            if(first==null)return content.IndexOf(text,StringComparison.OrdinalIgnoreCase);
            int start=0;
            while(start<=content.Length-text.Length) {
                start=content.IndexOf(first,start,StringComparison.OrdinalIgnoreCase);
                if(start<0)return -1;
                if(MatchesFrom(content,start+1))return start;
                start++;
            }
            return -1;
        }
        bool MatchesFrom(string content,int pos)
        {
            for(int i=1;i<text.Length;i++) {
                bool space=text[i]==' ';
                int before=pos;
                // A space may span punctuation and spaces, never the newline between fields.
                while(pos<content.Length && ((space && content[pos]==' ') || IsMark(content,pos)))
                    pos+=char.IsSurrogatePair(content,pos)?2:1;
                if(space) {
                    if(pos==before)return false;
                    continue;
                }
                if(pos>=content.Length || (content[pos]!=text[i] &&
                    string.Compare(content,pos,text,i,1,StringComparison.OrdinalIgnoreCase)!=0))return false;
                pos++;
            }
            return true;
        }
    }

    internal sealed class Slot
    {
        public const int Burmese=20;
        public readonly int Id;
        public readonly string English, Korean;
        readonly string[] prompts;
        public string Label(bool en) { return en ? English : Korean; }
        public bool Rtl { get { return Id==17 || Id==21 || Id==23 || Id==24 || Id==42; } }

        private Slot(int id,string ko,string en,params string[] aliases)
        {
            Id=id; Korean=ko; English=en;
            prompts=new[]{ko,en}.Concat(aliases).Select(Compact).ToArray();
        }
        public static readonly Slot[] All = {
            new Slot(10,"한국어","Korean"),
            new Slot(11,"영어","English"),
            new Slot(12,"중국어 간체","Chinese (Simplified)"),
            new Slot(13,"중국어 번체","Chinese (Traditional)"),
            new Slot(14,"러시아어","Russian"),
            new Slot(15,"몽골어","Mongolian"),
            new Slot(16,"터키어","Turkish"),
            new Slot(17,"히브리어","Hebrew"),
            new Slot(18,"베트남어","Vietnamese"),
            new Slot(19,"일본어","Japanese"),
            new Slot(Burmese,"미얀마어","Burmese","Myanmar","버마어","Bur"),
            new Slot(21,"우르두어","Urdu","우르드어"),
            new Slot(22,"라오어","Lao","라오스어"),
            new Slot(23,"아랍어","Arabic"),
            new Slot(24,"페르시아어","Farsi","Persian"),
            new Slot(25,"조지아어","Georgian"),
            new Slot(26,"키르기스어","Kyrgyz","키르기즈어"),
            new Slot(27,"힌디어 (로마자)","Hindi (Roman)"),
            new Slot(28,"스페인어","Spanish"),
            new Slot(29,"독일어","German"),
            new Slot(30,"프랑스어","French"),
            new Slot(31,"인도네시아어","Indonesian"),
            new Slot(32,"우즈베크어 (라틴)","Uzbek (Latin)"),
            new Slot(33,"우즈베크어 (키릴)","Uzbek (Cyrillic)"),
            new Slot(34,"아제르바이잔어","Azerbaijani","아제리어"),
            new Slot(35,"타지크어","Tajik","Tajiki","타직어"),
            new Slot(36,"네팔어","Nepali","Nepalis"),
            new Slot(37,"크메르어","Khmer","캄보디아어"),
            new Slot(38,"태국어","Thai","타이어"),
            new Slot(39,"암하라어","Amharic"),
            new Slot(40,"헝가리어","Hungarian"),
            new Slot(41,"카자흐어","Kazakh","카작어"),
            new Slot(42,"다리어","Dari"),
            new Slot(43,"불가리아어","Bulgarian"),
            new Slot(44,"포르투갈어","Portuguese"),
            new Slot(45,"텔루구어","Telugu"),
            new Slot(46,"조미어","Zomi"),
            new Slot(47,"벵골어","Bengali"),
            new Slot(48,"타갈로그어","Tagalog","따갈로그어"),
            new Slot(49,"루마니아어","Romanian"),
            new Slot(50,"미조어","Mizo"),
            new Slot(51,"스와힐리어","Swahili"),
            new Slot(52,"우크라이나어","Ukrainian"),
            new Slot(53,"카시어","Khasi"),
            new Slot(54,"이탈리아어","Italian"),
            new Slot(55,"히브리 독음","Hebrew Transliteration"),
            new Slot(56,"카빌어","Kabyle"),
            new Slot(57,"말라얄람어","Malayalam"),
            new Slot(58,"오로모어","Oromo"),
            new Slot(59,"밤바라어","Bambara"),
            new Slot(60,"아르메니아어","Armenian"),
            new Slot(61,"힌디어 (데바나가리)","Hindi (Devanagari)","힌디어(힌디문자)"),
            new Slot(62,"가로어","Garo")
        };

        // Normalize layout prompts once. The longest label wins, e.g. Hebrew Transliteration vs Hebrew.
        static string Compact(string text) { return Words.Clean(text).Replace(" (","("); }
        static readonly KeyValuePair<string,Slot>[] promptIndex=All
            .SelectMany(s=>s.prompts.Select(name=>new KeyValuePair<string,Slot>(name,s)))
            .OrderByDescending(p=>p.Key.Length).ToArray();
        public static Slot FromPrompt(string prompt)
        {
            string text=Compact(prompt);
            foreach(var p in promptIndex) {
                if(!text.StartsWith(p.Key,StringComparison.OrdinalIgnoreCase))continue;
                if(text.Length==p.Key.Length || char.IsWhiteSpace(text[p.Key.Length]) || text[p.Key.Length]=='(')
                    return p.Value;
            }
            return null;
        }
        public static bool Matches(int idx,string prompt)
        {
            var slot=FromPrompt(prompt);
            return slot!=null && slot.Id==idx;
        }
    }

    // Shared by slides using the same saved layout. Layout shape IDs are
    // independent of the shape IDs on an individual slide.
    internal sealed class SavedLayout
    {
        public sealed class Body
        {
            public int Slot;
            public double Left,Top;
        }
        public int PlaceholderCount;
        public readonly HashSet<int> Slots=new HashSet<int>();
        public readonly Dictionary<int,Body> Bodies=new Dictionary<int,Body>();
        public bool Complete=true;
    }

    // Snapshots are published to the UI only after their dictionaries have been filled.
    internal sealed class Slide
    {
        public int Id, Number;
        public string Section = "", SectionKey = "";
        string searchText = "";
        public string SearchText
        {
            get { return searchText; }
            set { searchText=Words.Clean(value); }
        }
        public void SetSearchFields(IEnumerable<string> fields)
        {
            // Fold line breaks within each field. Keep translations and table cells separate.
            searchText=string.Join("\n",fields.Select(Words.Clean).Where(t=>t.Length!=0));
        }
        public bool Pending;
        public SavedLayout Layout;
        public Dictionary<int,string> Lyrics = new Dictionary<int,string>();
        public Dictionary<int,int> ShapeSlots = new Dictionary<int,int>();
        public Dictionary<string,string> Tags = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        public static readonly string[] TagNames = { "WSONG_VERSION","SONG_ID","SLIDE_TYPE","PART","OCCURRENCE","PART_PAGE","PART_TOTAL" };

        public string Get(string name)
        {
            string value;
            return Tags.TryGetValue(name, out value) ? (value ?? "").Trim() : "";
        }
        public string Lyric(int slot) { string v; return Lyrics.TryGetValue(slot,out v) ? v : ""; }
        public bool Supported { get { return Get("WSONG_VERSION")=="" || Get("WSONG_VERSION")=="1"; } }
        public string SongId { get { return Supported ? Get("SONG_ID") : ""; } }
        public bool Blank
        {
            get { return !Pending && SearchText.Length == 0 && ((Supported && Get("SLIDE_TYPE")=="BLANK") ||
                (Lyrics.Count>0 && Get("SLIDE_TYPE")!="LYRIC")); }
        }
        public string Part
        {
            get { string p = Supported ? Get("PART") : ""; return p.Length<=20 && p.IndexOfAny(new[]{'\n','\r'})<0 ? p : ""; }
        }
        public int Occurrence { get { return Words.Number(Get("OCCURRENCE")); } }
        public int PartPage { get { return Words.Number(Get("PART_PAGE")); } }
        public int PartTotal { get { return Words.Number(Get("PART_TOTAL")); } }
        public bool PartStart { get { return Part!="" && PartPage==1 && Occurrence>0 && PartTotal>0; } }
        public string PartLabel
        {
            get {
                string label=Part;
                if(Regex.IsMatch(label,@"^B[AB][1-9][0-9]*$"))return "Bridge "+label.Substring(1);
                if(Regex.IsMatch(label,@"^T[1-9][0-9]*$"))return "Tag "+label.Substring(1);
                return label;
            }
        }

        public Slide At(int index, string sectionKey, string section)
        {
            var copy = (Slide)MemberwiseClone();
            copy.Number=index; copy.SectionKey=sectionKey; copy.Section=section;
            return copy;
        }

        public bool SameContent(Slide other)
        {
            return other!=null && Pending==other.Pending && Id==other.Id && Number==other.Number &&
                Section==other.Section && SectionKey==other.SectionKey && SearchText==other.SearchText &&
                ShapeSlots.Count==other.ShapeSlots.Count && ShapeSlots.All(k=>other.ShapeSlots.ContainsKey(k.Key) && other.ShapeSlots[k.Key]==k.Value) &&
                Lyrics.Count==other.Lyrics.Count && Lyrics.All(k=>other.Lyrics.ContainsKey(k.Key) && other.Lyric(k.Key)==k.Value)
                && TagNames.All(k=>Get(k)==other.Get(k));
        }
    }

    internal sealed class Song
    {
        public int Start, End, FirstLyric;
        public string Id="", Title="", Subtitle="", FirstLine="";
        public bool Known { get { return Id!="" || Title!=""; } }
        public string Range { get { return Start==End ? Start.ToString() : Start+" – "+End; } }
        public string Display(bool en)
        {
            return en && Subtitle!="" ? Subtitle : Title!="" ? Title : Id.Replace('_',' ');
        }
        public readonly List<Slide> Parts = new List<Slide>();
    }

    internal sealed class Deck
    {
        public readonly List<Slide> Slides;
        public readonly List<Song> Songs = new List<Song>();
        public readonly List<Slot> Languages = new List<Slot>();
        readonly Dictionary<int,Slide> byId = new Dictionary<int,Slide>();
        readonly Song[] groups;
        public Slide At(int number) { return number>0 && number<=Slides.Count ? Slides[number-1] : null; }
        public Slide Find(int id) { Slide s; return id>0 && byId.TryGetValue(id,out s) ? s : null; }
        public Song Group(int number) { return number>0 && number<=groups.Length ? groups[number-1] : null; }

        public Deck(IEnumerable<Slide> slides)
        {
            Slides = slides.ToList();
            groups=new Song[Slides.Count];
            var langs=new HashSet<int>();
            Song song=null;
            string previous=null;
            foreach (var slide in Slides) {
                if(slide.Id>0) byId[slide.Id]=slide;
                langs.UnionWith(slide.Lyrics.Keys);
                string key=slide.SectionKey!="" ? "section:"+slide.SectionKey : "song:"+slide.SongId;
                if(previous!=key || (song!=null && song.Id!="" && slide.SongId!="" && song.Id!=slide.SongId)) {
                    var names=Words.Lines(slide.Section).Split('\n');
                    song=new Song { Start=slide.Number, Title=names[0].Trim(), Subtitle=names.Length>1 ? names[1].Trim() : "" };
                    Songs.Add(song);
                    previous=key;
                }
                if(slide.SongId!="") song.Id=slide.SongId;
                song.End=slide.Number;
                if(song.FirstLyric==0 && !slide.Blank && slide.SearchText!="") {
                    song.FirstLyric=slide.Number;
                    song.FirstLine=Words.Clean(slide.Lyric(10)!="" ? slide.Lyric(10) : slide.Lyric(11));
                }
                if(slide.PartStart) song.Parts.Add(slide);
                groups[slide.Number-1]=song;
            }
            // The card start marker and jump button must refer to the same unambiguous slide.
            foreach(var group in Songs) {
                var duplicates=group.Parts.GroupBy(p=>new {Name=p.Part.ToUpperInvariant(),p.Occurrence})
                    .Where(g=>g.Count()>1).SelectMany(g=>g);
                var unsafeStarts=new HashSet<Slide>(duplicates);
                group.Parts.RemoveAll(p=>unsafeStarts.Contains(p) || p.PartTotal>group.End-p.Number+1);
            }
            Languages.AddRange(Slot.All.Where(s=>langs.Contains(s.Id)));
        }

        public IEnumerable<Slide> Search(string query)
        {
            return Search(new SearchQuery(query));
        }

        public IEnumerable<Slide> Search(SearchQuery query)
        {
            return Slides.Where(s=>query.IndexIn(s.SearchText)>=0);
        }

        public static string Match(Slide slide, SearchQuery query, bool en, out int slot)
        {
            slot=0;
            foreach (var language in Slot.All) {
                string line=Words.Clean(slide.Lyric(language.Id));
                int index=query.IndexIn(line);
                if(index>=0) {
                    slot=language.Id;
                    return language.Label(en)+"  ·  "+Excerpt(line,index);
                }
            }
            return Excerpt(slide.SearchText,query.IndexIn(slide.SearchText));
        }
        private static string Excerpt(string content,int index)
        {
            var start=Math.Max(0,index-12);
            return (start>0?"…":"")+Words.Clean(content.Substring(start,Math.Min(100,content.Length-start)));
        }
    }
}
