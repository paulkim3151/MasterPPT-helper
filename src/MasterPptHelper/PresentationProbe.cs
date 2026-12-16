using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace MasterPptHelper
{
    internal enum MasterMatch { None, LanguageLayout, Metadata }

    // One per open document, used only until the operator first connects.
    // Cache the identification result, never the deck or a second copy of its lyrics.
    internal sealed class PresentationProbe
    {
        readonly string path;
        readonly int count;
        readonly bool saved;
        readonly HashSet<object> layouts=new HashSet<object>();
        int position;
        public bool Complete {get;private set;}
        public MasterMatch Match {get;private set;}

        public PresentationProbe(string path,int count,bool saved)
        {
            this.path=path;this.count=count;this.saved=saved;
        }
        public bool Current(string file,int length,bool clean)
        {
            return file==path && count==length && saved==clean;
        }
        static bool Identified(string version,string song)
        {
            version=(version??"").Trim();
            return version=="1" || (version=="" && !string.IsNullOrWhiteSpace(song));
        }
        static bool Tagged(dynamic source)
        {
            try {
                dynamic tags=source.Tags;
                if((int)tags.Count==0)return false;
                string version=tags.Item("WSONG_VERSION");
                return Identified(version,string.IsNullOrWhiteSpace(version)?(string)tags.Item("SONG_ID"):null);
            } catch(COMException ex) {if(OfficeReader.IsBusy(ex))throw;return false;}
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) {return false;}
        }
        bool FromFile()
        {
            if(!saved || string.IsNullOrEmpty(path))return false;
            try {
                if(!Path.IsPathRooted(path) || !File.Exists(path))return false;
                var slides=PptxReader.Read(path);
                if(slides.Count!=count || slides.Any(s=>s.Pending))return false;
                if(slides.Any(s=>Identified(s.Get("WSONG_VERSION"),s.Get("SONG_ID"))))Match=MasterMatch.Metadata;
                else if(slides.Any(s=>s.Lyrics.Count>=2))Match=MasterMatch.LanguageLayout;
                return true;
            } catch(Exception ex) {System.Diagnostics.Debug.WriteLine(ex.Message);return false;}
        }
        bool HasLanguageLayout(dynamic slide)
        {
            dynamic layout=slide.CustomLayout;
            if(layout==null || layouts.Contains((object)layout))return false;
            dynamic shapes=layout.Shapes;
            int n=shapes.Count;
            var seen=new HashSet<int>();
            for(int i=1;i<=n;i++) {
                dynamic shape=shapes[i];
                if((int)shape.Type!=14 || (int)shape.PlaceholderFormat.Type!=2)continue;
                string text=shape.TextFrame.TextRange.Text;
                var slot=Slot.All.FirstOrDefault(s=>Slot.Matches(s.Id,text));
                if(slot!=null && seen.Add(slot.Id) && seen.Count>=2)return true;
            }
            layouts.Add((object)layout);
            return false;
        }

        // Unsaved, legacy and remote presentations must be checked in PowerPoint.
        // Yield between slides so manual selection preempts a long search.
        public void Advance(dynamic presentation)
        {
            if(Complete)return;
            try {
                if(position==0) {
                    if(Tagged(presentation)) {Match=MasterMatch.Metadata;Complete=true;return;}
                    if(count==0 || FromFile()) {Complete=true;return;}
                }
                dynamic slide=presentation.Slides[position+1];
                if(Tagged(slide)) {Match=MasterMatch.Metadata;Complete=true;return;}
                if(Match==MasterMatch.None && HasLanguageLayout(slide))Match=MasterMatch.LanguageLayout;
            } catch(COMException ex) {
                if(OfficeReader.IsBusy(ex))throw;
            } catch(UnauthorizedAccessException) { }
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            Complete=++position>=count;
            if(Complete)layouts.Clear();
        }
    }
}
