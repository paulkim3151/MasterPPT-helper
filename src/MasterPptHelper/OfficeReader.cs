using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace MasterPptHelper
{
    internal sealed class OfficeReader
    {
        public sealed class Section { public string Key="", Name=""; }
        readonly Dictionary<int,Section> sections=new Dictionary<int,Section>();
        readonly Dictionary<string,Dictionary<int,int>> layoutOrders=new Dictionary<string,Dictionary<int,int>>();
        readonly Action checkpoint;

        public OfficeReader(Action checkpoint=null)
        {
            this.checkpoint=checkpoint ?? delegate {};
        }

        public void RefreshSections(dynamic doc,LoadTrace trace=null)
        {
            var map=new Dictionary<int,Section>();
            try {
                dynamic groups=doc.SectionProperties;
                int count=groups.Count;
                for(int i=1;i<=count;i++) {
                    checkpoint();
                    int start=groups.FirstSlide(i), length=groups.SlidesCount(i);
                    if(start<1 || length<1) continue;
                    var section=new Section{Key=groups.SectionID(i),Name=Words.Lines((string)groups.Name(i))};
                    for(int n=start;n<start+length;n++) map[n]=section;
                }
            } catch(COMException ex) { if(trace!=null)trace.Error(ex);return; }
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException ex) { if(trace!=null)trace.Error(ex);return; }
            sections.Clear();
            foreach(var pair in map) sections[pair.Key]=pair.Value;
        }
        public void Seed(IEnumerable<Slide> pages)
        {
            sections.Clear();layoutOrders.Clear();
            foreach(var s in pages) if(s.SectionKey!="") sections[s.Number]=new Section{Key=s.SectionKey,Name=s.Section};
        }
        public Section Location(int n)
        {
            Section result;
            return sections.TryGetValue(n,out result) ? result : new Section();
        }

        static readonly int[] legacySlots={10,11,12,13,14,18,19,21,22,23,31,32,33,41,44,47,53,55};

        // A matching layout with at least one displacement is a hint, never
        // evidence that no slide text was edited in the same unsaved session.
        public bool HasMovedPlaceholders(object presentation,List<Slide> pages)
        {
            var seen=new HashSet<SavedLayout>();
            bool moved=false;
            try {
                dynamic slides=((dynamic)presentation).Slides;
                foreach(var page in pages) {
                    var layout=page.Layout;
                    if(page.Pending || layout==null || !layout.Complete || layout.Bodies.Count==0)return false;
                    if(!seen.Add(layout))continue;
                    dynamic slide=slides[page.Number];
                    if((int)slide.SlideID!=page.Id)return false;
                    dynamic placeholders=slide.CustomLayout.Shapes.Placeholders;
                    int count=placeholders.Count;
                    if(count!=layout.PlaceholderCount)return false;
                    var matched=new HashSet<int>();
                    for(int i=1;i<=count;i++) {
                        checkpoint();
                        dynamic shape=placeholders[i];
                        if((int)shape.PlaceholderFormat.Type!=2)continue;
                        int id=shape.Id;
                        SavedLayout.Body body;
                        if(!layout.Bodies.TryGetValue(id,out body) || !matched.Add(id) ||
                            !Slot.Matches(body.Slot,(string)shape.TextFrame.TextRange.Text))return false;
                        if(Math.Abs((double)shape.Left-body.Left)>0.01 ||
                           Math.Abs((double)shape.Top-body.Top)>0.01)moved=true;
                    }
                    if(matched.Count!=layout.Bodies.Count)return false;
                }
            } catch(COMException) {return false;}
            catch(UnauthorizedAccessException) {return false;}
            catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) {return false;}
            return moved;
        }

        // Only use layout order for a new, unsaved slide if the entire layout and
        // its body placeholders match the known MasterPPT template.
        Dictionary<int,int> LayoutOrder(dynamic slide,int count)
        {
            int languages=count-1; // One non-lyric shape in each supported template.
            if(languages!=legacySlots.Length && languages!=legacySlots.Length+1 && languages!=Slot.All.Length)return null;
            if((int)slide.Shapes.Placeholders.Count!=count)return null;
            dynamic layout=slide.CustomLayout;
            string key=(string)layout.Name+"|"+layout.Index+"|"+count;
            Dictionary<int,int> result;
            if(layoutOrders.TryGetValue(key,out result)) return result;
            result=new Dictionary<int,int>();
            dynamic shapes=layout.Shapes;
            // Layout-only text boxes can appear between the last few language placeholders.
            int position=0,total=shapes.Count;
            for(int i=1;i<=total;i++) {
                checkpoint();
                dynamic shape=shapes[i];
                if((int)shape.Type!=14)continue;
                position++;
                if((int)shape.PlaceholderFormat.Type!=2)continue;
                var slot=Slot.FromPrompt((string)shape.TextFrame.TextRange.Text);
                if(slot!=null) result[position]=slot.Id;
            }
            var ids=new HashSet<int>(result.Values);
            if(position!=count || result.Count!=languages || ids.Count!=languages || !ids.IsSupersetOf(legacySlots) ||
                (languages>legacySlots.Length && !ids.Contains(Slot.Burmese))) result=null;
            layoutOrders[key]=result;
            return result;
        }
        void ReadShape(dynamic shape,List<string> lines,int depth)
        {
            if(depth>10) return;
            if((int)shape.Type==6) {
                dynamic group=shape.GroupItems;
                int n=group.Count;
                for(int i=1;i<=n;i++) {
                    checkpoint();
                    ReadShape(group[i],lines,depth+1);
                }
            } else if((int)shape.HasTable==-1) {
                dynamic table=shape.Table;
                int rows=table.Rows.Count,cols=table.Columns.Count;
                for(int r=1;r<=rows;r++) for(int c=1;c<=cols;c++) {
                    checkpoint();
                    lines.Add((string)table.Cell(r,c).Shape.TextFrame.TextRange.Text);
                }
            } else if((int)shape.HasTextFrame==-1) {
                lines.Add((string)shape.TextFrame.TextRange.Text);
            }
        }
        public Slide Read(dynamic source,int index,int id,Slide old)
        {
            var loc=Location(index);
            var page=new Slide {Number=index,Id=id,SectionKey=loc.Key,Section=loc.Name,Layout=old==null?null:old.Layout};
            try {
                dynamic tags=source.Tags;
                if((int)tags.Count>0) foreach(string k in Slide.TagNames) {
                    checkpoint();
                    string v=tags.Item(k);
                    if(!string.IsNullOrWhiteSpace(v)) page.Tags[k]=v;
                }
            } catch(COMException ex) { if(IsBusy(ex)) throw; }
            var lines=new List<string>();
            dynamic shapes=source.Shapes;
            int count=shapes.Count;
            Dictionary<int,int> order=null;
            if(old==null || old.ShapeSlots.Count==0) {
                try {order=LayoutOrder(source,count);} catch(COMException ex){if(IsBusy(ex))throw;}
            }
            for(int i=1;i<=count;i++) {
                checkpoint();
                try {
                    dynamic shape=shapes[i];
                    int shapeId=shape.Id;
                    int slot=0;
                    if(old!=null) old.ShapeSlots.TryGetValue(shapeId,out slot);
                    if(slot==0 && order!=null) order.TryGetValue(i,out slot);
                    if(slot>0 && (int)shape.Type==14 && (int)shape.PlaceholderFormat.Type==2) {
                        string text=Words.Lines((string)shape.TextFrame.TextRange.Text);
                        page.Lyrics[slot]=text;page.ShapeSlots[shapeId]=slot;
                        lines.Add(text);
                    } else ReadShape(shape,lines,0);
                } catch(COMException ex) {if(IsBusy(ex)) throw;}
            }
            page.SetSearchFields(lines);
            return page;
        }
        public static bool IsBusy(COMException ex)
        {
            return ex.ErrorCode==unchecked((int)0x80010001) || ex.ErrorCode==unchecked((int)0x8001010A);
        }
    }
}
