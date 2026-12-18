using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace MasterPptHelper
{
    // Read the presentation's relationship graph, never guess order from slide filenames.
    internal sealed class PptxReader
    {
        static readonly XNamespace P="http://schemas.openxmlformats.org/presentationml/2006/main",
            R="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            A="http://schemas.openxmlformats.org/drawingml/2006/main",
            P14="http://schemas.microsoft.com/office/powerpoint/2010/main";
        readonly Dictionary<string,SavedLayout> layouts=new Dictionary<string,SavedLayout>();
        readonly ZipArchive archive;
        long remaining=160L*1024*1024;
        PptxReader(ZipArchive zip) { archive=zip; }

        public static List<Slide> Read(string path,CancellationToken cancel=default(CancellationToken))
        {
            using(var input=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var zip=new ZipArchive(input,ZipArchiveMode.Read))
                return new PptxReader(zip).ReadSlides(cancel);
        }
        XElement Xml(string path)
        {
            var entry=archive.GetEntry(path);
            if(entry==null || entry.Length>8000000 || (remaining-=entry.Length)<0) throw new InvalidDataException();
            using(var input=entry.Open())
            using(var xr=XmlReader.Create(input,new XmlReaderSettings { XmlResolver=null,DtdProcessing=DtdProcessing.Prohibit,MaxCharactersInDocument=8000000 }))
                return XElement.Load(xr,LoadOptions.PreserveWhitespace);
        }
        Dictionary<string,string> Refs(string source)
        {
            var result=new Dictionary<string,string>();
            var path=source.Insert(source.LastIndexOf('/')+1,"_rels/")+".rels";
            if(archive.GetEntry(path)==null) return result;
            var root=new Uri("https://package.invalid/"+source);
            foreach(var rel in Xml(path).Elements()) {
                string type=(string)rel.Attribute("Type")??"";
                string id=(string)rel.Attribute("Id");
                if(string.IsNullOrWhiteSpace(id)) continue;
                if((string)rel.Attribute("TargetMode")=="External") continue;
                if(!(type.EndsWith("/slide") || type.EndsWith("/slideLayout") || type.EndsWith("/tags"))) continue;
                Uri target;
                if(!Uri.TryCreate(root,(string)rel.Attribute("Target"),out target) || target.Host!=root.Host) continue;
                var part=Uri.UnescapeDataString(target.AbsolutePath.TrimStart('/'));
                result[id]=part;
                if(type.EndsWith("/slideLayout")) result["layout"]=part;
            }
            return result;
        }
        static string Text(XElement element)
        {
            return Words.Lines(string.Join("\n",element.Descendants(A+"p").Select(p=>
                string.Concat(p.Descendants().Where(t=>t.Name==A+"t" || t.Name==A+"br")
                    .Select(t=>t.Name==A+"br" ? "\n" : t.Value)))));
        }
        static int Index(XElement shape)
        {
            var ph=shape.Descendants(P+"ph").FirstOrDefault();
            return ph==null || (string)ph.Attribute("type")!="body" ? 0 : Words.Number((string)ph.Attribute("idx"));
        }
        SavedLayout Layout(string path)
        {
            SavedLayout layout;
            if(layouts.TryGetValue(path,out layout)) return layout;
            layout=new SavedLayout();
            foreach(var s in Xml(path).Descendants(P+"sp")) {
                var ph=s.Descendants(P+"ph").FirstOrDefault();
                if(ph==null)continue;
                layout.PlaceholderCount++;
                if((string)ph.Attribute("type")!="body")continue;
                int idx=Index(s);
                int id=Words.Number((string)s.Descendants(P+"cNvPr").Attributes("id").FirstOrDefault());
                var off=s.Elements(P+"spPr").Elements(A+"xfrm").Elements(A+"off").FirstOrDefault();
                long x,y;
                if(idx<=0 || !Slot.Matches(idx,Text(s)) || !layout.Slots.Add(idx) ||
                    id==0 || layout.Bodies.ContainsKey(id) || off==null ||
                    !long.TryParse((string)off.Attribute("x"),out x) || !long.TryParse((string)off.Attribute("y"),out y)) {
                    layout.Complete=false;
                    continue;
                }
                // DrawingML uses EMUs, PowerPoint exposes points.
                layout.Bodies.Add(id,new SavedLayout.Body{Slot=idx,Left=x/12700.0,Top=y/12700.0});
            }
            layouts[path]=layout;
            return layout;
        }
        Slide ReadSlide(string part,int id,int number)
        {
            var slide=new Slide{Id=id,Number=number};
            var root=Xml(part).Element(P+"cSld");
            if(root==null) throw new InvalidDataException();
            // Missing or damaged auxiliary relationships must not erase the slide text.
            var relations=new Dictionary<string,string>();
            try {relations=Refs(part);} catch(InvalidDataException) {} catch(XmlException) {}
            string path;
            if(relations.TryGetValue("layout",out path)) {
                try {slide.Layout=Layout(path);} catch(InvalidDataException) {} catch(XmlException) {}
            }
            var tag=root.Elements(P+"custDataLst").Elements(P+"tags").FirstOrDefault();
            if(tag!=null && relations.TryGetValue((string)tag.Attribute(R+"id")??"",out path)) {
                try {
                    foreach(var t in Xml(path).Elements(P+"tag")) {
                        string key=(string)t.Attribute("name")??"";
                        if(Slide.TagNames.Contains(key,StringComparer.OrdinalIgnoreCase)) slide.Tags[key]=(string)t.Attribute("val")??"";
                    }
                } catch(InvalidDataException) {} catch(XmlException) {}
            }
            var fields=new List<string>();
            foreach(var s in root.Descendants().Where(el=>el.Name==P+"sp" || el.Name==A+"tc")) {
                string text=Text(s);
                if(text.Length!=0) fields.Add(text);
                var idx=Index(s);
                if(slide.Layout==null || !slide.Layout.Slots.Contains(idx)) continue;
                var name=s.Descendants(P+"cNvPr").FirstOrDefault();
                if(name==null) continue;
                int shapeId=Words.Number((string)name.Attribute("id"));
                if(shapeId==0) continue;
                slide.Lyrics[idx]=text;
                slide.ShapeSlots[shapeId]=idx;
            }
            slide.SetSearchFields(fields);
            return slide;
        }
        List<Slide> ReadSlides(CancellationToken cancel)
        {
            const string source="ppt/presentation.xml";
            var root=Xml(source);
            var rel=Refs(source);
            var sections=new Dictionary<int,XElement>();
            foreach(var g in root.Descendants(P14+"section"))
                foreach(var item in g.Descendants(P14+"sldId")) sections[Words.Number((string)item.Attribute("id"))]=g;
            var pages=new List<Slide>();
            var ids=new HashSet<int>();
            foreach(var item in root.Elements(P+"sldIdLst").Elements(P+"sldId")) {
                cancel.ThrowIfCancellationRequested();
                int id=Words.Number((string)item.Attribute("id"));
                // Discard an ambiguous disk index and let the bridge obtain the live order.
                if(id==0 || !ids.Add(id)) throw new InvalidDataException("Invalid or duplicate slide ID.");
                string path;
                Slide s=new Slide{Id=id,Number=pages.Count+1,Pending=true};
                if(rel.TryGetValue((string)item.Attribute(R+"id")??"",out path)) {
                    try {s=ReadSlide(path,id,pages.Count+1);} catch(InvalidDataException) {} catch(XmlException) {}
                }
                XElement section;
                if(sections.TryGetValue(id,out section)) {
                    s.Section=Words.Lines((string)section.Attribute("name"));
                    s.SectionKey=(string)section.Attribute("id")??s.Section;
                }
                pages.Add(s);
            }
            return pages;
        }
    }
}
