using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using System.Collections.Generic;

namespace MasterPptHelper
{
    internal static partial class Tests
    {
        static readonly XNamespace P="http://schemas.openxmlformats.org/presentationml/2006/main",
            A="http://schemas.openxmlformats.org/drawingml/2006/main",
            P14="http://schemas.microsoft.com/office/powerpoint/2010/main";
        static int runs, errors;
        static void Edge(string label, Func<bool> verify)
        {
            runs++;
            try {
                if(verify()) { Console.WriteLine("PASS "+label); return; }
                Console.WriteLine("FAIL "+label);
            } catch(Exception ex) { Console.WriteLine("FAIL "+label+" "+ex.Message); }
            errors++;
        }
        // Only mutate unique test copies. Never open malformed packages in Office.
        static Deck Variant(string original,Action<ZipArchive> mutate)
        {
            string path=Path.Combine(work,Guid.NewGuid().ToString("N")+".pptx");
            File.Copy(original,path);
            try {
                using(var f=File.Open(path,FileMode.Open,FileAccess.ReadWrite))
                using(var z=new ZipArchive(f,ZipArchiveMode.Update)) mutate(z);
                return new Deck(PptxReader.Read(path));
            } finally { File.Delete(path); }
        }
        static void Write(ZipArchive z,string name,string text)
        {
            z.GetEntry(name).Delete();
            using(var w=new StreamWriter(z.CreateEntry(name).Open())) w.Write(text);
        }
        static void Edit(ZipArchive z,string name,Action<XElement> change)
        {
            XElement root;
            using(var stream=z.GetEntry(name).Open())root=XElement.Load(stream,LoadOptions.PreserveWhitespace);
            change(root);
            Write(z,name,root.ToString(SaveOptions.DisableFormatting));
        }
        static void Tag(ZipArchive z,int number,string key,string value)
        {
            Edit(z,"ppt/tags/tag"+number+".xml",t=>t.Elements().Single(x=>(string)x.Attribute("name")==key).SetAttributeValue("val",value));
        }
        static OperatorModel Queued(Deck d,int n)
        {
            var m=new OperatorModel(new Preferences());
            m.Reset(new Document{Key=1,Path="demo"});
            m.Replace(d);
            m.Confirm(new LiveState{Session=5,SlideId=d.At(1).Id,Index=1,State=3});
            m.Choose(d.At(n));
            return m;
        }
        static void EdgeSuite(string tagged,string withoutTags)
        {
            var source=new Deck(PptxReader.Read(tagged));
            Edge("optional Burmese placeholder in a copy of the 18-language deck",()=>{
                var extended=Variant(tagged,z=>{
                    foreach(string part in new[]{"ppt/slideLayouts/slideLayout1.xml","ppt/slides/slide40.xml"})
                        Edit(z,part,root=>{
                            var original=root.Descendants(P+"sp").First(s=>s.Descendants(P+"ph").Any(ph=>(string)ph.Attribute("idx")=="19"));
                            var added=new XElement(original);
                            added.Descendants(P+"ph").First().SetAttributeValue("idx",20);
                            added.Descendants(P+"cNvPr").First().SetAttributeValue("id",9020);
                            added.Element(P+"txBody").ReplaceNodes(new XElement(A+"p",new XElement(A+"r",
                                new XElement(A+"t",part.Contains("slideLayouts")?"Myanmar 미얀마어":"ယေရှု"))));
                            original.AddAfterSelf(added);
                        });
                });
                return extended.Languages.Count==19 && extended.At(40).Lyric(20)=="ယေရှု" &&
                    extended.At(40).ShapeSlots[9020]==20 && extended.Search("ယေရှု").Any(s=>s.Number==40) &&
                    extended.At(40).Lyric(19)==source.At(40).Lyric(19) && extended.At(41).Lyrics.Count==18;
            });
            var bare=Variant(withoutTags,z=>Edit(z,"ppt/presentation.xml",x=>x.Descendants(P14+"sectionLst").Remove()));
            Edge("no sections or tags retains languages and search",()=>bare.Slides.Count==620 && bare.Songs.All(s=>!s.Known)
                && bare.Languages.Count==18 && bare.Search("아바 아바 아바").Count()==2);
            Edge("no cross-file setlist match by slide id",()=>SetEntry.Capture(source.Group(42),source,tagged).Resolve(bare,withoutTags)==null);
            Edge("valid repeated parts remain separate",()=>source.Songs.Sum(s=>s.Parts.Count)==24 &&
                new[]{653,660,664}.All(n=>source.Group(n).Parts.Any(s=>s.Number==n)));
            var damage=Variant(tagged,z=>{
                z.GetEntry("ppt/tags/tag40.xml").Delete();
                Write(z,"ppt/tags/tag41.xml","<one>");
                Write(z,"ppt/slides/_rels/slide42.xml.rels","<bad");
                Write(z,"ppt/slides/slide43.xml","<bad");
                Tag(z,44,"PART_TOTAL","2147483647");
                Tag(z,45,"WSONG_VERSION","999");
                Edit(z,"ppt/slides/slide46.xml",x=>x.Descendants(P+"sp").Single(s=>s.Descendants(P+"ph").Any(q=>(string)q.Attribute("idx")=="10")).Descendants(A+"t").Remove());
                Edit(z,"ppt/slides/slide47.xml",x=>x.SetAttributeValue("show","0"));
                Tag(z,48,"OCCURRENCE","0");
                Write(z,"ppt/tags/tag49.xml","<!DOCTYPE x [<!ENTITY y 'bad'>]><x>&y;</x>");
                z.GetEntry("ppt/slides/slide50.xml").Delete();
                Edit(z,"ppt/slides/_rels/slide51.xml.rels",x=>x.Elements().First(e=>((string)e.Attribute("Type")).EndsWith("/tags")).SetAttributeValue("TargetMode","External"));
                Edit(z,"ppt/slides/_rels/slide52.xml.rels",x=>x.Elements().First(e=>((string)e.Attribute("Type")).EndsWith("/slideLayout")).Remove());
            });
            Edge("deleted tags keep text and numbering",()=>damage.At(40).Part=="" && damage.At(40).Lyric(10)==source.At(40).Lyric(10));
            Edge("malformed tags keep text",()=>damage.At(41).Part=="" && damage.At(41).SearchText==source.At(41).SearchText);
            Edge("malformed slide relationships keep searchable text",()=>!damage.At(42).Pending && damage.At(42).SearchText==source.At(42).SearchText && damage.Search("세상이 측량").Any(s=>s.Number==42));
            Edge("missing or broken slides keep positions",()=>damage.At(43).Pending && damage.At(50).Pending && damage.At(51).Id==source.At(51).Id && damage.Slides.Count==686);
            Edge("impossible part span cannot be a jump target",()=>damage.Group(44).Parts.All(s=>s.Number!=44));
            Edge("unsupported version leaves ordinary functions",()=>damage.At(45).SongId=="" && damage.At(45).Part=="" && damage.At(45).Lyrics.Count==18);
            Edge("missing translation differs from blank",()=>new OperatorModel(new Preferences()).Caption(damage.At(46))=="해당 언어 가사 없음" && !damage.At(46).Blank);
            Edge("hidden slides retain absolute number",()=>damage.At(47).SearchText==source.At(47).SearchText && damage.At(48).Id==source.At(48).Id);
            Edge("zero occurrence is not navigable",()=>damage.Group(48).Parts.All(s=>s.Number!=48));
            Edge("ignore DTD and external metadata",()=>damage.At(49).Part=="" && damage.At(51).Part=="" && damage.At(49).Lyrics.Count==18);
            Edge("unidentified layout keeps text but never guesses language",()=>damage.At(52).Lyrics.Count==0 &&
                damage.At(52).SearchText==source.At(52).SearchText && damage.At(52).Part==source.At(52).Part);
            Edge("missing relationship id is local to that tag",()=>{
                var changed=Variant(tagged,z=>Edit(z,"ppt/slides/_rels/slide42.xml.rels",x=>
                    x.Elements().First(e=>((string)e.Attribute("Type")).EndsWith("/tags")).Attribute("Id").Remove()));
                return changed.At(42).Part=="" && changed.At(42).Lyrics.Count==18 && changed.At(43).Part!="";
            });
            Edge("duplicate slide id rejects unsafe disk index",()=>{
                try {
                    Variant(tagged,z=>Edit(z,"ppt/presentation.xml",x=>{
                        var items=x.Element(P+"sldIdLst").Elements().Take(2).ToArray();
                        items[1].SetAttributeValue("id",(string)items[0].Attribute("id"));
                    }));
                    return false;
                } catch(InvalidDataException) {return true;}
            });
            Edge("missing root part rejects truncated package",()=>{
                try { Variant(tagged,z=>z.GetEntry("ppt/presentation.xml").Delete());return false; }
                catch(InvalidDataException) { return true; }
            });
            var edited=Variant(tagged,z=>{
                Tag(z,41,"PART_PAGE","1");
                Tag(z,44,"PART_TOTAL","3");
                Edit(z,"ppt/presentation.xml",x=>{
                    var list=x.Element(P+"sldIdLst");var s=list.Elements().ElementAt(41);
                    s.Remove();list.AddFirst(s);
                });
                Edit(z,"ppt/slides/slide53.xml",x=>{
                    var tree=x.Descendants(P+"spTree").First();
                    tree.Elements(P+"sp").Remove();
                    tree.Add(new XElement(P+"grpSp",new XElement(P+"sp",new XElement(P+"txBody",new XElement(A+"p",
                        new XElement(A+"r",new XElement(A+"t","Cafe\u0301")),new XElement(A+"br"),
                        new XElement(A+"r",new XElement(A+"t","한")),new XElement(A+"r",new XElement(A+"t","글")))))));
                    tree.Add(new XElement(P+"graphicFrame",new XElement(A+"tbl",new XElement(A+"tr",new XElement(A+"tc",
                        new XElement(A+"p",new XElement(A+"r",new XElement(A+"t","שלום العربية 🌕"))))))));
                });
            });
            Edge("relationship order supersedes file name",()=>edited.At(1).Id==source.At(42).Id && edited.At(43).Id==source.At(43).Id && edited.At(1).SectionKey==source.At(42).SectionKey);
            Edge("duplicate part starts are ambiguous",()=>edited.Group(41).Parts.All(s=>s.Part!="V1"));
            Edge("group runs line break Unicode NFC",()=>edited.Search("CAFÉ  한글").Single().Number==53);
            Edge("table Hebrew Arabic emoji",()=>edited.Search("שלום العربية 🌕").Single().Number==53);
            Edge("cue invalidated by changed part total",()=>{
                var m=Queued(source,44); m.Replace(edited);return m.CueId==0;
            });
            Edge("cue follows id after reorder",()=>{
                var m=Queued(source,42);m.Replace(edited);return m.CueId==edited.At(1).Id && m.FocusNumber==1;
            });
            Edge("typed number cannot silently change destination",()=>{
                var m=Queued(source,42);m.Digits="42";m.Replace(edited);return m.Digits=="";
            });
            Edge("invalid number cannot become active after insertion",()=>{
                var m=Queued(source,42);m.Digits="687";
                m.Replace(new Deck(source.Slides.Concat(new[]{new Slide{Number=687,Id=999999}})));return m.Digits=="";
            });
            Edge("changed shape mapping must refresh cache",()=>{
                var a=new Slide();var b=new Slide();a.ShapeSlots[42]=10;b.ShapeSlots[43]=10;
                return !a.SameContent(b);
            });
            Edge("duplicate song ID disables setlist jump",()=>{
                var item=SetEntry.Capture(source.Group(42),source,tagged);
                var extra=source.At(42).At(687,"other","same");
                extra.Id=999999;
                return item.Resolve(new Deck(source.Slides.Concat(new[]{extra})),tagged)==null;
            });
            Edge("disconnected session cannot reuse cue or digits",()=>{
                var m=Queued(source,42);m.Digits="42";m.Reset(null);
                return m.CueId==0 && m.Digits=="" && !m.Live.On && m.Toggle()==null && m.Make(ActionKind.Start)==null;
            });
            Edge("empty deck controls and search",()=>{
                var m=new OperatorModel(new Preferences());
                return m.FocusSong==null && m.Step(1)==null && !m.Deck.Search("query").Any() && m.Deck.At(1)==null;
            });
            Edge("5000 slides last page and empty query",()=>{
                var big=new Deck(Enumerable.Range(1,5000).Select(i=>new Slide{Id=i+255,Number=i,SearchText="line "+i}));
                return !big.Search(" \n ").Any() && big.Search("line 5000").Single()==big.Find(5255) && big.At(5001)==null;
            });
            Console.WriteLine("Edge cases "+(runs-errors)+"/"+runs);
            if(errors>0)throw new Exception(errors+" failing edge cases");
        }
    }
}
