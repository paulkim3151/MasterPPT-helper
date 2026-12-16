using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Media;

namespace MasterPptHelper
{
    // WPF resolves these lists per glyph. Only Pretendard is packaged with the app.
    internal sealed class LyricFont
    {
        public FontFamily Family {get;private set;}
        public FontWeight CardWeight {get;private set;}
        public FlowDirection Direction {get;private set;}
        public double TipSize {get;private set;}

        const string standard="./fonts/#Pretendard, Segoe UI, Malgun Gothic";
        public static readonly LyricFont Default=new LyricFont(standard,false);
        static readonly Dictionary<int,LyricFont> fonts=Slot.All.ToDictionary(s=>s.Id,Create);

        static LyricFont Create(Slot slot)
        {
            string family;
            switch(slot.Id) {
                case 12: family="Microsoft YaHei UI, Malgun Gothic";break;
                case 13: family="Microsoft JhengHei UI, Malgun Gothic";break;
                case 17: family="Segoe UI, Arial, Noto Sans Hebrew";break;
                case 19: family="Yu Gothic UI, Malgun Gothic";break;
                case Slot.Burmese: family="Pyidaungsu, Myanmar Text";break;
                case 21: family="Jameel Noori Nastaleeq, Segoe UI";break;
                case 22: family="Phetsarath OT, Leelawadee UI";break;
                case 23: case 42: family="Dubai, Segoe UI, Tahoma";break;
                case 24: family="Segoe UI, Tahoma, Arial";break;
                case 25: case 60: family="Segoe UI, Sylfaen";break;
                case 36: case 61: family="Nirmala UI, Noto Sans Devanagari, Mangal";break;
                case 37: family="Leelawadee UI, Noto Sans Khmer, Khmer UI";break;
                case 38: family="Leelawadee UI, Tahoma";break;
                case 39: family="Ebrima, Noto Sans Ethiopic, Nyala";break;
                case 45: family="Nirmala UI, Noto Sans Telugu, Gautami";break;
                case 47: family="Nirmala UI, Noto Sans Bengali, Vrinda";break;
                case 57: family="Nirmala UI, Noto Sans Malayalam, Kartika";break;
                // Korean, Latin, Cyrillic and transliterations use the embedded family.
                default: return Default;
            }
            return new LyricFont(family,slot.Rtl,slot.Id);
        }

        LyricFont(string families,bool rtl,int id=0)
        {
            Family=new FontFamily(new Uri("pack://application:,,,/"),families);
            Direction=rtl ? FlowDirection.RightToLeft : FlowDirection.LeftToRight;
            // Avoid synthetic bold on single-weight Nastaleeq and Lao fonts.
            CardWeight=id==21 || id==22 ? FontWeights.Normal : FontWeights.SemiBold;
            TipSize=id==21 ? 18 : 14;
        }
        public static LyricFont For(int id)
        {
            LyricFont font;
            return fonts.TryGetValue(id,out font) ? font : Default;
        }
    }
}
