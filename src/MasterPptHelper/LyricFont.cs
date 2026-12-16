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

        public static readonly LyricFont Default=new LyricFont(0,"./fonts/#Pretendard, Segoe UI, Malgun Gothic");
        static readonly Dictionary<int,LyricFont> fonts=new Dictionary<int,LyricFont> {
            {12,new LyricFont(12,"Microsoft YaHei UI, Malgun Gothic")},
            {13,new LyricFont(13,"Microsoft JhengHei UI, Malgun Gothic")},
            {19,new LyricFont(19,"Yu Gothic UI, Malgun Gothic")},
            {Slot.Burmese,new LyricFont(Slot.Burmese,"Pyidaungsu, Myanmar Text")},
            {21,new LyricFont(21,"Jameel Noori Nastaleeq, Segoe UI")},
            {22,new LyricFont(22,"Phetsarath OT, Leelawadee UI")},
            {23,new LyricFont(23,"Dubai, Segoe UI")},
            {47,new LyricFont(47,"Nirmala UI")}
        };

        LyricFont(int id,string families)
        {
            Family=new FontFamily(new Uri("pack://application:,,,/"),families);
            Direction=Slot.All.Any(s=>s.Id==id && s.Rtl) ? FlowDirection.RightToLeft : FlowDirection.LeftToRight;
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
