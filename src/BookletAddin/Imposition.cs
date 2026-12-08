using System.Collections.Generic;
using System.Drawing.Printing;

namespace BookletAddin
{
    /// <summary>נייר: w = הצלע הארוכה, h = הצלע הקצרה (הגיליון מודפס לרוחב), במ"מ.</summary>
    public sealed class PaperInfo
    {
        public string Key;
        public string Label;
        public double WidthMm;
        public double HeightMm;
        public PaperKind Kind;
        public override string ToString() { return Label; }
    }

    public static class Papers
    {
        public static readonly PaperInfo[] All =
        {
            new PaperInfo { Key = "A4",      Label = "A4",              WidthMm = 297,   HeightMm = 210,   Kind = PaperKind.A4 },
            new PaperInfo { Key = "A3",      Label = "A3",              WidthMm = 420,   HeightMm = 297,   Kind = PaperKind.A3 },
            new PaperInfo { Key = "Letter",  Label = "Letter",          WidthMm = 279.4, HeightMm = 215.9, Kind = PaperKind.Letter },
            new PaperInfo { Key = "Legal",   Label = "Legal",           WidthMm = 355.6, HeightMm = 215.9, Kind = PaperKind.Legal },
            new PaperInfo { Key = "Tabloid", Label = "Tabloid (11×17)", WidthMm = 431.8, HeightMm = 279.4, Kind = PaperKind.Tabloid },
        };

        public static PaperInfo ByKey(string key)
        {
            foreach (var p in All) if (p.Key == key) return p;
            return All[0];
        }
    }

    /// <summary>צד אחד של גיליון. Left/Right = מספרי עמודים (מבוסס 1); מספר גדול מכמות העמודים = עמוד ריק.</summary>
    public sealed class BookletSide
    {
        public int Sheet;
        public bool IsFront;
        public int Left;
        public int Right;
    }

    public sealed class BookletLayout
    {
        public int Total;
        public List<BookletSide> Sides = new List<BookletSide>();
    }

    public static class Imposition
    {
        /// <summary>שוליים בטוחים סביב כל עמוד, במ"מ.</summary>
        public const float PadMm = 4f;

        /// <summary>סידור חוברת מימין לשמאל (כריכה בצד ימין). זהה ל-impose() ב-shared.js של תוסף כרום.</summary>
        public static BookletLayout Impose(int pageCount)
        {
            int n = (System.Math.Max(pageCount, 1) + 3) / 4 * 4;
            var layout = new BookletLayout { Total = n };
            for (int i = 0; i < n / 4; i++)
            {
                layout.Sides.Add(new BookletSide { Sheet = i + 1, IsFront = true,  Left = 2 * i + 1,     Right = n - 2 * i });
                layout.Sides.Add(new BookletSide { Sheet = i + 1, IsFront = false, Left = n - 2 * i - 1, Right = 2 * i + 2 });
            }
            return layout;
        }
    }
}
