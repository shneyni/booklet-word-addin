using System;
using System.Drawing;
using System.Drawing.Text;
using System.Linq;
using Microsoft.Win32;

namespace BookletAddin
{
    /// <summary>ערכת עיצוב בסגנון Windows 11: עוקבת אחרי מצב כהה/בהיר וצבע ההדגשה של המערכת.</summary>
    internal static class Theme
    {
        public static readonly bool Dark;
        public static readonly Color Bg, Surface, SurfaceHover, SurfacePressed, Text, SubText, Border;
        public static readonly Color Accent, AccentHover, AccentPressed, AccentText;
        public static readonly string UiFont, IconFont;
        public static readonly float Scale;

        static Theme()
        {
            Dark = DetectDark();
            if (Dark)
            {
                Bg = Color.FromArgb(32, 32, 32);
                Surface = Color.FromArgb(45, 45, 45);
                SurfaceHover = Color.FromArgb(58, 58, 58);
                SurfacePressed = Color.FromArgb(38, 38, 38);
                Text = Color.White;
                SubText = Color.FromArgb(185, 185, 185);
                Border = Color.FromArgb(70, 70, 70);
            }
            else
            {
                Bg = Color.FromArgb(243, 243, 243);
                Surface = Color.White;
                SurfaceHover = Color.FromArgb(246, 246, 246);
                SurfacePressed = Color.FromArgb(236, 236, 236);
                Text = Color.FromArgb(27, 27, 27);
                SubText = Color.FromArgb(96, 96, 96);
                Border = Color.FromArgb(224, 224, 224);
            }

            var acc = ReadAccent();
            if (Dark && Luma(acc) < 0.45f) acc = Mix(acc, Color.White, 0.25f);
            Accent = acc;
            AccentHover = Dark ? Mix(acc, Color.White, 0.12f) : Mix(acc, Color.Black, 0.10f);
            AccentPressed = Dark ? Mix(acc, Color.Black, 0.12f) : Mix(acc, Color.Black, 0.20f);
            AccentText = Luma(acc) > 0.62f ? Color.Black : Color.White;

            using (var fc = new InstalledFontCollection())
            {
                var names = fc.Families.Select(f => f.Name).ToList();
                UiFont = names.Contains("Segoe UI Variable Text") ? "Segoe UI Variable Text" : "Segoe UI";
                IconFont = names.Contains("Segoe Fluent Icons") ? "Segoe Fluent Icons" : "Segoe MDL2 Assets";
            }

            using (var g = Graphics.FromHwnd(IntPtr.Zero)) { Scale = g.DpiX / 96f; }
        }

        public static int S(int px) { return (int)Math.Round(px * Scale); }
        public static Font Ui(float pt, FontStyle st = FontStyle.Regular) { return new Font(UiFont, pt, st, GraphicsUnit.Point); }

        public static Color Mix(Color a, Color b, float t)
        {
            return Color.FromArgb(
                (int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
        }

        private static float Luma(Color c) { return (0.299f * c.R + 0.587f * c.G + 0.114f * c.B) / 255f; }

        private static bool DetectDark()
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    var v = k == null ? null : k.GetValue("AppsUseLightTheme");
                    return v is int && (int)v == 0;
                }
            }
            catch { return false; }
        }

        private static Color ReadAccent()
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\DWM"))
                {
                    var v = k == null ? null : k.GetValue("AccentColor");
                    if (v is int)
                    {
                        int c = (int)v; // ABGR
                        return Color.FromArgb(c & 0xFF, (c >> 8) & 0xFF, (c >> 16) & 0xFF);
                    }
                }
            }
            catch { }
            return Color.FromArgb(0, 120, 212);
        }
    }
}
