using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace IndexWord
{
    internal static class Icons
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Picture
        {
            internal int Size, Type;
            internal IntPtr Bitmap, Palette;
        }

        [DllImport("oleaut32.dll", PreserveSig = false)]
        [return: MarshalAs(UnmanagedType.Interface)]
        private static extern object OleCreatePictureIndirect(ref Picture picture, ref Guid iid, bool own);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr handle);

        private static object ToPicture(Bitmap image)
        {
            // A black matte keeps the colour channels premultiplied for the
            // Word ribbon. AxHost uses white, leaving halos on a dark theme.
            var iid = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB"); // IPictureDisp
            var picture = new Picture {
                Size = Marshal.SizeOf(typeof(Picture)), Type = 1, Bitmap = image.GetHbitmap(Color.Black)
            };
            try { return OleCreatePictureIndirect(ref picture, ref iid, true); }
            catch { DeleteObject(picture.Bitmap); throw; }
        }

        internal static object Switch(bool index)
        {
            using (var image = new Bitmap(32, 32, PixelFormat.Format32bppPArgb))
            using (Graphics g = Graphics.FromImage(image))
            using (Pen track = Stroke(index ? 0x207AC5 : 0x087D70, 19))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.DrawLine(track, 10, 16, 22, 16);
                g.FillEllipse(Brushes.White, index ? 3 : 15, 9, 14, 14);
                return ToPicture(image);
            }
        }

        internal static object Get(string name)
        {
            bool large = name == "inline" || name == "display" || name == "left" || name == "right";
            // Supply a 200% source. Office downscales it for lower DPI windows.
            int size = large ? 64 : 32;
            using (var image = new Bitmap(size, size, PixelFormat.Format32bppPArgb))
            using (Graphics g = Graphics.FromImage(image))
            using (Pen blue = Stroke(0x207AC5, 1.7f))
            using (Pen slate = Stroke(0x72889F, large ? 2 : 1.5f))
            using (Pen accent = Stroke(0x079783, 1.6f))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                g.ScaleTransform(2, 2);
                if (large) Equation(g, name, blue, slate, accent);
                else Small(g, name, blue, slate, accent);
                return ToPicture(image);
            }
        }

        private static Pen Stroke(int rgb, float width)
        {
            return new Pen(Color.FromArgb(rgb | (255 << 24)), width) {
                StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round
            };
        }

        private static void Number(Graphics g, Pen pen)
        {
            g.DrawBezier(pen, 4, 2, 0.6f, 5, 0.6f, 11, 4, 14);
            g.DrawBezier(pen, 12, 2, 15.4f, 5, 15.4f, 11, 12, 14);
            g.DrawLine(pen, 6, 6, 8.5f, 4);
            g.DrawLine(pen, 8.5f, 4, 8.5f, 12);
            g.DrawLine(pen, 6.5f, 12, 10.5f, 12);
        }

        private static void Equation(Graphics g, string name, Pen blue, Pen slate, Pen accent)
        {
            g.DrawLine(slate, 3, 5, 29, 5);
            g.DrawLine(slate, 3, 27, 24, 27);
            g.FillPolygon(blue.Brush, new Point[] {
                new Point(10, 9), new Point(22, 9), new Point(22, 13), new Point(20, 13),
                new Point(20, 11), new Point(14, 11), new Point(19, 16), new Point(14, 21),
                new Point(20, 21), new Point(20, 19), new Point(22, 19), new Point(22, 23),
                new Point(10, 23), new Point(10, 21), new Point(15, 16), new Point(10, 11)
            });
            if (name == "inline")
            {
                g.DrawLine(slate, 3, 16, 9, 16);
                g.DrawLine(slate, 23, 16, 29, 16);
            }
            if (name == "left" || name == "right")
            {
                g.TranslateTransform(name == "left" ? 0 : 22, 10);
                g.ScaleTransform(0.625f, 0.75f);
                accent.Width = 2;
                Number(g, accent);
            }
        }

        private static void Small(Graphics g, string name, Pen blue, Pen slate, Pen accent)
        {
            switch (name)
            {
                case "number":
                    Number(g, blue);
                    break;
                case "reference":
                    g.TranslateTransform(8, 8);
                    g.RotateTransform(-45);
                    g.DrawArc(blue, -8, -3, 6, 6, 90, 180);
                    g.DrawLine(blue, -5, -3, -1, -3);
                    g.DrawLine(blue, -5, 3, -1, 3);
                    g.DrawArc(accent, 2, -3, 6, 6, -90, 180);
                    g.DrawLine(accent, 5, -3, 1, -3);
                    g.DrawLine(accent, 5, 3, 1, 3);
                    g.DrawLine(blue, -4, 0, 4, 0);
                    break;
                case "update":
                    g.DrawArc(blue, 2, 2, 12, 12, 198, 139);
                    g.DrawLine(blue, 14, 2, 14, 6);
                    g.DrawLine(blue, 14, 6, 10, 6);
                    g.DrawArc(accent, 2, 2, 12, 12, 18, 139);
                    g.DrawLine(accent, 2, 14, 2, 10);
                    g.DrawLine(accent, 2, 10, 6, 10);
                    break;
                case "format":
                    g.DrawLine(blue, 6, 2, 4, 11);
                    g.DrawLine(blue, 12, 2, 10, 11);
                    g.DrawLine(blue, 3, 5, 14, 5);
                    g.DrawLine(blue, 2, 8, 13, 8);
                    g.DrawLine(accent, 2, 14, 14, 14);
                    break;
                case "chapter":
                    g.FillRectangle(blue.Brush, 1, 1, 14, 3);
                    g.DrawLine(slate, 2, 7, 7, 7);
                    g.DrawLine(slate, 2, 10, 6, 10);
                    g.DrawLine(slate, 2, 13, 6, 13);
                    Plus(g, accent);
                    break;
                case "breaks":
                case "section":
                    g.DrawLine(blue, 2, 2, 14, 2);
                    g.DrawLine(slate, 3, 5, 3, 11);
                    g.DrawLine(slate, 3, 11, 6, 11);
                    g.DrawLine(blue, 6, 6, 14, 6);
                    if (name == "breaks") g.DrawLine(blue, 9, 11, 14, 11);
                    else Plus(g, accent);
                    break;
                case "custom":
                case "modify":
                    g.DrawLine(slate, 2, 2, 2, 14);
                    g.FillPolygon(blue.Brush, new Point[] { new Point(2, 1), new Point(13, 1),
                        new Point(10, 4), new Point(13, 7), new Point(2, 7) });
                    if (name == "custom") Plus(g, accent);
                    else
                    {
                        g.FillPolygon(accent.Brush, new Point[] { new Point(7, 15), new Point(8, 12),
                            new Point(13, 7), new Point(15, 9), new Point(10, 14) });
                    }
                    break;
            }
        }

        private static void Plus(Graphics g, Pen accent)
        {
            g.DrawLine(accent, 9, 11.5f, 15, 11.5f);
            g.DrawLine(accent, 12, 8.5f, 12, 14.5f);
        }
    }
}
