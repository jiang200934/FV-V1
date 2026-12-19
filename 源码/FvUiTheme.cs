// ============================================================================
// FV清理工具箱 · 意式磨砂玻璃界面组件库（FvUiTheme）
// 开发设计者：jiang mengfan（蒋梦梵）
// 设计风格：意式文艺复兴 / 欧式游戏菜单 · 深祖母绿 + 象牙白 + 古金 + 陶土红
// 说明：本文件会在运行时由主脚本通过 Add-Type 动态编译；同时保留为本项目源码文件。
// ============================================================================
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace FvUi
{
    // 原生窗口外观辅助：为 Win10 1809+ / Win11 开启深色标题栏，与祖母绿界面统一
    public static class FvNative
    {
        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        public static void EnableDarkTitleBar(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            try { int v = 1; DwmSetWindowAttribute(hwnd, 20, ref v, 4); } catch { }
            try { int v2 = 1; DwmSetWindowAttribute(hwnd, 19, ref v2, 4); } catch { }
        }
    }

    public static class Palette
    {
        public static readonly Color Night = Color.FromArgb(8, 22, 20);
        public static readonly Color Emerald0 = Color.FromArgb(11, 36, 32);
        public static readonly Color Emerald1 = Color.FromArgb(19, 61, 53);
        public static readonly Color Emerald2 = Color.FromArgb(27, 84, 72);
        public static readonly Color WarmDark = Color.FromArgb(36, 28, 23);
        public static readonly Color Ivory = Color.FromArgb(245, 237, 224);
        public static readonly Color IvorySoft = Color.FromArgb(216, 218, 207);
        public static readonly Color Sage = Color.FromArgb(160, 184, 169);
        public static readonly Color Gold = Color.FromArgb(206, 170, 102);
        public static readonly Color GoldBright = Color.FromArgb(240, 214, 156);
        public static readonly Color GoldDark = Color.FromArgb(126, 94, 48);
        public static readonly Color Terracotta = Color.FromArgb(192, 98, 68);
        public static readonly Color TerracottaDark = Color.FromArgb(128, 52, 38);
        public static readonly Color Venetian = Color.FromArgb(150, 46, 42);
        public static readonly Color Steel = Color.FromArgb(52, 108, 108);
        public static readonly Color LogBg = Color.FromArgb(8, 24, 21);
        public static readonly Color FieldBg = Color.FromArgb(8, 24, 21);
    }

    public enum FvAccent
    {
        Emerald,
        Terracotta,
        Gold,
        Steel,
        Crimson,
        Ghost
    }

    public static class AccentColors
    {
        public static void Get(FvAccent a, out Color c0, out Color c1, out Color rim)
        {
            switch (a)
            {
                case FvAccent.Terracotta:
                    c0 = Color.FromArgb(214, 116, 82); c1 = Color.FromArgb(146, 58, 42); rim = Palette.GoldBright; break;
                case FvAccent.Gold:
                    c0 = Color.FromArgb(176, 134, 68); c1 = Color.FromArgb(112, 80, 36); rim = Palette.GoldBright; break;
                case FvAccent.Steel:
                    c0 = Color.FromArgb(64, 124, 122); c1 = Color.FromArgb(32, 74, 76); rim = Color.FromArgb(168, 214, 206); break;
                case FvAccent.Crimson:
                    c0 = Color.FromArgb(176, 66, 58); c1 = Color.FromArgb(108, 34, 34); rim = Color.FromArgb(236, 168, 140); break;
                case FvAccent.Ghost:
                    c0 = Color.FromArgb(54, 88, 79); c1 = Color.FromArgb(28, 54, 48); rim = Palette.Gold; break;
                default:
                    c0 = Color.FromArgb(38, 112, 96); c1 = Color.FromArgb(16, 54, 47); rim = Palette.Gold; break;
            }
        }
    }

    public static class Primitives
    {
        public static GraphicsPath RoundRect(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float r = Math.Max(0.1f, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2f));
            float d = r * 2f;
            path.AddArc(rect.X, rect.Y, d, d, 180f, 90f);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270f, 90f);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0f, 90f);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        public static Color Lighten(Color c, int amount)
        {
            return Color.FromArgb(c.A, Math.Min(255, c.R + amount), Math.Min(255, c.G + amount), Math.Min(255, c.B + amount));
        }

        public static Color Darken(Color c, int amount)
        {
            return Color.FromArgb(c.A, Math.Max(0, c.R - amount), Math.Max(0, c.G - amount), Math.Max(0, c.B - amount));
        }

        public static void DrawSpaced(Graphics g, string text, Font font, Brush brush, float centerX, float y, float spacing)
        {
            if (string.IsNullOrEmpty(text)) return;
            StringFormat sf = new StringFormat(StringFormat.GenericTypographic);
            sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
            float total = 0f;
            int i;
            for (i = 0; i < text.Length; i++)
            {
                string s = text[i].ToString();
                float w = g.MeasureString(s, font, 1000, sf).Width;
                total += w + (i < text.Length - 1 ? spacing : 0f);
            }
            float x = centerX - total / 2f;
            for (i = 0; i < text.Length; i++)
            {
                string s = text[i].ToString();
                float w = g.MeasureString(s, font, 1000, sf).Width;
                g.DrawString(s, font, brush, x, y, sf);
                x += w + spacing;
            }
            sf.Dispose();
        }

        public static void DrawDiamond(Graphics g, Brush b, float cx, float cy, float r)
        {
            PointF[] pts = new PointF[]
            {
                new PointF(cx, cy - r), new PointF(cx + r * 0.78f, cy),
                new PointF(cx, cy + r), new PointF(cx - r * 0.78f, cy)
            };
            g.FillPolygon(b, pts);
        }
    }

    // 主页 / 工具页的意式磨砂背景（祖母绿渐变 + 金箔光晕 + 教堂玫瑰窗线稿 + 花纹边框）
    public class FvRootPanel : Panel
    {
        public string Variant { get; set; }

        public FvRootPanel()
        {
            Variant = "main";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Palette.Emerald0;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            PaintBackdrop(e.Graphics, ClientRectangle, Variant == null ? "main" : Variant);
        }

        static void PaintRadial(Graphics g, PointF c, float r, Color center, Color edge)
        {
            if (r <= 1f) return;
            using (GraphicsPath gp = new GraphicsPath())
            {
                gp.AddEllipse(c.X - r, c.Y - r, r * 2f, r * 2f);
                using (PathGradientBrush pgb = new PathGradientBrush(gp))
                {
                    pgb.CenterColor = center;
                    pgb.SurroundColors = new Color[] { edge };
                    pgb.FocusScales = new PointF(0.12f, 0.12f);
                    g.FillPath(pgb, gp);
                }
            }
        }

        static void DrawRoseWindow(Graphics g, PointF c, float r, int alpha)
        {
            using (Pen pen = new Pen(Color.FromArgb(alpha, Palette.GoldBright), 1.1f))
            {
                g.DrawEllipse(pen, c.X - r, c.Y - r, r * 2f, r * 2f);
                g.DrawEllipse(pen, c.X - r * 0.84f, c.Y - r * 0.84f, r * 1.68f, r * 1.68f);
                g.DrawEllipse(pen, c.X - r * 0.36f, c.Y - r * 0.36f, r * 0.72f, r * 0.72f);
                int petals = 16;
                int i;
                for (i = 0; i < petals; i++)
                {
                    double ang = i * Math.PI * 2.0 / petals;
                    float x1 = c.X + (float)(Math.Cos(ang) * r * 0.36f);
                    float y1 = c.Y + (float)(Math.Sin(ang) * r * 0.36f);
                    float x2 = c.X + (float)(Math.Cos(ang) * r * 0.84f);
                    float y2 = c.Y + (float)(Math.Sin(ang) * r * 0.84f);
                    g.DrawLine(pen, x1, y1, x2, y2);
                    double ang2 = (i + 0.5) * Math.PI * 2.0 / petals;
                    float px = c.X + (float)(Math.Cos(ang2) * r * 0.70f);
                    float py = c.Y + (float)(Math.Sin(ang2) * r * 0.70f);
                    g.DrawEllipse(pen, px - r * 0.10f, py - r * 0.10f, r * 0.20f, r * 0.20f);
                }
            }
        }

        static void DrawCornerFlourish(Graphics g, PointF p, float sx, float sy)
        {
            using (Pen pen = new Pen(Color.FromArgb(170, Palette.Gold), 1.5f))
            {
                PointF[] pts = new PointF[]
                {
                    new PointF(p.X + 10f * sx, p.Y), new PointF(p.X + 16f * sx, p.Y + 6f * sy),
                    new PointF(p.X + 10f * sx, p.Y + 12f * sy), new PointF(p.X + 4f * sx, p.Y + 6f * sy)
                };
                g.DrawPolygon(pen, pts);
                using (SolidBrush sb = new SolidBrush(Color.FromArgb(205, Palette.GoldBright)))
                    g.FillEllipse(sb, p.X + 10f * sx - 2f, p.Y + 6f * sy - 2f, 4f, 4f);
                using (Pen cp = new Pen(Color.FromArgb(105, Palette.Gold), 1.2f))
                {
                    g.DrawArc(cp, p.X + 20f * sx - (sx < 0 ? 22f : 0f), p.Y + 22f * sy - (sy < 0 ? 22f : 0f), 22f, 22f, sx > 0 ? 180f : 270f, 90f);
                    g.DrawArc(cp, p.X + 22f * sx - (sx > 0 ? 0f : 24f), p.Y + 20f * sy - (sy > 0 ? 0f : 24f), 24f, 24f, sx > 0 ? 270f : 0f, 90f);
                }
            }
        }

        public static void PaintBackdrop(Graphics g, Rectangle b, string variant)
        {
            if (b.Width <= 0 || b.Height <= 0) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            using (LinearGradientBrush lg = new LinearGradientBrush(new Rectangle(b.X, b.Y, b.Width, b.Height + 1), Palette.Night, Palette.WarmDark, 90f))
            {
                ColorBlend cb = new ColorBlend(4);
                cb.Colors = new Color[]
                {
                    Color.FromArgb(8, 22, 20), Color.FromArgb(14, 50, 44),
                    Color.FromArgb(18, 60, 52), Color.FromArgb(36, 28, 23)
                };
                cb.Positions = new float[] { 0f, 0.42f, 0.68f, 1f };
                lg.InterpolationColors = cb;
                g.FillRectangle(lg, b);
            }

            PaintRadial(g, new PointF(b.Width * 0.84f, b.Height * 0.12f), b.Width * 0.56f, Color.FromArgb(96, 224, 168, 96), Color.FromArgb(0, 224, 168, 96));
            PaintRadial(g, new PointF(b.Width * 0.08f, b.Height * 0.90f), b.Width * 0.54f, Color.FromArgb(82, 190, 92, 62), Color.FromArgb(0, 190, 92, 62));
            PaintRadial(g, new PointF(b.Width * 0.50f, b.Height * 0.01f), b.Width * 0.46f, Color.FromArgb(40, 150, 210, 190), Color.FromArgb(0, 150, 210, 190));

            // 织锦菱形暗纹
            using (Pen lat = new Pen(Color.FromArgb(11, 226, 200, 146), 1f))
            {
                int step = 48;
                int x;
                for (x = -b.Height; x < b.Width; x += step)
                {
                    g.DrawLine(lat, x, b.Y, x + b.Height, b.Bottom);
                    g.DrawLine(lat, x + b.Height, b.Y, x, b.Bottom);
                }
            }

            // 意大利教堂玫瑰窗（主页面居中背景，工具页移至右下）
            float rw = Math.Min(b.Width, b.Height) * (variant == "tool" ? 0.50f : 0.44f);
            PointF center = variant == "tool" ? new PointF(b.Width * 0.87f, b.Height * 0.80f) : new PointF(b.Width * 0.50f, b.Height * 0.53f);
            DrawRoseWindow(g, center, rw, variant == "tool" ? 16 : 22);

            // 顶部拱券线条
            using (Pen arcPen = new Pen(Color.FromArgb(38, Palette.Gold), 1.2f))
            {
                int i;
                for (i = 0; i < 3; i++)
                {
                    float rad = b.Width * (0.33f + i * 0.06f);
                    g.DrawArc(arcPen, b.Width / 2f - rad, -rad * 0.82f, rad * 2f, rad * 1.2f, 202f, 136f);
                }
            }

            // 金线双层画框
            using (GraphicsPath fp = Primitives.RoundRect(new RectangleF(14.5f, 14.5f, b.Width - 29f, b.Height - 29f), 16f))
            using (Pen p1 = new Pen(Color.FromArgb(115, Palette.Gold), 1.2f)) g.DrawPath(p1, fp);
            using (GraphicsPath fp2 = Primitives.RoundRect(new RectangleF(20f, 20f, b.Width - 40f, b.Height - 40f), 12f))
            using (Pen p2 = new Pen(Color.FromArgb(42, Palette.GoldBright), 1f)) g.DrawPath(p2, fp2);

            DrawCornerFlourish(g, new PointF(20f, 20f), 1f, 1f);
            DrawCornerFlourish(g, new PointF(b.Width - 20f, 20f), -1f, 1f);
            DrawCornerFlourish(g, new PointF(20f, b.Height - 20f), 1f, -1f);
            DrawCornerFlourish(g, new PointF(b.Width - 20f, b.Height - 20f), -1f, -1f);
        }
    }

    // 磨砂玻璃卡片（半透明象牙玻璃 + 高光 + 金边 + 轻阴影）
    public class FvGlassCard : Panel
    {
        public int Radius { get; set; }
        public Color AccentColor { get; set; }
        public int FillAlpha { get; set; }
        public bool DrawShadow { get; set; }

        public FvGlassCard()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Radius = 20;
            AccentColor = Palette.Gold;
            FillAlpha = 40;
            DrawShadow = true;
        }

        public static void PaintGlass(Graphics g, RectangleF rect, int radius, Color accent, int fillAlpha, bool shadow)
        {
            if (rect.Width <= 2f || rect.Height <= 2f) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF r = new RectangleF(rect.X + 0.5f, rect.Y + 0.5f, rect.Width - 1.5f, rect.Height - 1.5f);
            if (shadow)
            {
                int i;
                for (i = 4; i >= 1; i--)
                {
                    using (GraphicsPath sp = Primitives.RoundRect(new RectangleF(r.X, r.Y + i * 0.8f, r.Width, r.Height), radius + i))
                    using (SolidBrush sb = new SolidBrush(Color.FromArgb(9, 0, 0, 0))) g.FillPath(sb, sp);
                }
            }
            using (GraphicsPath path = Primitives.RoundRect(r, radius))
            {
                int a0 = Math.Min(132, fillAlpha + 14);
                int a1 = Math.Max(4, fillAlpha - 12);
                using (LinearGradientBrush lg = new LinearGradientBrush(r, Color.FromArgb(a0, 240, 234, 218), Color.FromArgb(a1, 168, 198, 188), 100f))
                    g.FillPath(lg, path);

                g.SetClip(path);
                RectangleF sheenR = new RectangleF(r.X, r.Y, r.Width, Math.Max(2f, r.Height * 0.5f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sheenR, Color.FromArgb(Math.Min(34, a0 / 2), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillRectangle(sheen, sheenR);
                // 磨砂斜纹
                using (Pen streak = new Pen(Color.FromArgb(7, 255, 255, 255), 1f))
                {
                    float x;
                    for (x = r.X - r.Height; x < r.Right; x += 44f)
                        g.DrawLine(streak, x, r.Bottom, x + r.Height, r.Y);
                }
                g.ResetClip();

                using (Pen pen = new Pen(Color.FromArgb(160, accent), 1.25f)) g.DrawPath(pen, path);
                using (GraphicsPath ip = Primitives.RoundRect(new RectangleF(r.X + 3f, r.Y + 3f, r.Width - 6f, r.Height - 6f), Math.Max(2f, radius - 2.5f)))
                using (Pen inner = new Pen(Color.FromArgb(36, 255, 255, 255), 1f)) g.DrawPath(inner, ip);
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            PaintGlass(e.Graphics, new RectangleF(0f, 0f, Width, Height), Radius, AccentColor, FillAlpha, DrawShadow);
        }
    }

    // 主页意式大标题（金箔渐变大字 FV + 象牙白中文 + 金线菱形分隔 + 副标题）
    public class FvHeroTitle : Control
    {
        public string Brand { get; set; }
        public string MainLatin { get; set; }
        public string MainChinese { get; set; }
        public string Subtitle { get; set; }

        public FvHeroTitle()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Brand = "FIRENZE  ·  DIGITAL WORKSHOP  ·  EDIZIONE ITALIANA";
            MainLatin = "FV";
            MainChinese = "清理工具箱";
            Subtitle = "电脑健康检测  ·  安全清理  ·  网络诊断  ·  接口端口探测";
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            float cx = Width / 2f;

            using (Font fb = new Font("Palatino Linotype", 9.5f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(225, Palette.Gold)))
                Primitives.DrawSpaced(g, Brand, fb, bg, cx, 2f, 2.2f);

            using (Font fLatin = new Font("Palatino Linotype", 62f, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Pixel))
            using (Font fCn = new Font("Microsoft YaHei", 38f, FontStyle.Bold, GraphicsUnit.Pixel))
            {
                SizeF sL = g.MeasureString(MainLatin, fLatin);
                SizeF sC = g.MeasureString(MainChinese, fCn);
                float gap = 6f;
                float total = sL.Width + gap + sC.Width;
                float x = cx - total / 2f;
                float yLatin = 20f;
                float yCn = 40f;

                using (SolidBrush sh = new SolidBrush(Color.FromArgb(120, 0, 0, 0)))
                {
                    g.DrawString(MainLatin, fLatin, sh, x + 2.5f, yLatin + 3f);
                    g.DrawString(MainChinese, fCn, sh, x + sL.Width + gap + 2.5f, yCn + 3f);
                }
                using (LinearGradientBrush gb = new LinearGradientBrush(new RectangleF(x, yLatin, sL.Width, sL.Height + 10f), Palette.GoldBright, Palette.GoldDark, 90f))
                    g.DrawString(MainLatin, fLatin, gb, x, yLatin);
                using (SolidBrush iv = new SolidBrush(Palette.Ivory))
                    g.DrawString(MainChinese, fCn, iv, x + sL.Width + gap, yCn);
            }

            float oy = 95f;
            using (Pen gp = new Pen(Color.FromArgb(180, Palette.Gold), 1.2f))
            {
                g.DrawLine(gp, cx - 190f, oy, cx - 22f, oy);
                g.DrawLine(gp, cx + 22f, oy, cx + 190f, oy);
            }
            using (SolidBrush gb2 = new SolidBrush(Palette.GoldBright))
            {
                Primitives.DrawDiamond(g, gb2, cx, oy, 6f);
                g.FillEllipse(gb2, cx - 198f, oy - 2.5f, 5f, 5f);
                g.FillEllipse(gb2, cx + 193f, oy - 2.5f, 5f, 5f);
            }

            using (Font fs = new Font("Microsoft YaHei", 11f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush sb = new SolidBrush(Palette.Sage))
            {
                StringFormat sf = new StringFormat();
                sf.Alignment = StringAlignment.Center;
                g.DrawString(Subtitle, fs, sb, cx, oy + 10f, sf);
                sf.Dispose();
            }
        }
    }

    // 磨砂玻璃按钮：支持胶囊/大圆两种形态、主副文字、悬停高亮、按下反馈、焦点框、禁用变暗
    // 继承 Control 而不是 Button，确保 BackColor=Transparent 时能正确透出父级磨砂背景（不出现黑底）
    public class FvButton : Control
    {
        public FvAccent Accent { get; set; }
        public string SubText { get; set; }
        public string Badge { get; set; }
        public bool Circle { get; set; }
        public int Radius { get; set; }

        bool _hover;
        bool _down;

        public FvButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor | ControlStyles.Selectable, true);
            BackColor = Color.Transparent;
            Font = new Font("Microsoft YaHei", 10.5f, FontStyle.Bold);
            ForeColor = Palette.Ivory;
            Cursor = Cursors.Hand;
            Accent = FvAccent.Emerald;
            SubText = "";
            Badge = "";
            Radius = 16;
            Circle = false;
            TabStop = true;
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) { _down = true; Focus(); Invalidate(); }
            base.OnMouseDown(e);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            bool fire = _down && e.Button == MouseButtons.Left && ClientRectangle.Contains(e.Location);
            _down = false;
            Invalidate();
            base.OnMouseUp(e);
            if (fire && Enabled) OnClick(EventArgs.Empty);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                Invalidate();
                OnClick(EventArgs.Empty);
            }
            base.OnKeyDown(e);
        }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs pe)
        {
            Graphics g = pe.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            Color c0, c1, rim;
            AccentColors.Get(Accent, out c0, out c1, out rim);
            float alpha = Enabled ? 1f : 0.42f;
            if (Circle) PaintCircle(g, c0, c1, rim, alpha);
            else PaintPill(g, c0, c1, rim, alpha);
        }

        void PaintPill(Graphics g, Color c0, Color c1, Color rim, float alpha)
        {
            float w = Width, h = Height;
            if (w < 4f || h < 4f) return;
            RectangleF r = new RectangleF(1.5f, 1.5f, w - 3f, h - 4f);
            using (GraphicsPath sp = Primitives.RoundRect(new RectangleF(r.X, r.Y + 3f, r.Width, r.Height), Radius))
            using (SolidBrush sb = new SolidBrush(Color.FromArgb((int)(55 * alpha), 0, 0, 0))) g.FillPath(sb, sp);

            using (GraphicsPath path = Primitives.RoundRect(r, Radius))
            {
                Color top = _hover ? Primitives.Lighten(c0, 24) : c0;
                Color bot = _hover ? Primitives.Lighten(c1, 16) : c1;
                if (_down) { top = Primitives.Darken(c0, 18); bot = Primitives.Darken(c1, 16); }
                using (LinearGradientBrush lg = new LinearGradientBrush(r, Color.FromArgb((int)(alpha * 235), top), Color.FromArgb((int)(alpha * 240), bot), 90f))
                    g.FillPath(lg, path);

                g.SetClip(path);
                RectangleF sr = new RectangleF(r.X, r.Y, r.Width, Math.Max(2f, r.Height * 0.5f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sr, Color.FromArgb((int)(alpha * 46), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillRectangle(sheen, sr);
                using (Pen streak = new Pen(Color.FromArgb((int)(alpha * 16), 255, 255, 255), 1f))
                {
                    g.DrawLine(streak, r.X + r.Width * 0.15f, r.Bottom, r.X + r.Width * 0.55f, r.Y);
                    g.DrawLine(streak, r.X + r.Width * 0.25f, r.Bottom, r.X + r.Width * 0.65f, r.Y);
                }
                g.ResetClip();

                Color rimC = _hover ? Primitives.Lighten(rim, 25) : rim;
                using (Pen p = new Pen(Color.FromArgb((int)(alpha * 210), rimC), _hover ? 1.8f : 1.25f)) g.DrawPath(p, path);
                using (GraphicsPath inPath = Primitives.RoundRect(new RectangleF(r.X + 3f, r.Y + 3f, r.Width - 6f, r.Height - 6f), Math.Max(3f, Radius - 3f)))
                using (Pen ip = new Pen(Color.FromArgb((int)(alpha * 42), 255, 255, 255), 1f)) g.DrawPath(ip, inPath);

                bool hasBadge = !string.IsNullOrEmpty(Badge) && !Circle;
                if (hasBadge)
                {
                    // 游戏菜单风格：左侧圆形徽章（金色描边 + 渐变底 + 单字标识）
                    float bx = r.X + 34f, by = r.Y + r.Height / 2f, br = 19f;
                    using (SolidBrush bsh = new SolidBrush(Color.FromArgb((int)(alpha * 80), 0, 0, 0)))
                        g.FillEllipse(bsh, bx - br + 1f, by - br + 2.5f, br * 2f, br * 2f);
                    RectangleF mbR = new RectangleF(bx - br, by - br, br * 2f, br * 2f);
                    using (LinearGradientBrush mb = new LinearGradientBrush(mbR, Primitives.Lighten(rim, 22), Primitives.Darken(rim, 46), 90f))
                        g.FillEllipse(mb, mbR);
                    using (Pen bp = new Pen(Color.FromArgb((int)(alpha * 240), Palette.GoldBright), 1.6f))
                        g.DrawEllipse(bp, bx - br, by - br, br * 2f, br * 2f);
                    using (Pen bp2 = new Pen(Color.FromArgb((int)(alpha * 110), 255, 255, 255), 1f))
                        g.DrawEllipse(bp2, bx - br + 3.5f, by - br + 3.5f, br * 2f - 7f, br * 2f - 7f);
                    StringFormat bsf = new StringFormat();
                    bsf.Alignment = StringAlignment.Center;
                    bsf.LineAlignment = StringAlignment.Center;
                    using (Font bf = new Font("Microsoft YaHei", 13f, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (SolidBrush bgb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Night)))
                        g.DrawString(Badge, bf, bgb, new RectangleF(bx - br, by - br - 1f, br * 2f, br * 2f), bsf);
                    bsf.Dispose();
                }
                else if (!string.IsNullOrEmpty(SubText))
                {
                    float mx = r.X + 18f, my = r.Y + r.Height / 2f;
                    using (SolidBrush mb = new SolidBrush(Color.FromArgb((int)(alpha * 225), Primitives.Lighten(rim, 28))))
                        Primitives.DrawDiamond(g, mb, mx, my, 5f);
                }
            }

            if (Focused)
            {
                using (GraphicsPath fp = Primitives.RoundRect(new RectangleF(r.X + 2f, r.Y + 2f, r.Width - 4f, r.Height - 4f), Math.Max(3f, Radius - 2f)))
                using (Pen pen = new Pen(Color.FromArgb(125, Palette.GoldBright), 1f))
                {
                    pen.DashStyle = DashStyle.Dot;
                    g.DrawPath(pen, fp);
                }
            }

            bool hasSub = !string.IsNullOrEmpty(SubText);
            bool hasBadge2 = !string.IsNullOrEmpty(Badge) && !Circle;
            bool leftAlign = hasBadge2;
            float tx = r.X + (hasBadge2 ? 62f : (hasSub ? 14f : 0f));
            float tw = r.Width - (hasBadge2 ? 74f : (hasSub ? 22f : 8f));
            StringFormat sf = new StringFormat();
            sf.Alignment = leftAlign ? StringAlignment.Near : StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;
            sf.Trimming = StringTrimming.EllipsisCharacter;
            using (SolidBrush tb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Ivory)))
            {
                RectangleF tr = new RectangleF(tx, r.Y + (hasSub ? 5f : 0f), tw, hasSub ? r.Height * 0.50f : r.Height);
                g.DrawString(Text, Font, tb, tr, sf);
                if (hasSub)
                {
                    RectangleF sr2 = new RectangleF(tx, r.Y + r.Height * 0.54f, tw, r.Height * 0.36f);
                    float subPx = Math.Max(8.5f, Math.Min(11f, Font.Size * 0.72f));
                    using (Font sfnt = new Font("Microsoft YaHei", subPx, FontStyle.Regular, GraphicsUnit.Pixel))
                    using (SolidBrush sb2 = new SolidBrush(Color.FromArgb((int)(alpha * 210), Palette.GoldBright)))
                        g.DrawString(SubText, sfnt, sb2, sr2, sf);
                }
            }
            sf.Dispose();
        }

        void PaintCircle(Graphics g, Color c0, Color c1, Color rim, float alpha)
        {
            float s = Math.Min(Width, Height) - 4f;
            if (s < 10f) return;
            float ox = (Width - s) / 2f, oy = (Height - s) / 2f;

            // 悬停金环光晕
            int gi;
            for (gi = 3; gi >= 1; gi--)
            {
                using (Pen gl = new Pen(Color.FromArgb(_hover ? (80 / gi) : (34 / gi), Palette.GoldBright), 2f))
                    g.DrawEllipse(gl, ox + 1f - gi * 2.4f, oy + 1f - gi * 2.4f, s - 2f + gi * 4.8f, s - 2f + gi * 4.8f);
            }
            using (SolidBrush sh = new SolidBrush(Color.FromArgb(85, 0, 0, 0)))
                g.FillEllipse(sh, ox + 3f, oy + 7f, s - 2f, s - 2f);

            Color top = _hover ? Primitives.Lighten(c0, 22) : c0;
            Color bot = _hover ? Primitives.Lighten(c1, 14) : c1;
            if (_down) { top = Primitives.Darken(c0, 20); bot = Primitives.Darken(c1, 18); }

            RectangleF disc = new RectangleF(ox + 11f, oy + 11f, s - 22f, s - 22f);
            using (GraphicsPath dp = new GraphicsPath())
            {
                dp.AddEllipse(disc);
                using (LinearGradientBrush lg = new LinearGradientBrush(disc, Color.FromArgb((int)(alpha * 245), top), Color.FromArgb((int)(alpha * 250), bot), 65f))
                    g.FillPath(lg, dp);
                g.SetClip(dp);
                RectangleF sheenR = new RectangleF(disc.X + 8f, disc.Y + 5f, disc.Width - 16f, Math.Max(2f, disc.Height * 0.52f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sheenR, Color.FromArgb((int)(alpha * 52), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillEllipse(sheen, sheenR);
                // 磨砂斜向高光带
                using (Pen streak = new Pen(Color.FromArgb((int)(alpha * 15), 255, 255, 255), 1.2f))
                {
                    int k;
                    for (k = -2; k <= 2; k++)
                        g.DrawLine(streak, disc.X + disc.Width * (0.28f + k * 0.07f), disc.Bottom, disc.X + disc.Width * (0.58f + k * 0.07f), disc.Y);
                }
                g.ResetClip();
                using (Pen ip = new Pen(Color.FromArgb((int)(alpha * 200), Palette.Gold), 1.5f))
                    g.DrawEllipse(ip, disc.X + 7f, disc.Y + 7f, disc.Width - 14f, disc.Height - 14f);
                using (Pen ip2 = new Pen(Color.FromArgb((int)(alpha * 70), Palette.GoldBright), 1f))
                    g.DrawEllipse(ip2, disc.X + 14f, disc.Y + 14f, disc.Width - 28f, disc.Height - 28f);
            }

            using (Pen ring1 = new Pen(Color.FromArgb((int)(alpha * 235), _hover ? Primitives.Lighten(rim, 24) : rim), 2.4f))
                g.DrawEllipse(ring1, ox + 4f, oy + 4f, s - 8f, s - 8f);
            using (Pen ring2 = new Pen(Color.FromArgb((int)(alpha * 150), Palette.GoldBright), 1.2f))
                g.DrawEllipse(ring2, ox + 9f, oy + 9f, s - 18f, s - 18f);

            using (SolidBrush db = new SolidBrush(Color.FromArgb((int)(alpha * 240), Palette.GoldBright)))
            {
                float cx = Width / 2f, cy = Height / 2f, rr = s / 2f - 4f;
                Primitives.DrawDiamond(g, db, cx, cy - rr, 5.5f);
                Primitives.DrawDiamond(g, db, cx, cy + rr, 5.5f);
                Primitives.DrawDiamond(g, db, cx - rr, cy, 5.5f);
                Primitives.DrawDiamond(g, db, cx + rr, cy, 5.5f);
            }

            float scale = Math.Max(0.5f, s / 300f);
            float mainPx = Math.Max(20f, 34f * scale);
            float subPx = Math.Max(9f, 11.5f * scale);
            StringFormat sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;
            using (Font fMain = new Font("Microsoft YaHei", mainPx, FontStyle.Bold, GraphicsUnit.Pixel))
            using (Font fSub = new Font("Microsoft YaHei", subPx, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush tb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Ivory)))
            using (SolidBrush sb2 = new SolidBrush(Color.FromArgb((int)(alpha * 230), Palette.GoldBright)))
            using (SolidBrush shb = new SolidBrush(Color.FromArgb((int)(alpha * 135), 0, 0, 0)))
            {
                RectangleF tr = new RectangleF(ox + 20f, oy + s * 0.13f, s - 40f, s * 0.52f);
                RectangleF trSh = new RectangleF(tr.X + 2f, tr.Y + 2.5f, tr.Width, tr.Height);
                g.DrawString(Text, fMain, shb, trSh, sf);
                g.DrawString(Text, fMain, tb, tr, sf);
                if (!string.IsNullOrEmpty(SubText))
                {
                    RectangleF sr = new RectangleF(ox + 22f, oy + s * 0.68f, s - 44f, s * 0.16f);
                    g.DrawString(SubText, fSub, sb2, sr, sf);
                }
            }
            sf.Dispose();
        }
    }

    // 磨砂玻璃进度条（金→陶土渐变 + 百分比）
    public class FvProgressBar : Control
    {
        int _value;
        public int Value
        {
            get { return _value; }
            set
            {
                int v = Math.Max(0, Math.Min(100, value));
                if (v != _value) { _value = v; Invalidate(); }
            }
        }

        public FvProgressBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (Width < 8 || Height < 4) return;
            RectangleF r = new RectangleF(1f, 1f, Width - 3f, Height - 3f);
            using (GraphicsPath track = Primitives.RoundRect(r, r.Height / 2f))
            {
                using (SolidBrush tb = new SolidBrush(Color.FromArgb(195, 6, 20, 17))) g.FillPath(tb, track);
                using (Pen bp = new Pen(Color.FromArgb(125, Palette.Gold), 1f)) g.DrawPath(bp, track);
                if (_value > 0)
                {
                    float fillW = Math.Max(r.Height, r.Width * (_value / 100f));
                    if (fillW > r.Width) fillW = r.Width;
                    RectangleF fr = new RectangleF(r.X, r.Y, fillW, r.Height);
                    using (GraphicsPath fp = Primitives.RoundRect(fr, r.Height / 2f))
                    {
                        g.SetClip(track);
                        using (LinearGradientBrush lg = new LinearGradientBrush(fr, Palette.GoldBright, Palette.Terracotta, 0f))
                            g.FillPath(lg, fp);
                        using (Pen glint = new Pen(Color.FromArgb(105, 255, 255, 255), 1f))
                            g.DrawLine(glint, fr.X + 4f, fr.Y + 2.5f, Math.Max(fr.X + 5f, fr.Right - 4f), fr.Y + 2.5f);
                        g.ResetClip();
                    }
                }
            }
            if (Height >= 16)
            {
                using (Font f = new Font("Segoe UI", 7.5f, FontStyle.Bold))
                using (SolidBrush sb = new SolidBrush(Palette.Ivory))
                {
                    StringFormat sf = new StringFormat();
                    sf.Alignment = StringAlignment.Far;
                    sf.LineAlignment = StringAlignment.Center;
                    g.DrawString(_value + "%", f, sb, new RectangleF(0f, 0f, Width - 8f, Height), sf);
                    sf.Dispose();
                }
            }
        }
    }
}