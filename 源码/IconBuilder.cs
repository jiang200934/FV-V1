// ============================================================
// FV清理工具箱 - 图标生成器（IconBuilder）
// 开发设计者：jiang mengfan（蒋梦梵）
// 功能：
//   1. 读取原始花卉图片，裁剪为圆角方形图标并绘制文字 "FV" 与 "jiang mengfan"
//   2. 像素微调整（LSB 蓝通道最低位隐写）：把 "jiang mengfan FV" 签名写入像素，肉眼不可见
//   3. 写入 PNG 底层信息（iTXt 元数据：Author / Copyright / Signature 等）
//   4. 输出多尺寸 PNG 与 Windows 多分辨率 .ico（16/32/48/64/128/256）
// ============================================================
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

class IconBuilder
{
    const string SignatureText = "jiang mengfan FV";

    static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        if (args.Length < 2)
        {
            Console.WriteLine("用法: IconBuilder <源图片.png> <输出目录>");
            return 1;
        }
        string src = args[0];
        string outDir = args[1];
        Directory.CreateDirectory(outDir);

        try
        {
            using (Bitmap source = new Bitmap(src))
            {
                int side = Math.Min(source.Width, source.Height);
                int sx = (int)((source.Width - side) * 0.55);
                int sy = (int)((source.Height - side) * 0.35);
                Rectangle crop = new Rectangle(sx, sy, side, side);

                // ---------- 1) 无文字底图（供小尺寸图标复用） ----------
                Bitmap baseBmp = new Bitmap(256, 256, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(baseBmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.Clear(Color.Transparent);
                    using (GraphicsPath path = RoundedRect(new Rectangle(0, 0, 256, 256), 56))
                    {
                        g.SetClip(path);
                        g.DrawImage(source, new Rectangle(0, 0, 256, 256), crop, GraphicsUnit.Pixel);
                        g.ResetClip();
                    }
                }

                // ---------- 2) 256 主图标（叠加渐变底与文字） ----------
                Bitmap master = new Bitmap(256, 256, PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(master))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    g.Clear(Color.Transparent);
                    using (GraphicsPath path = RoundedRect(new Rectangle(0, 0, 256, 256), 56))
                    {
                        g.SetClip(path);
                        g.DrawImage(baseBmp, 0, 0);
                        // 底部半透明渐变，托住文字
                        using (LinearGradientBrush lg = new LinearGradientBrush(
                            new Rectangle(0, 96, 256, 160),
                            Color.FromArgb(0, 16, 22, 44),
                            Color.FromArgb(215, 16, 22, 44),
                            LinearGradientMode.Vertical))
                        {
                            g.FillRectangle(lg, 0, 96, 256, 160);
                        }
                        g.ResetClip();
                    }
                    // 圆角描边
                    using (GraphicsPath border = RoundedRect(new Rectangle(3, 3, 250, 250), 53))
                    using (Pen pen = new Pen(Color.FromArgb(200, 255, 255, 255), 5f))
                    {
                        g.DrawPath(pen, border);
                    }
                    // 大字 FV
                    using (Font fvFont = new Font("Microsoft YaHei", 82f, FontStyle.Bold, GraphicsUnit.Pixel))
                    {
                        DrawShadowText(g, "FV", fvFont, new PointF(14, 62), Color.White);
                    }
                    // 分隔细线
                    using (Pen linePen = new Pen(Color.FromArgb(235, 255, 214, 228), 3f))
                    {
                        g.DrawLine(linePen, 22, 187, 150, 187);
                    }
                    // 署名
                    using (Font nameFont = new Font("Microsoft YaHei", 24f, FontStyle.Bold, GraphicsUnit.Pixel))
                    {
                        DrawShadowText(g, SignatureText, nameFont, new PointF(18, 200), Color.White);
                    }
                }

                // ---------- 3) 为各尺寸生成位图 ----------
                int[] sizes = new int[] { 16, 32, 48, 64, 128, 256 };
                List<Bitmap> icons = new List<Bitmap>();
                foreach (int s in sizes)
                {
                    Bitmap bmp;
                    if (s >= 48)
                    {
                        bmp = ResizeBitmap(master, s);
                    }
                    else
                    {
                        bmp = BuildSmallIcon(baseBmp, s);
                    }
                    if (s >= 32) EmbedWatermark(bmp); // 像素微调整：>=32 像素均嵌入 LSB 隐写签名
                    icons.Add(bmp);
                }

                // ---------- 4) 保存 256 图标 PNG（含底层元数据） ----------
                string pngPath = Path.Combine(outDir, "FV清理工具箱_图标.png");
                SavePngWithMetadata(icons[icons.Count - 1], pngPath);

                // ---------- 5) 写出 .ico ----------
                string icoPath = Path.Combine(outDir, "FV清理工具箱.ico");
                WriteIco(icoPath, icons);

                foreach (Bitmap b in icons) b.Dispose();
                master.Dispose();
                baseBmp.Dispose();

                Console.WriteLine("OK: " + pngPath);
                Console.WriteLine("OK: " + icoPath);
                return 0;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("FAIL: " + ex.ToString());
            return 2;
        }
    }

    // 圆角矩形路径
    static GraphicsPath RoundedRect(Rectangle r, int radius)
    {
        int d = radius * 2;
        GraphicsPath p = new GraphicsPath();
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    // 带阴影文字
    static void DrawShadowText(Graphics g, string text, Font font, PointF pt, Color color)
    {
        using (SolidBrush shadow = new SolidBrush(Color.FromArgb(150, 0, 0, 0)))
        using (SolidBrush brush = new SolidBrush(color))
        {
            g.DrawString(text, font, shadow, pt.X + 2f, pt.Y + 3f);
            g.DrawString(text, font, brush, pt);
        }
    }

    // 高质量缩放
    static Bitmap ResizeBitmap(Bitmap src, int size)
    {
        Bitmap dst = new Bitmap(size, size, PixelFormat.Format32bppArgb);
        using (Graphics g = Graphics.FromImage(dst))
        using (ImageAttributes attrs = new ImageAttributes())
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingQuality = CompositingQuality.HighQuality;
            attrs.SetWrapMode(WrapMode.TileFlipXY);
            g.DrawImage(src, new Rectangle(0, 0, size, size), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel, attrs);
        }
        return dst;
    }

    // 16/32 小尺寸：突出大字 FV，保证任务栏/桌面可辨识
    static Bitmap BuildSmallIcon(Bitmap baseBmp, int size)
    {
        Bitmap dst = new Bitmap(size, size, PixelFormat.Format32bppArgb);
        using (Graphics g = Graphics.FromImage(dst))
        using (ImageAttributes attrs = new ImageAttributes())
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.Clear(Color.Transparent);
            attrs.SetWrapMode(WrapMode.TileFlipXY);
            g.DrawImage(baseBmp, new Rectangle(0, 0, size, size), 0, 0, baseBmp.Width, baseBmp.Height, GraphicsUnit.Pixel, attrs);
            using (SolidBrush veil = new SolidBrush(Color.FromArgb(120, 16, 22, 44)))
            {
                g.FillEllipse(veil, -size * 0.1f, -size * 0.1f, size * 1.2f, size * 1.2f);
            }
            using (Font f = new Font("Microsoft YaHei", size * 0.62f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (SolidBrush shadow = new SolidBrush(Color.FromArgb(170, 0, 0, 0)))
            using (SolidBrush white = new SolidBrush(Color.White))
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                RectangleF rect = new RectangleF(0, 0, size, size + size * 0.06f);
                g.DrawString("FV", f, shadow, new RectangleF(1, 1.5f, size, size + size * 0.06f), sf);
                g.DrawString("FV", f, white, rect, sf);
            }
        }
        return dst;
    }

    // ============================================================
    // 像素微调整（LSB 隐写）
    // 载体：蓝色通道最低位；每个像素只改动 ±1，肉眼完全不可察觉
    // 结构：'J','M','F','V' + 版本(1B) + 长度(2B,大端) + UTF8正文 + CRC32(4B,大端)
    // ============================================================
    static byte[] BuildPayload()
    {
        byte[] msg = Encoding.UTF8.GetBytes(SignatureText + " | FV清理工具箱 | Copyright (c) jiang mengfan");
        List<byte> data = new List<byte>();
        data.Add((byte)'J'); data.Add((byte)'M'); data.Add((byte)'F'); data.Add((byte)'V');
        data.Add(1);
        data.Add((byte)((msg.Length >> 8) & 0xFF));
        data.Add((byte)(msg.Length & 0xFF));
        data.AddRange(msg);
        uint crc = Crc32(msg);
        data.Add((byte)((crc >> 24) & 0xFF));
        data.Add((byte)((crc >> 16) & 0xFF));
        data.Add((byte)((crc >> 8) & 0xFF));
        data.Add((byte)(crc & 0xFF));
        return data.ToArray();
    }

    static void EmbedWatermark(Bitmap bmp)
    {
        byte[] payload = BuildPayload();
        int totalBits = payload.Length * 8;
        Rectangle rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
        BitmapData bd = bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
        try
        {
            int stride = bd.Stride;
            int w = bmp.Width, h = bmp.Height;
            byte[] buf = new byte[stride * h];
            Marshal.Copy(bd.Scan0, buf, 0, buf.Length);
            int bitIndex = 0;
            int startPixel = 8; // 跳过开头少量像素（圆角透明边缘）
            for (int y = 0; y < h && bitIndex < totalBits; y++)
            {
                for (int x = 0; x < w && bitIndex < totalBits; x++)
                {
                    int pixel = y * w + x;
                    if (pixel < startPixel) continue;
                    int idx = y * stride + x * 4;
                    if (buf[idx + 3] < 250) continue; // 只写入不透明像素
                    int byteIdx = bitIndex / 8;
                    int bitPos = 7 - (bitIndex % 8);
                    int bit = (payload[byteIdx] >> bitPos) & 1;
                    buf[idx] = (byte)((buf[idx] & 0xFE) | bit); // 仅调整 B 通道最低位
                    bitIndex++;
                }
            }
            if (bitIndex < totalBits)
            {
                throw new Exception("图像太小，无法嵌入完整隐写签名：" + w + "x" + h);
            }
            Marshal.Copy(buf, 0, bd.Scan0, buf.Length);
        }
        finally
        {
            bmp.UnlockBits(bd);
        }
    }

    // ============================================================
    // PNG 底层元数据（iTXt 块，UTF-8，可被 ExifTool / 看图工具读取）
    // ============================================================
    static void SavePngWithMetadata(Bitmap bmp, string path)
    {
        byte[] png;
        using (MemoryStream ms = new MemoryStream())
        {
            bmp.Save(ms, ImageFormat.Png);
            png = ms.ToArray();
        }
        // 找到 IHDR 块结束位置：8 字节签名 + (4 长度 + 4 类型 + 13 数据 + 4 CRC) = 33
        if (png.Length < 33) throw new Exception("PNG 数据异常");
        List<byte> output = new List<byte>();
        for (int i = 0; i < 33; i++) output.Add(png[i]);

        string[,] meta = new string[,] {
            { "Title", "FV清理工具箱 图标" },
            { "Author", "jiang mengfan（蒋梦梵）" },
            { "Copyright", "Copyright (c) jiang mengfan. 不可商用；可修改；衍生版本必须全部开源" },
            { "Software", "FV清理工具箱 IconBuilder v5.0.0" },
            { "Comment", "图标内含像素微调整（LSB 隐写）签名：jiang mengfan FV" },
            { "Signature", SignatureText },
            { "License", "Non-Commercial Open Source: modify allowed, derivatives must be fully open-sourced" }
        };
        for (int i = 0; i < meta.GetLength(0); i++)
        {
            output.AddRange(BuildITxtChunk(meta[i, 0], meta[i, 1]));
        }
        // IDAT 及后续块原样写入
        for (int i = 33; i < png.Length; i++) output.Add(png[i]);
        File.WriteAllBytes(path, output.ToArray());
    }

    static byte[] BuildITxtChunk(string keyword, string text)
    {
        List<byte> data = new List<byte>();
        data.AddRange(Encoding.ASCII.GetBytes(keyword));
        data.Add(0);              // keyword 结束
        data.Add(0);              // compression flag = 未压缩
        data.Add(0);              // compression method
        data.Add(0);              // language tag 为空
        data.Add(0);              // translated keyword 为空
        data.AddRange(Encoding.UTF8.GetBytes(text));
        byte[] dataArr = data.ToArray();
        byte[] type = Encoding.ASCII.GetBytes("iTXt");
        List<byte> chunk = new List<byte>();
        chunk.AddRange(WriteUInt32BE((uint)dataArr.Length));
        chunk.AddRange(type);
        chunk.AddRange(dataArr);
        byte[] crcInput = new byte[type.Length + dataArr.Length];
        Array.Copy(type, 0, crcInput, 0, 4);
        Array.Copy(dataArr, 0, crcInput, 4, dataArr.Length);
        chunk.AddRange(WriteUInt32BE(Crc32(crcInput)));
        return chunk.ToArray();
    }

    static byte[] WriteUInt32BE(uint v)
    {
        return new byte[] { (byte)((v >> 24) & 0xFF), (byte)((v >> 16) & 0xFF), (byte)((v >> 8) & 0xFF), (byte)(v & 0xFF) };
    }

    static uint[] crcTable;
    static uint Crc32(byte[] data)
    {
        if (crcTable == null)
        {
            crcTable = new uint[256];
            for (uint n = 0; n < 256; n++)
            {
                uint c = n;
                for (int k = 0; k < 8; k++)
                    c = ((c & 1) != 0) ? (0xEDB88320u ^ (c >> 1)) : (c >> 1);
                crcTable[n] = c;
            }
        }
        uint crc = 0xFFFFFFFFu;
        foreach (byte b in data) crc = crcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        return crc ^ 0xFFFFFFFFu;
    }

    // ============================================================
    // ICO 写入：256 用 PNG 压缩（保留元数据），其余用 32 位 DIB（兼容旧版 Windows）
    // ============================================================
    static void WriteIco(string path, List<Bitmap> bitmaps)
    {
        int n = bitmaps.Count;
        List<byte[]> images = new List<byte[]>();
        List<int> sizes = new List<int>();
        foreach (Bitmap bmp in bitmaps)
        {
            sizes.Add(bmp.Width);
            if (bmp.Width >= 256)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    bmp.Save(ms, ImageFormat.Png);
                    images.Add(ms.ToArray());
                }
            }
            else
            {
                images.Add(BuildDibBytes(bmp));
            }
        }
        using (MemoryStream fs = new MemoryStream())
        using (BinaryWriter bw = new BinaryWriter(fs))
        {
            bw.Write((ushort)0); // reserved
            bw.Write((ushort)1); // type=icon
            bw.Write((ushort)n);
            int offset = 6 + 16 * n;
            for (int i = 0; i < n; i++)
            {
                int s = sizes[i];
                bw.Write((byte)(s >= 256 ? 0 : s));
                bw.Write((byte)(s >= 256 ? 0 : s));
                bw.Write((byte)0); // color count
                bw.Write((byte)0); // reserved
                bw.Write((ushort)1); // planes
                bw.Write((ushort)32); // bit count
                bw.Write((uint)images[i].Length);
                bw.Write((uint)offset);
                offset += images[i].Length;
            }
            for (int i = 0; i < n; i++) bw.Write(images[i]);
            bw.Flush();
            File.WriteAllBytes(path, fs.ToArray());
        }
    }

    static byte[] BuildDibBytes(Bitmap bmp)
    {
        int w = bmp.Width, h = bmp.Height;
        int maskStride = ((w + 31) / 32) * 4;
        int pixelBytes = w * h * 4;
        int maskBytes = maskStride * h;
        using (MemoryStream ms = new MemoryStream())
        using (BinaryWriter bw = new BinaryWriter(ms))
        {
            // BITMAPINFOHEADER
            bw.Write((uint)40);
            bw.Write((int)w);
            bw.Write((int)(h * 2));
            bw.Write((ushort)1);
            bw.Write((ushort)32);
            bw.Write((uint)0);
            bw.Write((uint)(pixelBytes + maskBytes));
            bw.Write((int)0); bw.Write((int)0); bw.Write((uint)0); bw.Write((uint)0);
            // XOR 像素数据（自下而上，BGRA）
            for (int y = h - 1; y >= 0; y--)
            {
                for (int x = 0; x < w; x++)
                {
                    Color c = bmp.GetPixel(x, y);
                    bw.Write(c.B); bw.Write(c.G); bw.Write(c.R); bw.Write(c.A);
                }
            }
            // AND 掩码（自下而上，透明像素置 1）
            for (int y = h - 1; y >= 0; y--)
            {
                byte[] row = new byte[maskStride];
                for (int x = 0; x < w; x++)
                {
                    if (bmp.GetPixel(x, y).A < 128)
                    {
                        row[x / 8] |= (byte)(0x80 >> (x % 8));
                    }
                }
                bw.Write(row);
            }
            bw.Flush();
            return ms.ToArray();
        }
    }
}