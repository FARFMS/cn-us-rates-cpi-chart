// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// ReadingCard.cs — 顶部读数卡：指标名（系列色）/ 最新值（大号）/ 最新月份。
// 底色为系列色 6% 混白，边框 #E2E8F0（同工作簿卡片样式）。
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace CnUs
{
    internal sealed class ReadingCard : Control
    {
        public string Title = "";
        public string ValueText = "";
        public string MonthText = "";
        public Color Accent = Color.Black;

        public ReadingCard()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            float s = g.DpiX / 96f;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            using (Brush bg = new SolidBrush(Theme.Tint(Accent)))
            using (Pen bd = new Pen(Theme.Border, 1f * s))
            {
                g.FillRectangle(bg, 0, 0, Width, Height);
                g.DrawRectangle(bd, 0, 0, Width - 1, Height - 1);
            }
            using (Brush accent = new SolidBrush(Accent))
            using (Brush cap = new SolidBrush(Theme.InkCaption))
            using (Font fName = Theme.FontBold(10f))
            using (Font fValue = Theme.FontBold(15f))
            using (Font fMonth = Theme.Font(9f))
            using (StringFormat nf = new StringFormat(StringFormatFlags.NoWrap))
            {
                nf.Trimming = StringTrimming.EllipsisCharacter;
                g.DrawString(Title, fName, accent, new RectangleF(12f * s, 8f * s, Width - 16f * s, 20f * s), nf);
                g.DrawString(ValueText, fValue, accent, new RectangleF(12f * s, 29f * s, Width - 16f * s, 32f * s), nf);
                g.DrawString(MonthText, fMonth, cap, new RectangleF(12f * s, 59f * s, Width - 16f * s, 19f * s), nf);
            }
        }
    }
}
