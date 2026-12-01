// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// ChartControl.cs — GDI+ 自绘四曲线图：双缓冲、抗锯齿、整年/整月横轴刻度、
// 整洁纵轴、浅色网格、零线、空值断线；悬停竖参考线+高亮点+数值面板；
// 滚轮缩放、拖动平移、双击复位。设计令牌见 UiUtil.cs（docs/DESIGN.md）。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace CnUs
{
    internal sealed class ChartControl : Control
    {
        private readonly DataStore _store;
        private readonly Font _fAxis;
        private readonly Font _fAxisBold;

        public bool[] VisibleSeries = new bool[] { true, true, true, true };
        private double _viewStart = 0.0, _viewEnd = 1.0;   // 行索引（含小数：缩放/平移）
        private int _winStart = 0, _winEnd = 1;            // 逻辑窗口（预设/自定义）
        private bool _dragging = false;
        private int _dragX = 0;
        private double _dragViewStart = 0.0, _dragViewEnd = 0.0;
        public int HoverIndex = -1;

        /// <summary>视图（缩放/平移/复位）变化通知；主窗口的「当前窗口」标签随之
        /// 显示实际可见的月份范围（--zoom/--pan 与真实鼠标走同一批方法）。</summary>
        public event EventHandler ViewChanged;

        private RectangleF _plot = RectangleF.Empty;
        private double _yMin = 0.0, _yMax = 1.0;

        public ChartControl(DataStore store)
        {
            _store = store;
            _fAxis = Theme.Font(9f);
            _fAxisBold = Theme.FontBold(9f);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Cross;
            TabStop = true;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _fAxis.Dispose();
                _fAxisBold.Dispose();
            }
            base.Dispose(disposing);
        }

        public void SetWindow(int startIdx, int endIdx)
        {
            _winStart = startIdx;
            _winEnd = endIdx;
            ResetView();
        }

        /// <summary>双击复位：回到当前逻辑窗口（预设/自定义）。</summary>
        public void ResetView()
        {
            _viewStart = _winStart;
            _viewEnd = Math.Max(_winEnd, _winStart + 1);
            Invalidate();
            RaiseViewChanged();
        }

        private void RaiseViewChanged()
        {
            EventHandler h = ViewChanged;
            if (h != null) h(this, EventArgs.Empty);
        }

        /// <summary>当前实际可见的月份范围文本（缩放/平移后可与逻辑窗口不同）。</summary>
        public string VisibleMonthText
        {
            get
            {
                if (_store == null || _store.Count == 0) return "";
                int a = Clamp((int)Math.Ceiling(_viewStart), 0, _store.Count - 1);
                int b = Clamp((int)Math.Floor(_viewEnd), 0, _store.Count - 1);
                if (b < a) b = a;
                return MonthUtil.Text(_store.Rows[a].MonthKey) + " ~ "
                    + MonthUtil.Text(_store.Rows[b].MonthKey);
            }
        }

        /// <summary>用给定 Graphics 计算（并缓存）绘图区矩形——无头模式尚未绘制时，
        /// 供 --zoom/--pan 的像素换算使用。</summary>
        public void EnsurePlotRect(Graphics g)
        {
            _plot = ComputePlotRectWith(g);
        }

        /// <summary>以视图中心为锚缩放：factor>1 放大、&lt;1 缩小（与滚轮同一换算，
        /// 供 --zoom 与测试调用）。</summary>
        public void ZoomAtCenter(double factor)
        {
            if (_store == null || _store.Count == 0) return;
            double span = _viewEnd - _viewStart;
            if (span <= 0) return;
            double newSpan = Math.Max(2.0, Math.Min(span / factor, _store.Count + 1.6));
            double anchor = (_viewStart + _viewEnd) / 2.0;
            ShiftView(anchor - 0.5 * newSpan, newSpan);
            Invalidate();
            RaiseViewChanged();
        }

        /// <summary>按像素平移：dx>0 相当于鼠标向右拖（看到更早的月份；与拖动同一换算，
        /// 供 --pan 与测试调用）。</summary>
        public void PanByPixels(int dx)
        {
            if (_store == null || _store.Count == 0 || _plot.Width <= 0 || dx == 0) return;
            double span = _viewEnd - _viewStart;
            double dxIdx = -(double)dx / _plot.Width * span;
            ShiftView(_viewStart + dxIdx, span);
            Invalidate();
            RaiseViewChanged();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            PaintChart(e.Graphics);
        }

        /// <summary>绘图区矩形（与 OnPaint 使用同一套边距，供几何自检）。</summary>
        public RectangleF ComputePlotRectWith(Graphics g)
        {
            float s = g.DpiX / 96f;
            float plotL = 58f * s, plotR = Width - 16f * s, plotT = 10f * s, plotB = Height - 62f * s;
            if (plotR - plotL < 20 || plotB - plotT < 20) return RectangleF.Empty;
            return new RectangleF(plotL, plotT, plotR - plotL, plotB - plotT);
        }

        public RectangleF PlotRect
        {
            get { return _plot; }
        }

        private void PaintChart(Graphics g)
        {
            float dpi = g.DpiX;
            float s = dpi / 96f;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            int W = Width, H = Height;
            using (SolidBrush bg = new SolidBrush(Theme.ChartBg))
            {
                g.FillRectangle(bg, 0, 0, W, H);
                using (Pen cardBorder = new Pen(Theme.Border, 1f * s))
                    g.DrawRectangle(cardBorder, 0, 0, W - 1, H - 1);
            }
            if (W < 60 || H < 60 || _store.Count == 0) return;

            _plot = ComputePlotRectWith(g);
            if (_plot.Width < 20 || _plot.Height < 20) return;
            float plotL = _plot.X, plotR = _plot.Right, plotT = _plot.Y, plotB = _plot.Bottom;

            int i0 = Clamp((int)Math.Ceiling(_viewStart), 0, _store.Count - 1);
            int i1 = Clamp((int)Math.Floor(_viewEnd), 0, _store.Count - 1);
            if (i1 < i0) i1 = i0;

            // ---- 纵轴范围：可见系列在窗口内的值域，始终包含 0（零线可见）
            double vmin = double.MaxValue, vmax = double.MinValue;
            for (int i = i0; i <= i1; i++)
            {
                for (int si = 0; si < 4; si++)
                {
                    if (!VisibleSeries[si]) continue;
                    double? v = _store.Values[si][i];
                    if (v.HasValue)
                    {
                        if (v.Value < vmin) vmin = v.Value;
                        if (v.Value > vmax) vmax = v.Value;
                    }
                }
            }
            if (vmin > vmax) { vmin = 0.0; vmax = 1.0; }
            if (vmin > 0.0) vmin = 0.0;
            if (vmax < 0.0) vmax = 0.0;
            double padv = Math.Max((vmax - vmin) * 0.06, 0.15);
            _yMin = vmin - padv;
            _yMax = vmax + padv;

            using (Pen gridPen = new Pen(Theme.Grid, (float)(0.75 * dpi / 72.0)))
            using (Pen zeroPen = new Pen(Theme.ZeroLine, (float)(1.75 * dpi / 72.0)))   // 零线加深加粗（独审修订）
            using (Pen axisPen = new Pen(Theme.AxisLine, (float)(1.0 * dpi / 72.0)))
            using (SolidBrush txtBrush = new SolidBrush(Theme.AxisText))
            using (StringFormat fRight = new StringFormat(StringFormatFlags.NoWrap))
            {
                fRight.Alignment = StringAlignment.Far;
                fRight.LineAlignment = StringAlignment.Center;

                // 网格 + 纵轴标签
                double step = NiceScale.Step(_yMax - _yMin, 8);
                // 独审修订：窗口内有负值时至少给出一个负刻度——把下界对齐到下一个
                // 负刻度。仅当负向深度已达半个刻度以上才扩展（避免为一两格的浅负
                // 值拉出大片空白）；典型场景：1998–2002 中国CPI同比、2009 美国CPI同比。
                if (_yMin < 0.0)
                {
                    double firstTick = Math.Ceiling(_yMin / step) * step;
                    if (firstTick >= -1e-9 && _yMin <= firstTick - 0.5 * step)
                        _yMin = firstTick - step;
                }
                string yfmt = step >= 0.95 ? "0" : (step >= 0.095 ? "0.0" : "0.00");
                double t = Math.Ceiling(_yMin / step) * step;
                while (t <= _yMax + 1e-9)
                {
                    float py = YOf(t);
                    if (py >= plotT - 0.5f && py <= plotB + 0.5f)
                    {
                        g.DrawLine(gridPen, plotL, py, plotR, py);
                        g.DrawString(t.ToString(yfmt, CultureInfo.InvariantCulture), _fAxis, txtBrush,
                            new RectangleF(plotL - 48f * s, py - 9f * s, 42f * s, 18f * s), fRight);
                    }
                    t += step;
                }
                // 零线
                if (0.0 >= _yMin && 0.0 <= _yMax)
                    g.DrawLine(zeroPen, plotL, YOf(0.0), plotR, YOf(0.0));
                // 底轴线
                g.DrawLine(axisPen, plotL, plotB, plotR, plotB);

                // 纵轴标题（旋转 90°，同工作簿「同比 / 利率（%）」）
                using (StringFormat fCenter = new StringFormat(StringFormatFlags.NoWrap))
                {
                    fCenter.Alignment = StringAlignment.Center;
                    fCenter.LineAlignment = StringAlignment.Center;
                    g.TranslateTransform(18f * s, (plotT + plotB) / 2f);
                    g.RotateTransform(-90f);
                    g.DrawString("同比 / 利率（%）", _fAxis, txtBrush, 0f, 0f, fCenter);
                    g.ResetTransform();
                }
            }

            // ---- 横轴刻度：对齐整年（跨度≥36月）或整月
            List<int> tickIdx;
            List<string> tickLabels;
            ComputeXTicks(i0, i1, out tickIdx, out tickLabels);
            using (SolidBrush txtBrush = new SolidBrush(Theme.AxisText))
            using (Pen tickPen = new Pen(Theme.AxisLine, 1f * s))
            using (StringFormat fNear = new StringFormat(StringFormatFlags.NoWrap))
            using (StringFormat fFar = new StringFormat(StringFormatFlags.NoWrap))
            using (StringFormat fCenter = new StringFormat(StringFormatFlags.NoWrap))
            {
                fNear.Alignment = StringAlignment.Near;
                fFar.Alignment = StringAlignment.Far;
                fCenter.Alignment = StringAlignment.Center;
                // 先收集落在绘图区内的刻度：首刻度贴左缘、末刻度贴右缘绘制（独审修订：
                // 不再被边缘抑制带丢弃），中间刻度居中、仅抑制贴边者
                List<int> vis = new List<int>();
                for (int j = 0; j < tickIdx.Count; j++)
                {
                    float x = XOf(tickIdx[j]);
                    if (x >= plotL - 0.5f && x <= plotR + 0.5f) vis.Add(j);
                }
                for (int vi = 0; vi < vis.Count; vi++)
                {
                    int j = vis[vi];
                    float x = XOf(tickIdx[j]);
                    g.DrawLine(tickPen, x, plotB, x, plotB + 4f * s);
                    if (vi == 0 && x < plotL + 18f * s)
                    {
                        g.DrawString(tickLabels[j], _fAxis, txtBrush,
                            new RectangleF(plotL, plotB + 6f * s, 68f * s, 16f * s), fNear);
                    }
                    else if (vi == vis.Count - 1 && x > plotR - 18f * s)
                    {
                        g.DrawString(tickLabels[j], _fAxis, txtBrush,
                            new RectangleF(plotR - 68f * s, plotB + 6f * s, 68f * s, 16f * s), fFar);
                    }
                    else if (x >= plotL + 18f * s && x <= plotR - 18f * s)
                    {
                        g.DrawString(tickLabels[j], _fAxis, txtBrush,
                            new RectangleF(x - 34f * s, plotB + 6f * s, 68f * s, 16f * s), fCenter);
                    }
                }
            }

            // ---- 系列曲线（空值断线；利率实线、CPI 虚线）
            for (int si = 0; si < 4; si++)
            {
                if (!VisibleSeries[si]) continue;
                using (Pen pen = new Pen(Theme.SeriesColors[si], (float)(2.25 * dpi / 72.0)))
                {
                    if (!DataStore.SeriesIsRate[si]) pen.DashStyle = DashStyle.Dash;
                    List<PointF> pts = new List<PointF>();
                    for (int i = i0; i <= i1; i++)
                    {
                        double? v = _store.Values[si][i];
                        if (v.HasValue) pts.Add(new PointF(XOf(i), YOf(v.Value)));
                        else FlushSegment(g, pen, pts);
                    }
                    FlushSegment(g, pen, pts);
                }
            }

            // ---- 悬停：竖参考线 + 高亮点 + 数值面板
            if (HoverIndex >= 0 && HoverIndex < _store.Count)
            {
                float hx = XOf(HoverIndex);
                if (hx >= plotL && hx <= plotR)
                {
                    using (Pen hl = new Pen(Theme.HoverLine, 1f * s))
                    {
                        hl.DashStyle = DashStyle.Dash;
                        g.DrawLine(hl, hx, plotT, hx, plotB);
                    }
                    for (int si = 0; si < 4; si++)
                    {
                        double? v = _store.Values[si][HoverIndex];
                        if (!v.HasValue) continue;
                        float y = YOf(v.Value);
                        float r = 4.5f * s;
                        Color c = VisibleSeries[si] ? Theme.SeriesColors[si] : Theme.Dim;
                        using (SolidBrush fill = new SolidBrush(c))
                        using (Pen rim = new Pen(Color.White, 1.5f * s))
                        {
                            g.FillEllipse(fill, hx - r, y - r, 2 * r, 2 * r);
                            g.DrawEllipse(rim, hx - r, y - r, 2 * r, 2 * r);
                        }
                    }
                    DrawHoverPanel(g, hx, s);
                }
            }

            // ---- 图例（底部居中，直接系列标注；隐藏项置灰）
            DrawLegend(g, s);
        }

        private void FlushSegment(Graphics g, Pen pen, List<PointF> pts)
        {
            if (pts.Count >= 2) g.DrawLines(pen, pts.ToArray());
            pts.Clear();
        }

        private void DrawHoverPanel(Graphics g, float hx, float s)
        {
            int k = _store.Rows[HoverIndex].MonthKey;
            string header = MonthUtil.Text(k);
            string[] names = new string[4];
            string[] vals = new string[4];
            float wName = 0f, wVal = 0f;
            using (Font f = Theme.Font(9f))
            using (Font fb = Theme.FontBold(9f))
            {
                SizeF hsz = g.MeasureString(header, fb);
                wName = hsz.Width;
                for (int si = 0; si < 4; si++)
                {
                    names[si] = DataStore.SeriesNames[si];
                    vals[si] = ValueText.Format(si, _store.Values[si][HoverIndex]);
                    SizeF nsz = g.MeasureString(names[si], f);
                    SizeF vsz = g.MeasureString(vals[si], f);
                    if (nsz.Width > wName) wName = nsz.Width;
                    if (vsz.Width > wVal) wVal = vsz.Width;
                }
                float w = wName + wVal + 30f * s;
                float h = 20f * s + 4 * 16f * s + 6f * s;
                float px = hx + 12f * s;
                if (px + w > _plot.Right) px = hx - w - 12f * s;
                if (px < _plot.X) px = _plot.X;
                float py = _plot.Y + 6f * s;
                using (SolidBrush bg = new SolidBrush(Color.FromArgb(248, 250, 252)))
                using (Pen bd = new Pen(Theme.AxisLine, 1f * s))
                {
                    g.FillRectangle(bg, px, py, w, h);
                    g.DrawRectangle(bd, px, py, w, h);
                }
                using (SolidBrush ink = new SolidBrush(Theme.InkBody))
                {
                    g.DrawString(header, fb, ink, px + 10f * s, py + 4f * s);
                    for (int si = 0; si < 4; si++)
                    {
                        float ry = py + 20f * s + si * 16f * s + 3f * s;
                        using (SolidBrush cb = new SolidBrush(VisibleSeries[si] ? Theme.SeriesColors[si] : Theme.Dim))
                            g.DrawString(names[si], f, cb, px + 10f * s, ry);
                        using (SolidBrush vb = new SolidBrush(VisibleSeries[si] ? Theme.InkBody : Theme.Dim))
                            g.DrawString(vals[si], f, vb, px + w - wVal - 10f * s, ry);
                    }
                }
            }
        }

        private void DrawLegend(Graphics g, float s)
        {
            using (Font f = Theme.Font(9f))
            {
                float itemPad = 10f * s;
                float swatch = 22f * s;
                float gap = 18f * s;
                float[] tw = new float[4];
                float total = 0f;
                for (int si = 0; si < 4; si++)
                {
                    tw[si] = g.MeasureString(DataStore.SeriesNames[si], f).Width;
                    total += swatch + 6f * s + tw[si] + (si < 3 ? gap : 0f);
                }
                float x = (Width - total) / 2f;
                float y = _plot.Bottom + 30f * s;
                for (int si = 0; si < 4; si++)
                {
                    Color c = VisibleSeries[si] ? Theme.SeriesColors[si] : Theme.Dim;
                    using (Pen pen = new Pen(c, (float)(2.25 * g.DpiX / 72.0)))
                    {
                        if (!DataStore.SeriesIsRate[si]) pen.DashStyle = DashStyle.Dash;
                        g.DrawLine(pen, x, y + 5f * s, x + swatch, y + 5f * s);
                    }
                    using (SolidBrush tb = new SolidBrush(VisibleSeries[si] ? Theme.AxisText : Theme.Dim))
                        g.DrawString(DataStore.SeriesNames[si], f, tb, x + swatch + 6f * s, y - 4f * s);
                    x += swatch + 6f * s + tw[si] + gap;
                }
            }
        }

        /// <summary>横轴刻度：跨度≥36月对齐整年（1/2/5/10/20/50 年），否则对齐整月（1/2/3/6/12 月）。</summary>
        private void ComputeXTicks(int i0, int i1, out List<int> tickIdx, out List<string> tickLabels)
        {
            tickIdx = new List<int>();
            tickLabels = new List<string>();
            if (i1 < i0 || _store.Count == 0) return;
            int k0 = _store.Rows[i0].MonthKey;
            int k1 = _store.Rows[i1].MonthKey;
            int span = k1 - k0;
            if (span < 0) return;
            if (span >= 36)
            {
                double years = span / 12.0;
                int[] cands = new int[] { 1, 2, 5, 10, 20, 50 };
                int stepY = 50;
                foreach (int c in cands)
                {
                    if (years / c <= 13.0) { stepY = c; break; }
                }
                for (int i = i0; i <= i1; i++)
                {
                    int k = _store.Rows[i].MonthKey;
                    if (MonthUtil.Month(k) == 1 && (MonthUtil.Year(k) % stepY == 0))
                    {
                        tickIdx.Add(i);
                        tickLabels.Add(MonthUtil.Text(k));
                    }
                }
            }
            else
            {
                int[] cands = new int[] { 1, 2, 3, 6, 12 };
                int stepM = 12;
                foreach (int c in cands)
                {
                    if ((double)span / c <= 13.0) { stepM = c; break; }
                }
                for (int i = i0; i <= i1; i++)
                {
                    int k = _store.Rows[i].MonthKey;
                    if ((MonthUtil.Month(k) - 1) % stepM == 0)
                    {
                        tickIdx.Add(i);
                        tickLabels.Add(MonthUtil.Text(k));
                    }
                }
            }
        }

        private float XOf(double idx)
        {
            return (float)(_plot.X + (idx - _viewStart) / (_viewEnd - _viewStart) * _plot.Width);
        }
        private float YOf(double v)
        {
            return (float)(_plot.Bottom - (v - _yMin) / (_yMax - _yMin) * _plot.Height);
        }
        private static int Clamp(int v, int lo, int hi)
        {
            return v < lo ? lo : (v > hi ? hi : v);
        }

        // ------------------------------------------------------------ 交互
        protected override void OnMouseEnter(EventArgs e)
        {
            Focus();
            base.OnMouseEnter(e);
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (_dragging && _plot.Width > 0)
            {
                double span = _dragViewEnd - _dragViewStart;
                double dxIdx = -(e.X - _dragX) / _plot.Width * span;
                double ns = _dragViewStart + dxIdx;
                ShiftView(ns, span);
                Invalidate();
                RaiseViewChanged();
                return;
            }
            if (_store.Count > 0 && _plot.Width > 0)
            {
                double idx = _viewStart + (e.X - _plot.X) / _plot.Width * (_viewEnd - _viewStart);
                int i = Clamp((int)Math.Round(idx), 0, _store.Count - 1);
                if (i != HoverIndex)
                {
                    HoverIndex = i;
                    Invalidate();
                }
            }
            base.OnMouseMove(e);
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                _dragging = true;
                _dragX = e.X;
                _dragViewStart = _viewStart;
                _dragViewEnd = _viewEnd;
                Capture = true;
            }
            base.OnMouseDown(e);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (_dragging)
            {
                _dragging = false;
                Capture = false;
            }
            base.OnMouseUp(e);
        }
        protected override void OnMouseLeave(EventArgs e)
        {
            if (HoverIndex != -1)
            {
                HoverIndex = -1;
                Invalidate();
            }
            base.OnMouseLeave(e);
        }
        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if (_plot.Width <= 0 || _store.Count == 0) { base.OnMouseWheel(e); return; }
            double span = _viewEnd - _viewStart;
            if (span <= 0) return;
            double factor = e.Delta > 0 ? 1.0 / 1.2 : 1.2;
            double newSpan = Math.Max(2.0, Math.Min(span * factor, _store.Count + 1.6));
            double anchor = _viewStart + (e.X - _plot.X) / _plot.Width * span;
            if (anchor < _viewStart) anchor = _viewStart;
            if (anchor > _viewEnd) anchor = _viewEnd;
            double ratio = (anchor - _viewStart) / span;
            double ns = anchor - ratio * newSpan;
            ShiftView(ns, newSpan);
            Invalidate();
            RaiseViewChanged();
            base.OnMouseWheel(e);
        }
        protected override void OnDoubleClick(EventArgs e)
        {
            ResetView();
            base.OnDoubleClick(e);
        }

        private void ShiftView(double newStart, double span)
        {
            double lo = -0.8;
            double hi = _store.Count - 1 + 0.8;
            if (newStart < lo) newStart = lo;
            if (newStart + span > hi) newStart = hi - span;
            if (newStart < lo) newStart = lo;
            _viewStart = newStart;
            _viewEnd = newStart + span;
        }
    }
}
