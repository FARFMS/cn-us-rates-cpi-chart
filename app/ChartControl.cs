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

        // ---- §11：深证成指（399001 日线，第五条曲线）——独立于四条月度系列 ----
        /// <summary>指数日线序列（null 或未加载 → 不画第五条曲线、不进纵轴范围）。</summary>
        public IndexSeries Index;
        /// <summary>指数曲线显隐（与四个复选框同一行为，隐藏时图例/悬停置灰）。</summary>
        public bool IndexVisible = true;
        private double _indexScale = ScaleUtil.Default;
        /// <summary>缩放比例 k（§11 S5，纵轴值 = 收盘 × k）：赋值即夹紧到 [1/10000, 1]。</summary>
        public double IndexScale
        {
            get { return _indexScale; }
            set { _indexScale = ScaleUtil.Clamp(value); Invalidate(); }
        }
        /// <summary>最近一次完整 OnPaint 的耗时（毫秒；未绘制过为 -1）。性能取证用
        /// （--screenshot + --dump-state 组合运行后读回，见 Program.cs）。</summary>
        public double LastPaintMs
        {
            get { return _lastPaintMs; }
            set { _lastPaintMs = value; }
        }
        private double _lastPaintMs = -1.0;

        /// <summary>视图（缩放/平移/复位）变化通知；主窗口的「当前窗口」标签随之
        /// 显示实际可见的月份范围（--zoom/--pan 与真实鼠标走同一批方法）。</summary>
        public event EventHandler ViewChanged;

        private RectangleF _plot = RectangleF.Empty;
        private double _yMin = 0.0, _yMax = 1.0;
        /// <summary>M1（§11.7 独审遗留）：负刻度对齐**之前**算好的网格步长。基底
        /// f2fe2cd 在 PaintChart 里先算一次 step、对齐与刻度循环共用；上批把纵轴范围
        /// 搬进 EnsureYRange 后 PaintChart 在对齐**后**的范围上重算，6 个自定义区间
        /// 的网格比基底稀。恢复基底时序：EnsureYRange 对齐前算好存这里，PaintChart
        /// 复用（yfmt 同用一个值）。</summary>
        private double _gridStep = 1.0;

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
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            PaintChart(e.Graphics);
            LastPaintMs = sw.Elapsed.TotalMilliseconds;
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

            // ---- 纵轴范围：可见系列（+ 可见的指数曲线）在窗口内的值域，始终含 0。
            // 提取成 EnsureYRange()（§11）：PaintChart 与 --dump-state 的无头像素
            // 换算（index.queried 的 y_pixel）共用同一份计算，截图与换算必然一致。
            EnsureYRange();
            int i0 = _visI0, i1 = _visI1;

            using (Pen gridPen = new Pen(Theme.Grid, (float)(0.75 * dpi / 72.0)))
            using (Pen zeroPen = new Pen(Theme.ZeroLine, (float)(1.75 * dpi / 72.0)))   // 零线加深加粗（独审修订）
            using (Pen axisPen = new Pen(Theme.AxisLine, (float)(1.0 * dpi / 72.0)))
            using (SolidBrush txtBrush = new SolidBrush(Theme.AxisText))
            using (StringFormat fRight = new StringFormat(StringFormatFlags.NoWrap))
            {
                fRight.Alignment = StringAlignment.Far;
                fRight.LineAlignment = StringAlignment.Center;

                // 网格 + 纵轴标签（M1：复用 EnsureYRange 在负刻度对齐之前算好的步长，
                // 不在对齐后的范围上重算——与基底 f2fe2cd 的取值时序一致）
                double step = _gridStep;
                // 独审修订（原负刻度对齐已并入 EnsureYRange，规则逐字不变）：
                // 窗口内有负值时至少给出一个负刻度——把下界对齐到下一个负刻度。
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

            // ---- §11 深证成指：日线共用月行 X 轴，细实线（线宽小于四条主线）；
            // 窗口外不送 DrawLines（二分取可见区间，两端各多带一点保证连到边缘）；
            // 每像素多点时按 min/max 抽稀（包络不变），整幅绘制保持几十毫秒内
            DrawIndexSeries(g, dpi);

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
                    // §11：指数高亮点——不晚于悬停月份月末的最近交易日，画在该交易日
                    // 的 X 位置（曲线上的 y = 收盘×k；面板行与读数卡显示原始点位）
                    if (Index != null && Index.Loaded)
                    {
                        int hj = IndexOnOrBeforeMonthEnd(_store.Rows[HoverIndex].MonthKey);
                        if (hj >= 0)
                        {
                            float ix = XOf(RowIndexOfDate(Index.Dates[hj]));
                            float iy = YOf(Index.Closes[hj] * _indexScale);
                            if (ix >= plotL - 2f && ix <= plotR + 2f && iy >= plotT - 6f && iy <= plotB + 6f)
                            {
                                float r = 4.5f * s;
                                Color c = IndexVisible ? Theme.SzIndex : Theme.Dim;
                                using (SolidBrush fill = new SolidBrush(c))
                                using (Pen rim = new Pen(Color.White, 1.5f * s))
                                {
                                    g.FillEllipse(fill, ix - r, iy - r, 2 * r, 2 * r);
                                    g.DrawEllipse(rim, ix - r, iy - r, 2 * r, 2 * r);
                                }
                            }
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
            bool showIndex = Index != null && Index.Loaded;
            int rows = showIndex ? 5 : 4;
            string[] names = new string[rows];
            string[] vals = new string[rows];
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
                if (showIndex)
                {
                    // §11 S6：悬停加一行「深证成指（yyyy-MM-dd）：原始点位」——
                    // 日期 = 不晚于悬停月份月末的最近交易日（与高亮点同一交易日）
                    int hj = IndexOnOrBeforeMonthEnd(k);
                    if (hj >= 0)
                    {
                        names[4] = IndexSeries.Name + "（" + IndexSeries.DateText(Index.Dates[hj]) + "）";
                        vals[4] = ValueText.IndexPoints(Index.Closes[hj]);
                    }
                    else
                    {
                        names[4] = IndexSeries.Name;
                        vals[4] = "—";
                    }
                    SizeF nsz = g.MeasureString(names[4], f);
                    SizeF vsz = g.MeasureString(vals[4], f);
                    if (nsz.Width > wName) wName = nsz.Width;
                    if (vsz.Width > wVal) wVal = vsz.Width;
                }
                float w = wName + wVal + 30f * s;
                float h = 20f * s + rows * 16f * s + 6f * s;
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
                    for (int si = 0; si < rows; si++)
                    {
                        bool vis = si < 4 ? VisibleSeries[si] : IndexVisible;
                        Color sc = si < 4 ? Theme.SeriesColors[si] : Theme.SzIndex;
                        float ry = py + 20f * s + si * 16f * s + 3f * s;
                        using (SolidBrush cb = new SolidBrush(vis ? sc : Theme.Dim))
                            g.DrawString(names[si], f, cb, px + 10f * s, ry);
                        using (SolidBrush vb = new SolidBrush(vis ? Theme.InkBody : Theme.Dim))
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
                // §11：第 5 项「深证成指 ×当前倍率」；隐藏时置灰（与图例既有行为一致）；
                // 指数未加载（资源缺失/校验失败）时不显示该条
                int n = 4 + (Index != null && Index.Loaded ? 1 : 0);
                string[] labels = new string[n];
                float[] tw = new float[n];
                float total = 0f;
                for (int si = 0; si < n; si++)
                {
                    labels[si] = si < 4 ? DataStore.SeriesNames[si] : ScaleUtil.LegendText(_indexScale);
                    tw[si] = g.MeasureString(labels[si], f).Width;
                    total += swatch + 6f * s + tw[si] + (si < n - 1 ? gap : 0f);
                }
                float x = (Width - total) / 2f;
                float y = _plot.Bottom + 30f * s;
                for (int si = 0; si < n; si++)
                {
                    bool vis = si < 4 ? VisibleSeries[si] : IndexVisible;
                    Color c = vis ? Theme.SeriesColors[si] : Theme.Dim;
                    using (Pen pen = new Pen(c, (float)((si < 4 ? 2.25 : 1.5) * g.DpiX / 72.0)))
                    {
                        if (si < 4 && !DataStore.SeriesIsRate[si]) pen.DashStyle = DashStyle.Dash;
                        g.DrawLine(pen, x, y + 5f * s, x + swatch, y + 5f * s);
                    }
                    using (SolidBrush tb = new SolidBrush(vis ? Theme.AxisText : Theme.Dim))
                        g.DrawString(labels[si], f, tb, x + swatch + 6f * s, y - 4f * s);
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

        // ------------------------------------------------------------ §11 深证成指

        /// <summary>可见月份行的窗口（EnsureYRange 顺带更新；PaintChart 复用）。</summary>
        private int _visI0 = 0, _visI1 = 0;

        /// <summary>
        /// 纵轴范围：可见的四条月度系列（+ 可见的指数曲线 ×k）在窗口内的值域，
        /// 始终包含 0，外加 6% / ≥0.15 的内边距；负值深度达半个刻度以上时把下界
        /// 对齐到负刻度（原 PaintChart 内联实现逐字搬移，四条月线行为不变）。
        /// 公开给 --dump-state 的无头像素换算（index.queried 的 y_pixel）：
        /// EnsurePlotRect 之后调用，YOf() 与真实绘制用同一份范围。
        /// </summary>
        public void EnsureYRange()
        {
            int i0 = Clamp((int)Math.Ceiling(_viewStart), 0, _store.Count - 1);
            int i1 = Clamp((int)Math.Floor(_viewEnd), 0, _store.Count - 1);
            if (i1 < i0) i1 = i0;
            _visI0 = i0;
            _visI1 = i1;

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
            // §11 S4：指数曲线可见时，其（收盘 × k）在窗口内的值域参与纵轴范围
            if (IndexVisible && Index != null && Index.Loaded)
            {
                int a = IndexFirstVisible();
                int b = IndexLastVisible();
                for (int j = a; j <= b; j++)
                {
                    double v = Index.Closes[j] * _indexScale;
                    if (v < vmin) vmin = v;
                    if (v > vmax) vmax = v;
                }
            }
            if (vmin > vmax) { vmin = 0.0; vmax = 1.0; }
            if (vmin > 0.0) vmin = 0.0;
            if (vmax < 0.0) vmax = 0.0;
            double padv = Math.Max((vmax - vmin) * 0.06, 0.15);
            _yMin = vmin - padv;
            _yMax = vmax + padv;
            // M1（§11.7 独审遗留）：网格步长在负刻度对齐**之前**取一次（与基底
            // f2fe2cd 同时序：基底在 PaintChart 里对齐前算 step、对齐与刻度循环共用；
            // PaintChart 现在复用 _gridStep，不再在对齐后重算——否则 6 个自定义区间
            // 网格比基底稀）。
            _gridStep = NiceScale.Step(_yMax - _yMin, 8);
            // 负刻度对齐（原内联实现的注释与规则）：窗口内有负值时至少给出一个负
            // 刻度——把下界对齐到下一个负刻度；仅当负向深度已达半个刻度以上才扩展。
            if (_yMin < 0.0)
            {
                double step = _gridStep;
                double firstTick = Math.Ceiling(_yMin / step) * step;
                if (firstTick >= -1e-9 && _yMin <= firstTick - 0.5 * step)
                    _yMin = firstTick - step;
            }
        }

        /// <summary>月行键（悬停月份）→ 不晚于该月月末的最近日线下标（无则 -1）。</summary>
        private int IndexOnOrBeforeMonthEnd(int monthKey)
        {
            if (Index == null || Index.Count == 0) return -1;
            int y = MonthUtil.Year(monthKey), m = MonthUtil.Month(monthKey);
            int dEnd = DateTime.DaysInMonth(y, m);
            return Index.IndexOnOrBefore(y * 10000 + m * 100 + dEnd);
        }

        /// <summary>
        /// 交易日（int yyyyMMdd）→ 现有「月行索引」坐标（§11：与四条月线共用同一
        /// X 轴）：月初 = 整数行；当月第 d 天落在该行内 (d-1)/当月天数 的位置。
        /// 月份行缺失（补录跳月）时按相邻两行的月份键线性插值；早于/晚于全部行时
        /// 按首/末行的月份键外推（点落在窗口外，由可见区间裁剪处理）。
        /// </summary>
        public double RowIndexOfDate(int dateInt)
        {
            int y = dateInt / 10000, m = dateInt / 100 % 100, d = dateInt % 100;
            int key = MonthUtil.Key(y, m);
            int n = _store.Count;
            if (n == 0) return 0.0;
            int i = _store.IndexAtOrAfter(key);
            double rowStart;
            if (i < n && _store.Rows[i].MonthKey == key) rowStart = i;
            else if (i <= 0) rowStart = (double)(key - _store.Rows[0].MonthKey);
            else if (i >= n) rowStart = (double)(n - 1 + (key - _store.Rows[n - 1].MonthKey));
            else
            {
                int kPrev = _store.Rows[i - 1].MonthKey, kNext = _store.Rows[i].MonthKey;
                rowStart = (i - 1) + (double)(key - kPrev) / (double)(kNext - kPrev);
            }
            int dim = DateTime.DaysInMonth(y, m);
            return rowStart + (double)(d - 1) / (double)dim;
        }

        /// <summary>二分：RowIndexOfDate 关于日期单调，找第一个 ≥ row 的日线下标。</summary>
        private int IndexFirstAtOrAfterRow(double row)
        {
            int lo = 0, hi = Index.Dates.Length;
            while (lo < hi)
            {
                int mid = (lo + hi) / 2;
                if (RowIndexOfDate(Index.Dates[mid]) < row) lo = mid + 1; else hi = mid;
            }
            return lo;
        }

        /// <summary>二分：最后一个 RowIndexOfDate(Dates[j]) ≤ row 的日线下标。</summary>
        private int IndexLastAtOrBeforeRow(double row)
        {
            int lo = 0, hi = Index.Dates.Length;
            while (lo < hi)
            {
                int mid = (lo + hi) / 2;
                if (RowIndexOfDate(Index.Dates[mid]) <= row) lo = mid + 1; else hi = mid;
            }
            return lo - 1;
        }

        private int IndexFirstVisible()
        {
            if (Index == null || Index.Count == 0) return 0;
            return IndexFirstAtOrAfterRow(_viewStart);
        }

        private int IndexLastVisible()
        {
            if (Index == null || Index.Count == 0) return -1;
            return IndexLastAtOrBeforeRow(_viewEnd);
        }

        /// <summary>画指数日线（§11 S4/S6）：细实线 1.5pt（四条主线 2.25pt），细于主线
        /// 且不与「利率实线 / CPI 虚线」的线型编码冲突（指数恒为实线）。窗口外的点
        /// 不送 DrawLines：二分取可见区间，两端各多带一个点保证线段连到绘图区边缘。</summary>
        private void DrawIndexSeries(Graphics g, float dpi)
        {
            if (!IndexVisible || Index == null || !Index.Loaded || _plot.Width <= 0) return;
            int n = Index.Count;
            int first = IndexFirstAtOrAfterRow(_viewStart) - 1;   // 左端多带一个点
            int last = IndexLastAtOrBeforeRow(_viewEnd) + 1;      // 右端多带一个点
            if (first < 0) first = 0;
            if (last > n - 1) last = n - 1;
            if (last - first < 1) return;
            using (Pen pen = new Pen(Theme.SzIndex, (float)(1.5 * dpi / 72.0)))
            {
                List<PointF> pts = new List<PointF>(last - first + 1);
                for (int j = first; j <= last; j++)
                    pts.Add(new PointF(XOf(RowIndexOfDate(Index.Dates[j])),
                                       YOf(Index.Closes[j] * _indexScale)));
                List<PointF> reduced = DecimateByPixel(pts);
                if (reduced.Count >= 2) g.DrawLines(pen, reduced.ToArray());
            }
        }

        /// <summary>
        /// 每像素列多点时抽稀（§11：窗口很宽时点数可达数千，须几十毫秒内画完）：
        /// 按整数像素列分桶，每桶保留首点、最小点、最大点、末点（按出现顺序输出），
        /// 逐列纵向值域（视觉包络）不变，线段仍连续；每列至多 4 点，总点数
        /// ≤ 4 ×（绘图区宽 + 2）。
        /// </summary>
        private static List<PointF> DecimateByPixel(List<PointF> pts)
        {
            if (pts.Count < 3) return pts;
            List<PointF> outPts = new List<PointF>(Math.Min(pts.Count, 4096));
            int curCol = int.MinValue;
            PointF first = PointF.Empty, last = PointF.Empty, minP = PointF.Empty, maxP = PointF.Empty;
            int minIdx = 0, maxIdx = 0;
            for (int i = 0; i < pts.Count; i++)
            {
                PointF p = pts[i];
                int col = (int)Math.Floor(p.X);
                if (col != curCol)
                {
                    if (curCol != int.MinValue)
                        FlushBucket(outPts, first, minP, maxP, last, minIdx < maxIdx);
                    curCol = col;
                    first = p;
                    last = p;
                    minP = p;
                    maxP = p;
                    minIdx = i;
                    maxIdx = i;
                }
                else
                {
                    last = p;
                    if (p.Y < minP.Y) { minP = p; minIdx = i; }
                    else if (p.Y > maxP.Y) { maxP = p; maxIdx = i; }
                }
            }
            if (curCol != int.MinValue)
                FlushBucket(outPts, first, minP, maxP, last, minIdx < maxIdx);
            return outPts;
        }

        private static void FlushBucket(List<PointF> outPts, PointF first, PointF minP,
            PointF maxP, PointF last, bool minFirst)
        {
            AppendPt(outPts, first);
            if (minFirst) { AppendPt(outPts, minP); AppendPt(outPts, maxP); }
            else { AppendPt(outPts, maxP); AppendPt(outPts, minP); }
            AppendPt(outPts, last);
        }

        private static void AppendPt(List<PointF> list, PointF p)
        {
            if (list.Count > 0)
            {
                PointF q = list[list.Count - 1];
                if (Math.Abs(q.X - p.X) < 0.02 && Math.Abs(q.Y - p.Y) < 0.02) return;
            }
            list.Add(p);
        }

        /// <summary>查询交易日（--index-date 解析结果）的曲线像素位置：x = 该交易日的
        /// X（月行索引坐标），y = YOf(收盘 × k)。截图像素断言（X2）与此共用换算。
        /// 需要 _plot / _yMin / _yMax 已就绪（EnsurePlotRect + EnsureYRange 之后）。</summary>
        public bool TryGetIndexPointPixel(int dateInt, out float x, out float y)
        {
            x = 0f;
            y = 0f;
            if (Index == null || !Index.Loaded || _plot.Width <= 0) return false;
            int j = Index.IndexOnOrBefore(dateInt);
            if (j < 0) return false;
            x = XOf(RowIndexOfDate(Index.Dates[j]));
            y = YOf(Index.Closes[j] * _indexScale);
            return true;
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
