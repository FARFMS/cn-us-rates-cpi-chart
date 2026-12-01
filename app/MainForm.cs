// 作者：王洪峰 <wanghongfeng@mozihealthcare.cn>
// MainForm.cs — 主窗口：标题、四张读数卡、区间预设与自定义起止、四条曲线显隐、
// 图表、脚注（沿用工作簿文案）、「添加数据」「更新数据（禁用占位）」「恢复内置数据」。
// 区间口径与工作簿一致：近N年=最新月-（12N-1）个月、2000年以来、全部。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

namespace CnUs
{
    internal sealed class MainForm : Form
    {
        private readonly DataStore _store;
        private readonly UserDataProvider _userProvider;
        private readonly string _dataDir;
        private readonly float _sc;      // 96dpi 基准的布局缩放
        private readonly float _dpi;

        private Label _lblTitle, _lblSubtitle, _lblPreset, _lblFrom, _lblTo, _lblWindow;
        private Label _lblFoot1, _lblFoot2, _lblCheck;
        private ComboBox _cboPreset;
        private DateTimePicker _dtpFrom, _dtpTo;
        private CheckBox[] _chk = new CheckBox[4];
        private Button _btnAdd, _btnUpdate, _btnReset;
        private ReadingCard[] _cards = new ReadingCard[4];
        private ChartControl _chart;
        private ToolTip _tip;
        private string _windowText = "";
        private int _intendedHover = -1;   // --hover 指定的悬停（无头渲染用）

        // 与工作簿「总览」B42/B43 逐字相同
        private const string Foot1 = "悬停曲线可查看数值提示 · 空白月份为官方未发布或数据文件未收录，曲线断开属真实状态 · 加新数据见「说明」表";
        private const string Foot2 = "数据来源：人民银行/中国货币网(LPR) · 国家统计局/IMF·IFS(中国CPI) · 美联储 H.15/FRED (FEDFUNDS) · BLS (CPIAUCSL)";

        public int CurrentDpi { get { return (int)Math.Round(_dpi); } }

        public MainForm(DataStore store, UserDataProvider userProvider, string dataDir)
        {
            _store = store;
            _userProvider = userProvider;
            _dataDir = dataDir;
            using (Graphics g = CreateGraphics()) _dpi = g.DpiX;
            _sc = _dpi / 96f;

            Text = "中美利率与CPI四曲线";
            Font = Theme.Font(9f);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            MinimumSize = new Size((int)(1100 * _sc), (int)(640 * _sc));

            CreateControls();
            ClientSize = new Size((int)(1180 * _sc), (int)(780 * _sc));
            LayoutAll();
            _cboPreset.SelectedItem = "全部";
            RefreshAll();
            Resize += delegate { LayoutAll(); };
        }

        private void CreateControls()
        {
            _lblTitle = new Label();
            _lblTitle.Text = "中美利率与 CPI 四曲线";
            _lblTitle.Font = Theme.FontBold(16f);
            _lblTitle.ForeColor = Theme.InkTitle;
            _lblTitle.AutoSize = true;
            _lblTitle.BackColor = Color.Transparent;

            _lblSubtitle = new Label();
            _lblSubtitle.Text = "月度";
            _lblSubtitle.Font = Theme.Font(10f);
            _lblSubtitle.ForeColor = Theme.InkCaption;
            _lblSubtitle.AutoSize = true;
            _lblSubtitle.BackColor = Color.Transparent;

            for (int si = 0; si < 4; si++)
            {
                _cards[si] = new ReadingCard();
                _cards[si].Accent = Theme.SeriesColors[si];
                _cards[si].Title = DataStore.SeriesNames[si];
            }

            _lblPreset = new Label();
            _lblPreset.Text = "预设";
            _lblPreset.Font = Theme.Font(10f);
            _lblPreset.ForeColor = Theme.InkBody;
            _lblPreset.AutoSize = true;
            _lblPreset.BackColor = Color.Transparent;

            _cboPreset = new ComboBox();
            _cboPreset.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboPreset.Font = Theme.Font(10f);
            _cboPreset.Items.AddRange(new object[] { "近1年", "近3年", "近5年", "近10年", "2000年以来", "全部", "自定义" });
            _cboPreset.SelectedIndexChanged += delegate { RefreshWindow(); };

            _lblFrom = new Label();
            _lblFrom.Text = "自定义起";
            _lblFrom.Font = Theme.Font(10f);
            _lblFrom.ForeColor = Theme.InkBody;
            _lblFrom.AutoSize = true;
            _lblFrom.BackColor = Color.Transparent;

            _dtpFrom = new DateTimePicker();
            _dtpFrom.Format = DateTimePickerFormat.Custom;
            _dtpFrom.CustomFormat = "yyyy-MM";
            _dtpFrom.Font = Theme.Font(10f);
            _dtpFrom.MinDate = new DateTime(1990, 1, 1);
            _dtpFrom.MaxDate = new DateTime(2099, 12, 1);
            _dtpFrom.Value = new DateTime(2018, 1, 1);
            _dtpFrom.ValueChanged += delegate { if (IsCustom) RefreshWindow(); };

            _lblTo = new Label();
            _lblTo.Text = "自定义止";
            _lblTo.Font = Theme.Font(10f);
            _lblTo.ForeColor = Theme.InkBody;
            _lblTo.AutoSize = true;
            _lblTo.BackColor = Color.Transparent;

            _dtpTo = new DateTimePicker();
            _dtpTo.Format = DateTimePickerFormat.Custom;
            _dtpTo.CustomFormat = "yyyy-MM";
            _dtpTo.Font = Theme.Font(10f);
            _dtpTo.MinDate = new DateTime(1990, 1, 1);
            _dtpTo.MaxDate = new DateTime(2099, 12, 1);
            _dtpTo.Value = new DateTime(2026, 10, 1);
            _dtpTo.ValueChanged += delegate { if (IsCustom) RefreshWindow(); };

            _lblWindow = new Label();
            _lblWindow.Text = "当前窗口";
            _lblWindow.Font = Theme.Font(10f);
            _lblWindow.ForeColor = Theme.InkBody;
            _lblWindow.AutoSize = true;
            _lblWindow.BackColor = Color.Transparent;

            _lblCheck = new Label();
            _lblCheck.Text = "曲线显隐";
            _lblCheck.Font = Theme.Font(10f);
            _lblCheck.ForeColor = Theme.InkBody;
            _lblCheck.AutoSize = true;
            _lblCheck.BackColor = Color.Transparent;

            for (int si = 0; si < 4; si++)
            {
                int captured = si;
                _chk[si] = new CheckBox();
                _chk[si].Text = DataStore.SeriesNames[si];
                _chk[si].Font = Theme.Font(9f);
                _chk[si].ForeColor = Theme.SeriesColors[si];
                _chk[si].Checked = true;
                _chk[si].AutoCheck = true;
                _chk[si].CheckedChanged += delegate
                {
                    _chart.VisibleSeries[captured] = _chk[captured].Checked;
                    _chart.Invalidate();
                };
            }

            _btnAdd = new Button();
            _btnAdd.Text = "添加数据";
            _btnAdd.Font = Theme.Font(9f);
            _btnAdd.Click += delegate { OnAddData(); };

            _btnUpdate = new Button();
            _btnUpdate.Text = "更新数据";
            _btnUpdate.Font = Theme.Font(9f);
            _btnUpdate.Enabled = false;   // 第 2 段（联网）接入点：OnlineDataProvider.FetchLatest()
            _btnUpdate.Click += delegate
            {
                string msg;
                OnlineDataProvider p = new OnlineDataProvider();
                p.FetchLatest(out msg);
                MessageBox.Show(this, msg, "更新数据", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            _btnReset = new Button();
            _btnReset.Text = "恢复内置数据";
            _btnReset.Font = Theme.Font(9f);
            _btnReset.Click += delegate { OnResetData(); };

            _tip = new ToolTip();
            _tip.SetToolTip(_btnUpdate, "联网更新将在第 2 段接入（app/DataModel.cs: OnlineDataProvider）");

            _chart = new ChartControl(_store);

            _lblFoot1 = new Label();
            _lblFoot1.Text = Foot1;
            _lblFoot1.Font = Theme.Font(9f);
            _lblFoot1.ForeColor = Theme.InkCaption;
            _lblFoot1.BackColor = Color.Transparent;

            _lblFoot2 = new Label();
            _lblFoot2.Text = Foot2;
            _lblFoot2.Font = Theme.Font(9f);
            _lblFoot2.ForeColor = Theme.InkCaption;
            _lblFoot2.BackColor = Color.Transparent;

            Controls.Add(_lblTitle);
            Controls.Add(_lblSubtitle);
            for (int si = 0; si < 4; si++) Controls.Add(_cards[si]);
            Controls.Add(_lblPreset);
            Controls.Add(_cboPreset);
            Controls.Add(_lblFrom);
            Controls.Add(_dtpFrom);
            Controls.Add(_lblTo);
            Controls.Add(_dtpTo);
            Controls.Add(_lblWindow);
            Controls.Add(_lblCheck);
            for (int si = 0; si < 4; si++) Controls.Add(_chk[si]);
            Controls.Add(_btnAdd);
            Controls.Add(_btnUpdate);
            Controls.Add(_btnReset);
            Controls.Add(_chart);
            Controls.Add(_lblFoot1);
            Controls.Add(_lblFoot2);
        }

        private bool IsCustom
        {
            get { return object.Equals(_cboPreset.SelectedItem, "自定义"); }
        }

        private void LayoutAll()
        {
            int W = ClientSize.Width;
            int H = ClientSize.Height;
            float s = _sc;
            float pad = 16f * s;
            float gap = 12f * s;
            float y = 12f * s;

            _lblTitle.Location = new Point((int)pad, (int)y);
            y += 36f * s;
            _lblSubtitle.Location = new Point((int)pad, (int)y);
            y += 24f * s;

            float cardW = (W - 2 * pad - 3 * gap) / 4f;
            float cardH = 78f * s;
            for (int si = 0; si < 4; si++)
                _cards[si].SetBounds((int)(pad + si * (cardW + gap)), (int)y, (int)cardW, (int)cardH);
            y += cardH + 12f * s;

            float x = pad;
            _lblPreset.Location = new Point((int)x, (int)(y + 5f * s));
            x += 46f * s;
            _cboPreset.SetBounds((int)x, (int)y, (int)(96f * s), (int)(26f * s));
            x += 96f * s + 14f * s;
            _lblFrom.Location = new Point((int)x, (int)(y + 5f * s));
            x += 66f * s;
            _dtpFrom.SetBounds((int)x, (int)y, (int)(86f * s), (int)(26f * s));
            x += 86f * s + 14f * s;
            _lblTo.Location = new Point((int)x, (int)(y + 5f * s));
            x += 66f * s;
            _dtpTo.SetBounds((int)x, (int)y, (int)(86f * s), (int)(26f * s));
            _lblWindow.Location = new Point((int)(W - pad - _lblWindow.Width), (int)(y + 5f * s));
            y += 32f * s;

            x = pad;
            _lblCheck.Location = new Point((int)x, (int)(y + 3f * s));
            x += 64f * s;
            for (int si = 0; si < 4; si++)
            {
                _chk[si].SetBounds((int)x, (int)y, (int)(172f * s), (int)(24f * s));
                x += 174f * s;
            }
            float bwAdd = 92f * s, bwUpd = 92f * s, bwRst = 112f * s;
            float bx = W - pad - (bwAdd + bwUpd + bwRst + 2 * 8f * s);
            _btnAdd.SetBounds((int)bx, (int)(y - 2f * s), (int)bwAdd, (int)(28f * s));
            _btnUpdate.SetBounds((int)(bx + bwAdd + 8f * s), (int)(y - 2f * s), (int)bwUpd, (int)(28f * s));
            _btnReset.SetBounds((int)(bx + bwAdd + bwUpd + 16f * s), (int)(y - 2f * s), (int)bwRst, (int)(28f * s));
            y += 30f * s;

            float footH = 42f * s;
            int chartH = (int)(H - y - footH - 6f * s);
            if (chartH < (int)(60f * s)) chartH = (int)(60f * s);
            _chart.SetBounds((int)pad, (int)y, (int)(W - 2 * pad), chartH);

            _lblFoot1.SetBounds((int)pad, (int)(H - 36f * s), (int)(W - 2 * pad), (int)(16f * s));
            _lblFoot2.SetBounds((int)pad, (int)(H - 19f * s), (int)(W - 2 * pad), (int)(16f * s));
        }

        /// <summary>数据变化后全量刷新：读数卡、副标题、窗口与图表。</summary>
        public void RefreshAll()
        {
            for (int si = 0; si < 4; si++)
            {
                int li = _store.LastValueIndex(si);
                if (li >= 0)
                {
                    _cards[si].ValueText = ValueText.Format(si, _store.Values[si][li]);
                    _cards[si].MonthText = "最新 " + MonthUtil.Text(_store.Rows[li].MonthKey);
                }
                else
                {
                    _cards[si].ValueText = "—";
                    _cards[si].MonthText = "（暂无数据）";
                }
                _cards[si].Title = DataStore.SeriesNames[si];
                _cards[si].Invalidate();
            }
            _lblSubtitle.Text = string.Format(CultureInfo.InvariantCulture,
                "月度 · {0} 至 {1} · 添加数据后曲线自动延伸",
                MonthUtil.Text(_store.FirstKey), MonthUtil.Text(_store.LastDataKey));
            _dtpTo.MaxDate = new DateTime(2099, 12, 1);
            RefreshWindow();
        }

        /// <summary>窗口口径同工作簿：预设=最新月往回 11/35/59/119 个月或 2000-01；自定义=起止年月。</summary>
        private void RefreshWindow()
        {
            int sKey, eKey;
            int sIdx, eIdx;
            ComputeWindow(out sKey, out eKey, out sIdx, out eIdx);
            _chart.SetWindow(sIdx, eIdx);
            _windowText = MonthUtil.Text(sKey) + " ~ " + MonthUtil.Text(eKey);
            _lblWindow.Text = "当前窗口  " + _windowText;
            _lblWindow.Location = new Point(
                (int)(ClientSize.Width - 16f * _sc - _lblWindow.Width),
                _lblWindow.Location.Y);
        }

        private void ComputeWindow(out int sKey, out int eKey, out int sIdx, out int eIdx)
        {
            int lastData = _store.LastDataKey;
            eKey = lastData;
            string preset = _cboPreset.SelectedItem as string;
            if (preset == "近1年") sKey = lastData - 11;
            else if (preset == "近3年") sKey = lastData - 35;
            else if (preset == "近5年") sKey = lastData - 59;
            else if (preset == "近10年") sKey = lastData - 119;
            else if (preset == "2000年以来") sKey = MonthUtil.Key(2000, 1);
            else if (preset == "自定义")
            {
                sKey = MonthUtil.KeyOf(_dtpFrom.Value);
                eKey = MonthUtil.KeyOf(_dtpTo.Value);
            }
            else sKey = _store.FirstKey;

            sIdx = _store.IndexAtOrAfter(Math.Max(sKey, _store.FirstKey));
            if (sIdx >= _store.Count) sIdx = _store.Count - 1;
            eIdx = _store.IndexAtOrBefore(Math.Min(eKey, _store.LastKey));
            if (eIdx < 0) eIdx = 0;
            if (sIdx > eIdx) sIdx = eIdx;
        }

        /// <summary>无头截图：窗口移到屏幕外显示（WM_PRINT 需要显示状态才有内容，
        /// 离屏则保证鼠标不会落进窗口触发真实悬停/焦点）。</summary>
        public void PrepareHeadlessShow()
        {
            StartPosition = FormStartPosition.Manual;
            Location = new Point(-8000, -8000);
        }

        /// <summary>无头渲染（--screenshot）前把悬停复位为 --hover 指定值（默认 -1），
        /// 排除窗口短暂可见时鼠标触发真实悬停的非确定性。</summary>
        public void ClearTransientMouseState()
        {
            _chart.HoverIndex = _intendedHover;
        }

        public void ApplyOptions(Options o)
        {
            string preset = "全部";
            switch (o.View)
            {
                case "10y": preset = "近10年"; break;
                case "5y": preset = "近5年"; break;
                case "3y": preset = "近3年"; break;
                case "1y": preset = "近1年"; break;
                case "2000": preset = "2000年以来"; break;
                case "custom": preset = "自定义"; break;
                default: preset = "全部"; break;
            }
            if (preset == "自定义")
            {
                if (o.From != null)
                {
                    int k = MonthUtil.KeyOf(o.From);
                    _dtpFrom.Value = new DateTime(MonthUtil.Year(k), MonthUtil.Month(k), 1);
                }
                if (o.To != null)
                {
                    int k = MonthUtil.KeyOf(o.To);
                    _dtpTo.Value = new DateTime(MonthUtil.Year(k), MonthUtil.Month(k), 1);
                }
            }
            _cboPreset.SelectedItem = preset;
            for (int si = 0; si < 4; si++)
            {
                if (o.Hidden.Contains(DataStore.SeriesNames[si]))
                    _chk[si].Checked = false;
            }
            if (o.Hover != null)
            {
                _intendedHover = _store.IndexOfKey(MonthUtil.KeyOf(o.Hover));
                _chart.HoverIndex = _intendedHover;
            }
            RefreshAll();
        }

        private void OnAddData()
        {
            int suggest = _store.LastDataKey + 1;
            DateTime suggestDt = new DateTime(MonthUtil.Year(suggest), MonthUtil.Month(suggest), 1);
            using (AddRowForm dlg = new AddRowForm(suggestDt, new Predicate<int>(_store.UserHasRow)))
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    if (dlg.DeleteRequested)
                        _store.DeleteUserRow(dlg.MonthKey);
                    else
                        _store.AddUserRow(dlg.MonthKey, dlg.Values);
                    RefreshAll();
                }
            }
        }

        private void OnResetData()
        {
            DialogResult r = MessageBox.Show(this,
                "将删除全部用户补录行并恢复内置数据（不影响之后的联网更新）。继续？",
                "恢复内置数据", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (r == DialogResult.Yes)
            {
                _store.ClearUserRows();
                RefreshAll();
            }
        }

        /// <summary>
        /// 几何自检数据：每个 UI 元素的矩形（控件用 Bounds；卡片内文字与绘图区用
        /// GDI 实测）。tests/exe_selftest.py 断言：全部落在客户区内、两两不重叠
        /// （卡片内文字允许包含于卡片矩形内）。
        /// </summary>
        private string BuildUiBoundsJson()
        {
            StringBuilder b = new StringBuilder(2048);
            b.Append("{");
            AppendRect(b, "title", _lblTitle.Bounds);
            AppendRect(b, "subtitle", _lblSubtitle.Bounds);
            for (int si = 0; si < 4; si++) AppendRect(b, "card" + si, _cards[si].Bounds);
            AppendRect(b, "preset_label", _lblPreset.Bounds);
            AppendRect(b, "preset_combo", _cboPreset.Bounds);
            AppendRect(b, "from_label", _lblFrom.Bounds);
            AppendRect(b, "from_picker", _dtpFrom.Bounds);
            AppendRect(b, "to_label", _lblTo.Bounds);
            AppendRect(b, "to_picker", _dtpTo.Bounds);
            AppendRect(b, "window_label", _lblWindow.Bounds);
            AppendRect(b, "check_label", _lblCheck.Bounds);
            for (int si = 0; si < 4; si++) AppendRect(b, "chk" + si, _chk[si].Bounds);
            AppendRect(b, "btn_add", _btnAdd.Bounds);
            AppendRect(b, "btn_update", _btnUpdate.Bounds);
            AppendRect(b, "btn_reset", _btnReset.Bounds);
            AppendRect(b, "chart", _chart.Bounds);
            AppendRect(b, "foot1", _lblFoot1.Bounds);
            AppendRect(b, "foot2", _lblFoot2.Bounds);

            using (Graphics g = CreateGraphics())
            {
                float s = g.DpiX / 96f;
                using (Font fName = Theme.FontBold(10f))
                using (Font fValue = Theme.FontBold(15f))
                using (Font fMonth = Theme.Font(9f))
                {
                    for (int si = 0; si < 4; si++)
                    {
                        Rectangle cb = _cards[si].Bounds;
                        SizeF nsz = g.MeasureString(_cards[si].Title, fName);
                        SizeF vsz = g.MeasureString(_cards[si].ValueText, fValue);
                        SizeF msz = g.MeasureString(_cards[si].MonthText, fMonth);
                        AppendRect(b, "card" + si + "_name",
                            new Rectangle((int)(cb.X + 12f * s), (int)(cb.Y + 8f * s), (int)nsz.Width, (int)nsz.Height));
                        AppendRect(b, "card" + si + "_value",
                            new Rectangle((int)(cb.X + 12f * s), (int)(cb.Y + 29f * s), (int)vsz.Width, (int)vsz.Height));
                        AppendRect(b, "card" + si + "_month",
                            new Rectangle((int)(cb.X + 12f * s), (int)(cb.Y + 59f * s), (int)msz.Width, (int)msz.Height));
                    }
                }
                RectangleF pr = _chart.ComputePlotRectWith(g);
                if (!pr.IsEmpty)
                {
                    AppendRect(b, "plot", new Rectangle(
                        (int)(_chart.Location.X + pr.X), (int)(_chart.Location.Y + pr.Y),
                        (int)pr.Width, (int)pr.Height));
                }
            }
            b.Remove(b.Length - 1, 1); // 末尾逗号
            b.Append("}");
            return b.ToString();
        }

        private static void AppendRect(StringBuilder b, string name, Rectangle r)
        {
            b.Append("\"").Append(name).Append("\": [").Append(r.X).Append(",").Append(r.Y)
             .Append(",").Append(r.Width).Append(",").Append(r.Height).Append("],");
        }

        private string ViewToken()
        {
            string p = _cboPreset.SelectedItem as string;
            switch (p)
            {
                case "近1年": return "1y";
                case "近3年": return "3y";
                case "近5年": return "5y";
                case "近10年": return "10y";
                case "2000年以来": return "2000";
                case "自定义": return "custom";
                default: return "all";
            }
        }

        /// <summary>--dump-state 输出（stdout, UTF-8）：供 tests/exe_selftest.py 断言。</summary>
        public string BuildDumpState()
        {
            StringBuilder b = new StringBuilder(96 * 1024);
            b.Append("{\n");
            b.Append("  \"exe\": \"中美利率与CPI四曲线 1.0（第1段·离线）\",\n");
            b.Append("  \"dpi\": ").Append(CurrentDpi).Append(",\n");
            b.Append("  \"data_dir\": ").Append(Json.Q(_dataDir)).Append(",\n");
            b.Append("  \"user_rows\": ").Append(_store.UserRowCount).Append(",\n");
            b.Append("  \"user_months\": [");
            List<int> um = _store.UserMonthKeys;
            for (int i = 0; i < um.Count; i++)
            {
                if (i > 0) b.Append(", ");
                b.Append(Json.Q(MonthUtil.Text(um[i])));
            }
            b.Append("],\n");
            b.Append("  \"months_count\": ").Append(_store.Count).Append(",\n");
            b.Append("  \"first_month\": ").Append(Json.Q(MonthUtil.Text(_store.FirstKey))).Append(",\n");
            b.Append("  \"last_month\": ").Append(Json.Q(MonthUtil.Text(_store.LastKey))).Append(",\n");
            b.Append("  \"last_data_month\": ").Append(Json.Q(MonthUtil.Text(_store.LastDataKey))).Append(",\n");
            b.Append("  \"view\": ").Append(Json.Q(ViewToken())).Append(",\n");
            b.Append("  \"window_text\": ").Append(Json.Q(_windowText)).Append(",\n");
            b.Append("  \"client_size\": [").Append(ClientSize.Width).Append(", ").Append(ClientSize.Height).Append("],\n");
            b.Append("  \"ui_bounds\": ").Append(BuildUiBoundsJson()).Append(",\n");
            if (_chart.HoverIndex >= 0 && _chart.HoverIndex < _store.Count)
            {
                int i = _chart.HoverIndex;
                b.Append("  \"hover\": {\"month\": ").Append(Json.Q(MonthUtil.Text(_store.Rows[i].MonthKey))).Append(", \"values\": {");
                for (int si = 0; si < 4; si++)
                {
                    if (si > 0) b.Append(", ");
                    b.Append(Json.Q(DataStore.SeriesNames[si])).Append(": ").Append(Json.Str(_store.Values[si][i]));
                }
                b.Append("}},\n");
            }
            else
            {
                b.Append("  \"hover\": null,\n");
            }
            b.Append("  \"series\": {\n");
            for (int si = 0; si < 4; si++)
            {
                bool vis = _chart.VisibleSeries[si];
                int pts = vis ? _store.PointCount(si) : 0;
                int li = _store.LastValueIndex(si);
                b.Append("    ").Append(Json.Q(DataStore.SeriesNames[si]));
                b.Append(": {\"visible\": ").Append(vis ? "true" : "false");
                b.Append(", \"points\": ").Append(pts);
                if (vis && li >= 0)
                {
                    b.Append(", \"last_month\": ").Append(Json.Q(MonthUtil.Text(_store.Rows[li].MonthKey)));
                    b.Append(", \"last_value\": ").Append(Json.Str(_store.Values[si][li]));
                }
                else
                {
                    b.Append(", \"last_month\": null, \"last_value\": null");
                }
                b.Append(si < 3 ? "},\n" : "}\n");
            }
            b.Append("  },\n");
            b.Append("  \"cards\": [\n");
            for (int si = 0; si < 4; si++)
            {
                b.Append("    {\"name\": ").Append(Json.Q(DataStore.SeriesNames[si]));
                b.Append(", \"value_text\": ").Append(Json.Q(_cards[si].ValueText));
                b.Append(", \"month_text\": ").Append(Json.Q(_cards[si].MonthText));
                b.Append(si < 3 ? "},\n" : "}\n");
            }
            b.Append("  ],\n");
            b.Append("  \"table\": {\"months\": [");
            for (int i = 0; i < _store.Count; i++)
            {
                if (i > 0) b.Append(",");
                b.Append(Json.Q(MonthUtil.Text(_store.Rows[i].MonthKey)));
            }
            b.Append("]");
            for (int si = 0; si < 4; si++)
            {
                b.Append(", ").Append(Json.Q(DataStore.SeriesNames[si])).Append(": [");
                for (int i = 0; i < _store.Count; i++)
                {
                    if (i > 0) b.Append(",");
                    b.Append(Json.Str(_store.Values[si][i]));
                }
                b.Append("]");
            }
            b.Append("}\n}\n");
            return b.ToString();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _tip != null) _tip.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>「添加数据」对话框：录入月份与四个可空数值；可删除该月已补录的行。</summary>
    internal sealed class AddRowForm : Form
    {
        private readonly float _s;
        private readonly Predicate<int> _hasUserRow;
        private DateTimePicker _dtp;
        private TextBox[] _txt = new TextBox[4];
        private Button _btnOk, _btnCancel, _btnDel;

        public int MonthKey;
        public double?[] Values = new double?[4];
        public bool DeleteRequested;

        public AddRowForm(DateTime suggestMonth, Predicate<int> hasUserRow)
        {
            _hasUserRow = hasUserRow;
            using (Graphics g = CreateGraphics()) _s = g.DpiX / 96f;
            Text = "添加数据（补录一行）";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = Theme.Font(9f);

            Label lMonth = new Label();
            lMonth.Text = "月份";
            lMonth.AutoSize = true;
            _dtp = new DateTimePicker();
            _dtp.Format = DateTimePickerFormat.Custom;
            _dtp.CustomFormat = "yyyy-MM";
            _dtp.MinDate = new DateTime(1990, 1, 1);
            _dtp.MaxDate = new DateTime(2099, 12, 1);
            _dtp.Value = new DateTime(suggestMonth.Year, suggestMonth.Month, 1);

            Label[] labels = new Label[4];
            for (int si = 0; si < 4; si++)
            {
                labels[si] = new Label();
                labels[si].Text = DataStore.SeriesNames[si];
                labels[si].AutoSize = true;
                labels[si].ForeColor = Theme.SeriesColors[si];
                _txt[si] = new TextBox();
            }

            Label hint = new Label();
            hint.Text = "只填有官方新值的项，留空 = 该月曲线断开；填已有的月份则覆盖该值。";
            hint.ForeColor = Theme.InkCaption;
            hint.AutoSize = false;

            _btnOk = new Button();
            _btnOk.Text = "保存";
            _btnOk.Click += delegate { OnOk(); };
            _btnDel = new Button();
            _btnDel.Text = "删除该月补录";
            _btnDel.Click += delegate
            {
                MonthKey = MonthUtil.KeyOf(_dtp.Value);
                DeleteRequested = true;
                DialogResult = DialogResult.OK;
                Close();
            };
            _btnCancel = new Button();
            _btnCancel.Text = "取消";
            _btnCancel.DialogResult = DialogResult.Cancel;

            AcceptButton = _btnOk;
            CancelButton = _btnCancel;

            Controls.Add(lMonth);
            Controls.Add(_dtp);
            for (int si = 0; si < 4; si++) { Controls.Add(labels[si]); Controls.Add(_txt[si]); }
            Controls.Add(hint);
            Controls.Add(_btnOk);
            Controls.Add(_btnDel);
            Controls.Add(_btnCancel);

            ClientSize = new Size((int)(372 * _s), (int)(262 * _s));

            float s = _s;
            float x = 16f * s, y = 14f * s;
            lMonth.Location = new Point((int)x, (int)(y + 3f * s));
            _dtp.SetBounds((int)(x + 56f * s), (int)y, (int)(96f * s), (int)(24f * s));
            y += 34f * s;
            for (int si = 0; si < 4; si++)
            {
                labels[si].Location = new Point((int)x, (int)(y + 3f * s));
                _txt[si].SetBounds((int)(x + 120f * s), (int)y, (int)(216f * s), (int)(24f * s));
                y += 32f * s;
            }
            hint.SetBounds((int)x, (int)y, (int)(336f * s), (int)(28f * s));
            y += 34f * s;
            _btnOk.SetBounds((int)x, (int)y, (int)(84f * s), (int)(28f * s));
            _btnDel.SetBounds((int)(x + 92f * s), (int)y, (int)(116f * s), (int)(28f * s));
            _btnCancel.SetBounds((int)(x + 216f * s), (int)y, (int)(84f * s), (int)(28f * s));

            _dtp.ValueChanged += delegate { UpdateDelEnabled(); };
            UpdateDelEnabled();
        }

        private void UpdateDelEnabled()
        {
            _btnDel.Enabled = _hasUserRow(MonthUtil.KeyOf(_dtp.Value));
        }

        private void OnOk()
        {
            int key = MonthUtil.KeyOf(_dtp.Value);
            double?[] vals = new double?[4];
            for (int si = 0; si < 4; si++)
            {
                string t = _txt[si].Text.Trim();
                if (t.Length == 0) { vals[si] = null; continue; }
                double d;
                if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                {
                    MessageBox.Show(this, "「" + DataStore.SeriesNames[si] + "」不是数字： " + t,
                        "添加数据", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                vals[si] = d;
            }
            MonthKey = key;
            Values = vals;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
