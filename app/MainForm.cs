// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// MainForm.cs — 主窗口：标题、五张读数卡（§11 起第五张为深证成指）、区间预设与
// 自定义起止、五条曲线显隐、深证成指缩放比例（可编辑下拉，1/1~1/10000 或手输）、
// 图表、脚注（沿用工作簿文案 + §11 指数口径 + A9「数据截至某日（联网更新/内置）」）、
// 「添加数据」「更新数据（联网，app/OnlineUpdate.cs）」「恢复内置数据」、联网更新
// 状态行（非模态，按 S4 区分失败原因；§11 起月度与指数两部分分述）。
// 区间口径与工作簿一致：近N年=最新月-（12N-1）个月、2000年以来、全部。
// §11：深证成指（399001 日线）为独立日线序列（app/IndexSeries.cs，内置资源
// CnUs.SzIndexCsv + 联网下载的 online_sz_index.csv 二者择一生效——A8 生效规则，
// 见 _index/_indexBuiltin 字段注释）：加载失败不影响启动（无曲线、读数卡「—」、
// dump-state 如实报告）；联网更新采纳后整对象替换；缩放比例记住在
// <数据目录>\ui_settings.txt（沿用 --add 的 CLI 持久化语义；无头 dump 不主动写文件）。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace CnUs
{
    internal sealed class MainForm : Form
    {
        private readonly DataStore _store;
        private readonly UserDataProvider _userProvider;
        private readonly OnlineDataProvider _online;
        private readonly string _dataDir;
        private readonly float _sc;      // 96dpi 基准的布局缩放
        private readonly float _dpi;
        private readonly int _forcedDpi; // --dpi：测试用强制布局 DPI（0=跟随系统）
        private readonly float _realDpi; // 本机实际 DPI（--dpi 时换算 AutoSize 控件尺寸用）
        private Bitmap _measureBmp;      // 强制 DPI 时的测量画布（按该分辨率测量文字）
        private Graphics _measureG;

        // §11：深证成指日线序列。_indexBuiltin = 内置资源（基线，永不替换）；
        // _index = 当前生效序列——A8 生效规则：本机有校验通过且末日不早于内置末日
        // 的已下载指数（OnlineDataProvider.SzSeries，LoadFromDisk 已按 A2 校验）就
        // 用它，否则用内置。联网更新采纳后整对象替换（第五张读数卡、曲线、悬停立即
        // 用新序列）；「恢复内置数据」回退为 _indexBuiltin（之后再点「更新数据」能
        // 重新取回）。_indexFromDownload 标记当前生效序列的来源（脚注与 dump 用）。
        private readonly IndexSeries _indexBuiltin;
        private IndexSeries _index;
        private bool _indexFromDownload;

        private Label _lblTitle, _lblSubtitle, _lblPreset, _lblFrom, _lblTo, _lblWindow;
        private Label _lblFoot1, _lblFoot2, _lblFoot3, _lblCheck, _lblUpdate;
        private Label _lblScale, _lblScaleHint;
        private ComboBox _cboPreset;
        private ComboBox _cboScale;             // §11：缩放比例（可编辑：快捷档 + 手输）
        private DateTimePicker _dtpFrom, _dtpTo;
        private CheckBox[] _chk = new CheckBox[5];
        private Button _btnAdd, _btnUpdate, _btnReset;
        private ReadingCard[] _cards = new ReadingCard[5];
        private ChartControl _chart;
        private ToolTip _tip;
        private string _windowText = "";
        private int _intendedHover = -1;   // --hover 指定的悬停（无头渲染用）
        private int _indexQueryDate = -1;  // --index-date 指定的查询日（yyyyMMdd；-1 = 未指定）
        private bool _updating;            // 联网更新进行中（防重入）
        private bool _updateStatusWarn;    // 状态行是否用警示色（独审建议 c）
        private bool _customFromTouched;   // 「自定义起」已被设定（用户手动改或 --from）——同步默认值时不再动它
        private bool _customToTouched;     // 同上（「自定义止」）
        private bool _customSyncing;       // 程序同步默认值期间置 true：ValueChanged 据此区分「用户手动改」

        /// <summary>启动时是否后台自动检查更新（B2）。无头模式（--dump-state /
        /// --screenshot）不置 true——离线自测不联网、截图不受网络抖动影响。</summary>
        public bool AutoCheckOnStartup;

        // 与工作簿「总览」B42/B43 逐字相同（末句改为与 exe 操作一致的指引）
        private const string Foot1 = "悬停曲线可查看数值提示 · 空白月份为官方未发布或数据文件未收录，曲线断开属真实状态 · 加新数据点「添加数据」";
        private const string Foot2 = "数据来源：人民银行/中国货币网(LPR) · 国家统计局/IMF·IFS(中国CPI) · 美联储 H.15/FRED (FEDFUNDS) · BLS (CPIAUCSL)";
        // §11：深证成指口径与来源（原话建议文案，详见 REQUIREMENTS §11）
        private const string Foot3 = "深证成指（399001）：日线收盘点位，数据来自国证指数网；1991-04-03 起，基日 1994-07-20 = 1000 点，之前为回溯计算值；图上按缩放比例绘制。";

        public int CurrentDpi { get { return (int)Math.Round(_dpi); } }

        public MainForm(DataStore store, UserDataProvider userProvider, OnlineDataProvider online,
                        string dataDir, int forcedDpi)
        {
            _store = store;
            _userProvider = userProvider;
            _online = online;
            _dataDir = dataDir;
            _forcedDpi = forcedDpi;
            using (Graphics g = CreateGraphics()) _realDpi = g.DpiX;
            if (forcedDpi > 0) _dpi = forcedDpi;          // --dpi：布局与文字测量按该 DPI
            else _dpi = _realDpi;
            _sc = _dpi / 96f;

            Text = "观澜 · 中美利率与 CPI + 深证成指";
            // §10 W1：标题栏/任务栏/Alt+Tab 图标。csc /win32icon 只写 exe 文件图标
            // （资源管理器/文件属性用），Form.Icon 默认是程序集内嵌的默认窗口图标、
            // 不随它变——故把同一份 app/观澜.ico（构建期 /resource: 编入，资源名
            // CnUs.AppIcon，见 scripts/build_exe.py；写法参考 DataModel.cs 的内置
            // CSV 读取）经资源流显式赋给窗体。多尺寸保留，高 DPI 由系统取合适档
            // （10.3）；资源缺失/数据无效时降级为默认图标、不影响启动（不抛）。
            try
            {
                using (Stream s = System.Reflection.Assembly.GetExecutingAssembly()
                    .GetManifestResourceStream("CnUs.AppIcon"))
                {
                    if (s != null) Icon = new Icon(s);   // 构造即解码，之后不依赖流
                }
            }
            catch { /* 资源缺失或图标数据无效：保持默认图标（Form.DefaultIcon） */ }
            Font = Theme.Font(9f);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.White;
            MinimumSize = new Size((int)(1100 * _sc), (int)(640 * _sc));

            // §11：启动即加载内置日线（基线）。LoadEmbedded 不抛：失败 → 空序列 +
            // Error，界面降级（无指数曲线、读数卡「—」、--dump-state 的 index.error
            // 如实报告），启动不受影响。
            _indexBuiltin = IndexSeries.LoadEmbedded();
            // §11 第 3 段（A8 生效规则）：本机已下载且校验通过、末日不早于内置末日
            // 的指数（OnlineDataProvider 启动时已按 A2 校验并守此门槛）→ 用它；否则
            // 内置。末日守门在 provider 侧做了一遍，这里再核一次（纵深防御：provider
            // 侧判定的任何疏漏都不会让比内置旧的序列生效）。
            IndexSeries downloaded = _online.SzSeries;
            if (downloaded != null && downloaded.Loaded
                && (!_indexBuiltin.Loaded
                    || downloaded.Dates[downloaded.Count - 1] >= _indexBuiltin.Dates[_indexBuiltin.Count - 1]))
            {
                _index = downloaded;
                _indexFromDownload = true;
            }
            else
            {
                _index = _indexBuiltin;
                _indexFromDownload = false;
            }

            CreateControls();
            _chart.Index = _index;
            // §11 S5：记住的缩放比例（<数据目录>\ui_settings.txt）——存在且合法则
            // 作为初始值（默认 1/1000）；--index-scale（ApplyOptions）之后仍可覆盖。
            double? saved = LoadScaleSetting();
            if (saved.HasValue) _chart.IndexScale = saved.Value;
            _cboScale.Text = ScaleUtil.Text(_chart.IndexScale);
            ClientSize = new Size((int)(1180 * _sc), (int)(780 * _sc));
            LayoutAll();
            // 「当前窗口」标签始终显示实际可见的月份（缩放/平移后跟随）
            _chart.ViewChanged += delegate { UpdateWindowLabel(); };
            _cboPreset.SelectedItem = "全部";
            RefreshAll();
            // 启动状态行（独审 M-5：本地快照损坏不再静默——先说损坏，再说用户数据问题）
            SetStartupStatus();
            // B2：启动时后台自动检查更新（AutoCheckOnStartup 由 Program 在交互模式置
            // true；Shown 时窗口已出现，取数不阻塞界面）。用户数据文件读不了/全坏
            // 时先弹窗说明路径与原因（独审修订），再进入自动更新。「恢复内置数据」
            // 已删除快照时（I-1①）本次会话跳过自动检查。
            Shown += delegate
            {
                // §11.9 修复：记住的倍率若非快捷档文案（如 1/2500），构造函数里赋的
                // Text 在句柄创建时只按「匹配列表项」应用、非项文本被丢（句柄创建
                // 实测会按缓存 SelectedIndex 回退默认档）——窗口显示后回设一次，
                // 回显与图表/设置文件一致（快捷档本来就能匹配，不受影响）。
                _cboScale.Text = ScaleUtil.Text(_chart.IndexScale);
                ShowUserDataProblemIfNeeded();
                if (AutoCheckOnStartup && !_online.Discarded) OnUpdateData();
            };
            Resize += delegate { LayoutAll(); };
        }

        /// <summary>启动时的状态行：本地快照损坏（M-5，警示色）｜ 本地指数数据不可用
        /// （A7，警示色）｜ 用户数据坏行 ｜ --update-now 的联网结果（无头渲染用）。</summary>
        private void SetStartupStatus()
        {
            string corrupt = null;
            if (_online.LocalCorruptReason != null)
                corrupt = "本地快照已损坏（" + _online.LocalCorruptReason + "），已改用内置数据";
            // §11 A7：本地已下载指数两件套校验不过/比内置旧 → 已忽略并回退内置，
            // 原因如实说明（不弹模态框；--dump-state 的 index.downloaded.reason 同源）
            string corruptSz = null;
            if (_online.SzLocalCorruptReason != null)
                corruptSz = "本地指数数据不可用（" + _online.SzLocalCorruptReason + "），已改用内置数据";
            string note = UserNote();
            string online = _online.LastStatus;
            string text = CombineStatus(CombineStatus(CombineStatus(corrupt, corruptSz), note), online);
            if (text == null || text.Length == 0) return;
            _lblUpdate.Text = text;
            // 警示色判定（独审 c）：本地快照/指数数据损坏，或 --update-now 无头取数
            // 失败（成功/已是最新为正常灰；降级取到数据也属可用，保持灰）。指数部分
            // 的失败类（SzStatusWarn：拒收/写不进/网络失败）同样警示；缺文件（A5）
            // 与 ok=false 沿用上一版（A4）不算。
            bool fetchFailed = _online.LastStatusKind != null
                && _online.LastStatusKind != "updated" && _online.LastStatusKind != "uptodate";
            _updateStatusWarn = corrupt != null || corruptSz != null || fetchFailed || _online.SzStatusWarn;
            _lblUpdate.ForeColor = StatusColor(_updateStatusWarn);
            UpdateStatusTip();   // §8 C2：--update-now 无头路径同样把落盘失败详情挂到悬停
        }

        /// <summary>测量用的 Graphics：--dpi 强制时按该分辨率创建（MeasureString 与
        /// 布局同一比例），否则用窗口设备上下文。调用方不得释放返回值。</summary>
        private Graphics MeasureGraphics()
        {
            if (_forcedDpi <= 0) return CreateGraphics();
            if (_measureG == null)
            {
                _measureBmp = new Bitmap(4, 4);
                _measureBmp.SetResolution(_forcedDpi, _forcedDpi);
                _measureG = Graphics.FromImage(_measureBmp);
            }
            return _measureG;
        }

        /// <summary>用户数据逐行问题的状态行文字（null = 无）。</summary>
        private string UserNote()
        {
            if (_userProvider.ReadError != null) return null;   // 弹窗说明过了
            if (_userProvider.BadLines == null || _userProvider.BadLines.Count == 0) return null;
            List<string> nums = new List<string>();
            foreach (string b in _userProvider.BadLines)
            {
                int p = b.IndexOf("行：");
                if (p > 1) nums.Add(b.Substring(1, p - 1).Trim());
            }
            if (nums.Count == 0) return null;
            return "用户数据第 " + string.Join("、", nums.ToArray()) + " 行格式不对，已忽略（其余行不受影响）";
        }

        private static string CombineStatus(string a, string b)
        {
            if (a == null || a.Length == 0) return b;
            if (b == null || b.Length == 0) return a;
            return a + " ｜ " + b;
        }

        /// <summary>用户数据文件读不了或所有行都坏：交互模式弹窗给出路径与原因。</summary>
        private void ShowUserDataProblemIfNeeded()
        {
            string severe = _userProvider.SevereProblem;
            if (severe == null
                && _userProvider.FileExists
                && _store.UserRowCount == 0
                && _userProvider.BadLines != null && _userProvider.BadLines.Count > 0)
            {
                int n = _userProvider.BadLines.Count;
                int shown = Math.Min(3, n);
                string[] head = new string[shown];
                for (int i = 0; i < shown; i++) head[i] = _userProvider.BadLines[i];
                severe = "用户数据文件的所有行都有问题，已全部忽略（可删掉该文件重新补录）：\n"
                    + _userProvider.FilePath + "\n"
                    + string.Join("\n", head)
                    + (n > shown ? "\n（共 " + n + " 行）" : "");
            }
            if (severe != null)
                MessageBox.Show(this, severe, "用户数据", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void CreateControls()
        {
            _lblTitle = new Label();
            _lblTitle.Text = "观澜 · 中美利率与 CPI + 深证成指";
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

            for (int si = 0; si < 5; si++)
            {
                _cards[si] = new ReadingCard();
                _cards[si].Accent = Theme.SeriesColors[si];
                _cards[si].Title = si < 4 ? DataStore.SeriesNames[si] : IndexSeries.Name;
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
            _cboPreset.SelectedIndexChanged += delegate { RefreshWindow(); UpdateCustomEnabled(); };

            _lblFrom = new Label();
            _lblFrom.Text = "自定义起";
            _lblFrom.Font = Theme.Font(10f);
            _lblFrom.ForeColor = Theme.InkBody;
            _lblFrom.AutoSize = true;
            _lblFrom.BackColor = Color.Transparent;
            _lblFrom.Enabled = false;   // 独审建议 d：预设生效时灰显，仅「自定义」可用

            _dtpFrom = new DateTimePicker();
            _dtpFrom.Format = DateTimePickerFormat.Custom;
            _dtpFrom.CustomFormat = "yyyy-MM";
            _dtpFrom.Font = Theme.Font(10f);
            _dtpFrom.MinDate = new DateTime(1990, 1, 1);
            _dtpFrom.MaxDate = new DateTime(2099, 12, 1);
            _dtpFrom.Enabled = false;   // 同上
            _dtpFrom.ValueChanged += delegate
            {
                if (!_customSyncing) _customFromTouched = true;   // 用户手动改（程序同步默认值不算）
                if (IsCustom) RefreshWindow();
            };

            _lblTo = new Label();
            _lblTo.Text = "自定义止";
            _lblTo.Font = Theme.Font(10f);
            _lblTo.ForeColor = Theme.InkBody;
            _lblTo.AutoSize = true;
            _lblTo.BackColor = Color.Transparent;
            _lblTo.Enabled = false;     // 独审建议 d：预设生效时灰显，仅「自定义」可用

            _dtpTo = new DateTimePicker();
            _dtpTo.Format = DateTimePickerFormat.Custom;
            _dtpTo.CustomFormat = "yyyy-MM";
            _dtpTo.Font = Theme.Font(10f);
            _dtpTo.MinDate = new DateTime(1990, 1, 1);
            _dtpTo.MaxDate = new DateTime(2099, 12, 1);
            _dtpTo.Enabled = false;     // 同上
            _dtpTo.ValueChanged += delegate
            {
                if (!_customSyncing) _customToTouched = true;     // 用户手动改（程序同步默认值不算）
                if (IsCustom) RefreshWindow();
            };
            // 默认起止初值跟随当前数据（原写死 2018-01 / 2026-10，收尾修订）：此刻
            // SelectedItem 尚未设置（非「自定义」），ValueChanged 不会触发 RefreshWindow
            // （_chart 也未创建），只落默认值；此后每次 RefreshAll 都会再跟随数据同步。
            SyncCustomDefaults();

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

            for (int si = 0; si < 5; si++)
            {
                int captured = si;
                _chk[si] = new CheckBox();
                _chk[si].Text = si < 4 ? DataStore.SeriesNames[si] : IndexSeries.Name;
                _chk[si].Font = Theme.Font(9f);
                _chk[si].ForeColor = Theme.SeriesColors[si];
                _chk[si].Checked = true;
                _chk[si].AutoCheck = true;
                _chk[si].CheckedChanged += delegate
                {
                    if (captured < 4) _chart.VisibleSeries[captured] = _chk[captured].Checked;
                    else _chart.IndexVisible = _chk[captured].Checked;   // §11 第五条曲线同行为
                    // 取消勾选后图例（复选框）的色字置灰，表达“当前已隐藏”；重新勾选恢复系列色
                    _chk[captured].ForeColor = _chk[captured].Checked
                        ? Theme.SeriesColors[captured]
                        : Theme.InkCaption;
                    _chart.Invalidate();
                };
            }

            // §11 S5：缩放比例（可编辑下拉）——快捷档 1/1、1/10、1/100、1/1000、
            // 1/10000，也可手输「1/N」或小数（如 1/250、0.0004）；越界夹紧到
            // [1/10000, 1]；非法输入回退上一个有效值并用旁边提示行说明（非模态）
            _lblScale = new Label();
            _lblScale.Text = "缩放比例";
            _lblScale.Font = Theme.Font(10f);
            _lblScale.ForeColor = Theme.InkBody;
            _lblScale.AutoSize = true;
            _lblScale.BackColor = Color.Transparent;

            _cboScale = new ComboBox();
            _cboScale.DropDownStyle = ComboBoxStyle.DropDown;   // 可编辑
            _cboScale.Font = Theme.Font(10f);
            foreach (string it in ScaleUtil.QuickItems) _cboScale.Items.Add(it);
            _cboScale.Text = ScaleUtil.Text(ScaleUtil.Default);
            // 用户提交（下拉选择 / 回车 / 输入失焦）→ 解析与夹紧同命令行规则。
            // §11.9 修复：SelectionChangeCommitted 读「提交项」而非编辑框文本——
            // .NET 4.8 该事件在原生组合框把点选项写回编辑框**之前**触发（事件时
            // SelectedIndex 已新、Text 仍是旧值），读 Text 会把旧值重新应用并把
            // 即将生效的新文案覆写掉（1.2.0.0 用户实测「下拉点选无效」的根因，
            // combo_probe 最小复现取证：事件时 SelIdx=2、Text 仍 1/1000，原生把
            // 1/100 写进编辑框发生在 DropDownClosed 之后）。
            _cboScale.SelectionChangeCommitted += delegate { ApplyScaleFromUi(true); };
            _cboScale.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                // §11.9 修复：列表展开时回车交给原生「提交并收起」——提交后由
                // SelectionChangeCommitted 以提交项应用；收起状态才视为提交手输
                // 文本，此时吞掉回车（不走任何默认按钮行为）。
                if (e.KeyCode == Keys.Enter && !_cboScale.DroppedDown)
                {
                    ApplyScaleFromUi(false);
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
            };
            _cboScale.Validated += delegate { ApplyScaleFromUi(false); };

            // 非模态提示行（与按钮同一行左侧，平时为空）：非法输入回退时说明
            _lblScaleHint = new Label();
            _lblScaleHint.Text = "";
            _lblScaleHint.Font = Theme.Font(9f);
            _lblScaleHint.ForeColor = Theme.Warning;
            _lblScaleHint.AutoSize = false;
            _lblScaleHint.BackColor = Color.Transparent;
            _lblScaleHint.TextAlign = ContentAlignment.MiddleLeft;

            _btnAdd = new Button();
            _btnAdd.Text = "添加数据";
            _btnAdd.Font = Theme.Font(9f);
            _btnAdd.Click += delegate { OnAddData(); };

            _btnUpdate = new Button();
            _btnUpdate.Text = "更新数据";
            _btnUpdate.Font = Theme.Font(9f);
            // 独审建议 b：主行动按钮做强调（深色底白字，与另两个白底描边按钮区分）；
            // 令牌复用系列蓝 USFF #1D4ED8（不新增设计令牌）
            _btnUpdate.FlatStyle = FlatStyle.Flat;
            _btnUpdate.BackColor = Theme.USFF;
            _btnUpdate.ForeColor = Color.White;
            _btnUpdate.FlatAppearance.BorderColor = Theme.USFF;
            _btnUpdate.FlatAppearance.BorderSize = 1;
            _btnUpdate.FlatAppearance.MouseOverBackColor = Theme.USFF;
            _btnUpdate.FlatAppearance.MouseDownBackColor = Theme.USFF;
            _btnUpdate.Click += delegate { OnUpdateData(); };

            _btnReset = new Button();
            _btnReset.Text = "恢复内置数据";
            _btnReset.Font = Theme.Font(9f);
            _btnReset.Click += delegate { OnResetData(); };

            _tip = new ToolTip();
            _tip.SetToolTip(_btnUpdate, "联网取最新公共数据快照（jsDelivr CDN，详见状态行）");
            _tip.SetToolTip(_cboScale, "深证成指的纵轴倍率：可下拉或手输 1/N、小数（范围 1/10000–1）；读数与悬停始终显示原始点位");

            // 联网更新状态行（非模态：结果/失败原因都在这里说，不弹阻塞对话框）
            _lblUpdate = new Label();
            _lblUpdate.Text = "";
            _lblUpdate.Font = Theme.Font(9f);
            _lblUpdate.ForeColor = Theme.InkCaption;
            _lblUpdate.AutoSize = false;
            _lblUpdate.BackColor = Color.Transparent;
            _lblUpdate.TextAlign = ContentAlignment.MiddleLeft;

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

            _lblFoot3 = new Label();
            _lblFoot3.Text = Foot3;
            _lblFoot3.Font = Theme.Font(9f);
            _lblFoot3.ForeColor = Theme.InkCaption;
            _lblFoot3.BackColor = Color.Transparent;

            Controls.Add(_lblTitle);
            Controls.Add(_lblSubtitle);
            for (int si = 0; si < 5; si++) Controls.Add(_cards[si]);
            Controls.Add(_lblPreset);
            Controls.Add(_cboPreset);
            Controls.Add(_lblFrom);
            Controls.Add(_dtpFrom);
            Controls.Add(_lblTo);
            Controls.Add(_dtpTo);
            Controls.Add(_lblWindow);
            Controls.Add(_lblCheck);
            for (int si = 0; si < 5; si++) Controls.Add(_chk[si]);
            Controls.Add(_lblScale);
            Controls.Add(_cboScale);
            Controls.Add(_btnAdd);
            Controls.Add(_btnUpdate);
            Controls.Add(_btnReset);
            Controls.Add(_lblScaleHint);
            Controls.Add(_lblUpdate);
            Controls.Add(_chart);
            Controls.Add(_lblFoot1);
            Controls.Add(_lblFoot2);
            Controls.Add(_lblFoot3);
        }

        private bool IsCustom
        {
            get { return object.Equals(_cboPreset.SelectedItem, "自定义"); }
        }

        /// <summary>独审建议 d：预设 ≠「自定义」时灰显「自定义起/止」（不可编辑），
        /// 选「自定义」即启用——默认值不再以可编辑形态示人，避免误读。</summary>
        private void UpdateCustomEnabled()
        {
            bool custom = IsCustom;
            _dtpFrom.Enabled = custom;
            _dtpTo.Enabled = custom;
            _lblFrom.Enabled = custom;
            _lblTo.Enabled = custom;
        }

        // 自定义起止默认值的上下界（与两个 DateTimePicker 的 MinDate/MaxDate 取值一致）
        private static readonly int CustomMinKey = MonthUtil.Key(1990, 1);
        private static readonly int CustomMaxKey = MonthUtil.Key(2099, 12);

        /// <summary>「自定义起/止」默认值跟随当前生效数据（收尾修订：原写死 2018-01 /
        /// 2026-10，在线数据前进后会一直落后）：止 = 当前数据的最后一个月（
        /// DataStore.LastDataKey，与副标题/各预设同口径）；起 = 止往前 119 个月，即与
        /// 「近10年」预设同口径的十年窗口——默认自定义视图即近 10 年，且随数据前移。
        /// 两侧都夹在 MinDate/MaxDate（1990-01 ~ 2099-12）之间：即使补录了界外月份
        /// （如手写 user_data.csv 出现 2100-01），赋值也不会抛 ArgumentOutOfRangeException。
        /// 已被设定过的一侧（用户手动改、或 --from/--to 显式给出）不再改动——数据
        /// 更新不应重置用户的选择。</summary>
        private void SyncCustomDefaults()
        {
            int last = _store.LastDataKey;
            int toKey = Math.Max(CustomMinKey, Math.Min(last, CustomMaxKey));
            int fromKey = Math.Max(CustomMinKey, Math.Min(toKey - 119, CustomMaxKey));
            _customSyncing = true;
            try
            {
                if (!_customFromTouched)
                    _dtpFrom.Value = new DateTime(MonthUtil.Year(fromKey), MonthUtil.Month(fromKey), 1);
                if (!_customToTouched)
                    _dtpTo.Value = new DateTime(MonthUtil.Year(toKey), MonthUtil.Month(toKey), 1);
            }
            finally { _customSyncing = false; }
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

            // §11：五张卡一行（宽度重算；窗口默认尺寸不变）
            float cardW = (W - 2 * pad - 4 * gap) / 5f;
            float cardH = 78f * s;
            for (int si = 0; si < 5; si++)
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

            // 显隐行：五个复选框 + 缩放比例（§11 工具行）。复选框从 172 收窄到 166
            // （文案最长的「美国联邦基金利率」约 124px，仍富余）；「缩放比例」标签
            // 用固定步进 66f*s（同「自定义起/止」的既有写法——AutoSize 标签在
            // --dpi 强制/真实 DPI 不一致时实测宽度不可作布局依据）；行高按可编辑
            // 下拉的自动高度（约 31px，随字体 DPI）留足 36，避免与下一行按钮叠压。
            x = pad;
            _lblCheck.Location = new Point((int)x, (int)(y + 3f * s));
            x += 64f * s;
            for (int si = 0; si < 5; si++)
            {
                _chk[si].SetBounds((int)x, (int)y, (int)(166f * s), (int)(24f * s));
                x += 168f * s;
            }
            x += 14f * s;
            _lblScale.Location = new Point((int)x, (int)(y + 5f * s));
            x += 66f * s;
            _cboScale.SetBounds((int)x, (int)y, (int)(78f * s), (int)(26f * s));
            y += 36f * s;

            // 按钮行（自显隐行换行而来）+ 缩放比例非模态提示（左，平时为空）
            float bwAdd = 92f * s, bwUpd = 92f * s, bwRst = 112f * s;
            float bx = W - pad - (bwAdd + bwUpd + bwRst + 2 * 8f * s);
            _btnAdd.SetBounds((int)bx, (int)y, (int)bwAdd, (int)(28f * s));
            _btnUpdate.SetBounds((int)(bx + bwAdd + 8f * s), (int)y, (int)bwUpd, (int)(28f * s));
            _btnReset.SetBounds((int)(bx + bwAdd + bwUpd + 16f * s), (int)y, (int)bwRst, (int)(28f * s));
            _lblScaleHint.SetBounds((int)pad, (int)(y + 4f * s),
                (int)Math.Max(0f, bx - 8f * s - pad), (int)(18f * s));
            y += 32f * s;

            // 联网更新状态行（位于按钮行与图表之间，独占一整行：非模态状态文字）
            _lblUpdate.SetBounds((int)pad, (int)(y + 1f * s), (int)(W - 2 * pad), (int)(16f * s));
            y += 21f * s;

            // §11：脚注三行（原两行 + 指数口径与来源），图表相应让出 21px
            float footH = 63f * s;
            int chartH = (int)(H - y - footH - 6f * s);
            if (chartH < (int)(60f * s)) chartH = (int)(60f * s);
            _chart.SetBounds((int)pad, (int)y, (int)(W - 2 * pad), chartH);

            _lblFoot1.SetBounds((int)pad, (int)(H - 53f * s), (int)(W - 2 * pad), (int)(16f * s));
            _lblFoot2.SetBounds((int)pad, (int)(H - 36f * s), (int)(W - 2 * pad), (int)(16f * s));
            _lblFoot3.SetBounds((int)pad, (int)(H - 19f * s), (int)(W - 2 * pad), (int)(16f * s));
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
            // §11：第五张读数卡「深证成指」——值显示原始点位（千分位、2 位小数），
            // 下行显示最新交易日；序列未加载（资源缺失/校验失败）时显示「—」
            if (_index.Loaded)
            {
                int li = _index.Count - 1;
                _cards[4].Title = IndexSeries.Name;
                _cards[4].ValueText = ValueText.IndexPoints(_index.Closes[li]);
                _cards[4].MonthText = "最新 " + IndexSeries.DateText(_index.Dates[li]);
            }
            else
            {
                _cards[4].Title = IndexSeries.Name;
                _cards[4].ValueText = "—";
                _cards[4].MonthText = "（暂无数据）";
            }
            _cards[4].Invalidate();
            _lblSubtitle.Text = string.Format(CultureInfo.InvariantCulture,
                "月度 · {0} 至 {1} · 添加数据后曲线自动延伸",
                MonthUtil.Text(_store.FirstKey), MonthUtil.Text(_store.LastDataKey));
            // §11 A9：脚注第三行尾部动态带「深证成指数据截至某日（联网更新 或 内置）」
            // ——用户随时能看到指数数据的新旧与来源（布局见 LayoutAll 的 foot3 矩形，
            // 文字加长后仍须在最小窗口宽度内放下：自测有像素与测宽双重断言）
            _lblFoot3.Text = Foot3 + IndexAsOfSuffix();
            _dtpTo.MaxDate = new DateTime(2099, 12, 1);
            SyncCustomDefaults();   // 数据变化后默认起止跟随（已被设定过的一侧不动）
            RefreshWindow();
        }

        /// <summary>§11 A9：脚注第三行的动态后缀——「数据截至 yyyy-MM-dd（联网更新
        /// 或 内置）。」；序列未加载（资源缺失/校验失败）时为空串（降级不添乱）。</summary>
        private string IndexAsOfSuffix()
        {
            if (_index == null || !_index.Loaded || _index.Count == 0) return "";
            return " 数据截至 " + IndexSeries.DateText(_index.Dates[_index.Count - 1])
                + "（" + (_indexFromDownload ? "联网更新" : "内置") + "）。";
        }

        /// <summary>窗口口径同工作簿：预设=最新月往回 11/35/59/119 个月或 2000-01；自定义=起止年月。
        /// 标签文字显示实际可见的月份（初始=逻辑窗口，缩放/平移后跟随视图）。</summary>
        private void RefreshWindow()
        {
            int sKey, eKey;
            int sIdx, eIdx;
            ComputeWindow(out sKey, out eKey, out sIdx, out eIdx);
            _chart.SetWindow(sIdx, eIdx);
            UpdateWindowLabel();
        }

        private void UpdateWindowLabel()
        {
            _windowText = _chart.VisibleMonthText;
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
            // §11 期间实测（2026-12-07）：--screenshot 显示离屏窗口时，Explorer 会为
            // 其任务栏按钮解析程序名并写 HKCU MuiCache（...观澜.exe.FriendlyAppName，
            // 由系统写、非程序写）——E1-7「无污染」曾因此环境性变红（HEAD 的原版
            // exe 同样触发）。无头截图窗口本就不该出现在任务栏：不建任务栏按钮即
            // 不触发该解析；交互模式不受影响（照常有任务栏按钮与图标）。
            ShowInTaskbar = false;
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
                    // 独审 Minor：显式 --from 一律直接计为「已设定」，不依赖 ValueChanged
                    // ——该事件只在值实际变化时触发，恰等于当时默认值时不来，
                    // 该侧会被同会话内数据刷新后的默认值跟随移走。
                    _customFromTouched = true;
                }
                if (o.To != null)
                {
                    int k = MonthUtil.KeyOf(o.To);
                    _dtpTo.Value = new DateTime(MonthUtil.Year(k), MonthUtil.Month(k), 1);
                    _customToTouched = true;   // 同上（显式 --to）
                }
            }
            _cboPreset.SelectedItem = preset;
            for (int si = 0; si < 4; si++)
            {
                if (o.Hidden.Contains(DataStore.SeriesNames[si]))
                    _chk[si].Checked = false;
            }
            // §11：指数三项命令行设置（无头/测试用）。--index-scale 的解析与夹紧
            // 规则同 UI（ScaleUtil）；显式给出且合法时按 --add 的语义落盘记住；
            // 非法输入（如 abc）不改动当前值（保持默认或设置文件里的值）
            if (o.IndexHidden) _chk[4].Checked = false;
            if (o.IndexDate != null)
                _indexQueryDate = IndexSeries.ParseDateInt(o.IndexDate);
            if (o.IndexScaleText != null)
            {
                double k;
                if (ScaleUtil.TryParse(o.IndexScaleText, out k))
                    SetIndexScale(ScaleUtil.Clamp(k), true);
            }
            if (o.Hover != null)
            {
                _intendedHover = _store.IndexOfKey(MonthUtil.KeyOf(o.Hover));
                _chart.HoverIndex = _intendedHover;
            }
            RefreshAll();
            // --zoom / --pan（独审修订：缩放与平移可命令行驱动，与滚轮/拖动同一批方法；
            // 无头模式先确保绘图区矩形已按布局尺寸算好，像素换算才有依据）
            if (o.ZoomFactor > 0.0 || o.PanPixels != 0)
            {
                _chart.EnsurePlotRect(MeasureGraphics());
                if (o.ZoomFactor > 0.0) _chart.ZoomAtCenter(o.ZoomFactor);
                if (o.PanPixels != 0) _chart.PanByPixels(o.PanPixels);
                UpdateWindowLabel();
            }
        }

        /// <summary>应用缩放比例（§11 S5）：图表即时重绘 + 下拉回显规范化文案；
        /// persist=true 时记入 <数据目录>\ui_settings.txt（界面提交与 --index-scale 共用，
        /// 与 --add 的 CLI 持久化同语义；无头 dump 不经此路径、不写文件）。</summary>
        private void SetIndexScale(double k, bool persist)
        {
            _chart.IndexScale = k;
            _cboScale.Text = ScaleUtil.Text(k);
            _lblScaleHint.Text = "";
            if (persist) SaveScaleSetting(k);
        }

        /// <summary>用户提交（下拉选择 / 回车 / 输入失焦）：解析 → 夹紧 → 应用并记住。
        /// 非法输入回退上一个有效值，并在按钮行的非模态提示行说明（不弹模态框）。
        /// fromSelection=true 为下拉点选提交：此刻 Text 仍是旧值（见 CreateControls
        /// 里 §11.9 的注释），须读提交项文字；false（回车 / 失焦）读编辑框文本。</summary>
        private void ApplyScaleFromUi(bool fromSelection)
        {
            string input = _cboScale.Text;
            if (fromSelection && _cboScale.SelectedIndex >= 0)
            {
                string committed = _cboScale.GetItemText(_cboScale.SelectedItem);
                if (committed != null && committed.Length > 0) input = committed;
            }
            double k;
            if (ScaleUtil.TryParse(input, out k))
            {
                SetIndexScale(ScaleUtil.Clamp(k), true);
                return;
            }
            double prev = _chart.IndexScale;
            _cboScale.Text = ScaleUtil.Text(prev);
            string shown = input == null ? "" : input.Trim();
            if (shown.Length > 16) shown = shown.Substring(0, 16) + "…";
            _lblScaleHint.Text = "缩放比例无法识别（" + shown + "），已回退 ×"
                + ScaleUtil.Text(prev) + "；可输 1/N 或小数，范围 1/10000–1";
        }

        // §11 S5：记住的缩放比例——<数据目录>\ui_settings.txt（单行 index_scale=…；
        // 读失败/坏值一律用默认 1/1000，不影响启动；读取不创建目录）
        private const string SettingsFile = "ui_settings.txt";

        private void SaveScaleSetting(double k)
        {
            string path = Path.Combine(_dataDir, SettingsFile);
            try
            {
                Directory.CreateDirectory(_dataDir);
                // 无 BOM 的 UTF-8：单行 ASCII 文本，读回/比对最简单（编码器默认带 BOM）
                File.WriteAllText(path, "index_scale=" + ScaleUtil.Text(k) + "\r\n", new UTF8Encoding(false));
            }
            catch (Exception ex)
            {
                // M3（§11.7 独审遗留）：写不进（目录建不出来/只读/被占用）不再静默——
                // 用现有缩放提示行说明没能记住（非模态，警示色），内存值继续生效；
                // 完整路径与系统原因进提示与 --dump-state 的 scale_hint 供定位
                _lblScaleHint.Text = "缩放比例未能记住（本次设置仍生效；写不进 " + path
                    + "：" + ex.GetType().Name + "）";
            }
        }

        private double? LoadScaleSetting()
        {
            try
            {
                string path = Path.Combine(_dataDir, SettingsFile);
                if (!File.Exists(path)) return null;
                string[] lines = File.ReadAllLines(path);
                foreach (string line in lines)
                {
                    string t = line == null ? "" : line.Trim();
                    if (!t.StartsWith("index_scale=", StringComparison.Ordinal)) continue;
                    double k;
                    if (ScaleUtil.TryParse(t.Substring(12), out k)) return ScaleUtil.Clamp(k);
                    return null;   // 坏值：忽略，用默认
                }
            }
            catch (Exception) { }
            return null;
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
            if (_updating)
            {
                MessageBox.Show(this, "正在联网更新，请等它结束再恢复内置数据。", "恢复内置数据",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            // 独审 I-1①：名实相符——清补录 + 删除联网快照 + 数据真正回退内置。
            // 之后仍可随时点「更新数据」重新联网（本次会话的启动自动检查已过，
            // 不会再自动取回）。
            DialogResult r = MessageBox.Show(this,
                "将清空全部用户补录行、删除已下载的联网快照，数据恢复为程序内置版本。\n（不影响之后再点「更新数据」重新联网取最新。）继续？",
                "恢复内置数据", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (r == DialogResult.Yes)
            {
                _store.ClearUserRows();
                _online.DiscardSnapshot();   // §11 A8：连带删除指数两件套与临时残留
                _store.ClearOnline();
                // §11 A8：指数同时恢复为内置（与四条曲线语义一致；之后再点
                // 「更新数据」能重新取回）
                _index = _indexBuiltin;
                _indexFromDownload = false;
                _chart.Index = _indexBuiltin;
                RefreshAll();
                _lblUpdate.Text = "已恢复内置数据（联网快照已删除；点「更新数据」可重新联网取最新）";
                _updateStatusWarn = false;
                _lblUpdate.ForeColor = StatusColor(false);
                UpdateStatusTip();   // 独审 M-1：DiscardSnapshot 已清 LastErrorDetail，同步刷新悬停，不残留上次「落盘失败」详情
            }
        }

        /// <summary>状态行颜色（独审建议 c）：失败/降级类用警示色，成功/正常态保持灰。</summary>
        private static Color StatusColor(bool warn)
        {
            return warn ? Theme.Warning : Theme.InkCaption;
        }

        /// <summary>§8 C2 / §11 A6：状态行悬停提示——联网更新「落盘失败」时给出可定位
        /// 详情（数据目录完整路径 + 系统原因，U4 ①）；月度（update_detail）与指数
        /// （index.update_detail）两部分都有失败时用「 ｜ 」连接同屏。无此类失败时
        /// 清除提示，不残留上次的。文案本体仍在状态行（一行人话）；完整路径太长，
        /// 悬停与 --dump-state 才展开。</summary>
        private void UpdateStatusTip()
        {
            string detail = _online.LastErrorDetail;
            string szDetail = _online.SzLastErrorDetail;
            bool hasMonthly = detail != null && detail.Length > 0;
            bool hasSz = szDetail != null && szDetail.Length > 0;
            string combined;
            if (hasMonthly && hasSz) combined = detail + " ｜ " + szDetail;
            else if (hasSz) combined = szDetail;
            else combined = detail;
            if (combined != null && combined.Length > 0) _tip.SetToolTip(_lblUpdate, combined);
            else _tip.SetToolTip(_lblUpdate, "");
        }

        /// <summary>联网更新（「更新数据」按钮与启动自动检查共用）：后台线程取数，
        /// 完成后回 UI 线程合并刷新。取数期间按钮禁用并显示「正在更新…」；
        /// 结果写状态行（成功：数据截至月份/快照生成时间/来源；失败：一句人话加重试
        /// 提示，按 S4 区分原因，警示色），不弹阻塞对话框。失败不改变任何数据。</summary>
        private void OnUpdateData()
        {
            if (_updating) return;
            _updating = true;
            _btnUpdate.Enabled = false;
            _btnUpdate.Text = "正在更新…";
            _lblUpdate.ForeColor = StatusColor(false);
            _lblUpdate.Text = "正在更新…（后台进行，可继续查看图表）";
            System.Threading.Thread worker = new System.Threading.Thread(delegate()
            {
                string msg;
                bool ok = _online.FetchLatest(out msg);
                try
                {
                    BeginInvoke((MethodInvoker)delegate
                    {
                        _updating = false;
                        _btnUpdate.Enabled = true;
                        _btnUpdate.Text = "更新数据";
                        if (ok)
                        {
                            // 快照可用（含“已是最新”）→ 重新合并：内置 → 联网 → 用户补录
                            _store.UpdateOnline(_online.GetRows());
                        }
                        // §11 A8：指数部分独立采纳（A3：月度失败不影响它）——本轮校验
                        // 通过并落盘后 SzSeries 即新序列，整对象替换（第五张读数卡、
                        // 曲线、悬停立即用新序列；主窗体的生效守门与启动同一规则）。
                        IndexSeries szNow = _online.SzSeries;
                        bool indexChanged = false;
                        if (szNow != null && szNow.Loaded
                            && (!ReferenceEquals(szNow, _index))
                            && (!_indexBuiltin.Loaded
                                || szNow.Dates[szNow.Count - 1] >= _indexBuiltin.Dates[_indexBuiltin.Count - 1]))
                        {
                            _index = szNow;
                            _indexFromDownload = true;
                            _chart.Index = szNow;
                            indexChanged = true;
                        }
                        if (ok || indexChanged) RefreshAll();
                        // 更新结果与用户数据问题（若有）同屏呈现，互不顶掉；
                        // 警示色：月度失败或指数部分失败类（SzStatusWarn；缺文件 A5 /
                        // ok=false A4 不警示）
                        _updateStatusWarn = !ok || _online.SzStatusWarn;
                        _lblUpdate.ForeColor = StatusColor(_updateStatusWarn);
                        _lblUpdate.Text = CombineStatus(CombineStatus(CombineStatus(
                            _online.LocalCorruptReason != null
                                ? "本地快照已损坏（" + _online.LocalCorruptReason + "），已改用内置数据"
                                : null,
                            _online.SzLocalCorruptReason != null
                                ? "本地指数数据不可用（" + _online.SzLocalCorruptReason + "），已改用内置数据"
                                : null),
                            UserNote()), msg);
                        UpdateStatusTip();   // §8 C2：落盘失败详情可悬停查看（U4 ①）
                    });
                }
                catch (ObjectDisposedException) { }
                catch (InvalidOperationException) { }   // 窗口已关闭：结果已在落盘文件里
            });
            worker.IsBackground = true;
            worker.Start();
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
            AppendRect(b, "title", AutoRect(_lblTitle));
            AppendRect(b, "subtitle", AutoRect(_lblSubtitle));
            for (int si = 0; si < 5; si++) AppendRect(b, "card" + si, _cards[si].Bounds);
            AppendRect(b, "preset_label", AutoRect(_lblPreset));
            AppendRect(b, "preset_combo", _cboPreset.Bounds);
            AppendRect(b, "from_label", AutoRect(_lblFrom));
            AppendRect(b, "from_picker", _dtpFrom.Bounds);
            AppendRect(b, "to_label", AutoRect(_lblTo));
            AppendRect(b, "to_picker", _dtpTo.Bounds);
            AppendRect(b, "window_label", AutoRectWindow());
            AppendRect(b, "check_label", AutoRect(_lblCheck));
            for (int si = 0; si < 5; si++) AppendRect(b, "chk" + si, AutoRect(_chk[si]));
            AppendRect(b, "scale_label", AutoRect(_lblScale));          // §11
            AppendRect(b, "scale_combo", _cboScale.Bounds);             // §11
            AppendRect(b, "btn_add", _btnAdd.Bounds);
            AppendRect(b, "btn_update", _btnUpdate.Bounds);
            AppendRect(b, "btn_reset", _btnReset.Bounds);
            AppendRect(b, "scale_hint", _lblScaleHint.Bounds);          // §11（非模态提示行）
            AppendRect(b, "update_status", _lblUpdate.Bounds);
            AppendRect(b, "chart", _chart.Bounds);
            AppendRect(b, "foot1", _lblFoot1.Bounds);
            AppendRect(b, "foot2", _lblFoot2.Bounds);
            AppendRect(b, "foot3", _lblFoot3.Bounds);

            // 测量用 Graphics：--dpi 强制时按该分辨率测量（与布局同比例）；不释放
            Graphics g = MeasureGraphics();
            {
                float s = g.DpiX / 96f;
                using (Font fName = Theme.FontBold(10f))
                using (Font fValue = Theme.FontBold(15f))
                using (Font fMonth = Theme.Font(9f))
                {
                    for (int si = 0; si < 5; si++)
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
                    // §11 A9：脚注第三行文字的实测矩形（fMonth 与 foot3 同为 9pt 常规体）——
                    // 供自测断言「截至某日（来源）」后缀加长后仍在脚注矩形（乃至最小窗口
                    // 宽度下的脚注矩形）内，不溢出
                    SizeF foot3sz = g.MeasureString(_lblFoot3.Text, fMonth);
                    AppendRect(b, "foot3_text", new Rectangle(
                        _lblFoot3.Bounds.X, _lblFoot3.Bounds.Y, (int)foot3sz.Width, (int)foot3sz.Height));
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

        /// <summary>--dpi 模拟下，AutoSize 控件（各文字标签）的实际尺寸按本机真实 DPI
        /// 渲染；报告几何时按 强制DPI/真实DPI 换算，得到“真实跑在该 DPI 机器上”的尺寸。
        /// 定宽控件（复选框/按钮/下拉等）布局本来就按强制 DPI 缩放，不换算。</summary>
        private Rectangle AutoRect(Control c)
        {
            Rectangle r = c.Bounds;
            if (_forcedDpi > 0 && _realDpi > 0 && c.AutoSize)
            {
                float ratio = _dpi / _realDpi;
                r.Width = (int)Math.Round(r.Width * ratio);
                r.Height = (int)Math.Round(r.Height * ratio);
            }
            return r;
        }

        /// <summary>「当前窗口」右锚标签：换算后按右锚重算 X。</summary>
        private Rectangle AutoRectWindow()
        {
            Rectangle r = AutoRect(_lblWindow);
            if (_forcedDpi > 0)
                r.X = ClientSize.Width - (int)(16f * _sc) - r.Width;
            return r;
        }

        /// <summary>dump-state 的 online 节：最近一次更新状态（分类 + 原文）、已采纳
        /// 快照的 last_month / generated_at / source_commit / 来源取数状态、落盘文件在否。</summary>
        private string BuildOnlineJson()
        {
            StringBuilder b = new StringBuilder(512);
            b.Append("{");
            b.Append("\"status_kind\": ").Append(_online.LastStatusKind == null ? "null" : Json.Q(_online.LastStatusKind));
            b.Append(", \"status\": ").Append(_online.LastStatus == null ? "null" : Json.Q(_online.LastStatus));
            b.Append(", \"rows\": ").Append(_online.GetRows().Count);
            OnlineMeta m = _online.Meta;
            if (m != null)
            {
                b.Append(", \"last_month\": ").Append(Json.Q(m.LastMonth));
                b.Append(", \"generated_at\": ").Append(Json.Q(m.GeneratedAt));
                b.Append(", \"source_commit\": ").Append(Json.Q(m.SourceCommit));
                b.Append(", \"cn_ok\": ").Append(m.CnOk ? "true" : "false");
                b.Append(", \"us_ok\": ").Append(m.UsOk ? "true" : "false");
            }
            else
            {
                b.Append(", \"last_month\": null, \"generated_at\": null, \"source_commit\": null, \"cn_ok\": null, \"us_ok\": null");
            }
            b.Append(", \"data_file\": ").Append(File.Exists(_online.DataFilePath) ? "true" : "false");
            b.Append(", \"meta_file\": ").Append(File.Exists(_online.MetaFilePath) ? "true" : "false");
            b.Append(", \"discarded\": ").Append(_online.Discarded ? "true" : "false");
            b.Append(", \"local_corrupt\": ").Append(_online.LocalCorruptReason == null ? "null" : Json.Q(_online.LocalCorruptReason));
            b.Append("}");
            return b.ToString();
        }

        /// <summary>dump-state 的 user_data 节：逐行问题、文件级读取失败、严重性
        /// （读不了/全坏 → 交互模式弹窗）。</summary>
        private string BuildUserDataJson()
        {
            StringBuilder b = new StringBuilder(256);
            b.Append("{");
            b.Append("\"file_exists\": ").Append(_userProvider.FileExists ? "true" : "false");
            b.Append(", \"rows\": ").Append(_store.UserRowCount);
            List<string> bad = _userProvider.BadLines;
            b.Append(", \"bad_lines\": [");
            if (bad != null)
            {
                for (int i = 0; i < bad.Count; i++)
                {
                    if (i > 0) b.Append(", ");
                    b.Append(Json.Q(bad[i]));
                }
            }
            b.Append("]");
            b.Append(", \"read_error\": ").Append(_userProvider.ReadError == null ? "null" : Json.Q(_userProvider.ReadError));
            bool severe = _userProvider.SevereProblem != null
                || (_userProvider.FileExists && _store.UserRowCount == 0
                    && bad != null && bad.Count > 0);
            b.Append(", \"severe\": ").Append(severe ? "true" : "false");
            b.Append(", \"note\": ").Append(Json.Q(UserNote()));
            b.Append("}");
            return b.ToString();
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

        /// <summary>dump-state 的 form_icon 节（§10 W2）：窗体图标 this.Icon 的
        /// 运行时读回。sha16 = Icon.Save 回写字节的 sha256 前 16 位十六进制——
        /// 流构造的 Icon 回写即原始 ICO 全部字节，与 app/观澜.ico 逐字节相同；
        /// size = Icon 标称尺寸（本机 96dpi 下为 32x32）。未赋值/资源缺失回退
        /// 默认图标时回写字节必不同，tests/exe_selftest.py E1-15 据此发现回退。
        /// 注意不能用 Icon.ToBitmap 取像素：.NET 4.8 上全 PNG 帧 ICO 的 ToBitmap
        /// 像素错乱（实测 1024 点全错、alpha 几乎全满），而 HICON 本身逐像素
        /// 正确（GetIconInfo+GetDIBits 实测全等）——标题栏渲染走 HICON 不受影响，
        /// 像素级证据由 WM_GETICON+GetDIBits 取证（窗口自测报告）。</summary>
        private string BuildFormIconJson()
        {
            try
            {
                StringBuilder b = new StringBuilder(96);
                b.Append("{\"size\": \"").Append(Icon.Width).Append("x").Append(Icon.Height).Append("\"");
                using (MemoryStream ms = new MemoryStream())
                {
                    Icon.Save(ms);
                    b.Append(", \"bytes\": ").Append(ms.Length);
                    byte[] h;
                    using (System.Security.Cryptography.SHA256 sha =
                        System.Security.Cryptography.SHA256.Create())
                    {
                        h = sha.ComputeHash(ms.ToArray());
                    }
                    StringBuilder hx = new StringBuilder(16);
                    for (int i = 0; i < 8; i++) hx.Append(h[i].ToString("x2"));
                    b.Append(", \"sha16\": \"").Append(hx).Append("\"");
                }
                b.Append("}");
                return b.ToString();
            }
            catch (Exception)
            {
                return "{\"size\": null, \"bytes\": 0, \"sha16\": null}";
            }
        }

        /// <summary>--dump-state 的 index 节（§11）：当前生效日线的行数/首末日期/末日
        /// 收盘/CSV 整文件 sha256（第 2 轮·独审专项裁决：一律描述当前生效序列——
        /// 已下载生效时为下载字节的 sha；X1「内置资源与仓库基准同一」的证据另在
        /// builtin_csv_sha256）、加载失败原因（正常 null）、显隐、缩放比例（数值 +
        /// 规范化文案 + 图例文字）、读数卡文案，以及 --index-date 的查询结果（该日
        /// 或其最近交易日的收盘与曲线像素位置）。§11 第 3 段新增（A12）：source
        /// （内置 或 已下载）、downloaded（已下载两件套的存在性与启动校验结果/
        /// 原因）、update_status / update_status_kind / update_detail（指数部分最近
        /// 一次联网更新的结果与可定位原因——供测试断言）。
        /// 像素换算与真实绘制共用 EnsurePlotRect + EnsureYRange + XOf/YOf。</summary>
        private string BuildIndexJson()
        {
            StringBuilder b = new StringBuilder(320);
            b.Append("{");
            b.Append("\"rows\": ").Append(_index.Count);
            if (_index.Count > 0)
            {
                b.Append(", \"first_date\": ").Append(Json.Q(IndexSeries.DateText(_index.Dates[0])));
                b.Append(", \"last_date\": ").Append(Json.Q(IndexSeries.DateText(_index.Dates[_index.Count - 1])));
                b.Append(", \"last_close\": ").Append(_index.Closes[_index.Count - 1]
                    .ToString("R", CultureInfo.InvariantCulture));
            }
            else
            {
                b.Append(", \"first_date\": null, \"last_date\": null, \"last_close\": null");
            }
            // 第 2 轮（独审专项裁决）：csv_sha256 一律描述**当前生效序列**的 CSV 字节
            // sha256（已下载生效时为下载字节的 sha，启动读盘与更新采纳两处都在
            // provider 侧计算）；「内置资源与仓库基准文件同一」（X1）的证据另放在
            // 名称无歧义的 builtin_csv_sha256——此前两者混用一个字段，已下载生效时
            // 仍报内置 sha，交叉核对会误判「下载件与 sha 不符」。
            string effSha = _indexFromDownload ? _online.SzCsvSha256 : _indexBuiltin.CsvSha256;
            b.Append(", \"csv_sha256\": ").Append(effSha == null ? "null" : Json.Q(effSha));
            b.Append(", \"builtin_csv_sha256\": ").Append(_indexBuiltin.CsvSha256 == null ? "null" : Json.Q(_indexBuiltin.CsvSha256));
            b.Append(", \"error\": ").Append(_index.Error == null ? "null" : Json.Q(_index.Error));
            // §11 第 3 段（A12）——来源与已下载文件的校验情况
            b.Append(", \"source\": ").Append(Json.Q(_indexFromDownload ? "已下载" : "内置"));
            b.Append(", \"downloaded\": {\"exists\": ").Append(_online.SzFileExists ? "true" : "false");
            b.Append(", \"valid\": ").Append(!_online.SzFileExists
                ? "null" : (_online.SzLocalCorruptReason == null ? "true" : "false"));
            b.Append(", \"reason\": ").Append(_online.SzLocalCorruptReason == null
                ? "null" : Json.Q(_online.SzLocalCorruptReason));
            b.Append("}");
            // §11 第 3 段（A12）——指数部分最近一次联网更新的结果与原因
            b.Append(", \"update_status\": ").Append(_online.SzLastStatus == null ? "null" : Json.Q(_online.SzLastStatus));
            b.Append(", \"update_status_kind\": ").Append(_online.SzLastStatusKind == null ? "null" : Json.Q(_online.SzLastStatusKind));
            b.Append(", \"update_detail\": ").Append(_online.SzLastErrorDetail == null ? "null" : Json.Q(_online.SzLastErrorDetail));
            b.Append(", \"visible\": ").Append(_chart.IndexVisible ? "true" : "false");
            b.Append(", \"scale\": ").Append(_chart.IndexScale.ToString("R", CultureInfo.InvariantCulture));
            b.Append(", \"scale_text\": ").Append(Json.Q(ScaleUtil.Text(_chart.IndexScale)));
            b.Append(", \"legend_text\": ")
              .Append(_index.Loaded ? Json.Q(ScaleUtil.LegendText(_chart.IndexScale)) : "null");
            b.Append(", \"card_value_text\": ").Append(Json.Q(_cards[4].ValueText));
            b.Append(", \"card_date_text\": ").Append(Json.Q(_cards[4].MonthText));
            // --index-date 查询：该日或其最近交易日的收盘 + 曲线像素位置（X2 像素断言依据）
            if (_indexQueryDate >= 0 && _index.Loaded)
            {
                int j = _index.IndexOnOrBefore(_indexQueryDate);
                if (j >= 0)
                {
                    float px, py;
                    bool ok = _chart.TryGetIndexPointPixel(_indexQueryDate, out px, out py);
                    b.Append(", \"queried\": {\"date\": ").Append(Json.Q(IndexSeries.DateText(_index.Dates[j])));
                    b.Append(", \"close\": ").Append(_index.Closes[j]
                        .ToString("R", CultureInfo.InvariantCulture));
                    b.Append(", \"x_pixel\": ").Append(ok ? px.ToString("0.##", CultureInfo.InvariantCulture) : "null");
                    b.Append(", \"y_pixel\": ").Append(ok ? py.ToString("0.##", CultureInfo.InvariantCulture) : "null");
                    b.Append("}");
                }
                else
                {
                    b.Append(", \"queried\": {\"date\": null, \"close\": null, \"x_pixel\": null, \"y_pixel\": null}");
                }
            }
            else
            {
                b.Append(", \"queried\": null");
            }
            b.Append("}");
            return b.ToString();
        }

        /// <summary>--dump-state 输出（stdout, UTF-8）：供 tests/exe_selftest.py 断言。</summary>
        public string BuildDumpState()
        {
            StringBuilder b = new StringBuilder(96 * 1024);
            b.Append("{\n");
            b.Append("  \"exe\": \"观澜 1.2.1（第3段·深证成指）\",\n");
            // 独审（测试覆盖缺口2）：窗体标题/界面标题的运行时读数——window_text 是区间串
            // （如「近5年」），不是窗体 Text；dist 与源码脱节时源码文本断言抓不到。
            // 纯新增调试输出字段，不改界面行为/数据格式/版本号。
            b.Append("  \"form_title\": ").Append(Json.Q(Text)).Append(",\n");
            b.Append("  \"ui_title\": ").Append(Json.Q(_lblTitle.Text)).Append(",\n");
            // §10 W2：窗体图标运行时读回（指纹供 E1-15 断言，见 BuildFormIconJson）
            b.Append("  \"form_icon\": ").Append(BuildFormIconJson()).Append(",\n");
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
            b.Append("  \"online\": ").Append(BuildOnlineJson()).Append(",\n");
            b.Append("  \"update_status\": ").Append(Json.Q(_lblUpdate.Text)).Append(",\n");
            b.Append("  \"update_status_color\": ").Append(_updateStatusWarn ? "\"warn\"" : "\"normal\"").Append(",\n");
            // §8 C2：落盘失败的可定位详情（数据目录完整路径 + 系统原因），无失败为空串。
            // update_tooltip 是状态行悬停提示的运行时读回（U4 ① 的可断言形式），与
            // update_detail 同源（UpdateStatusTip 用同一 LastErrorDetail 赋值）。
            b.Append("  \"update_detail\": ").Append(Json.Q(_online.LastErrorDetail == null ? "" : _online.LastErrorDetail)).Append(",\n");
            b.Append("  \"update_tooltip\": ").Append(Json.Q(_tip.GetToolTip(_lblUpdate))).Append(",\n");
            // M3（§11.7 独审遗留）：缩放提示行的运行时读回——ui_settings.txt 写不进时
            // 的「未能记住」非模态提示（平时为空串），供自测断言
            b.Append("  \"scale_hint\": ").Append(Json.Q(_lblScaleHint.Text)).Append(",\n");
            b.Append("  \"custom_range_enabled\": ").Append(_dtpFrom.Enabled ? "true" : "false").Append(",\n");
            // 独审 Minor：「自定义起/止」已设定标志——显式 --from/--to 恰等于默认值时
            // ValueChanged 不触发（值未变化），是否置位只能从这里观察（测试断言用）
            b.Append("  \"custom_from_touched\": ").Append(_customFromTouched ? "true" : "false").Append(",\n");
            b.Append("  \"custom_to_touched\": ").Append(_customToTouched ? "true" : "false").Append(",\n");
            // §11：index 节。像素换算前先按当前布局尺寸算好绘图区矩形与纵轴范围
            // （与 --zoom/--pan 同一 EnsurePlotRect 路径；EnsureYRange 与绘制共用）
            _chart.EnsurePlotRect(MeasureGraphics());
            _chart.EnsureYRange();
            b.Append("  \"index\": ").Append(BuildIndexJson()).Append(",\n");
            // §11：最近一次完整 OnPaint 的耗时（--screenshot + --dump-state 组合运行后
            // 有值；纯 dump 未绘制为 null）——性能取证（几十毫秒内）
            b.Append("  \"paint_ms\": ")
             .Append(_chart.LastPaintMs >= 0.0
                 ? _chart.LastPaintMs.ToString("0.##", CultureInfo.InvariantCulture) : "null")
             .Append(",\n");
            b.Append("  \"user_data\": ").Append(BuildUserDataJson()).Append(",\n");
            b.Append("  \"update_button\": {\"enabled\": ")
             .Append(_btnUpdate.Enabled ? "true" : "false")
             .Append(", \"text\": ").Append(Json.Q(_btnUpdate.Text)).Append("},\n");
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
                b.Append("}");
                // §11 S6：悬停月份的指数行——不晚于该月月末的最近交易日 + 原始点位
                if (_index.Loaded)
                {
                    int key = _store.Rows[i].MonthKey;
                    int yEnd = MonthUtil.Year(key), mEnd = MonthUtil.Month(key);
                    int q = yEnd * 10000 + mEnd * 100 + DateTime.DaysInMonth(yEnd, mEnd);
                    int j = _index.IndexOnOrBefore(q);
                    if (j >= 0)
                        b.Append(", \"index\": {\"date\": ").Append(Json.Q(IndexSeries.DateText(_index.Dates[j])))
                         .Append(", \"close\": ").Append(_index.Closes[j].ToString("R", CultureInfo.InvariantCulture))
                         .Append("}");
                    else
                        b.Append(", \"index\": null");
                }
                else
                {
                    b.Append(", \"index\": null");
                }
                b.Append("},\n");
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
            for (int si = 0; si < 5; si++)
            {
                b.Append("    {\"name\": ").Append(Json.Q(si < 4 ? DataStore.SeriesNames[si] : IndexSeries.Name));
                b.Append(", \"value_text\": ").Append(Json.Q(_cards[si].ValueText));
                b.Append(", \"month_text\": ").Append(Json.Q(_cards[si].MonthText));
                b.Append(si < 4 ? "},\n" : "}\n");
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
            if (disposing)
            {
                if (_tip != null) _tip.Dispose();
                if (_measureG != null) _measureG.Dispose();
                if (_measureBmp != null) _measureBmp.Dispose();
            }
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
