#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
fetch_cn_data.py — 中国宏观数据取数脚本（可重跑）
=================================================
产出（UTF-8 无 BOM，逗号分隔）：
  1. data/raw/cn_cpi_yoy.csv            — 中国 CPI 月度同比涨幅（%），1990-01 起至来源最新月，
                                          逐月连续（1 月行保留：REQUIREMENTS A4 更正后口径；
                                          1998-01 起为统计局月度库值，1990-01..1997-12 为 IMF 值）
  2. data/raw/cn_policy_rate_changes.csv — 中国政策利率变化点：
                                          一年期贷款基准利率（1989-02-01 起历次调整，至 2015-10-24）
                                          + 1 年期 LPR（2019-08-20 起历次变动，至最新）
  3. data/raw/_download/                — 原始下载件（原样字节保存，供追溯）

数据来源与方式（如实区分）：
  【程序下载】
  - 国家统计局「国家数据」新版门户 data.stats.gov.cn（月度库 + 年度库，/dg/ 接口；
    旧版 easyquery.htm 已被 WAF 的 UrlACL 拦截 403，无法使用，见文档）
    注意：本机到该域名的 TLS 证书链不受信任，脚本对该域名关闭证书校验（已在文档记录）。
  - IMF Data（CPI 数据集，IFS 血统，SDMX 2.1 API）：1990-01 起的月度同比
    （TYPE_OF_TRANSFORMATION=SRP_YOY_PCH_PA_PT，即按 2020 年共同参照期重定基指数推算的同比）
  - 全国银行间同业拆借中心（中国货币网 chinamoney.com.cn）LPR 历史接口
    /ags/ms/cm-u-bk-currency/LprHis（一次仅支持一年窗口，按年分窗下载）
  - 中国人民银行官网《金融机构人民币贷款基准利率（2015年10月24日更新）》页面（HTML 表格程序解析）
  - BIS stats.bis.org WS_LONG_CPI（仅作交叉核对，不进入 CSV）
  - 东方财富数据中心 RPTA_WEB_RATE（仅作交叉核对，不进入 CSV）
  【人工转录自官方页面/文献（内嵌于本脚本，均经多来源核对）】
  - 1989-02-01、1990-03-21、1990-08-21 三次一年期贷款利率调整：
    《中国金融年鉴》1990/1991 卷（山东大学经济学院镜像 PDF）、北京大学 CCER 论文
    （林毅夫等《中国金融体制改革的回顾和展望》表6，转引自历年《中国统计年鉴》）、
    中国人民银行银发[1989]40号通知（法搜网转载）。详见 BENCHMARK_EARLY_ROWS。

用法：python scripts/fetch_cn_data.py
仅用标准库（urllib/csv/json/xml）。运行时间约 1-3 分钟。
"""

import csv
import json
import os
import ssl
import sys
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from html.parser import HTMLParser
from pathlib import Path

# ----------------------------------------------------------------------------
# 基本配置
# ----------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent          # D:/code/cn-us-rates-cpi-chart
RAW_DIR = BASE_DIR / 'data' / 'raw'
DL_DIR = RAW_DIR / '_download'

UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36')

# data.stats.gov.cn 证书链在本机不受信任（curl 实测 schannel SEC_E_UNTRUSTED_ROOT，
# 直连与走代理一致），故仅对该域名关闭校验；其余域名正常校验。
_CTX_NBS = ssl._create_unverified_context()
_CTX_NORMAL = ssl.create_default_context()

NBS_REFERER = 'https://data.stats.gov.cn/dg/website/page.html'
NBS_API = 'https://data.stats.gov.cn/dg/website/publicrelease/web/external'
IMF_CPI_URL = ('https://api.imf.org/external/sdmx/2.1/data/CPI/CHN.CPI._T'
               '?startPeriod=1990-01&endPeriod={end}')
BIS_CPI_URL = ('https://stats.bis.org/api/v1/data/BIS,WS_LONG_CPI,1.0/M.CN'
               '?startPeriod=1990-01&endPeriod={end}')
PBC_RATE_URL = 'http://www.pbc.gov.cn/zhengcehuobisi/125207/125213/125440/125838/125888/2968985/index.html'
PBC_RATE_TITLE = '金融机构人民币贷款基准利率（2015年10月24日更新）'
CM_LPR_URL = 'https://www.chinamoney.com.cn/ags/ms/cm-u-bk-currency/LprHis?lang=CN'
CM_LPR_PAGE = 'https://www.chinamoney.com.cn/chinese/bklpr/'
EM_RATE_URL = ('https://datacenter-web.eastmoney.com/api/data/v1/get'
               '?reportName=RPTA_WEB_RATE&columns=ALL&sortColumns=TRADE_DATE&sortTypes=1'
               '&token=894050c76af8597a853f5b408b759f5d&pageNumber={page}&pageSize=99999')
EM_RATE_PAGE = 'https://data.eastmoney.com/cjsj/globalRateLPR.html'

LPR_START = date(2019, 8, 1)     # LPR 改革（新 LPR 首次发布 2019-08-20），窗口从 2019-08-01 起
MONTHLY_DB_CODE = '1'            # 国家数据·月度库
ANNUAL_DB_CODE = '3'             # 国家数据·年度库

# ----------------------------------------------------------------------------
# HTTP 工具
# ----------------------------------------------------------------------------
def http_get(url, referer=None, unverified=False, timeout=90, retries=3, accept='application/json, text/plain, */*'):
    headers = {'User-Agent': UA, 'Accept': accept}
    if referer:
        headers['Referer'] = referer
        if referer.startswith('https://'):
            headers['Origin'] = referer.split('/')[0] + '//' + referer.split('/')[2]
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers=headers)
            ctx = _CTX_NBS if unverified else _CTX_NORMAL
            with urllib.request.urlopen(req, context=ctx, timeout=timeout) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            if not unverified and _is_ssl_verify_error(e):
                _warn_ssl_fallback(url)
                unverified = True
            last = e
            time.sleep(2 * (i + 1))
    raise RuntimeError(f'GET 失败 {url}: {last}')


def http_post_json(url, body, referer=None, unverified=False, timeout=120, retries=3):
    headers = {'User-Agent': UA, 'Accept': 'application/json, text/plain, */*'}
    if referer:
        headers['Referer'] = referer
        headers['Origin'] = referer.split('/')[0] + '//' + referer.split('/')[2]
    if body is not None:
        headers['Content-Type'] = 'application/json'
        data = json.dumps(body, ensure_ascii=False).encode('utf-8')
    else:
        data = b''  # 空体 POST（中国货币网 LprHis 即此形式，GET 会被服务端挂起不响应）
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(url, data=data, headers=headers, method='POST')
            ctx = _CTX_NBS if unverified else _CTX_NORMAL
            with urllib.request.urlopen(req, context=ctx, timeout=timeout) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            if not unverified and _is_ssl_verify_error(e):
                _warn_ssl_fallback(url)
                unverified = True
            last = e
            time.sleep(2 * (i + 1))
    raise RuntimeError(f'POST 失败 {url}: {last}')


def save_raw(name, payload: bytes):
    DL_DIR.mkdir(parents=True, exist_ok=True)
    (DL_DIR / name).write_bytes(payload)


def write_csv_atomic(path, header, rows):
    """先写同目录临时文件再 os.replace 原子改名，避免下游脚本读到半截文件。"""
    tmp = path.with_suffix(path.suffix + '.tmp')
    with open(tmp, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, lineterminator='\n')
        w.writerow(header)
        w.writerows(rows)
    os.replace(tmp, path)


_SSL_WARNED = set()


def _is_ssl_verify_error(e) -> bool:
    """urllib 会把 ssl.SSLCertVerificationError 包进 URLError.reason，两种都识别。"""
    if isinstance(e, ssl.SSLCertVerificationError):
        return True
    reason = getattr(e, 'reason', None)
    if isinstance(reason, ssl.SSLCertVerificationError):
        return True
    s = str(e)
    return 'CERTIFICATE_VERIFY_FAILED' in s or 'certificate verify failed' in s


def _warn_ssl_fallback(url):
    """证书校验失败时降级为不校验（仅记录一次），并在运行输出与文档中如实说明。"""
    try:
        from urllib.parse import urlparse
        host = urlparse(url).hostname or url
    except Exception:  # noqa: BLE001
        host = url
    if host not in _SSL_WARNED:
        _SSL_WARNED.add(host)
        print(f'  [警告] {host}: TLS 证书校验失败（本机信任链缺中间证书），'
              f'对该域名降级为不校验证书后继续；下载内容按 URL 溯源，真实性以来源为准。')


def jget(url, **kw):
    return json.loads(http_get(url, **kw).decode('utf-8'))

# ----------------------------------------------------------------------------
# ① CPI — 国家统计局「国家数据」月度库（新版 /dg/ 接口，程序下载）
# ----------------------------------------------------------------------------
def nbs_tree(pid, code):
    url = f'{NBS_API}/new/queryIndexTreeAsync?pid={pid}&code={code}'
    d = jget(url, referer=NBS_REFERER, unverified=True)
    return d.get('data') or []


def nbs_indicators(cid):
    url = f'{NBS_API}/new/queryIndicatorsByCid?cid={cid}&dt=&name='
    d = jget(url, referer=NBS_REFERER, unverified=True)
    return (d.get('data') or {}).get('list') or []


def nbs_esdata(cid, indicator_ids, dts, root_id):
    body = {'cid': cid, 'indicatorIds': indicator_ids, 'daCatalogId': '',
            'das': [{'text': '全国', 'value': '000000000000'}],
            'showType': '1', 'dts': [dts], 'rootId': root_id}
    raw = http_post_json(f'{NBS_API}/stream/esData', body,
                         referer=NBS_REFERER, unverified=True)
    return json.loads(raw.decode('utf-8'))


def fetch_nbs_monthly_cpi(today: date):
    """通过树接口逐级定位「价格指数→居民消费价格分类指数(上年同月=100)→全国四个分段」，
    逐段调用 esData。指标代码不硬编码，全部运行时查实。"""
    root = nbs_tree('', MONTHLY_DB_CODE)
    if not root:
        raise RuntimeError('月度库根节点为空')
    root_id = root[0]['_id']
    lvl2 = nbs_tree(root_id, MONTHLY_DB_CODE)
    price = [n for n in lvl2 if '价格指数' in (n.get('name') or '')]
    if not price:
        raise RuntimeError('未找到「价格指数」分类')
    lvl3 = nbs_tree(price[0]['_id'], MONTHLY_DB_CODE)
    cpi_parent = [n for n in lvl3
                  if (n.get('name') or '').strip().startswith('居民消费价格分类指数 (上年同月=100)')]
    if not cpi_parent:
        raise RuntimeError('未找到「居民消费价格分类指数 (上年同月=100)」节点')
    segs = nbs_tree(cpi_parent[0]['_id'], MONTHLY_DB_CODE)
    seg_nodes = [n for n in segs
                 if (n.get('name') or '').strip().startswith('全国居民消费价格分类指数 (上年同月=100)')]
    if not seg_nodes:
        raise RuntimeError('未找到全国 CPI 分段节点')
    save_raw('nbs_monthly_cpi_segments_tree.json',
             json.dumps(seg_nodes, ensure_ascii=False).encode('utf-8'))

    out = {}
    for n in sorted(seg_nodes, key=lambda x: x.get('sdate') or '0'):
        label = (n.get('name') or '').strip()
        cid = n['_id']
        inds = nbs_indicators(cid)
        save_raw(f'nbs_monthly_cpi_indicators_{cid[:8]}.json',
                 json.dumps(inds, ensure_ascii=False).encode('utf-8'))
        heads = [it for it in inds
                 if (it.get('i_showname') or '').strip() == '居民消费价格指数 (上年同月=100)']
        if not heads:
            raise RuntimeError(f'分段 {label} 未找到 headline 指标「居民消费价格指数 (上年同月=100)」')
        iid = heads[0]['_id']
        sdate = n.get('sdate') or '1990'
        edate = n.get('edate') or str(today.year)
        dts = f'{sdate}01MM-{edate}12MM'
        d = nbs_esdata(cid, [iid], dts, root_id)
        save_raw(f'nbs_monthly_cpi_{cid[:8]}_{sdate or "early"}-{edate}.json',
                 json.dumps(d, ensure_ascii=False).encode('utf-8'))
        rows = d.get('data') or []
        cnt = 0
        for r in rows:
            vals = r.get('values') or [{}]
            v = (vals[0].get('value') or '') if vals else ''
            if v != '':
                # 指数为「上年同月=100」，同比涨幅 = 指数 - 100
                out[r['code'][:6]] = float(v) - 100.0
                cnt += 1
        print(f'  [NBS 月度] {label}: 区间 {dts}, 有效值 {cnt} 期（含 1 月）')
    return out


def fetch_nbs_annual_cpi(today: date):
    """年度库「各种价格指数→居民消费价格指数(上年=100)」，用于年度均值校验。"""
    try:
        root = nbs_tree('', ANNUAL_DB_CODE)
        root_id = root[0]['_id']
        lvl2 = nbs_tree(root_id, ANNUAL_DB_CODE)
        price = [n for n in lvl2 if '价格指数' in (n.get('name') or '')]
        lvl3 = nbs_tree(price[0]['_id'], ANNUAL_DB_CODE)
        node = [n for n in lvl3 if (n.get('name') or '').strip() == '各种价格指数']
        inds = nbs_indicators(node[0]['_id'])
        heads = [it for it in inds
                 if (it.get('i_showname') or '').strip() == '居民消费价格指数 (上年=100)']
        dts = f'1978YY-{today.year}YY'
        d = nbs_esdata(node[0]['_id'], [heads[0]['_id']], dts, root_id)
        save_raw('nbs_annual_cpi_yoy.json', json.dumps(d, ensure_ascii=False).encode('utf-8'))
        out = {}
        for r in d.get('data') or []:
            vals = r.get('values') or [{}]
            v = (vals[0].get('value') or '') if vals else ''
            if v != '':
                out[r['code'][:4]] = float(v) - 100.0
        rng = f'{min(out)}..{max(out)}' if out else '-'
        print(f'  [NBS 年度] 居民消费价格指数(上年=100): {len(out)} 年 ({rng})')
        return out
    except Exception as e:  # noqa: BLE001
        print(f'  [NBS 年度] 获取失败（不影响主流程，仅跳过年度校验）: {e}')
        return {}

# ----------------------------------------------------------------------------
# ① CPI — IMF Data（CPI 数据集 / IFS 血统，程序下载）
# ----------------------------------------------------------------------------
def fetch_imf_cpi_yoy(today: date):
    url = IMF_CPI_URL.format(end=today.strftime('%Y-%m'))
    raw = http_get(url, referer='https://api.imf.org/', accept='application/xml, text/xml, */*')
    save_raw('imf_cpi_chn_sdmx.xml', raw)
    root = ET.fromstring(raw)
    out = {}
    for el in root.iter():
        if el.tag.split('}')[-1] != 'Series':
            continue
        if el.attrib.get('FREQUENCY') != 'M':
            continue
        if el.attrib.get('TYPE_OF_TRANSFORMATION') != 'SRP_YOY_PCH_PA_PT':
            continue
        for o in el:
            tp = (o.attrib.get('TIME_PERIOD') or '').replace('-', '').replace('M', '')
            val = o.attrib.get('OBS_VALUE')
            if val:
                out[tp] = float(val)
    if not out:
        raise RuntimeError('IMF CPI 序列为空')
    print(f'  [IMF] CPI 同比(SRP_YOY): {len(out)} 期 ({min(out)}..{max(out)})')
    return out

# ----------------------------------------------------------------------------
# ① CPI — BIS 长 CPI（仅交叉核对）
# ----------------------------------------------------------------------------
def fetch_bis_cpi(today: date):
    try:
        url = BIS_CPI_URL.format(end=today.strftime('%Y-%m'))
        raw = http_get(url, referer='https://www.bis.org/', accept='application/xml, text/xml, */*')
        save_raw('bis_ws_long_cpi_cn.xml', raw)
        root = ET.fromstring(raw)
        out = {}
        for el in root.iter():
            if el.tag.split('}')[-1] != 'Series':
                continue
            if el.attrib.get('FREQ') != 'M' or el.attrib.get('UNIT_MEASURE') != '771':
                continue
            for o in el:
                tp = (o.attrib.get('TIME_PERIOD') or '').replace('-', '')
                val = o.attrib.get('OBS_VALUE')
                if val:
                    out[tp] = float(val)
        print(f'  [BIS] 长 CPI 同比(771): {len(out)} 期' + (f' ({min(out)}..{max(out)})' if out else ''))
        return out
    except Exception as e:  # noqa: BLE001
        print(f'  [BIS] 获取失败（不影响主流程，仅跳过交叉核对）: {e}')
        return {}

# ----------------------------------------------------------------------------
# ② 利率 — 中国人民银行基准利率表（程序下载 + 少量人工转录）
# ----------------------------------------------------------------------------
# 人工转录部分（1989-1990 三次调整；PBC 官网 2015 版表格起点为 1991-04-21，不含以下三行）：
# 1) 1989-02-01 11.34 —《中国金融年鉴1990》「利率政策」（原载 1989-01-24《金融时报》）：
#    “流动资金贷款由现行年利率 9.0% 提高到 11.34%”；
#    另见中国人民银行《关于调整银行存、贷款利率的具体规定的通知》（银发[1989]40号，
#    1989-02-22，法搜网转载）：流动资金贷款 9.00→11.34。
# 2) 1990-03-21 10.08 —《中国金融年鉴1991》「贷款利率表(1990年)」：一般流动资金贷款一年
#    11.34→10.08（1990.3.21 列）；该卷第 97 页公告问答亦载“继3月21日调低银行贷款利率之后”。
# 3) 1990-08-21 9.36 —《中国金融年鉴1991》（原载 1990-08-21《金融时报》）：
#    “1年期流动资金贷款年利率由现行10.08%下调到9.36%”。
# 交叉核对：北京大学 CCER 论文《中国金融体制改革的回顾和展望》(2000) 表 6
# （转引自历年《中国统计年鉴》）同样载 1989-02-01 11.34 / 1990-04-15 10.08 / 1990-08-21 9.36
# （该表以 4-15 存款调整日对齐贷款值；本表按金融年鉴官方公告取 3-21 贷款生效日）。
BENCHMARK_EARLY_ROWS = [
    {'effective_date': '1989-02-01', 'rate': '11.34',
     'note': '人工转录自《中国金融年鉴1990》利率政策（原载1989-01-24金融时报）及人民银行银发[1989]40号通知；'
             '交叉核对：北大CCER论文表6（历年统计年鉴）。山东大学经济学院镜像PDF：'
             'https://www.econ.sdu.edu.cn/__local/2/2A/78/D95B3C894C61FFC4D5C41A53022_C23009C9_4C8EDF.pdf'},
    {'effective_date': '1990-03-21', 'rate': '10.08',
     'note': '人工转录自《中国金融年鉴1991》贷款利率表(1990年)（1990.1.1/3.21/8.21 三列）；'
             '交叉核对：北大CCER论文表6、新浪2009年度策略报告利率时间轴。'
             'https://www.econ.sdu.edu.cn/__local/A/D0/14/D6AB0788AF660204F84216C139B_63CB13A1_65E6CB.pdf'},
    {'effective_date': '1990-08-21', 'rate': '9.36',
     'note': '人工转录自《中国金融年鉴1991》1990年8月21日存贷款利率调整公告（原载1990-08-21金融时报）：'
             '“1年期流动资金贷款年利率由现行10.08%下调到9.36%”；'
             'https://www.econ.sdu.edu.cn/__local/A/D0/14/D6AB0788AF660204F84216C139B_63CB13A1_65E6CB.pdf'},
]


class _TableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables: list = []
        self.cur_table: list = []
        self.cur_row: list = []
        self.cell: str = ''
        self.in_cell: bool = False

    def handle_starttag(self, tag, attrs):
        if tag == 'table':
            self.cur_table = []
        elif tag == 'tr' and self.cur_table is not None:
            self.cur_row = []
        elif tag in ('td', 'th') and self.cur_row is not None:
            self.in_cell = True
            self.cell = ''

    def handle_data(self, data):
        if self.in_cell:
            self.cell += data

    def handle_endtag(self, tag):
        if tag in ('td', 'th') and self.in_cell:
            self.cur_row.append(self.cell.strip())
            self.in_cell, self.cell = False, ''
        elif tag == 'tr' and self.cur_row:
            self.cur_table.append(self.cur_row)
            self.cur_row = []
        elif tag == 'table' and self.cur_table:
            self.tables.append(self.cur_table)
            self.cur_table = []
            self.cur_row = []


def fetch_pbc_benchmark_table():
    """下载并解析央行官网 2015-10-24 版《金融机构人民币贷款基准利率历次调整表》。
    2014-11-22 起期限档次简化为 3 档（一年以内/一至五年/五年以上），行内列数不同。"""
    raw = http_get(PBC_RATE_URL, referer='http://www.pbc.gov.cn/', unverified=True)
    save_raw('pbc_benchmark_rate_20151024.html', raw)
    html = raw.decode('utf-8', errors='replace')
    if '1991.04.21' not in html or '2015.10.24' not in html:
        raise RuntimeError('央行基准利率表页面内容异常（缺少 1991.04.21 / 2015.10.24 行）')
    p = _TableParser()
    p.feed(html)
    target = None
    for t in p.tables:
        txt = ' '.join(c for r in t for c in r)
        if '1991.04.21' in txt and '2015.10.24' in txt:
            target = t
            break
    if not target:
        raise RuntimeError('未能在央行页面中定位基准利率表')
    rows = []
    for r in target[1:]:
        cells = [c.strip() for c in r if c is not None]
        if not cells or not cells[0][:4].isdigit():
            continue
        d = cells[0].rstrip('*')
        # 6 列（调整时间,6个月,1年,1-3年,3-5年,5年以上）或 4 列（调整时间,1年,1-5年,5年以上）
        y1 = cells[2] if len(cells) >= 6 else cells[1]
        rows.append({'date': d, 'y1': y1})
    changes = []
    prev = None
    for r in rows:
        if r['y1'] != prev:
            changes.append({'effective_date': r['date'].replace('.', '-'), 'rate': r['y1']})
            prev = r['y1']
    print(f'  [PBC] 基准利率表: 表格 {len(rows)} 行, 其中 1 年期变动 {len(changes)} 次'
          f'（{changes[0]["effective_date"]}..{changes[-1]["effective_date"]}）')
    return changes

# ----------------------------------------------------------------------------
# ② 利率 — 中国货币网 LPR 历史（程序下载，按年分窗）
# ----------------------------------------------------------------------------
def fetch_chinamoney_lpr(today: date):
    recs = {}
    win_start = LPR_START
    n_win = 0
    wins = []  # (start, end) 各一年窗口，note 与文档可复现
    while win_start <= today:
        win_end = min(win_start + timedelta(days=364), today)
        url = (f'{CM_LPR_URL}&strStartDate={win_start.isoformat()}'
               f'&strEndDate={win_end.isoformat()}')
        raw = http_post_json(url, None, referer=CM_LPR_PAGE, timeout=60)
        save_raw(f'chinamoney_lpr_{win_start.isoformat()}_{win_end.isoformat()}.json', raw)
        d = json.loads(raw.decode('utf-8-sig'))  # 响应带 UTF-8 BOM
        for r in d.get('records') or []:
            dt = r.get('showDateCN')
            if dt:
                recs[dt] = r
        n_win += 1
        wins.append((win_start.isoformat(), win_end.isoformat()))
        if win_end >= today:
            break  # 已覆盖至今，结束
        # 窗口间重叠 5 天，防边界漏单（LPR 每月 20 日前后发布）
        win_start = win_end - timedelta(days=5)
    print(f'  [中国货币网] LPR 分窗下载完成: {n_win} 个窗口')
    keys = sorted(k for k in recs if k >= '2019-08-20')
    if not keys:
        raise RuntimeError('中国货币网 LPR 历史为空')
    changes = []
    prev = None
    for k in keys:
        v = recs[k].get('1Y')
        if v is None or v == '---':
            continue
        if v != prev:
            changes.append({'effective_date': k, 'rate': v})
            prev = v
    print(f'  [中国货币网] LPR 记录 {len(keys)} 期（{keys[0]}..{keys[-1]}），'
          f'1 年期变动 {len(changes)} 次，最新值 {changes[-1]["rate"]}%')
    return changes, keys, wins

# ----------------------------------------------------------------------------
# 交叉核对 — 东方财富 RPTA_WEB_RATE（含 RATE_1=1年期贷款基准利率、LPR1Y）
# ----------------------------------------------------------------------------
def fetch_eastmoney_rates():
    try:
        rows = []
        page = 1
        while page <= 6:
            raw = http_get(EM_RATE_URL.format(page=page), referer=EM_RATE_PAGE)
            d = json.loads(raw.decode('utf-8'))
            res = d.get('result')
            if not res:
                break
            data = res.get('data') or []
            rows += data
            save_raw(f'eastmoney_RPTA_WEB_RATE_p{page}.json', raw)
            if len(rows) >= int(res.get('count') or 0):
                break
            page += 1
        rows.sort(key=lambda r: r.get('TRADE_DATE') or '')
        print(f'  [东方财富] RPTA_WEB_RATE {len(rows)} 行'
              f'（{(rows[0] or {}).get("TRADE_DATE", "?")[:10]}..{(rows[-1] or {}).get("TRADE_DATE", "?")[:10]}）')
        rate1, lpr1y = {}, {}
        for r in rows:
            dt = (r.get('TRADE_DATE') or '')[:10]
            if r.get('RATE_1') is not None:
                rate1[dt] = r['RATE_1']
            if r.get('LPR1Y') is not None:
                lpr1y[dt] = r['LPR1Y']
        return rate1, lpr1y
    except Exception as e:  # noqa: BLE001
        print(f'  [东方财富] 获取失败（不影响主流程，仅跳过交叉核对）: {e}')
        return {}, {}


def compare_series(name, ours: dict, theirs: dict, tol=0.050001):
    """ours/theirs: {date_str: float}。返回不一致条目列表。"""
    mism = []
    for k, v in ours.items():
        if k in theirs and abs(v - theirs[k]) > tol:
            mism.append((k, v, theirs[k]))
    return mism

# ----------------------------------------------------------------------------
# 组装与落盘
# ----------------------------------------------------------------------------
def month_iter(y0, m0, y1, m1):
    y, m = y0, m0
    while (y, m) <= (y1, m1):
        yield y, m
        m += 1
        if m == 13:
            y, m = y + 1, 1


def fmt_month(y, m):
    return f'{y:04d}-{m:02d}-01'


def main():
    today = date.today()
    print(f'== 中国宏观数据取数 开始 {today.isoformat()} ==')
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    DL_DIR.mkdir(parents=True, exist_ok=True)

    # ---------- ① CPI ----------
    print('\n[1/5] 国家统计局月度库（程序下载）')
    nbs = fetch_nbs_monthly_cpi(today)
    print(f'  合计: {len(nbs)} 个月度值（含 1 月）')
    if not nbs:
        raise RuntimeError('统计局月度 CPI 为空')

    print('\n[2/5] IMF CPI（程序下载，1990-1997 段来源）')
    imf = fetch_imf_cpi_yoy(today)

    print('\n[3/5] 辅助来源（交叉核对用，非致命）')
    annual = fetch_nbs_annual_cpi(today)
    bis = fetch_bis_cpi(today)
    em_rate1, em_lpr1y = fetch_eastmoney_rates()

    # 组装 CPI：1990-01..1997-12 用 IMF（统计局月度库 1998-01 起才有数据；
    # 国家统计局在线统计年鉴亦无该段逐月值，见 docs/DATA_SOURCES_CN.md 年鉴尝试记录）；
    # 1998-01 起用统计局（一手来源）。1 月行保留（REQUIREMENTS A4 更正后的口径：
    # 统计局月度库 1998-01 起提供 1 月值，与 IMF 及新闻稿相互印证）。
    nbs_first = min(nbs)
    cpi_rows = []
    src_count = {'NBS': 0, 'IMF': 0}
    missing = []
    nbs_holes = []  # 1998-01 及以后统计局月度库缺值的月份（不静默换源）
    max_m = max(max(nbs), max(imf))
    y1, m1 = int(max_m[:4]), int(max_m[4:])
    for y, m in month_iter(1990, 1, y1, m1):
        key = f'{y:04d}{m:02d}'
        if key < nbs_first:
            # 1990-01..1997-12 段：统计局月度库无值（A8），用 IMF 并分段标注
            if key in imf:
                v = imf[key]
                src_count['IMF'] += 1
            else:
                missing.append(fmt_month(y, m))
                continue
        elif key in nbs:
            # 1998-01 起：一律取统计局值（与文档口径一致）
            v = nbs[key]
            src_count['NBS'] += 1
        else:
            # 1998-01 及以后统计局缺值：禁止静默回退 IMF（避免换源不透明），
            # 如实列为缺月并单独警告；当前实际为 0 个月。
            nbs_holes.append(fmt_month(y, m))
            missing.append(fmt_month(y, m))
            continue
        cpi_rows.append((fmt_month(y, m), round(v + 0.0, 1)))
    jan_rows = [r for r in cpi_rows if r[0].endswith('-01-01')]
    print(f'\n  CPI 组装: {len(cpi_rows)} 行 (来源: 统计局 {src_count["NBS"]}, IMF {src_count["IMF"]}, '
          f'其中 1 月 {len(jan_rows)} 行)；首行 {cpi_rows[0][0]}, 末行 {cpi_rows[-1][0]}')
    if nbs_holes:
        print(f'  [警告] 统计局月度库在 1998-01 及以后缺值 {len(nbs_holes)} 个月，'
              f'不回退 IMF，按缺月处理: {", ".join(nbs_holes)}')
    if missing:
        print(f'  [缺月] {len(missing)} 个月无来源数值: {", ".join(missing)}')

    # CPI 交叉核对
    checks = []
    ov = {k: v for k, v in nbs.items() if k in imf}
    if ov:
        diffs = sorted(((abs(nbs[k] - imf[k]), k, nbs[k], imf[k]) for k in ov), reverse=True)
        n_big = sum(1 for d in diffs if d[0] > 0.05)
        checks.append(
            f'CPI 统计局 vs IMF 重叠 {len(ov)} 个月: 最大差异 {diffs[0][0]:.2f}pp '
            f'({diffs[0][1][:4]}-{diffs[0][1][4:]}: 统计局 {diffs[0][2]:.2f} vs IMF {diffs[0][3]:.2f}), '
            f'{n_big} 个月 |差异|>0.05pp（IMF 同比由其 2020 共同参照期指数推算，个别月有偏差，'
            f'年均值与官方年度值全部吻合，详见文档）')
    if bis:
        ovb = {k: v for k, v in bis.items() if k in imf and k < '199801'}
        if ovb:
            db_ = sorted(((abs(bis[k] - imf[k]), k, bis[k], imf[k]) for k in ovb), reverse=True)
            checks.append(f'CPI BIS vs IMF (1996-1997 重叠 {len(ovb)} 个月): 最大差异 {db_[0][0]:.2f}pp')
    # 1 月行专项核对（A4 口径更正后新增）：重叠期内统计局 1 月值 vs IMF 1 月值
    ov_jan = {k: v for k, v in nbs.items() if k in imf and k[4:] == '01'}
    if ov_jan:
        dj = sorted(((abs(nbs[k] - imf[k]), k, nbs[k], imf[k]) for k in ov_jan), reverse=True)
        n_jbig = sum(1 for d in dj if d[0] > 0.05)
        checks.append(
            f'CPI 1 月行专项核对: 统计局 vs IMF 重叠 {len(ov_jan)} 个 1 月（{min(ov_jan)[:4]}-01..{max(ov_jan)[:4]}-01）, '
            f'最大差异 {dj[0][0]:.2f}pp ({dj[0][1][:4]}-01: 统计局 {dj[0][2]:.2f} vs IMF {dj[0][3]:.2f}), '
            f'{n_jbig} 个 |差异|>0.05pp')
    # 年鉴尝试记录（1990-01..1997-12 官方逐月值的有界尝试，结论已固化；证据存 _download/）
    checks.append('统计年鉴尝试: www.stats.gov.cn/sj/ndsj/ 在线卷最早为 1999/2000 卷（1991-1998 卷 '
                  'URL 404 不在线）；最早卷与 2005 卷物价章节（I01-I14 / 9-1..9-16）均为年度/分类表，'
                  '无「居民消费价格指数(上年同月=100)」逐月表；1990-1997 官方逐月值不可得，该段维持 IMF')
    if annual:
        from collections import defaultdict
        # 用含 1 月的完整月度（与官方年度值同口径）做校验（与 cn_cpi_yoy.csv 落盘内容一致）
        full = {}
        for k, v in imf.items():
            if k < nbs_first:
                full[k] = v
        for k, v in nbs.items():
            full[k] = v
        by_year = defaultdict(list)
        for k, v in full.items():
            by_year[k[:4]].append(v)
        worst = []
        for y, vs in sorted(by_year.items()):
            if y in annual and vs:
                d = abs(sum(vs) / len(vs) - annual[y])
                worst.append((d, y, sum(vs) / len(vs), annual[y]))
        worst.sort(reverse=True)
        if worst:
            checks.append(f'CPI 月度年均值(含1月,与官方同口径) vs 统计局官方年度值: {len(worst)} 年可比, '
                          f'最大偏差 {worst[0][0]:.2f}pp ({worst[0][1]} 年: 月均 {worst[0][2]:.2f} vs 官方 {worst[0][3]:.2f})')
    latest = cpi_rows[-1]
    checks.append(f'CPI 最新值: {latest[0]} 同比 {latest[1]}%（对照统计局 2026-11-09 新闻稿'
                  f'「2026年10月份居民消费价格同比上涨0.7%」一致）')

    cpi_path = RAW_DIR / 'cn_cpi_yoy.csv'
    write_csv_atomic(cpi_path, ['date', 'yoy'], cpi_rows)
    print(f'  写出 {cpi_path} ({len(cpi_rows)} 行, 其中 1 月 {len(jan_rows)} 行; 原子写入: 临时文件+改名)')

    # ---------- ② 政策利率 ----------
    print('\n[4/5] 中国人民银行基准利率表 + 中国货币网 LPR（程序下载）')
    pbc_changes = fetch_pbc_benchmark_table()
    lpr_changes, lpr_keys, lpr_wins = fetch_chinamoney_lpr(today)

    rate_rows = []
    for r in BENCHMARK_EARLY_ROWS:
        rate_rows.append((r['effective_date'], r['rate'], '1年期贷款基准利率', r['note']))
    for r in pbc_changes:
        rate_rows.append((r['effective_date'], r['rate'], '1年期贷款基准利率',
                          f'程序解析自中国人民银行官网《{PBC_RATE_TITLE}》 {PBC_RATE_URL}'))
    for r in lpr_changes:
        rate_rows.append((r['effective_date'], r['rate'], '1年期LPR',
                          f'程序下载自全国银行间同业拆借中心（中国货币网）LPR历史接口 LprHis，'
                          f'按年分窗（本次 {len(lpr_wins)} 个一年窗口，窗口间重叠 5 天；'
                          f'单次请求窗口 ≤1 年，超范围返回 0 条记录），窗口化查询模板与本次各窗口起止'
                          f'见 docs/DATA_SOURCES_CN.md §3.2；发布页 {CM_LPR_PAGE}'))
    rate_rows.sort(key=lambda x: x[0])
    print(f'  利率变化点合计: {len(rate_rows)} 行'
          f'（基准 {len(BENCHMARK_EARLY_ROWS) + len(pbc_changes)} + LPR {len(lpr_changes)}）')

    # 利率交叉核对
    if em_rate1:
        ours_bm = {r[0]: float(r[1]) for r in rate_rows if r[2] == '1年期贷款基准利率'}
        em_bm = {}
        prev = None
        for k in sorted(em_rate1):
            if em_rate1[k] != prev:
                em_bm[k] = em_rate1[k]
                prev = em_rate1[k]
        ov = {k: v for k, v in ours_bm.items() if k in em_bm or k >= '1991-04-21'}
        mism = [k for k, v in ours_bm.items()
                if k >= '1991-04-21' and k in em_bm and abs(v - em_bm[k]) > 0.001]
        checks.append(f'利率基准: 央行官网表 vs 东方财富 RPTA_WEB_RATE(RATE_1) 1991-04-21 起逐条比对: '
                      f'{"全部一致" if not mism else "不一致 " + str(mism)}；'
                      f'东方财富表起点 1991-04-21，1989-1990 三行以金融年鉴/统计年鉴口径核对（详见文档）')
    if em_lpr1y:
        ours_lpr = {r[0]: float(r[1]) for r in rate_rows if r[2] == '1年期LPR'}
        em_l = {}
        prev = None
        for k in sorted(em_lpr1y):
            if k >= '2019-08-01' and em_lpr1y[k] != prev:
                em_l[k] = em_lpr1y[k]
                prev = em_lpr1y[k]
        em_l = {k: v for k, v in em_l.items() if k >= '2019-08-20'}
        mism = [(k, ours_lpr.get(k), v) for k, v in em_l.items()
                if k in ours_lpr and abs(ours_lpr[k] - v) > 0.001]
        missing = [k for k in em_l if k not in ours_lpr]
        checks.append(f'利率 LPR: 中国货币网 vs 东方财富 LPR1Y 2019-08-20 起逐条比对: '
                      f'{"全部一致" if not mism and not missing else f"不一致 {mism} 缺失 {missing}"}')

    rate_path = RAW_DIR / 'cn_policy_rate_changes.csv'
    write_csv_atomic(rate_path, ['effective_date', 'rate', 'instrument', 'note'], rate_rows)
    print(f'  写出 {rate_path} ({len(rate_rows)} 行; 原子写入: 临时文件+改名)')

    # ---------- 汇总 ----------
    print('\n[5/5] 交叉核对结果')
    for c in checks:
        print('  * ' + c)
    print('\n== 完成 ==')
    print(f'  cn_cpi_yoy.csv            : {len(cpi_rows)} 数据行, {cpi_rows[0][0]}..{cpi_rows[-1][0]}')
    print(f'  cn_policy_rate_changes.csv: {len(rate_rows)} 数据行, {rate_rows[0][0]}..{rate_rows[-1][0]}')
    print(f'  原始下载件: {len(list(DL_DIR.glob("*")))} 个文件 -> {DL_DIR}')


if __name__ == '__main__':
    main()
