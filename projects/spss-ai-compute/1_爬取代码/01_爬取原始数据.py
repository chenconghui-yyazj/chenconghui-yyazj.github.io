# -*- coding: utf-8 -*-
"""
====================================================================
 第1步：数据爬取代码（原始数据，尚未清洗）
====================================================================
任务背景：SPSS实训四《AI算力产业链上市公司研发投入、财务特征与估值水平研究》
数据来源（全部为公开真实数据，脚本可复现）：
  1) 东方财富数据中心 - 业绩报表接口  RPT_LICO_FN_CPD
     提供：股票代码、公司简称、所属行业(BOARD_NAME)、上市板块(TRADE_MARKET)
  2) 东方财富数据中心 - F10主要财务指标接口  RPT_F10_FINANCE_MAINFINADATA
     提供：营收、净利润、研发支出、研发人员占比、毛利率、净利率、ROE、
           资产负债率、流动比率、总资产周转率、每股指标、股本、员工人数
  3) 腾讯财经行情接口  qt.gtimg.cn
     提供：最新收盘价、换手率、总市值

运行环境：Python 3.9+，安装 pandas、requests
运行命令：
    pip install pandas requests
    python 01_爬取原始数据.py              # 全量抓取
    python 01_爬取原始数据.py --limit 3    # 只抓前3页，验证脚本能跑通

输出文件（与本脚本同目录的 ../2_原始数据/ 下）：
    02_原始数据_未清洗.csv   —— 抓取后、清洗前的原始结果，保留接口原始字段
====================================================================
"""
import os
import time
import argparse
import requests
import pandas as pd

# ---------- 可调参数 ----------
REPORT_DATE = '2025-12-31'                 # 报表期：2025 年报
# 东方财富二级行业，即 AI 算力产业链覆盖的 8 个行业
INDUSTRIES = ['半导体', '软件开发', 'IT服务', '光学光电子',
              '消费电子', '通信设备', '计算机设备', '元件']
HEADERS = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
           'Referer': 'https://data.eastmoney.com/'}
API = 'https://datacenter-web.eastmoney.com/api/data/v1/get'
OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '2_原始数据')


def fetch_page(report_name, page, page_size=50, filter_str=None, retries=5):
    """抓取东方财富数据中心的一页数据（pageSize 上限 50，必须顺序翻页）。"""
    params = {'reportName': report_name, 'columns': 'ALL',
              'pageNumber': page, 'pageSize': page_size,
              'source': 'WEB', 'client': 'WEB'}
    if filter_str:
        params['filter'] = filter_str
    for k in range(retries):
        try:
            resp = requests.get(API, params=params, headers=HEADERS, timeout=20)
            js = resp.json()
            if js.get('success') and js.get('result'):
                return js['result']['data'], js['result']['pages']
            time.sleep(1 + k)          # 触发“服务器繁忙”时限流退避
        except Exception:
            time.sleep(1 + k)
    return [], 0


def fetch_all(report_name, filter_str=None, limit=None, tag=''):
    """按页顺序抓完整个报表，返回 DataFrame。"""
    rows, page, pages = [], 1, 1
    while page <= pages:
        data, pages = fetch_page(report_name, page, filter_str=filter_str)
        if not data:
            print('  [警告] 第%d页抓取失败，跳过' % page)
        rows += data
        print('  %s 第%d/%d页，累计%d行' % (tag, page, pages, len(rows)))
        if limit and page >= limit:
            break
        page += 1
        time.sleep(0.15)              # 适度限速，避免被封
    return pd.DataFrame(rows)


def fetch_quotes(codes, batch=40):
    """腾讯行情：一次请求多只股票，返回收盘价、换手率、总市值（亿元）。"""
    def prefix(code):
        if code.startswith(('6', '9')):
            return 'sh' + code
        if code.startswith(('8', '4')):
            return 'bj' + code
        return 'sz' + code

    out = {}
    for i in range(0, len(codes), batch):
        chunk = codes[i:i + batch]
        url = 'https://qt.gtimg.cn/q=' + ','.join(prefix(c) for c in chunk)
        try:
            resp = requests.get(url, headers={'Referer': 'https://gu.qq.com/'}, timeout=15)
            resp.encoding = 'gbk'
            for line in resp.text.split(';'):
                if '~' not in line:
                    continue
                parts = line.split('"')
                if len(parts) < 2:
                    continue
                f = parts[1].split('~')
                if len(f) < 50:
                    continue
                code = f[2]
                try:
                    out[code] = {'PRICE': float(f[3]),      # 收盘价
                                 'TURN': float(f[38]),      # 换手率 %
                                 'MKTCAP_Q': float(f[45])}  # 总市值 亿元
                except (ValueError, IndexError):
                    continue
        except Exception as e:
            print('  [警告] 行情批次%d失败：%s' % (i // batch + 1, e))
        time.sleep(0.3)
    return pd.DataFrame(out).T.rename_axis('CODE').reset_index()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--limit', type=int, default=None, help='只抓前N页，用于测试')
    args = ap.parse_args()

    # 第1步：行业与业绩报表
    print('第1步：抓取行业归属与业绩报表（RPT_LICO_FN_CPD）')
    df_ind = fetch_all('RPT_LICO_FN_CPD',
                       "(REPORTDATE='%s')" % REPORT_DATE,
                       args.limit, tag='行业表')
    if df_ind.empty:
        raise SystemExit('行业表抓取失败，请检查网络后重试')
    df_ind = df_ind[['SECURITY_CODE', 'SECURITY_NAME_ABBR', 'BOARD_NAME',
                     'TRADE_MARKET', 'SECURITY_TYPE']].copy()
    df_ind.columns = ['CODE', 'NAME', 'IND_NAME', 'MARKET', 'SEC_TYPE']
    df_ind['CODE'] = df_ind.CODE.astype(str).str.zfill(6)
    # 东财行业名带“Ⅱ”后缀（如 IT服务Ⅱ），先去掉后缀再匹配
    df_ind['IND_NAME'] = df_ind.IND_NAME.astype(str).str.replace('Ⅱ', '', regex=False).str.strip()
    df_ind = df_ind[df_ind.IND_NAME.isin(INDUSTRIES)]   # 只保留算力产业链 8 个行业

    # 第2步：F10 主要财务指标
    print('第2步：抓取主要财务指标（RPT_F10_FINANCE_MAINFINADATA）')
    df_fin = fetch_all('RPT_F10_FINANCE_MAINFINADATA',
                       "(REPORT_DATE='%s')" % REPORT_DATE,
                       args.limit, tag='财务表')
    if df_fin.empty:
        raise SystemExit('财务表抓取失败')
    keep = ['SECURITY_CODE', 'TOTALOPERATEREVE', 'PARENTNETPROFIT', 'RDEXPEND',
            'RDPERSONNEL', 'PRATIO', 'STAFF_NUM', 'XSMLL', 'XSJLL', 'ROEJQ',
            'ZCFZL', 'LD', 'TOAZZL', 'EPSJB', 'BPS', 'MGJYXJJE',
            'TOTALOPERATEREVETZ', 'PARENTNETPROFITTZ', 'TOTAL_SHARE']
    for c in keep:
        if c not in df_fin.columns:
            df_fin[c] = None
    df_fin = df_fin[keep].copy()
    df_fin.columns = ['CODE', 'REV_Y', 'NP_Y', 'RD_Y', 'RDPERSONNEL', 'PRATIO',
                      'STAFF', 'GPM', 'NPM', 'ROE', 'LEV', 'CR', 'TAT',
                      'EPS', 'BPS', 'CFPS', 'REVGR', 'NPGR', 'SHARES_Y']
    df_fin['CODE'] = df_fin.CODE.astype(str).str.zfill(6)
    df_fin = df_fin.drop_duplicates('CODE')

    # 第3步：合并行业表与财务表（此时尚未做任何清洗）
    print('第3步：合并行业与财务数据（原始合并，未清洗）')
    raw = df_ind.merge(df_fin, on='CODE', how='inner')

    # 第4步：抓取行情并合并
    print('第4步：抓取行情（收盘价、换手率、总市值）')
    q = fetch_quotes(raw.CODE.tolist())
    q['CODE'] = q.CODE.astype(str).str.zfill(6)
    raw = raw.merge(q, on='CODE', how='left')

    # 第5步：保存原始数据（清洗前，缺失与异常值原样保留）
    os.makedirs(OUT_DIR, exist_ok=True)
    csv_path = os.path.join(OUT_DIR, '02_原始数据_未清洗.csv')
    raw.to_csv(csv_path, index=False, encoding='utf-8-sig')
    print('原始数据已保存：%s（%d 行 × %d 列）' % (csv_path, raw.shape[0], raw.shape[1]))
    print('接下来请运行：3_清洗代码/03_清洗整合代码.py')


if __name__ == '__main__':
    main()
