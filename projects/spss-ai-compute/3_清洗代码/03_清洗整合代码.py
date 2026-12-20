# -*- coding: utf-8 -*-
"""
====================================================================
 第3步：数据整合与清洗代码（读取“原始数据_未清洗.csv”）
====================================================================
本脚本承接 01_爬取原始数据.py 的输出，完成：
  1) 去重；
  2) 剔除 B 股（900/200 开头）、北交所（8/4/920 开头）；
  3) 剔除关键财务指标缺失的记录；
  4) 单位换算（元 -> 亿元、亿股）；
  5) 派生分析变量（研发强度、市净率、市盈率、盈亏标识、营收对数等）；
  6) 连续比率变量 1%/99% 分位数缩尾（去除极端值但不删除样本）；
  7) 生成清洗后 Excel（数据 + 变量说明两张表）与可直接导入 SPSS 的 .sav 文件。

运行环境：Python 3.9+，安装 pandas、openpyxl、pyreadstat
运行命令：
    pip install pandas openpyxl pyreadstat
    python 03_清洗整合代码.py

输入：../2_原始数据/02_原始数据_未清洗.csv
输出：../4_清洗后数据/04_清洗后数据.xlsx
      ../4_清洗后数据/05_导入SPSS数据.sav
====================================================================
"""
import os
import numpy as np
import pandas as pd
import pyreadstat

# ---------- 路径 ----------
BASE = os.path.dirname(os.path.abspath(__file__))
RAW_CSV = os.path.join(BASE, '..', '2_原始数据', '02_原始数据_未清洗.csv')
OUT_DIR = os.path.join(BASE, '..', '4_清洗后数据')
XLSX_OUT = os.path.join(OUT_DIR, '04_清洗后数据.xlsx')
SAV_OUT = os.path.join(OUT_DIR, '05_导入SPSS数据.sav')

# ---------- 行业/板块编码映射 ----------
SUBIND_MAP = {'半导体': 1, '通信设备': 2, '计算机设备': 3, '软件开发': 4,
              'IT服务': 5, '元件': 6, '光学光电子': 7, '消费电子': 8}
SUBIND_LABEL = {1: '半导体', 2: '通信设备', 3: '计算机设备', 4: '软件开发',
                5: 'IT服务', 6: '元件', 7: '光学光电子', 8: '消费电子'}
BOARD_LABEL = {1: '上交所主板', 2: '上交所科创板', 3: '深交所主板',
               4: '深交所创业板', 5: '风险警示板'}
LOSS_LABEL = {0: '盈利', 1: '亏损'}

# 参与 1%/99% 缩尾的连续比率变量
WINSOR_COLS = ['RDI', 'RDPER', 'GPM', 'NPM', 'ROE', 'LEV', 'CR', 'TAT',
               'REVGR', 'NPGR', 'PB', 'PE']

# 变量中文标签（用于 sav 变量说明）
VAR_LABEL = {
    'ID': '样本序号', 'CODE': '股票代码', 'NAME': '公司简称',
    'SUBIND': '所属子行业', 'BOARD': '上市板块',
    'REV': '营业收入(亿元)', 'NP': '归母净利润(亿元)', 'SHARES': '总股本(亿股)',
    'STAFF': '员工人数(人)', 'RD': '研发支出(亿元)', 'RDI': '研发强度(%)',
    'RDPER': '研发人员占比(%)', 'GPM': '毛利率(%)', 'NPM': '净利率(%)',
    'ROE': '净资产收益率(%)', 'LEV': '资产负债率(%)', 'CR': '流动比率(倍)',
    'TAT': '总资产周转率(次)', 'EPS': '每股收益(元)', 'BPS': '每股净资产(元)',
    'CFPS': '每股经营现金流(元)', 'REV': '营业收入(亿元)', 'REVGR': '营收增速(%)',
    'NPGR': '净利增速(%)', 'MKTCAP': '总市值(亿元)', 'PE': '市盈率(倍)',
    'PB': '市净率(倍)', 'TURN': '换手率(%)', 'LOSS': '盈亏状态(0盈利/1亏损)',
    'LNREV': '营业收入对数'}


def board_code(market: str) -> int:
    """把东财板块名称映射为编码 1~5。"""
    m = str(market)
    if '科创板' in m:
        return 2
    if '风险警示' in m:
        return 5
    if '上交所' in m:
        return 1
    if '创业板' in m:
        return 4
    if '深交所' in m:
        return 3
    return np.nan


def winsorize(s: pd.Series, lo=0.01, hi=0.99) -> pd.Series:
    """1%/99% 分位数缩尾：把超出分位的极端值截断到分位值。"""
    s = pd.to_numeric(s, errors='coerce')
    ql, qh = s.quantile(lo), s.quantile(hi)
    return s.clip(ql, qh)


def main():
    # 1. 读取原始抓取数据
    print('读取原始数据：%s' % RAW_CSV)
    raw = pd.read_csv(RAW_CSV, dtype={'CODE': str})
    raw['CODE'] = raw.CODE.str.zfill(6)
    n0 = len(raw)
    print('  原始记录数：%d' % n0)

    # 2. 按股票代码去重（同一股票保留第一条记录）
    raw = raw.drop_duplicates('CODE')
    print('  去重后：%d' % len(raw))

    # 3. 剔除 B 股、北交所股票
    def is_rejected_bj_bj(code: str) -> bool:
        return code.startswith(('900', '200', '8', '4', '920'))
    raw = raw[~raw.CODE.apply(is_rejected_bj_bj)].copy()
    print('  剔除 B 股/北交所后：%d' % len(raw))

    # 4. 关键财务字段转数值
    num_cols = ['REV_Y', 'NP_Y', 'RD_Y', 'PRATIO', 'STAFF', 'GPM', 'NPM', 'ROE',
                'LEV', 'CR', 'TAT', 'EPS', 'BPS', 'CFPS', 'REVGR', 'NPGR',
                'SHARES_Y', 'PRICE', 'TURN', 'MKTCAP_Q']
    for c in num_cols:
        raw[c] = pd.to_numeric(raw[c], errors='coerce')

    # 5. 剔除关键财务缺失（营收、净利润、每股净资产、研发支出缺失无法建模）
    raw = raw.dropna(subset=['REV_Y', 'NP_Y', 'BPS', 'RD_Y']).copy()
    print('  剔除关键财务缺失后：%d' % len(raw))

    # 6. 单位换算：元 -> 亿元；股 -> 亿股
    raw['REV'] = raw.REV_Y / 1e8
    raw['NP'] = raw.NP_Y / 1e8
    raw['RD'] = raw.RD_Y / 1e8
    raw['SHARES'] = raw.SHARES_Y / 1e8

    # 7. 派生分析变量
    raw['RDI'] = raw.RD / raw.REV * 100                      # 研发强度 = 研发支出/营收
    raw['RDPER'] = raw.PRATIO                                # 研发人员占比(%)
    raw['PB'] = raw.PRICE / raw.BPS                          # 市净率 = 股价/每股净资产
    # 市盈率：亏损(EPS<=0)记为缺失，不参与 PE 分析
    raw['PE'] = np.where(raw.EPS > 0, raw.PRICE / raw.EPS, np.nan)
    raw['MKTCAP'] = raw.PRICE * raw.SHARES                   # 总市值(亿元)
    raw['LOSS'] = (raw.NP < 0).astype(int)                   # 1=亏损 0=盈利
    raw['LNREV'] = np.log(raw.REV.clip(lower=0.0001))        # 营收取自然对数

    # 8. 行业、板块编码
    raw['SUBIND'] = raw.IND_NAME.map(SUBIND_MAP)
    raw['BOARD'] = raw.MARKET.apply(board_code)
    raw = raw.dropna(subset=['SUBIND', 'BOARD'])

    # 9. 连续比率变量 1%/99% 缩尾
    for c in WINSOR_COLS:
        if c in raw.columns:
            raw[c] = winsorize(raw[c])

    # 10. 整理输出表（按作业数据集顺序排列）
    cols = ['CODE', 'NAME', 'SUBIND', 'BOARD', 'REV', 'NP', 'SHARES', 'STAFF', 'RD',
            'RDI', 'RDPER', 'GPM', 'NPM', 'ROE', 'LEV', 'CR', 'TAT', 'EPS', 'BPS',
            'CFPS', 'REVGR', 'NPGR', 'MKTCAP', 'PE', 'PB', 'TURN', 'LOSS', 'LNREV']
    clean = raw[cols].copy().reset_index(drop=True)
    clean.insert(0, 'ID', range(1, len(clean) + 1))

    # 数值精度：金额/比率保留两位小数，周转率保留四位
    round2 = ['REV', 'NP', 'SHARES', 'RD', 'RDI', 'RDPER', 'GPM', 'NPM', 'ROE',
              'LEV', 'CR', 'EPS', 'BPS', 'CFPS', 'REVGR', 'NPGR', 'MKTCAP', 'PE',
              'PB', 'TURN', 'LNREV']
    for c in round2:
        clean[c] = clean[c].round(2)
    clean['TAT'] = clean.TAT.round(4)

    os.makedirs(OUT_DIR, exist_ok=True)

    # 11. 输出 Excel（数据 + 变量说明两张表）
    var_desc = pd.DataFrame(
        [{'变量名': k, '含义': v} for k, v in VAR_LABEL.items()])
    var_desc.loc[var_desc['变量名'] == 'SUBIND', '取值说明'] = '1=半导体 2=通信设备 3=计算机设备 4=软件开发 5=IT服务 6=元件 7=光学光电子 8=消费电子'
    var_desc.loc[var_desc['变量名'] == 'BOARD', '取值说明'] = '1=上交所主板 2=上交所科创板 3=深交所主板 4=深交所创业板 5=风险警示板'
    var_desc.loc[var_desc['变量名'] == 'LOSS', '取值说明'] = '0=盈利 1=亏损'
    with pd.ExcelWriter(XLSX_OUT, engine='openpyxl') as w:
        clean.to_excel(w, sheet_name='清洗后数据', index=False)
        var_desc.to_excel(w, sheet_name='变量说明', index=False)
    print('清洗后 Excel 已保存：%s（%d 行 × %d 列）' % (XLSX_OUT, clean.shape[0], clean.shape[1]))

    # 12. 输出可导入 SPSS 的 .sav（带变量标签与值标签）
    labels = {c: VAR_LABEL.get(c, '') for c in clean.columns}
    value_labels = {'SUBIND': SUBIND_LABEL, 'BOARD': BOARD_LABEL, 'LOSS': LOSS_LABEL}
    pyreadstat.write_sav(clean, SAV_OUT, column_labels=labels,
                         variable_value_labels=value_labels)
    print('导入 SPSS 的 SAV 已保存：%s' % SAV_OUT)
    print('清洗完成，可在 SPSS 中打开 05_导入SPSS数据.sav，再运行 SPSS语法_一键跑完.sps。')


if __name__ == '__main__':
    main()
