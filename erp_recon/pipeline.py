"""
ERP-Recon: 多平台财务对账引擎 — 主流水线

用法:
    from erp_recon import ERPReconPipeline
    pipeline = ERPReconPipeline(config)
    pipeline.run()
"""

import os
import sys
import sqlite3
import re
import json
from datetime import datetime
from pathlib import Path

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("❌ 请安装依赖: pip install pandas openpyxl")
    sys.exit(1)


# ============================================================
#  配置常量
# ============================================================

ALIPAY_COL_MAP = {
    '商户订单号': 'order_id', '支付宝交易号': 'alipay_trade_no',
    '交易时间': 'tx_time', '账务类型': 'account_type',
    '收入金额（+元）': 'income', '收入金额': 'income',
    '支出金额（-元）': 'expense', '支出金额': 'expense',
    '账户余额（元）': 'balance', '备注': 'remark',
    '业务基础订单号': 'base_order_id', '原始订单号': 'original_order_id',
    '商品说明': 'product_desc',
}

WECHAT_COL_MAP = {
    '交易时间': 'tx_time', '商户订单号': 'order_id',
    '微信支付订单号': 'wechat_trade_no', '金额(元)': 'amount', '金额': 'amount',
    '收/支': 'direction', '交易状态': 'status', '商品名称': 'product_name',
    '备注': 'remark', '手续费': 'fee', '费率': 'fee_rate',
}

JST_COL_MAP = {
    '线上订单号': 'order_id', '订单号': 'order_id', '款式编码': 'style_code',
    '商品名称': 'product_name', '数量': 'quantity', '实发金额': 'ship_amount',
    '实发数量': 'ship_quantity', '已发数量': 'ship_quantity',
    '发货时间': 'ship_time', '订单状态': 'order_status',
    '物流单号': 'tracking_no', '供应商': 'supplier',
}

ORDER_ID_PATTERN = re.compile(r'(?<!\d)(\d{19})(?!\d)')

FEE_KEYWORDS = {
    '技术服务费': ['技术服务费', '技术'],
    '天猫佣金': ['天猫佣金', '佣金'],
    '基础软件服务费': ['基础软件服务费', '基础'],
    '返点积分': ['返点'],
    '淘宝客佣金': ['淘宝客'],
    '公益捐赠': ['公益'],
    '花呗分期': ['花呗', '分期'],
    '分账': ['分账'],
}


# ============================================================
#  工具函数
# ============================================================

def find_header_row(filepath, keywords, max_scan=15):
    """扫描Excel前N行找到包含关键词的表头行"""
    wb = openpyxl.load_workbook(filepath, read_only=True)
    ws = wb.active
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan,
                                          values_only=True)):
        vals = [str(v).strip() for v in row if v is not None]
        for kw in keywords:
            if any(kw in v for v in vals):
                wb.close()
                return i
    wb.close()
    return 0


def extract_order_id(row):
    """三字段优先级提取19位订单号"""
    for field in ['order_id', '商户订单号']:
        val = str(row.get(field, '')).strip()
        if val and val != 'nan':
            m = ORDER_ID_PATTERN.search(val)
            if m:
                return m.group(1)
    for field in ['remark', '备注']:
        val = str(row.get(field, '')).strip()
        if val and val != 'nan':
            m = ORDER_ID_PATTERN.search(val)
            if m:
                return m.group(1)
    for field in ['base_order_id', 'original_order_id',
                  '业务基础订单号', '原始订单号']:
        val = str(row.get(field, '')).strip()
        if val and val != 'nan':
            m = ORDER_ID_PATTERN.search(val)
            if m:
                return m.group(1)
    return None


def classify_fee_type(remark):
    """根据备注识别费用类型"""
    remark = str(remark).lower()
    for fee_type, keywords in FEE_KEYWORDS.items():
        if any(kw.lower() in remark for kw in keywords):
            return fee_type
    return '其他费用'


def normalize_columns(df, col_map):
    """列名归一化"""
    renamed = {}
    for col in df.columns:
        col_clean = col.strip()
        if col_clean in col_map:
            renamed[col] = col_map[col_clean]
    for col in df.columns:
        if col not in renamed:
            col_clean = col.strip()
            for key, val in col_map.items():
                if key in col_clean or col_clean in key:
                    renamed[col] = val
                    break
    return df.rename(columns=renamed)


def standardize_amounts(df, cols):
    """金额标准化"""
    for col in cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.replace('¥', '', regex=False)
            df[col] = df[col].str.replace(',', '', regex=False)
            df[col] = df[col].str.replace(' ', '')
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)
    return df


def bulk_insert_sqlite(conn, table, df, batch_size=5000):
    """批量写入SQLite（PRAGMA优化）"""
    cur = conn.cursor()
    cur.execute('PRAGMA synchronous=OFF')
    cur.execute('PRAGMA journal_mode=OFF')
    cur.execute('PRAGMA cache_size=-64000')
    cur.execute('PRAGMA temp_store=MEMORY')
    cols = ', '.join(f'"{c}"' for c in df.columns)
    cur.execute(f'DROP TABLE IF EXISTS "{table}"')
    cur.execute(f'CREATE TABLE "{table}" ({cols})')
    ph = ', '.join(['?' for _ in df.columns])
    vals = [tuple(str(v) if pd.notna(v) else '')
            for v in df.itertuples(index=False)]
    for i in range(0, len(vals), batch_size):
        cur.executemany(
            f'INSERT INTO "{table}" VALUES ({ph})', vals[i:i + batch_size])
    conn.commit()


# ============================================================
#  Pipeline
# ============================================================

class ERPReconPipeline:
    """完整对账流水线"""

    def __init__(self, config):
        self.config = config
        self.db_path = config.get('db_path', 'recon.db')
        self.output_path = config.get('output', '对账报表.xlsx')
        self.conn = None

    def run(self):
        t0 = datetime.now()
        print("=" * 60)
        print(f"🏭 ERP Recon Pipeline — {t0.strftime('%Y-%m-%d %H:%M:%S')}")
        print("=" * 60)

        self.conn = sqlite3.connect(self.db_path)

        # Phase 1: 数据仓库
        print("\n[1/6] 📥 构建统一数据仓库...")
        stats = self._build_warehouse()
        print(f"      支付宝: {stats.get('alipay', 0):>8,} 行")
        print(f"      微信:   {stats.get('wechat', 0):>8,} 行")
        print(f"      聚水潭: {stats.get('jst_ship', 0):>8,} 行")

        # Phase 2: 订单匹配
        print("\n[2/6] 🔗 三平台订单匹配...")
        match_results = self._match_orders()
        print(f"      匹配率: {match_results.get('alipay_match_rate', 0):.1f}%")
        print(f"      一单多款: {match_results.get('multi_style_count', 0)}")

        # Phase 3: 款号嫁接
        print("\n[3/6] 🧬 款号嫁接...")
        grafted = self._graft_style_codes(match_results)
        print(f"      已嫁接: {len(grafted)} 条目")
        print(f"      款号数: {grafted['style_code'].nunique()}")

        # Phase 4: 费用分摊
        print("\n[4/6] 💰 费用分摊...")
        fees = self._allocate_fees(grafted)
        print(f"      费用条目: {len(fees)}")

        # Phase 5: 分销分佣
        print("\n[5/6] 👥 分销商分佣...")
        commission = self._calculate_commission(grafted)
        print(f"      佣金条目: {len(commission)}")

        # Phase 6: 报表
        print("\n[6/6] 📊 生成对账报表...")
        self._generate_report(grafted, commission, match_results)

        elapsed = (datetime.now() - t0).total_seconds()
        print(f"\n✅ 对账完成! 耗时: {elapsed:.1f}s")
        print(f"   报表: {self.output_path}")
        self._print_summary(match_results, grafted)

        self.conn.close()
        return match_results

    def _build_warehouse(self):
        """Phase 1"""
        stats = {}

        if 'alipay' in self.config:
            hr = find_header_row(self.config['alipay'],
                                 ['商户订单号', '支付宝交易号'])
            df = pd.read_excel(self.config['alipay'], header=hr)
            df = normalize_columns(df, ALIPAY_COL_MAP)
            df = standardize_amounts(df, ['income', 'expense', 'balance'])
            df['extracted_order_id'] = df.apply(extract_order_id, axis=1)
            bulk_insert_sqlite(self.conn, 'alipay_flow', df)
            stats['alipay'] = len(df)

        if 'wechat' in self.config:
            hr = find_header_row(self.config['wechat'],
                                 ['商户订单号', '金额(元)'])
            df = pd.read_excel(self.config['wechat'], header=hr)
            df = normalize_columns(df, WECHAT_COL_MAP)
            df = standardize_amounts(df, ['amount', 'fee'])
            df['extracted_order_id'] = df.apply(extract_order_id, axis=1)
            bulk_insert_sqlite(self.conn, 'wechat_txn', df)
            stats['wechat'] = len(df)

        if 'jst_ship' in self.config:
            hr = find_header_row(self.config['jst_ship'],
                                 ['线上订单号', '款式编码'])
            df = pd.read_excel(self.config['jst_ship'], header=hr)
            df = normalize_columns(df, JST_COL_MAP)
            df = standardize_amounts(df, ['ship_amount'])
            df = df[df['order_id'].notna() & (df['order_id'] != '')]
            bulk_insert_sqlite(self.conn, 'jst_shipment', df)
            stats['jst_ship'] = len(df)

        self.conn.commit()
        return stats

    def _match_orders(self):
        """Phase 2"""
        cur = self.conn.cursor()

        # 获取订单号集合
        cur.execute("SELECT DISTINCT extracted_order_id FROM alipay_flow "
                    "WHERE extracted_order_id IS NOT NULL "
                    "AND extracted_order_id != ''")
        alipay_set = set(r[0] for r in cur.fetchall())

        cur.execute("SELECT DISTINCT order_id FROM jst_shipment "
                    "WHERE order_id IS NOT NULL")
        jst_set = set(r[0] for r in cur.fetchall())

        cur.execute("SELECT DISTINCT extracted_order_id FROM wechat_txn "
                    "WHERE extracted_order_id IS NOT NULL "
                    "AND extracted_order_id != ''")
        wechat_set = set(r[0] for r in cur.fetchall())

        # 集合运算
        matched = alipay_set & jst_set
        alipay_only = alipay_set - jst_set - wechat_set
        jst_only = jst_set - alipay_set - wechat_set
        wechat_only = wechat_set - alipay_set - jst_set

        # 一单多款检测
        if matched:
            query = ("SELECT order_id, COUNT(DISTINCT style_code) as sc "
                     "FROM jst_shipment "
                     f"WHERE order_id IN ({','.join('?' for _ in range(min(1000, len(matched))))}) "
                     "GROUP BY order_id HAVING sc > 1")
            params = list(matched)[:1000]
            multi = cur.execute(query, params).fetchall()
        else:
            multi = []

        return {
            'alipay_total': len(alipay_set),
            'jst_total': len(jst_set),
            'wechat_total': len(wechat_set),
            'matched': matched,
            'alipay_matched': matched,
            'alipay_jst': matched,
            'alipay_only': alipay_only,
            'jst_only': jst_only,
            'wechat_only': wechat_only,
            'alipay_match_rate': len(matched) / len(alipay_set) * 100
                if alipay_set else 0,
            'multi_style_count': len(multi),
        }

    def _graft_style_codes(self, match_results):
        """Phase 3"""
        matched = match_results.get('matched', set())
        if not matched:
            return pd.DataFrame()

        # 读支付宝和聚水潭数据
        alipay_df = pd.read_sql("""
            SELECT extracted_order_id as order_id, account_type, income, expense
            FROM alipay_flow
        """, self.conn)

        jst_df = pd.read_sql("""
            SELECT order_id, style_code, product_name, ship_amount
            FROM jst_shipment
        """, self.conn)

        alipay_income = alipay_df[alipay_df['account_type'] == '在线支付']
        alipay_fees = alipay_df[alipay_df['account_type'].isin(
            ['收费', '分账', '转账'])].copy()
        alipay_fees['expense_abs'] = alipay_fees['expense'].abs()

        records = []
        for order_id in list(matched)[:10000]:  # 上限
            income_rows = alipay_income[alipay_income['order_id'] == order_id]
            total_income = income_rows['income'].sum()
            fee_rows = alipay_fees[alipay_fees['order_id'] == order_id]
            total_fees = fee_rows['expense_abs'].sum()
            shipments = jst_df[jst_df['order_id'] == order_id]

            if shipments.empty:
                records.append({
                    'order_id': order_id, 'style_code': '无发货记录',
                    'product_name': '', 'ship_amount': 0,
                    'allocation_ratio': 0, 'income_allocated': total_income,
                    'fee_allocated': 0, 'net_amount': total_income,
                    'status': 'ANOMALY',
                })
                continue

            total_ship = shipments['ship_amount'].sum()
            if total_ship == 0:
                total_ship = len(shipments)

            for _, s in shipments.iterrows():
                ratio = s['ship_amount'] / total_ship if total_ship > 0 else 1.0 / len(shipments)
                income_alloc = round(total_income * ratio, 2)
                fee_alloc = round(total_fees * ratio, 2)
                records.append({
                    'order_id': order_id,
                    'style_code': s['style_code'],
                    'product_name': s.get('product_name', ''),
                    'ship_amount': s['ship_amount'],
                    'allocation_ratio': round(ratio, 6),
                    'income_allocated': income_alloc,
                    'fee_allocated': fee_alloc,
                    'net_amount': round(income_alloc - fee_alloc, 2),
                    'status': 'MATCHED',
                })

        return pd.DataFrame(records)

    def _allocate_fees(self, grafted_df):
        """Phase 4"""
        if grafted_df.empty:
            return pd.DataFrame()

        alipay_df = pd.read_sql("""
            SELECT extracted_order_id as order_id, account_type, remark, expense
            FROM alipay_flow WHERE account_type IN ('收费','分账','转账')
        """, self.conn)

        records = []
        for _, row in grafted_df.iterrows():
            fees = alipay_df[alipay_df['order_id'] == row['order_id']]
            for _, f in fees.iterrows():
                records.append({
                    'order_id': row['order_id'],
                    'style_code': row['style_code'],
                    'fee_type': classify_fee_type(f.get('remark', '')),
                    'fee_amount': abs(float(f.get('expense', 0))),
                })
        return pd.DataFrame(records)

    def _calculate_commission(self, grafted_df, config_path=None):
        """Phase 5"""
        if grafted_df.empty:
            return pd.DataFrame()

        # 默认配置
        config = {
            'distributors': [
                {'name': '默认分销商', 'level': 1,
                 'commission_rate': 0.01, 'style_codes': ['ALL']},
            ],
            'commission_rules': {
                'max_commission_per_order': 5000,
            }
        }

        if config_path and os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)

        records = []
        for _, sale in grafted_df.iterrows():
            if sale['status'] != 'MATCHED':
                continue
            for dist in config['distributors']:
                codes = dist.get('style_codes', [])
                if 'ALL' in codes or sale['style_code'] in codes:
                    rate = dist['commission_rate']
                    commission = sale['net_amount'] * rate
                    cap = config.get('commission_rules', {}).get(
                        'max_commission_per_order', float('inf'))
                    commission = min(commission, cap)
                    records.append({
                        'order_id': sale['order_id'],
                        'style_code': sale['style_code'],
                        'distributor': dist['name'],
                        'distributor_level': dist['level'],
                        'net_sales': sale['net_amount'],
                        'commission_rate': rate,
                        'commission_amount': round(commission, 2),
                    })
        return pd.DataFrame(records)

    def _generate_report(self, grafted_df, commission_df, match_results):
        """Phase 6"""
        wb = openpyxl.Workbook()

        # 样式
        hf = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
        hfill = PatternFill('solid', fgColor='FF4472C4')
        cf = Font(name='Microsoft YaHei', size=10)
        even = PatternFill('solid', fgColor='FFF2F2F2')
        anom_bg = PatternFill('solid', fgColor='FFFFC7CE')
        thin = Border(
            left=Side('thin', 'FFD9D9D9'), right=Side('thin', 'FFD9D9D9'),
            top=Side('thin', 'FFD9D9D9'), bottom=Side('thin', 'FFD9D9D9'),
        )

        def write_header(ws, headers, row=1):
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row, c, h)
                cell.font = hf
                cell.fill = hfill
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = thin

        # Sheet 1: 对账总览
        ws1 = wb.active
        ws1.title = '对账总览'
        ws1.merge_cells('A1:D1')
        ws1['A1'] = 'ERP多平台对账报表'
        ws1['A1'].font = Font(name='Microsoft YaHei', size=16, bold=True)
        ws1['A2'] = f'生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}'
        ws1['A2'].font = Font(size=9, color='FF888888')

        overview = [
            ['指标', '数值'],
            ['支付宝订单总数', f"{match_results.get('alipay_total', 0):,}"],
            ['微信订单总数', f"{match_results.get('wechat_total', 0):,}"],
            ['聚水潭发货', f"{match_results.get('jst_total', 0):,}"],
            ['匹配成功', f"{match_results.get('alipay_match_rate', 0):.1f}%"],
            ['一单多款', match_results.get('multi_style_count', 0)],
            ['未匹配支付宝', len(match_results.get('alipay_only', set()))],
            ['未匹配聚水潭', len(match_results.get('jst_only', set()))],
        ]
        write_header(ws1, overview[0], row=4)
        for i, data in enumerate(overview[1:], 5):
            for c, v in enumerate(data, 1):
                cell = ws1.cell(i, c, v)
                cell.font = cf
                cell.border = thin
                if i % 2 == 1:
                    cell.fill = even

        ws1.column_dimensions['A'].width = 20
        ws1.column_dimensions['B'].width = 14

        # Sheet 2: 款号明细
        if not grafted_df.empty:
            ws2 = wb.create_sheet('款号明细')
            headers = ['订单号', '款号', '商品名', '发货金额',
                       '分摊比例', '分摊收入', '分摊费用', '净额', '状态']
            write_header(ws2, headers)
            for i, (_, row) in enumerate(grafted_df.iterrows(), 2):
                vals = [row.get(h, '') for h in
                        ['order_id', 'style_code', 'product_name',
                         'ship_amount', 'allocation_ratio',
                         'income_allocated', 'fee_allocated',
                         'net_amount', 'status']]
                for c, v in enumerate(vals, 1):
                    cell = ws2.cell(i, c, v)
                    cell.font = cf
                    cell.border = thin
                    if row.get('status') != 'MATCHED':
                        cell.fill = anom_bg
            ws2.column_dimensions['A'].width = 22
            ws2.column_dimensions['B'].width = 15
            ws2.column_dimensions['C'].width = 25

        # Sheet 3: 分佣
        if not commission_df.empty:
            ws3 = wb.create_sheet('分销商分佣')
            headers = ['订单号', '款号', '分销商', '层级',
                       '净销售额', '佣金比例', '佣金金额']
            write_header(ws3, headers)
            for i, (_, row) in enumerate(commission_df.iterrows(), 2):
                vals = [row.get(h, '') for h in
                        ['order_id', 'style_code', 'distributor',
                         'distributor_level', 'net_sales',
                         'commission_rate', 'commission_amount']]
                for c, v in enumerate(vals, 1):
                    cell = ws3.cell(i, c, v)
                    cell.font = cf
                    cell.border = thin
            ws3.column_dimensions['A'].width = 22
            ws3.column_dimensions['C'].width = 25

        # Sheet 4: 款号汇总
        if not grafted_df.empty:
            ws4 = wb.create_sheet('款号销售汇总')
            summary = (grafted_df[grafted_df['status'] == 'MATCHED']
                       .groupby('style_code')
                       .agg({'order_id': 'nunique', 'income_allocated': 'sum',
                             'fee_allocated': 'sum', 'net_amount': 'sum',
                             'product_name': 'first'})
                       .reset_index()
                       .sort_values('net_amount', ascending=False))
            headers = ['款号', '商品名', '订单数', '收入', '费用', '净额']
            write_header(ws4, headers)
            for i, (_, row) in enumerate(summary.iterrows(), 2):
                for c, h in enumerate(headers, 1):
                    val = row.get(h, '')
                    if h in ('收入', '费用', '净额'):
                        val = round(val, 2)
                    cell = ws4.cell(i, c, val)
                    cell.font = cf
                    cell.border = thin

        wb.save(self.output_path)

    def _print_summary(self, match_results, grafted_df):
        print("\n" + "=" * 60)
        print("📋 对账摘要")
        print("=" * 60)
        print(f"  支付宝订单:     {match_results.get('alipay_total', 0):>8,}")
        print(f"  微信订单:       {match_results.get('wechat_total', 0):>8,}")
        print(f"  聚水潭发货:     {match_results.get('jst_total', 0):>8,}")
        print(f"  ─────────────────────────────")
        print(f"  匹配率:         {match_results.get('alipay_match_rate', 0):>7.1%}")
        print(f"  一单多款:       {match_results.get('multi_style_count', 0):>8,}")
        if not grafted_df.empty:
            print(f"  款号数:         {grafted_df['style_code'].nunique():>8,}")
        print("=" * 60)


# ============================================================
#  CLI
# ============================================================

def main():
    import argparse
    parser = argparse.ArgumentParser(description='ERP-Recon 多平台对账引擎')
    parser.add_argument('mode', choices=['pipeline', 'build-db', 'match',
                                         'graft', 'report', 'verify',
                                         'collect'])
    parser.add_argument('--alipay', help='支付宝流水Excel路径')
    parser.add_argument('--wechat', help='微信支付Excel路径')
    parser.add_argument('--jst-ship', help='聚水潭发货单路径')
    parser.add_argument('--jst-return', help='聚水潭退货单路径')
    parser.add_argument('--style-catalog', help='款式编码表路径')
    parser.add_argument('--output', default='对账报表.xlsx')
    parser.add_argument('--db', default='recon.db')
    parser.add_argument('--commission-config', help='分销商配置JSON路径')
    args = parser.parse_args()

    if args.mode == 'pipeline':
        config = {
            'alipay': args.alipay, 'wechat': args.wechat,
            'jst_ship': args.jst_ship, 'jst_return': args.jst_return,
            'style_catalog': args.style_catalog,
            'db_path': args.db, 'output': args.output,
        }
        config = {k: v for k, v in config.items() if v is not None}
        pipeline = ERPReconPipeline(config)
        pipeline.run()
    else:
        print(f"模式 {args.mode} 实现中...")


if __name__ == '__main__':
    main()
