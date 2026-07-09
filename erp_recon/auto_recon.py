#!/usr/bin/env python
"""
ERP 全自动对账系统 — 天猫测(2)完整版本
=========================================
读取：天猫测(2).xlsx (8个sheet)
输出：对账报表.xlsx (7个sheet)
核心理念：支付宝订单号=JST线上订单号=99.2%匹配
"""

import os, sys, re, json, time
from datetime import datetime
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP

import pandas as pd
import numpy as np

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请安装 openpyxl: pip install openpyxl pandas numpy")
    sys.exit(1)


# ================================================================
#  全局配置
# ================================================================

SRC_FILE = r'C:\Users\18612\Desktop\企业erp数据嫁接，报表汇总\天猫测(2).xlsx'
OUT_DIR = Path(r'C:\Users\18612\Desktop\企业erp数据嫁接，报表汇总')
OUT_FILE = OUT_DIR / f'对账报表_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
DB_FILE = OUT_DIR / 'recon_temp.db'

# 支付宝费用类型 → 标准名称
FEE_CATEGORY_MAP = {
    '天猫佣金': ['天猫佣金', '类目软件服务费', '0030003', '佣金'],
    '基础软件服务费': ['基础软件服务费', '0030130'],
    '技术&服务费': ['技术&服务费', '0530288T', '技术'],
    '返点积分': ['返点积分', '返点'],
    '淘宝客佣金': ['淘宝客佣金', '淘宝客'],
    '公益捐赠': ['公益', '0110001'],
    '花呗分期': ['花呗', '分期'],
    '热浪引擎服务费': ['热浪引擎', '0530294'],
    '其他费用': [],
}


# ================================================================
#  类别：ERP Recon 自动对账引擎
# ================================================================

class AutoRecon:
    """全自动ERP对账引擎"""

    def __init__(self, src_path=SRC_FILE, out_path=OUT_FILE):
        self.src_path = Path(src_path)
        self.out_path = Path(out_path)
        self.t0 = time.time()
        self.data = {}       # 原始 DataFrame
        self.matched = {}    # 匹配结果
        self.report_data = {}  # 报表数据
        self.anomalies = []
        self.stats = {
            'shop': 'fed旗舰',
            'month': '2026-05',
        }

    def run(self):
        """完整流程"""
        print('=' * 70)
        print(f'🏭 FED 全自动ERP对账引擎 v2.0')
        print(f'   源文件: {self.src_path.name}')
        print(f'   输出:   {self.out_path.name}')
        print('=' * 70)

        try:
            self.step1_load_data()
            self.step2_clean_normalize()
            self.step3_match_orders()
            self.step4_graft_style_codes()
            self.step5_allocate_fees()
            self.step6_calculate_supplier_commission()
            self.step7_handle_returns()
            self.step8_generate_report()
            self.step9_print_summary()
        except Exception as e:
            import traceback
            print(f'\n❌ 错误: {e}')
            traceback.print_exc()
            return False

        elapsed = time.time() - self.t0
        print(f'\n✅ 对账完成! 耗时: {elapsed:.1f}s')
        print(f'   报表: {self.out_path}')
        return True

    # ---------------------------------------------------------------
    #  Step 1: 加载数据
    # ---------------------------------------------------------------

    def step1_load_data(self):
        print(f'\n[1/9] 📥 加载数据...')

        t1 = time.time()

        # 销售主体分析财务 (JST主表)
        self.data['sale'] = pd.read_excel(
            self.src_path, sheet_name='销售主体分析财务', header=0)
        print(f'  销售主体:     {len(self.data["sale"]):>8,} 行 ({time.time()-t1:.1f}s)')

        # 支付宝收款
        t1 = time.time()
        self.data['alipay'] = pd.read_excel(
            self.src_path, sheet_name='支付宝收款', header=0)
        print(f'  支付宝:       {len(self.data["alipay"]):>8,} 行 ({time.time()-t1:.1f}s)')

        # 微信收款
        t1 = time.time()
        self.data['wechat'] = pd.read_excel(
            self.src_path, sheet_name='微信收款', header=0)
        print(f'  微信:         {len(self.data["wechat"]):>8,} 行 ({time.time()-t1:.1f}s)')

        # 商品 (款式映射表，可选，当前流程未使用)
        self.data['product'] = pd.DataFrame()  # 跳过加载以节省时间

        # 售后
        t1 = time.time()
        self.data['after'] = pd.read_excel(
            self.src_path, sheet_name='售后主体分析', header=0)
        print(f'  售后:         {len(self.data["after"]):>8,} 行 ({time.time()-t1:.1f}s)')

        # ia (发货明细)
        t1 = time.time()
        self.data['ia'] = pd.read_excel(
            self.src_path, sheet_name='ia', header=0)
        self.data['ia'] = self.data['ia'].dropna(how='all')
        print(f'  ia发货明细:   {len(self.data["ia"]):>8,} 行 ({time.time()-t1:.1f}s)')

        # Sheet6 (订单汇总)
        t1 = time.time()
        self.data['summary'] = pd.read_excel(
            self.src_path, sheet_name='Sheet6', header=2)
        self.data['summary'] = self.data['summary'].dropna(how='all')
        print(f'  Sheet6汇总:   {len(self.data["summary"]):>8,} 行')

        # Sheet5 (订单明细)
        self.data['detail'] = pd.read_excel(
            self.src_path, sheet_name='Sheet5', header=0)
        self.data['detail'] = self.data['detail'].dropna(how='all')
        print(f'  Sheet5明细:   {len(self.data["detail"]):>8,} 行')

    # ---------------------------------------------------------------
    #  Step 2: 清洗与归一化
    # ---------------------------------------------------------------

    def step2_clean_normalize(self):
        print(f'\n[2/9] 🧹 清洗与归一化...')

        # --- 2a. JST 销售主表 ---
        df = self.data['sale']
        df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
        df['款式编码'] = df['款式编码'].astype(str).str.strip()
        df['商品编码'] = df['商品编码'].astype(str).str.strip()
        # 金额字段转数值
        for col in ['实发金额', '销售金额', '销售成本', '销售毛利',
                     '实发数量', '销售数量', '售价', '基本金额',
                     '运费收入', '运费支出', '优惠金额']:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
        df['店铺'] = df['店铺'].astype(str).str.strip()
        # 标记空款号和空供应商
        df['款式编码'] = df['款式编码'].fillna('未知款号').replace('', '未知款号').replace('nan', '未知款号')
        df['供应商'] = df['供应商'].fillna('未知供应商').replace('', '未知供应商').replace('nan', '未知供应商')
        print(f'  JST订单: {df["线上订单号"].nunique():,} 唯一, '
              f'{df[df["款式编码"]!="未知款号"]["款式编码"].nunique():,} 款号, '
              f'{(df["款式编码"]=="未知款号").sum()} 行无款号')

        # --- 2b. 支付宝 ---
        df = self.data['alipay']
        df['订单'] = df['订单'].astype(str).str.strip()
        for col in ['收入（+元）', '支出（-元）', '账户余额（元）', '服务费（元）']:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
        df['账务类型'] = df['账务类型'].astype(str).str.strip()
        # 分类：是否在线支付（收入）vs 费用
        df['is_income'] = df['账务类型'] == '在线支付'
        df['is_fee'] = df['账务类型'].isin(['转账', '分账', '收费'])
        df['is_refund'] = df['账务类型'].str.contains('退款', na=False)
        # 费用类型归类
        df['fee_category'] = df.apply(self._classify_fee, axis=1)
        print(f'  支付宝: {df["订单"].nunique():,} 订单, '
              f'在线支付{df["is_income"].sum():,}笔, '
              f'费用{df["is_fee"].sum():,}笔')

        # --- 2c. 微信 ---
        df = self.data['wechat']
        df['淘宝订单编号'] = df['淘宝订单编号'].astype(str).str.strip()
        for col in ['收入金额（元）', '支出金额']:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
        df['入账类型'] = df['入账类型'].astype(str).str.strip()
        print(f'  微信: {df["淘宝订单编号"].nunique():,} 订单')

        # --- 2d. ia ---
        df = self.data['ia']
        df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
        df['实发金额'] = pd.to_numeric(df['实发金额'], errors='coerce').fillna(0)
        df['实发数量'] = pd.to_numeric(df['实发数量'], errors='coerce').fillna(0)
        print(f'  ia: {df["线上订单号"].nunique():,} 订单')

        # --- 2e. 售后 ---
        df = self.data['after']
        df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
        for col in ['退货金额', '实际入库金额', '退货成本金额']:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
        print(f'  售后: {df["线上订单号"].nunique():,} 订单')

    def _classify_fee(self, row):
        """根据备注/业务描述归类费用类型"""
        text = str(row.get('备注', '')) + ' ' + str(row.get('业务描述', ''))
        text_lower = text.lower()
        for fee_type, keywords in FEE_CATEGORY_MAP.items():
            if any(kw.lower() in text_lower for kw in keywords):
                return fee_type
        # 按账务类型兜底
        at = row.get('账务类型', '')
        if at == '转账': return '天猫佣金'
        if at == '分账': return '基础软件服务费'
        if at == '收费': return '其他收费'
        return '其他'

    # ---------------------------------------------------------------
    #  Step 3: 订单匹配
    # ---------------------------------------------------------------

    def step3_match_orders(self):
        print(f'\n[3/9] 🔗 三平台订单匹配...')

        sale = self.data['sale']
        ali = self.data['alipay']
        wx = self.data['wechat']

        # JST 唯一订单号
        jst_orders = set(sale['线上订单号'].unique())

        # 支付宝 唯一订单号
        ali_orders = set(ali['订单'].unique())

        # 微信 唯一订单号
        wx_orders = set(wx['淘宝订单编号'].unique())

        # 匹配
        jst_ali_matched = jst_orders & ali_orders
        jst_only = jst_orders - ali_orders
        ali_only = ali_orders - jst_orders

        # 微信特殊处理：检查格式是否不同
        # 尝试将JST订单号与微信匹配
        jst_wx_matched = set()
        for wo in wx_orders:
            if wo in jst_orders:
                jst_wx_matched.add(wo)

        # 如果为0，尝试截断匹配（微信可能缺几位）
        if len(jst_wx_matched) == 0 and wx_orders:
            # 检查微信订单号长度
            wx_lens = set(len(o) for o in wx_orders if o != 'nan')
            jst_lens = set(len(o) for o in jst_orders if o != 'nan')
            print(f'  微信订单号长度: {wx_lens}, JST订单号长度: {jst_lens}')
            # 尝试后19位匹配
            for wo in wx_orders:
                if len(wo) >= 19:
                    suffix = wo[-19:]
                    if suffix in jst_orders:
                        jst_wx_matched.add(suffix)

        self.matched = {
            'jst_ali': jst_ali_matched,
            'jst_only': jst_only,
            'ali_only': ali_only,
            'jst_wx': jst_wx_matched,
            'jst_total': len(jst_orders),
            'ali_total': len(ali_orders),
            'wx_total': len(wx_orders),
            'ali_match_rate': len(jst_ali_matched) / len(jst_orders) * 100 if jst_orders else 0,
            'wx_match_rate': len(jst_wx_matched) / len(jst_orders) * 100 if jst_orders else 0,
        }

        print(f'  JST总订单:     {len(jst_orders):>8,}')
        print(f'  支付宝总订单:  {len(ali_orders):>8,}')
        print(f'  JST∩支付宝:    {len(jst_ali_matched):>8,}  ({self.matched["ali_match_rate"]:.1f}%)')
        print(f'  JST∩微信:      {len(jst_wx_matched):>8,}  ({self.matched["wx_match_rate"]:.1f}%)')
        print(f'  仅JST:         {len(jst_only):>8,}')
        print(f'  仅支付宝:      {len(ali_only):>8,}')

    # ---------------------------------------------------------------
    #  Step 4: 款号嫁接
    # ---------------------------------------------------------------

    def step4_graft_style_codes(self):
        print(f'\n[4/9] 🧬 款号嫁接与金额回退验证...')

        sale = self.data['sale']
        ali = self.data['alipay']
        matched_orders = self.matched['jst_ali']

        # 构建订单→款式列表的索引（JST侧）
        order_styles = sale[sale['线上订单号'].isin(matched_orders)].copy()

        # 构建支付宝收入索引（订单→总收入）
        ali_income_map = (
            ali[ali['is_income']]
            .groupby('订单')['收入（+元）']
            .sum()
            .to_dict()
        )

        # 支付宝费用索引（订单→总费用）
        ali_fee_map = (
            ali[ali['is_fee']]
            .groupby('订单')['支出（-元）']
            .sum()
            .apply(abs)
            .to_dict()
        )

        # 对每个订单的每个款号进行嫁接 + 金额验证
        grafted = []
        amount_issues = []

        # 按订单分组处理
        for order_id, group in order_styles.groupby('线上订单号'):
            ali_income = ali_income_map.get(order_id, 0)
            ali_fees = abs(ali_fee_map.get(order_id, 0))
            total_ship = group['实发金额'].sum()

            if total_ship == 0:
                total_ship = len(group)  # 防除零

            for _, row in group.iterrows():
                style_code = row['款式编码']
                ship_amt = float(row['实发金额'])
                ratio = ship_amt / total_ship if total_ship > 0 else 1.0 / len(group)
                income_alloc = round(ali_income * ratio, 2)
                fee_alloc = round(ali_fees * ratio, 2)
                net = round(income_alloc - fee_alloc, 2)
                cost = float(row.get('销售成本', 0))
                gross = round(income_alloc - fee_alloc - cost, 2)

                grafted.append({
                    'order_id': order_id,
                    'style_code': style_code,
                    'product_code': row.get('商品编码', ''),
                    'product_name': row.get('线上商品名', ''),
                    'supplier': row.get('供应商', ''),
                    'ship_qty': int(row.get('实发数量', 0)),
                    'ship_amount': ship_amt,
                    'sale_amount': float(row.get('销售金额', 0)),
                    'cost': cost,
                    'ali_income': ali_income,
                    'ali_fee_total': ali_fees,
                    'allocation_ratio': round(ratio, 6),
                    'income_allocated': income_alloc,
                    'fee_allocated': fee_alloc,
                    'gross_profit': gross,
                    'net_amount': net,
                })

            # 金额回退验证
            total_allocated = sum(
                round(ali_income * (float(g['ship_amount']) / total_ship), 2)
                for g in grafted[-len(group):]
            )
            diff = round(abs(ali_income - total_allocated), 2)
            if diff > 0.01:
                amount_issues.append({
                    'order_id': order_id,
                    'ali_income': ali_income,
                    'allocated': total_allocated,
                    'diff': diff,
                })

        self.report_data['grafted'] = pd.DataFrame(grafted)
        self.anomalies.extend(amount_issues)

        print(f'  款号嫁接: {len(grafted):>8,} 条目')
        print(f'  唯一款号: {self.report_data["grafted"]["style_code"].nunique():>8,}')
        print(f'  金额差异: {len(amount_issues):>8,} 笔')

    # ---------------------------------------------------------------
    #  Step 5: 费用分摊
    # ---------------------------------------------------------------

    def step5_allocate_fees(self):
        print(f'\n[5/9] 💰 费用分摊...')

        ali = self.data['alipay']
        grafted = self.report_data['grafted']

        fee_records = []
        for _, g_row in grafted.iterrows():
            order_id = g_row['order_id']
            ratio = g_row['allocation_ratio']
            order_fees = ali[
                (ali['订单'] == order_id) & (ali['is_fee'])
            ]
            for _, f_row in order_fees.iterrows():
                fee_amt = abs(float(f_row['支出（-元）']))
                allocated = round(fee_amt * ratio, 2)
                if allocated > 0:
                    fee_records.append({
                        'order_id': order_id,
                        'style_code': g_row['style_code'],
                        'fee_category': f_row.get('fee_category', '其他'),
                        'account_type': f_row['账务类型'],
                        'fee_total': round(fee_amt, 2),
                        'allocation_ratio': ratio,
                        'fee_allocated': allocated,
                        'remark': str(f_row.get('备注', ''))[:80],
                    })

        self.report_data['fees'] = pd.DataFrame(fee_records) if fee_records else pd.DataFrame()

        # 费用类型汇总
        if not self.report_data['fees'].empty:
            fee_summary = (
                self.report_data['fees']
                .groupby('fee_category')
                .agg(
                    总笔数=('fee_allocated', 'count'),
                    总金额=('fee_allocated', 'sum'),
                )
                .sort_values('总金额', ascending=False)
            )
            print(f'  费用条目: {len(fee_records):>8,}')
            for cat, row in fee_summary.iterrows():
                print(f'    {cat:16s}: {row["总金额"]:>10,.2f} ({int(row["总笔数"]):,}笔)')

    # ---------------------------------------------------------------
    #  Step 6: 供应商分佣（替代分销商分佣）
    # ---------------------------------------------------------------

    def step6_calculate_supplier_commission(self):
        print(f'\n[6/9] 👥 供应商分佣计算...')

        grafted = self.report_data['grafted']

        # 按供应商汇总
        supplier_summary = (
            grafted.groupby('supplier')
            .agg(
                订单数=('order_id', 'nunique'),
                款式数=('style_code', 'nunique'),
                总发货金额=('ship_amount', 'sum'),
                总收入分配=('income_allocated', 'sum'),
                总费用分摊=('fee_allocated', 'sum'),
                总净额=('net_amount', 'sum'),
                总成本=('cost', 'sum'),
                总毛利=('gross_profit', 'sum'),
            )
            .reset_index()
            .sort_values('总净额', ascending=False)
        )

        # 计算佣金（按净额的固定比例，默认1%作为参照）
        supplier_summary['commission_rate'] = 0.01
        supplier_summary['commission_amount'] = (
            supplier_summary['总净额'] * supplier_summary['commission_rate']
        ).round(2)

        self.report_data['supplier_commission'] = supplier_summary

        # 款式维度的供应商分析
        style_supplier = (
            grafted.groupby(['style_code', 'supplier'])
            .agg(订单数=('order_id', 'nunique'), 净额=('net_amount', 'sum'))
            .reset_index()
            .sort_values('净额', ascending=False)
        )
        self.report_data['style_supplier'] = style_supplier

        print(f'  供应商数: {len(supplier_summary)}')
        top5 = supplier_summary.head(5)
        for _, r in top5.iterrows():
            print(f'    {r["supplier"][:30]:30s}: 净额¥{r["总净额"]:>10,.2f}')

    # ---------------------------------------------------------------
    #  Step 7: 售后处理
    # ---------------------------------------------------------------

    def step7_handle_returns(self):
        print(f'\n[7/9] 🔄 售后处理...')

        after = self.data['after']
        grafted = self.report_data['grafted']

        # 售后按订单汇总
        after_summary = (
            after.groupby('线上订单号')
            .agg(
                退货单数=('售后单号', 'nunique'),
                退货总金额=('退货金额', 'sum'),
                实际入库金额=('实际入库金额', 'sum'),
                售后分类=('售后分类', lambda x: ','.join(str(v) for v in x.unique()[:5] if pd.notna(v))),
            )
            .reset_index()
        )

        # 与已匹配订单关联
        after_summary.columns = ['order_id', '退货单数', '退货总金额',
                                  '实际入库金额', '售后分类']
        after_summary['in_jst'] = after_summary['order_id'].isin(
            self.matched['jst_ali'])

        # 订单级别的退款影响分析
        merged = after_summary.merge(
            grafted.groupby('order_id').agg(
                JST总金额=('ship_amount', 'sum'),
                JST净额=('net_amount', 'sum'),
            ).reset_index(),
            on='order_id', how='left'
        )
        merged['退款占比'] = (
            merged['退货总金额'] / merged['JST总金额']
        ).fillna(0).round(4)

        self.report_data['returns'] = merged

        total_refund = merged['退货总金额'].sum()
        print(f'  售后订单: {len(merged):,} 单')
        print(f'  总退款:    ¥{total_refund:,.2f}')

    # ---------------------------------------------------------------
    #  Step 8: 报表生成
    # ---------------------------------------------------------------

    def step8_generate_report(self):
        print(f'\n[8/9] 📊 生成对账报表...')

        wb = openpyxl.Workbook()

        # ---- 样式定义 ----
        fmt_title = Font(name='Microsoft YaHei', size=16, bold=True, color='FF1A1A2E')
        fmt_subtitle = Font(name='Microsoft YaHei', size=9, color='FF888888')
        fmt_header = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
        fill_header = PatternFill('solid', fgColor='FF4472C4')
        fmt_cell = Font(name='Microsoft YaHei', size=10)
        fmt_money = '#,##0.00'
        fill_even = PatternFill('solid', fgColor='FFF5F5F5')
        fill_anomaly = PatternFill('solid', fgColor='FFFFC7CE')
        fill_success = PatternFill('solid', fgColor='FFC6EFCE')
        thin_border = Border(
            left=Side('thin', 'FFD9D9D9'), right=Side('thin', 'FFD9D9D9'),
            top=Side('thin', 'FFD9D9D9'), bottom=Side('thin', 'FFD9D9D9'),
        )

        def set_header(ws, headers, row=1):
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row, c, h)
                cell.font = fmt_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal='center', vertical='center',
                                           wrap_text=True)
                cell.border = thin_border

        def write_rows(ws, data, headers, start_row=2, money_cols=None):
            """写数据行，支持交替色和金额格式"""
            if money_cols is None:
                money_cols = set()
            for i, row_data in enumerate(data):
                r = start_row + i
                for c, h in enumerate(headers, 1):
                    val = row_data.get(h, '') if isinstance(row_data, dict) else (
                        row_data[c-1] if isinstance(row_data, (list, tuple)) else '')
                    cell = ws.cell(r, c, val)
                    cell.font = fmt_cell
                    cell.border = thin_border
                    if h in money_cols and isinstance(val, (int, float)):
                        cell.number_format = fmt_money
                    if i % 2 == 1:
                        cell.fill = fill_even

        # ================================================================
        #  Sheet 1: 对账总览
        # ================================================================
        ws1 = wb.active
        ws1.title = '对账总览'

        ws1.merge_cells('A1:F1')
        ws1['A1'] = 'FED 全自动ERP对账报表'
        ws1['A1'].font = fmt_title
        ws1['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws1.row_dimensions[1].height = 35

        ws1.merge_cells('A2:F2')
        ws1['A2'] = f'生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}  |  数据源: {self.src_path.name}'
        ws1['A2'].font = fmt_subtitle
        ws1['A2'].alignment = Alignment(horizontal='center')

        # 匹配概况
        r = 4
        ws1.cell(r, 1, '📊 三平台匹配概况').font = Font(name='Microsoft YaHei', size=13,
                                                       bold=True, color='FF1A1A2E')
        r += 1
        m = self.matched
        overview = [
            ['指标', '数值', '说明'],
            ['JST销售订单总数', f"{m['jst_total']:,}", '聚水潭ERP发货订单'],
            ['支付宝交易订单', f"{m['ali_total']:,}", '支付宝收款中的唯一订单'],
            ['微信交易订单', f"{m['wx_total']:,}", '微信收款中的唯一订单'],
            ['JST↔支付宝匹配', f"{len(m['jst_ali']):,}",
             f"匹配率 {m['ali_match_rate']:.1f}%"],
            ['JST↔微信匹配', f"{len(m['jst_wx']):,}",
             f"匹配率 {m['wx_match_rate']:.1f}%"],
            ['仅JST(无支付宝)', f"{len(m['jst_only']):,}",
             '需人工核查（可能是手工单/线下单）'],
            ['仅支付宝(无JST)', f"{len(m['ali_only']):,}",
             '非交易记录(转账/保证金/提现等)'],
        ]
        set_header(ws1, overview[0], r)
        for i, row_data in enumerate(overview[1:], r+1):
            for c, v in enumerate(row_data, 1):
                cell = ws1.cell(i, c, v)
                cell.font = fmt_cell
                cell.border = thin_border

        # 金额概况
        r += len(overview) + 2
        ws1.cell(r, 1, '💰 金额概况').font = Font(name='Microsoft YaHei', size=13,
                                                    bold=True, color='FF1A1A2E')
        r += 1
        ali_income = self.data['alipay'][self.data['alipay']['is_income']]['收入（+元）'].sum()
        ali_fees = abs(self.data['alipay'][self.data['alipay']['is_fee']]['支出（-元）'].sum())
        wx_income = self.data['wechat']['收入金额（元）'].sum()
        jst_ship = self.data['sale']['实发金额'].sum()
        after_refund = self.report_data['returns']['退货总金额'].sum() if 'returns' in self.report_data else 0

        money_data = [
            ['JST总实发金额', jst_ship],
            ['支付宝在线支付收入', ali_income],
            ['支付宝费用总计', ali_fees],
            ['微信收款总计', wx_income],
            ['售后总退款', after_refund],
            ['预估净收入', ali_income - ali_fees + wx_income - after_refund],
        ]
        set_header(ws1, ['指标', '金额(元)'], r)
        for i, (label, amt) in enumerate(money_data, r+1):
            ws1.cell(i, 1, label).font = fmt_cell
            ws1.cell(i, 1).border = thin_border
            c = ws1.cell(i, 2, round(amt, 2))
            c.font = fmt_cell
            c.number_format = fmt_money
            c.border = thin_border

        # 一单多款统计
        r += len(money_data) + 2
        multi_count = self.report_data['grafted'].groupby('order_id').size()
        multi_count = (multi_count > 1).sum()
        ws1.cell(r, 1, '📦 一单多款统计').font = Font(name='Microsoft YaHei', size=13,
                                                      bold=True, color='FF1A1A2E')
        r += 1
        for label, val in [
            ('一单多款订单数', multi_count),
            ('占比', f'{multi_count/len(self.matched["jst_ali"])*100:.1f}%' if self.matched['jst_ali'] else '0%'),
            ('总款号数', self.report_data['grafted']['style_code'].nunique()),
            ('供应商数', len(self.report_data.get('supplier_commission', pd.DataFrame()))),
        ]:
            ws1.cell(r, 1, label).font = fmt_cell
            ws1.cell(r, 1).border = thin_border
            ws1.cell(r, 2, val).font = fmt_cell
            ws1.cell(r, 2).border = thin_border
            r += 1

        ws1.column_dimensions['A'].width = 22
        ws1.column_dimensions['B'].width = 16
        ws1.column_dimensions['C'].width = 35

        # ================================================================
        #  Sheet 2: 订单匹配明细
        # ================================================================
        ws2 = wb.create_sheet('订单匹配明细')
        grafted = self.report_data['grafted']
        headers2 = ['订单号', '款号', '商品编码', '供应商',
                     '实发数量', '实发金额', '销售金额', '成本',
                     '支付宝收入', '费用总计', '分摊比例',
                     '分摊收入', '分摊费用', '毛利', '净额']
        set_header(ws2, headers2)

        money2 = {'实发金额', '销售金额', '成本', '支付宝收入', '费用总计',
                   '分摊收入', '分摊费用', '毛利', '净额'}
        batch_size = 5000
        total_rows = len(grafted)
        for start in range(0, total_rows, batch_size):
            end = min(start + batch_size, total_rows)
            batch = grafted.iloc[start:end]
            for i, (_, row) in enumerate(batch.iterrows()):
                r = start + i + 2
                vals = {
                    '订单号': row['order_id'],
                    '款号': row['style_code'],
                    '商品编码': str(row.get('product_code', '')),
                    '供应商': str(row.get('supplier', ''))[:30],
                    '实发数量': int(row['ship_qty']),
                    '实发金额': row['ship_amount'],
                    '销售金额': row['sale_amount'],
                    '成本': row['cost'],
                    '支付宝收入': row['ali_income'],
                    '费用总计': row['ali_fee_total'],
                    '分摊比例': row['allocation_ratio'],
                    '分摊收入': row['income_allocated'],
                    '分摊费用': row['fee_allocated'],
                    '毛利': row['gross_profit'],
                    '净额': row['net_amount'],
                }
                for c, h in enumerate(headers2, 1):
                    val = vals.get(h, '')
                    cell = ws2.cell(r, c, val)
                    cell.font = fmt_cell
                    cell.border = thin_border
                    if h in money2:
                        cell.number_format = fmt_money

        ws2.column_dimensions['A'].width = 22
        ws2.column_dimensions['B'].width = 15
        ws2.column_dimensions['C'].width = 18
        ws2.column_dimensions['D'].width = 35

        # ================================================================
        #  Sheet 3: 支付宝费用明细
        # ================================================================
        ws3 = wb.create_sheet('支付宝费用明细')
        if not self.report_data['fees'].empty:
            fees = self.report_data['fees']
            headers3 = ['订单号', '款号', '费用类别', '账务类型',
                         '费用总额', '分摊比例', '分摊金额', '备注']
            set_header(ws3, headers3)
            money3 = {'费用总额', '分摊金额'}
            for i, (_, row) in enumerate(fees.iterrows()):
                r = i + 2
                vals = {
                    '订单号': row['order_id'],
                    '款号': row['style_code'],
                    '费用类别': row['fee_category'],
                    '账务类型': row['account_type'],
                    '费用总额': row['fee_total'],
                    '分摊比例': round(row['allocation_ratio'], 4),
                    '分摊金额': row['fee_allocated'],
                    '备注': str(row.get('remark', ''))[:60],
                }
                for c, h in enumerate(headers3, 1):
                    val = vals.get(h, '')
                    cell = ws3.cell(r, c, val)
                    cell.font = fmt_cell
                    cell.border = thin_border
                    if h in money3:
                        cell.number_format = fmt_money

            # 费用类型汇总
            r = len(fees) + 4
            ws3.cell(r, 1, '📋 费用类型汇总').font = Font(name='Microsoft YaHei', size=12,
                                                          bold=True)
            r += 1
            fee_summary = fees.groupby('fee_category').agg(
                总笔数=('fee_allocated', 'count'),
                总金额=('fee_allocated', 'sum'),
            ).sort_values('总金额', ascending=False).reset_index()
            for i, (_, row) in enumerate(fee_summary.iterrows()):
                ws3.cell(r+i, 1, row['fee_category']).font = fmt_cell
                c = ws3.cell(r+i, 2, round(row['总金额'], 2))
                c.font = fmt_cell
                c.number_format = fmt_money
                ws3.cell(r+i, 3, int(row['总笔数'])).font = fmt_cell

        # ================================================================
        #  Sheet 4: 款号销售汇总
        # ================================================================
        ws4 = wb.create_sheet('款号销售汇总')
        style_summary = (
            grafted.groupby('style_code')
            .agg(
                订单数=('order_id', 'nunique'),
                总销量=('ship_qty', 'sum'),
                总发货金额=('ship_amount', 'sum'),
                总成本=('cost', 'sum'),
                总收入分配=('income_allocated', 'sum'),
                总费用分摊=('fee_allocated', 'sum'),
                总毛利=('gross_profit', 'sum'),
                总净额=('net_amount', 'sum'),
                主要供应商=('supplier', lambda x: x.mode().iloc[0] if not x.mode().empty else ''),
            )
            .reset_index()
            .sort_values('总净额', ascending=False)
        )
        headers4 = ['款号', '订单数', '总销量', '发货金额', '成本',
                     '收入分配', '费用分摊', '毛利', '净额', '主要供应商']
        col_map4 = {
            '款号': 'style_code', '订单数': '订单数', '总销量': '总销量',
            '发货金额': '总发货金额', '成本': '总成本',
            '收入分配': '总收入分配', '费用分摊': '总费用分摊',
            '毛利': '总毛利', '净额': '总净额', '主要供应商': '主要供应商',
        }
        set_header(ws4, headers4)
        money4 = {'发货金额', '成本', '收入分配', '费用分摊', '毛利', '净额'}
        for i, (_, row) in enumerate(style_summary.iterrows()):
            r = i + 2
            for c, h in enumerate(headers4, 1):
                col = col_map4.get(h, h)
                val = row.get(col, '')
                cell = ws4.cell(r, c, val)
                cell.font = fmt_cell
                cell.border = thin_border
                if h in money4:
                    cell.number_format = fmt_money

        # ================================================================
        #  Sheet 5: 供应商分佣
        # ================================================================
        ws5 = wb.create_sheet('供应商分佣')
        if 'supplier_commission' in self.report_data:
            sc = self.report_data['supplier_commission']
            headers5 = ['供应商', '订单数', '款式数', '发货金额',
                         '收入分配', '费用分摊', '净额', '成本', '毛利',
                         '佣金比例', '佣金金额']
            set_header(ws5, headers5)
            money5 = {'发货金额', '收入分配', '费用分摊', '净额', '成本', '毛利', '佣金金额'}
            for i in range(len(sc)):
                r = i + 2
                row = sc.iloc[i]
                vals_row = [
                    row['supplier'], row['订单数'], row['款式数'],
                    row['总发货金额'], row['总收入分配'], row['总费用分摊'],
                    row['总净额'], row['总成本'], row['总毛利'],
                    row['commission_rate'], row['commission_amount'],
                ]
                for c, val in enumerate(vals_row, 1):
                    cell = ws5.cell(r, c, val)
                    h = headers5[c-1]
                    cell.font = fmt_cell
                    cell.border = thin_border
                    if h in money5:
                        cell.number_format = '#,##0.00'
                    if h == '佣金比例':
                        cell.number_format = '0.00%'

        # ================================================================
        #  Sheet 6: 售后分析
        # ================================================================
        ws6 = wb.create_sheet('售后分析')
        if 'returns' in self.report_data:
            returns = self.report_data['returns']
            headers6 = ['订单号', '退货单数', '退货总金额', '实际入库金额',
                         '在JST中', '退款占比', '售后分类']
            col_map6 = {
                '订单号': 'order_id', '退货单数': '退货单数',
                '退货总金额': '退货总金额', '实际入库金额': '实际入库金额',
                '在JST中': 'in_jst', '退款占比': '退款占比',
                '售后分类': '售后分类',
            }
            set_header(ws6, headers6)
            money6 = {'退货总金额', '实际入库金额'}
            for i, (_, row) in enumerate(returns.iterrows()):
                r = i + 2
                for c, h in enumerate(headers6, 1):
                    col = col_map6.get(h, h)
                    val = row.get(col, '')
                    cell = ws6.cell(r, c, val)
                    cell.font = fmt_cell
                    cell.border = thin_border
                    if h in money6:
                        cell.number_format = fmt_money
                    if h == '退款占比':
                        cell.number_format = '0.00%'

        # ================================================================
        #  Sheet 7: 异常告警
        # ================================================================
        ws7 = wb.create_sheet('异常告警')

        # 金额差异
        r = 1
        ws7.cell(r, 1, '⚠️ 金额回退验证异常').font = Font(name='Microsoft YaHei', size=12,
                                                       bold=True, color='FF9C0006')
        r += 1
        headers7 = ['订单号', '支付宝收入', '分摊总额', '差异']
        set_header(ws7, headers7, r)
        r += 1
        for issue in self.anomalies[:500]:  # 最多500条
            ws7.cell(r, 1, issue['order_id']).font = fmt_cell
            ws7.cell(r, 2, issue['ali_income']).font = fmt_cell
            ws7.cell(r, 2).number_format = fmt_money
            ws7.cell(r, 3, issue['allocated']).font = fmt_cell
            ws7.cell(r, 3).number_format = fmt_money
            diff_cell = ws7.cell(r, 4, issue['diff'])
            diff_cell.font = Font(name='Microsoft YaHei', size=10,
                                  color='FFFF0000', bold=True)
            diff_cell.number_format = fmt_money
            r += 1

        # 仅JST订单
        r += 2
        ws7.cell(r, 1, '📋 仅JST(无支付宝匹配)订单').font = Font(name='Microsoft YaHei',
                                                           size=12, bold=True)
        r += 1
        jst_only_list = list(self.matched['jst_only'])[:500]
        if jst_only_list:
            ws7.cell(r, 1, '订单号').font = fmt_header
            for i, oid in enumerate(jst_only_list):
                ws7.cell(r+1+i, 1, oid).font = fmt_cell

        # 仅支付宝订单
        r += len(jst_only_list) + 2
        ws7.cell(r, 1, '📋 仅支付宝(非JST交易)').font = Font(name='Microsoft YaHei',
                                                         size=12, bold=True)
        r += 1
        ali_only_list = list(self.matched['ali_only'])[:500]
        if ali_only_list:
            ws7.cell(r, 1, '订单号').font = fmt_header
            for i, oid in enumerate(ali_only_list):
                ws7.cell(r+1+i, 1, oid).font = fmt_cell

        # 保存
        self.out_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(self.out_path))
        print(f'  报表已保存: {self.out_path}')

    # ---------------------------------------------------------------
    #  Step 9: 摘要
    # ---------------------------------------------------------------

    def step9_print_summary(self):
        print(f'\n{"="*70}')
        print('📋 对账摘要')
        print('='*70)
        m = self.matched
        print(f'  JST订单:      {m["jst_total"]:>8,}')
        print(f'  支付宝:       {m["ali_total"]:>8,}')
        print(f'  微信:         {m["wx_total"]:>8,}')
        print(f'  匹配成功:     {len(m["jst_ali"]):>8,}  ({m["ali_match_rate"]:.1f}%)')
        print(f'  一单多款:     {(self.report_data["grafted"].groupby("order_id").size()>1).sum():>8,}')
        print(f'  款号:         {self.report_data["grafted"]["style_code"].nunique():>8,}')
        print(f'  供应商:       {len(self.report_data["supplier_commission"]):>8,}')
        print(f'  金额差异:     {len(self.anomalies):>8,}')
        print(f'  仅JST:        {len(m["jst_only"]):>8,}')
        print(f'  仅支付宝:     {len(m["ali_only"]):>8,}')


# ================================================================
#  入口
# ================================================================

if __name__ == '__main__':
    engine = AutoRecon()
    engine.run()
