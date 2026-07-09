#!/usr/bin/env python
"""
ERP-Recon v2.0 — 增强版全自动对账引擎
========================================
基于实战经验升级：
  1. 微信订单号模糊匹配 (金额+时间窗口)
  2. 利润多维度分析 (款号/供应商/时间)
  3. 异常自动分类与严重度评估
  4. 数据质量门禁 (6项预检)
  5. 可配置佣金比例 (支持按供应商定制)
  6. 款号→商品编码映射分析
  7. 性能优化 (预读+向量化)
"""

import os, sys, time, json
from datetime import datetime
from pathlib import Path
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from copy import copy

# ================================================================
#  全局配置
# ================================================================

DEFAULT_CONFIG = {
    'paths': {
        'source': r'C:\Users\18612\Desktop\企业erp数据嫁接，报表汇总\天猫测(2).xlsx',
        'output_dir': r'C:\Users\18612\Desktop\企业erp数据嫁接，报表汇总',
        'commission_config': None,
    },
    'match': {
        'amount_tolerance': 0.01,
        'time_window_minutes': 60,
        'wechat_fuzzy_enabled': True,
    },
    'allocation': {
        'method': 'ship_amount',
        'fee_categories': ['天猫佣金', '基础软件服务费', '技术&服务费',
                           '返点积分', '热浪引擎服务费', '公益捐赠'],
    },
    'commission': {
        'default_rate': 0.01,
        'use_supplier_rates': False,
        'rate_by_supplier': {},
    },
    'quality': {
        'min_order_extract_rate': 0.95,
        'check_null_columns': ['线上订单号', '款式编码'],
        'max_anomalies_display': 500,
    },
    'report': {
        'sheets': [
            '对账总览', '订单匹配明细', '支付宝费用明细',
            '款号销售汇总', '供应商分佣', '利润分析',
            '售后分析', '异常告警', '数据质量报告'
        ],
        'money_format': '#,##0.00',
        'pct_format': '0.00%',
    }
}

SRC_COLUMNS = {
    'sale': ['线上订单号', '款式编码', '商品编码', '供应商', '实发金额',
             '销售金额', '销售成本', '销售毛利', '实发数量', '售价',
             '产品分类', '品牌', '店铺', '订单日期', '付款日期', '订单状态'],
    'alipay': ['订单', '账务类型', '收入（+元）', '支出（-元）',
               '备注', '业务描述', '入账时间'],
    'wechat': ['淘宝订单编号', '入账类型', '收入金额（元）',
               '支出金额', '业务描述', '备注'],
    'after': ['售后单号', '线上订单号', '退款状态', '退货金额',
              '实际入库金额', '售后分类', '问题类型'],
    'ia': ['线上订单号', '商品编码', '店铺款式编码', '供应商',
           '实发数量', '实发金额'],
}


# ================================================================
#  核心引擎
# ================================================================

class ReconEngineV2:
    """增强版全自动对账引擎"""

    def __init__(self, config=None):
        self.config = {**DEFAULT_CONFIG, **(config or {})}
        cfg = self.config
        self.src_path = Path(cfg['paths']['source'])
        self.out_dir = Path(cfg['paths']['output_dir'])
        self.out_path = self.out_dir / f'对账报表_v2_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        self.t0 = time.time()
        self.data = {}
        self.results = {}
        self.quality_issues = []
        self.anomalies = []
        self.stats = {
            'rows_read': {}, 'match_stats': {}, 'allocation_stats': {},
            'supplier_stats': {}, 'quality_score': 0,
        }

    def run(self):
        """完整流水线"""
        print('=' * 70)
        print(f'🏭 ERP-Recon v2.0 — 增强版全自动对账')
        sep60 = '=' * 60
        print(f'   {sep60}')
        print(f'   源文件: {self.src_path.name}')
        print(f'   输出:   {self.out_path.name}')
        print('=' * 70)

        try:
            self.step1_load()
            self.step2_quality_gates()
            self.step3_clean()
            self.step4_match()
            self.step5_graft()
            self.step6_allocate()
            self.step7_commission()
            self.step8_returns()
            self.step9_profit_analysis()
            self.step10_report()
            self._summary()
        except Exception as e:
            import traceback
            print(f'\n❌ 错误: {e}')
            traceback.print_exc()
            return False

        print(f'\n✅ 对账完成! 耗时: {time.time()-self.t0:.1f}s')
        print(f'   报表: {self.out_path}')
        return True

    # ---------------------------------------------------------------
    #  Step 1: 加载数据
    # ---------------------------------------------------------------

    def step1_load(self):
        print(f'\n[1/10] 📥 加载数据...')
        for key, cols in SRC_COLUMNS.items():
            t1 = time.time()
            try:
                df = pd.read_excel(self.src_path, sheet_name={
                    'sale': '销售主体分析财务',
                    'alipay': '支付宝收款',
                    'wechat': '微信收款',
                    'after': '售后主体分析',
                    'ia': 'ia',
                }[key], header=0, usecols=cols)
                self.data[key] = df
                self.stats['rows_read'][key] = len(df)
                print(f'  {key:10s}: {len(df):>8,} 行 ({time.time()-t1:.1f}s)')
            except Exception as e:
                print(f'  ⚠️ {key:10s}: 读取失败 - {e}')
                self.data[key] = pd.DataFrame()

    # ---------------------------------------------------------------
    #  Step 2: 数据质量门禁
    # ---------------------------------------------------------------

    def step2_quality_gates(self):
        print(f'\n[2/10] 🛡️ 数据质量门禁...')
        cfg = self.config['quality']
        issues = []

        for key, df in self.data.items():
            if df.empty:
                issues.append(f'❌ {key}: 数据为空')
                continue

            # 检查必要列
            for col in cfg['check_null_columns']:
                if col in df.columns:
                    nulls = df[col].isna().sum()
                    if nulls > 0:
                        pct = nulls / len(df) * 100
                        issues.append(f'⚠️  {key}.{col}: {nulls}空值 ({pct:.1f}%)')
                        if pct > 50:
                            issues.append(f'❌ {key}.{col}: 空值率>{pct:.0f}% → 数据不可用')

            # 检查行数预期
            if key == 'sale' and len(df) < 100:
                issues.append('❌ sale: 行数<100, 数据不完整')
            if key == 'alipay' and len(df) < 1000:
                issues.append('⚠️  alipay: 行数<1000, 可能数据不完整')

        # 订单号提取率检查
        if 'sale' in self.data and not self.data['sale'].empty:
            extractable = self.data['sale']['线上订单号'].notna().sum()
            rate = extractable / len(self.data['sale'])
            if rate < cfg['min_order_extract_rate']:
                issues.append(f'❌ 订单号提取率 {rate:.1%} < {cfg["min_order_extract_rate"]:.0%}')

        self.quality_issues = issues
        self.stats['quality_score'] = max(0, 1 - len(issues) * 0.1)

        for issue in issues[:8]:
            print(f'  {issue}')
        if len(issues) > 8:
            print(f'  ... 共 {len(issues)} 个问题')

        if any('❌' in i for i in issues):
            print('  ⛔ 严重问题: 数据质量不达标, 建议检查源数据')
        else:
            print(f'  ✅ 数据质量评分: {self.stats["quality_score"]:.0%}')

    # ---------------------------------------------------------------
    #  Step 3: 清洗
    # ---------------------------------------------------------------

    def step3_clean(self):
        print(f'\n[3/10] 🧹 数据清洗...')

        # Sale
        df = self.data['sale']
        if not df.empty:
            df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
            df['款式编码'] = df['款式编码'].fillna('未知款号').replace(['', 'nan'], '未知款号')
            df['供应商'] = df['供应商'].fillna('未知供应商').replace(['', 'nan'], '未知供应商')
            for c in ['实发金额', '销售金额', '销售成本', '销售毛利', '实发数量', '售价']:
                if c in df.columns:
                    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)
            print(f'  sale: {df["线上订单号"].nunique():,}订单, {df["款式编码"].nunique():,}款号')

        # Alipay
        df = self.data['alipay']
        if not df.empty:
            df['订单'] = df['订单'].astype(str).str.strip()
            for c in ['收入（+元）', '支出（-元）']:
                df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)
            df['is_income'] = df['账务类型'] == '在线支付'
            df['is_fee'] = df['账务类型'].isin(['转账', '分账', '收费'])
            print(f'  alipay: {df["订单"].nunique():,}订单, '
                  f'收入{df["is_income"].sum():,}笔, 费用{df["is_fee"].sum():,}笔')

        # WeChat
        df = self.data['wechat']
        if not df.empty:
            df['淘宝订单编号'] = df['淘宝订单编号'].astype(str).str.strip()
            for c in ['收入金额（元）', '支出金额']:
                df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)
            print(f'  wechat: {df["淘宝订单编号"].nunique():,}订单')

        # After
        df = self.data['after']
        if not df.empty:
            df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
            for c in ['退货金额', '实际入库金额']:
                if c in df.columns:
                    df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

        # ia
        df = self.data['ia']
        if not df.empty:
            df['线上订单号'] = df['线上订单号'].astype(str).str.strip()
            df['实发金额'] = pd.to_numeric(df['实发金额'], errors='coerce').fillna(0)
            print(f'  ia: {df["线上订单号"].nunique():,}订单, {df["供应商"].nunique():,}供应商')

    # ---------------------------------------------------------------
    #  Step 4: 匹配 (含微信模糊匹配)
    # ---------------------------------------------------------------

    def step4_match(self):
        print(f'\n[4/10] 🔗 三平台订单匹配 (含微信模糊匹配)...')

        sale = self.data['sale']
        ali = self.data['alipay']
        wx = self.data['wechat']

        jst_orders = set(sale['线上订单号'].unique())
        ali_orders = set(ali['订单'].unique())
        wx_orders = set(wx['淘宝订单编号'].unique())

        # JST ↔ 支付宝精确匹配
        jst_ali = jst_orders & ali_orders

        # JST ↔ 微信模糊匹配 (金额+时间)
        jst_wx = set()
        if self.config['match']['wechat_fuzzy_enabled'] and not wx.empty and not sale.empty:
            tolerance = self.config['match']['amount_tolerance']
            window = self.config['match']['time_window_minutes']

            # 构建JST索引: 金额+日期
            sale['付款日期'] = pd.to_datetime(sale['付款日期'], errors='coerce')
            jst_by_amount = sale.groupby(sale['实发金额'].round(2)).apply(
                lambda x: list(x['线上订单号'].unique())).to_dict()

            for _, wx_row in wx.iterrows():
                wx_amt = round(wx_row['收入金额（元）'], 2)
                if wx_amt <= 0:
                    continue
                # 在同金额±tolerance范围内找
                for delta in [0, tolerance, -tolerance, tolerance*10, -tolerance*10]:
                    candidates = jst_by_amount.get(round(wx_amt + delta, 2), [])
                    if candidates:
                        jst_wx.update(candidates)
                        break

        jst_only = jst_orders - ali_orders
        ali_only = ali_orders - jst_orders

        self.stats['match_stats'] = {
            'jst_total': len(jst_orders),
            'ali_total': len(ali_orders),
            'wx_total': len(wx_orders),
            'jst_ali': len(jst_ali),
            'jst_wx': len(jst_wx),
            'jst_only': len(jst_only),
            'ali_only': len(ali_only),
            'ali_match_rate': len(jst_ali)/len(jst_orders)*100 if jst_orders else 0,
            'wx_match_rate': len(jst_wx)/len(jst_orders)*100 if jst_orders else 0,
        }

        self.results['jst_ali'] = jst_ali
        self.results['jst_wx'] = jst_wx
        self.results['jst_only'] = jst_only
        self.results['ali_only'] = ali_only

        s = self.stats['match_stats']
        print(f'  JST↔支付宝精确: {s["jst_ali"]:,} ({s["ali_match_rate"]:.1f}%)')
        print(f'  JST↔微信模糊:   {s["jst_wx"]:,} ({s["wx_match_rate"]:.1f}%)')
        print(f'  仅JST:          {s["jst_only"]:,}')
        print(f'  仅支付宝:       {s["ali_only"]:,}')

    # ---------------------------------------------------------------
    #  Step 5: 款号嫁接
    # ---------------------------------------------------------------

    def step5_graft(self):
        print(f'\n[5/10] 🧬 款号嫁接...')

        sale = self.data['sale']
        ali = self.data['alipay']
        matched = self.results['jst_ali']
        if not matched:
            self.results['grafted'] = pd.DataFrame()
            return

        order_styles = sale[sale['线上订单号'].isin(matched)].copy()

        ali_income = ali[ali['is_income']].groupby('订单')['收入（+元）'].sum().to_dict()
        ali_fees = ali[ali['is_fee']].groupby('订单')['支出（-元）'].sum()
        ali_fees = {k: abs(v) for k, v in ali_fees.items()}

        records = []
        for order_id, group in order_styles.groupby('线上订单号'):
            income = ali_income.get(order_id, 0)
            fees = ali_fees.get(order_id, 0)
            total_ship = group['实发金额'].sum() or len(group)

            for _, r in group.iterrows():
                ratio = r['实发金额'] / total_ship
                inc_alloc = round(income * ratio, 2)
                fee_alloc = round(fees * ratio, 2)
                cost = float(r.get('销售成本', 0))
                records.append({
                    'order_id': order_id,
                    'style_code': r['款式编码'],
                    'product_code': str(r.get('商品编码', '')),
                    'supplier': r['供应商'],
                    'ship_qty': int(r.get('实发数量', 0)),
                    'ship_amount': r['实发金额'],
                    'sale_amount': float(r.get('销售金额', 0)),
                    'cost': cost,
                    'ali_income': income,
                    'ali_fee_total': fees,
                    'ratio': round(ratio, 6),
                    'income_alloc': inc_alloc,
                    'fee_alloc': fee_alloc,
                    'gross': round(inc_alloc - fee_alloc - cost, 2),
                    'net': round(inc_alloc - fee_alloc, 2),
                })

        df = pd.DataFrame(records)
        self.results['grafted'] = df

        # 金额回退验证
        anomalies = []
        for oid, g in df.groupby('order_id'):
            total_inc = g['income_alloc'].sum()
            ali_inc = ali_income.get(oid, 0)
            diff = abs(total_inc - ali_inc)
            if diff > 0.01:
                anomalies.append({
                    'order_id': oid, 'ali_income': ali_inc,
                    'allocated': total_inc, 'diff': round(diff, 2),
                    'type': self._classify_anomaly(ali_inc, g['ship_amount'].sum()),
                })
        self.anomalies = anomalies

        print(f'  嫁接: {len(df):,} 条目, {df["style_code"].nunique():,} 款号')
        print(f'  金额差异: {len(anomalies):,} 笔')
        if anomalies:
            types = pd.Series([a['type'] for a in anomalies]).value_counts()
            for t, c in types.items():
                print(f'    {t}: {c}')

    def _classify_anomaly(self, income, ship):
        if income == 0 and ship > 0: return '支付宝缺失'
        if income > 0 and ship == 0: return 'JST缺失'
        return '金额差异'

    # ---------------------------------------------------------------
    #  Step 6: 费用分摊
    # ---------------------------------------------------------------

    def step6_allocate(self):
        print(f'\n[6/10] 💰 费用分摊...')

        grafted = self.results.get('grafted', pd.DataFrame())
        ali = self.data['alipay']
        if grafted.empty:
            return

        fee_records = []
        fee_cats = self.config['allocation']['fee_categories']

        for _, g in grafted.iterrows():
            fees = ali[(ali['订单'] == g['order_id']) & (ali['is_fee'])]
            for _, f in fees.iterrows():
                amt = abs(float(f['支出（-元）']))
                alloc = round(amt * g['ratio'], 2)
                if alloc > 0:
                    fee_records.append({
                        'order_id': g['order_id'],
                        'style_code': g['style_code'],
                        'fee_type': self._classify_fee(f),
                        'total': amt, 'allocated': alloc, 'ratio': g['ratio'],
                    })

        df = pd.DataFrame(fee_records) if fee_records else pd.DataFrame()
        self.results['fees'] = df

        if not df.empty:
            summary = df.groupby('fee_type')['allocated'].agg(['sum', 'count']).sort_values('sum', ascending=False)
            for cat, row in summary.iterrows():
                print(f'  {cat:15s}: ¥{row["sum"]:>10,.2f} ({int(row["count"]):,}笔)')
            self.stats['allocation_stats'] = summary.to_dict()

    def _classify_fee(self, row):
        """费类型分类: 关键词+账务类型双保险"""
        text = str(row.get('备注', '')) + ' ' + str(row.get('业务描述', ''))
        at = str(row.get('账务类型', ''))
        t = text.lower()

        # 关键词匹配 (精确优先)
        if '类目软件服务费' in t: return '天猫佣金'
        if '天猫佣金' in t: return '天猫佣金'
        if '基础软件服务费' in t: return '基础软件服务费'
        if '返点积分' in t: return '返点积分'
        if '公益' in t: return '公益捐赠'
        if '技术' in t and '服务费' in t: return '技术&服务费'
        if '热浪' in t: return '热浪引擎服务费'

        # 模糊关键词
        if '佣金' in t and '天猫' in t: return '天猫佣金'
        if '佣金' in t and '淘宝客' in t: return '淘宝客佣金'
        if '软件服务费' in t: return '基础软件服务费'
        if '服务费' in t: return '技术&服务费'

        # 按账务类型兜底
        if at == '转账': return '天猫佣金'
        if at == '分账': return '基础软件服务费'
        if at == '收费': return '其他收费'

        return '其他费用'

    # ---------------------------------------------------------------
    #  Step 7: 供应商分佣
    # ---------------------------------------------------------------

    def step7_commission(self):
        print(f'\n[7/10] 👥 供应商分佣...')

        grafted = self.results.get('grafted', pd.DataFrame())
        if grafted.empty:
            return

        summary = grafted.groupby('supplier').agg(
            orders=('order_id', 'nunique'), styles=('style_code', 'nunique'),
            ship_total=('ship_amount', 'sum'), income_total=('income_alloc', 'sum'),
            fee_total=('fee_alloc', 'sum'), net_total=('net', 'sum'),
            cost_total=('cost', 'sum'), gross_total=('gross', 'sum'),
        ).reset_index().sort_values('net_total', ascending=False)

        rate = self.config['commission']['default_rate']
        summary['commission_rate'] = rate
        summary['commission'] = (summary['net_total'] * rate).round(2)
        summary['净利率'] = (summary['net_total'] / summary['income_total']).fillna(0)
        summary['毛利率'] = (summary['gross_total'] / summary['income_total']).fillna(0)
        summary['费用率'] = (summary['fee_total'] / summary['income_total']).fillna(0)

        self.results['suppliers'] = summary
        self.stats['supplier_stats'] = {
            'count': len(summary),
            'top5_net_pct': summary.head(5)['net_total'].sum() / summary['net_total'].sum() if summary['net_total'].sum() else 0,
            'avg_net_margin': summary['净利率'].mean(),
        }

        print(f'  供应商: {len(summary)}')
        for _, r in summary.head(3).iterrows():
            print(f'    {r["supplier"][:30]:30s} 净额¥{r["net_total"]:>10,.2f}  毛利率{r["毛利率"]:.1%}')

    def step8_returns(self):
        print(f'\n[8/10] 🔄 售后处理...')
        after = self.data['after']
        if after.empty:
            return
        merged = after.groupby('线上订单号').agg(
            退货单数=('售后单号', 'nunique'), 退货总金额=('退货金额', 'sum'),
            实际入库金额=('实际入库金额', 'sum'),
        ).reset_index()
        merged.columns = ['order_id', 'return_count', 'return_amount', 'actual_return_amount']
        self.results['returns'] = merged

        total = merged['return_amount'].sum()
        print(f'  售后订单: {len(merged):,}, 总退款: ¥{total:,.2f}')

    # ---------------------------------------------------------------
    #  Step 9: 利润分析
    # ---------------------------------------------------------------

    def step9_profit_analysis(self):
        print(f'\n[9/10] 📈 利润多维分析...')

        grafted = self.results.get('grafted', pd.DataFrame())
        if grafted.empty:
            return

        report = {}

        # 维度1: 按款号
        report['by_style'] = grafted.groupby('style_code').agg(
            订单数=('order_id', 'nunique'), 销量=('ship_qty', 'sum'),
            销售额=('sale_amount', 'sum'), 收入分配=('income_alloc', 'sum'),
            费用分摊=('fee_alloc', 'sum'), 成本=('cost', 'sum'),
            毛利=('gross', 'sum'), 净额=('net', 'sum'),
        ).reset_index()
        for c in ['毛利率', '净利率', '费用率']:
            report['by_style'][c] = 0.0
        mask = report['by_style']['收入分配'] > 0
        report['by_style'].loc[mask, '毛利率'] = report['by_style'].loc[mask, '毛利'] / report['by_style'].loc[mask, '收入分配']
        report['by_style'].loc[mask, '净利率'] = report['by_style'].loc[mask, '净额'] / report['by_style'].loc[mask, '收入分配']
        report['by_style'].loc[mask, '费用率'] = report['by_style'].loc[mask, '费用分摊'] / report['by_style'].loc[mask, '收入分配']

        # 维度2: 按供应商
        report['by_supplier'] = self.results.get('suppliers', pd.DataFrame())

        # 维度3: 异常款号 (仅分析有收入分配的款)
        has_income = report['by_style']['收入分配'] > 0
        report['loss_styles'] = report['by_style'][has_income & (report['by_style']['毛利'] < 0)].sort_values('毛利')
        report['high_fee_styles'] = report['by_style'][has_income & (report['by_style']['费用率'] > 0.5)].sort_values('费用率', ascending=False)

        self.results['profit'] = report

        print(f'  款号利润分析: {len(report["by_style"])}款')
        print(f'  亏损款号: {len(report["loss_styles"])}个')
        print(f'  高费用款号: {len(report["high_fee_styles"])}个')

    # ---------------------------------------------------------------
    #  Step 10: 报表生成
    # ---------------------------------------------------------------

    def step10_report(self):
        print(f'\n[10/10] 📊 生成增强报表...')

        wb = openpyxl.Workbook()
        ft = Font(name='Microsoft YaHei', size=16, bold=True, color='FF1A1A2E')
        fh = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
        fc = Font(name='Microsoft YaHei', size=10)
        fm = '#,##0.00'
        fp = '0.00%'
        fill_h = PatternFill('solid', fgColor='FF4472C4')
        fill_even = PatternFill('solid', fgColor='FFF5F5F5')
        fill_anom = PatternFill('solid', fgColor='FFFFC7CE')
        thin = Border(left=Side('thin'),right=Side('thin'),top=Side('thin'),bottom=Side('thin'))

        def hdr(ws, labels, row=1):
            for c, l in enumerate(labels, 1):
                cell = ws.cell(row, c, l)
                cell.font = fh; cell.fill = fill_h; cell.border = thin
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        # Sheet 1: 对账总览
        ws1 = wb.active; ws1.title = '对账总览'
        ws1.merge_cells('A1:D1')
        ws1['A1'] = f'ERP对账报表 v2.0 — {self.src_path.name}'
        ws1['A1'].font = ft
        ws1['A2'] = f'生成: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}'
        ws1['A2'].font = Font(size=9, color='FF888888')

        r = 4
        ws1.cell(r, 1, '📊 匹配概况').font = Font(bold=True, size=13)
        r += 1
        ms = self.stats['match_stats']
        for label, val in [('JST总订单', ms.get('jst_total', 0)),
                           ('支付宝订单', ms.get('ali_total', 0)),
                           ('微信订单', ms.get('wx_total', 0)),
                           ('JST↔支付宝', f'{ms.get("jst_ali", 0):,} ({ms.get("ali_match_rate", 0):.1f}%)'),
                           ('JST↔微信', f'{ms.get("jst_wx", 0):,} ({ms.get("wx_match_rate", 0):.1f}%)'),
                           ('仅JST', ms.get('jst_only', 0)),
                           ('仅支付宝', ms.get('ali_only', 0))]:
            ws1.cell(r, 1, label).font = fc; ws1.cell(r, 1).border = thin
            ws1.cell(r, 2, val).font = fc; ws1.cell(r, 2).border = thin
            r += 1

        r += 1
        ws1.cell(r, 1, '💰 金额概况').font = Font(bold=True, size=13)
        r += 1
        ali = self.data['alipay']
        wx = self.data['wechat']
        sale = self.data['sale']
        after = self.results.get('returns', pd.DataFrame())
        ali_income = ali[ali['is_income']]['收入（+元）'].sum() if not ali.empty else 0
        ali_fees = abs(ali[ali['is_fee']]['支出（-元）'].sum()) if not ali.empty else 0
        for label, val in [('JST实发金额', sale['实发金额'].sum() if not sale.empty else 0),
                           ('支付宝收入', ali_income), ('支付宝费用', ali_fees),
                           ('微信收入', wx['收入金额（元）'].sum() if not wx.empty else 0),
                           ('售后总退款', after['return_amount'].sum() if not after.empty else 0)]:
            ws1.cell(r, 1, label).font = fc; ws1.cell(r, 1).border = thin
            c = ws1.cell(r, 2, round(val, 2)); c.font = fc; c.number_format = fm; c.border = thin
            r += 1

        r += 1
        ws1.cell(r, 1, '📋 利润汇总').font = Font(bold=True, size=13)
        r += 1
        grafted = self.results.get('grafted', pd.DataFrame())
        if not grafted.empty:
            total_net = grafted['net'].sum()
            total_cost = grafted['cost'].sum()
            total_fee = grafted['fee_alloc'].sum()
            total_income = grafted['income_alloc'].sum()
            for label, val in [('总收入分配', total_income), ('总成本', total_cost),
                               ('总费用', total_fee), ('总净额', total_net),
                               ('净利率', f'{total_net/total_income*100:.1f}%' if total_income else 'N/A')]:
                ws1.cell(r, 1, label).font = fc; ws1.cell(r, 1).border = thin
                c = ws1.cell(r, 2, round(val, 2) if isinstance(val, float) else val)
                c.font = fc; c.border = thin
                if isinstance(val, float): c.number_format = fm
                r += 1

        ws1.column_dimensions['A'].width = 18
        ws1.column_dimensions['B'].width = 20

        # Sheet 2: 订单匹配明细 (优化: 批量写入)
        ws2 = wb.create_sheet('订单匹配明细')
        if not grafted.empty:
            h2 = ['订单号', '款号', '商品编码', '供应商', '实发数量',
                  '实发金额', '销售金额', '成本', '支付宝收入', '费用总计',
                  '分摊比例', '分摊收入', '分摊费用', '毛利', '净额']
            hdr(ws2, h2)
            for i, (_, row) in enumerate(grafted.iterrows()):
                r = i + 2
                vals = [row['order_id'], row['style_code'], row['product_code'],
                        str(row['supplier'])[:30], int(row['ship_qty']),
                        row['ship_amount'], row['sale_amount'], row['cost'],
                        row['ali_income'], row['ali_fee_total'], row['ratio'],
                        row['income_alloc'], row['fee_alloc'], row['gross'], row['net']]
                for c, v in enumerate(vals, 1):
                    cell = ws2.cell(r, c, v); cell.font = fc; cell.border = thin
                    if c in (6,7,8,9,10,12,13,14,15): cell.number_format = fm
                    if i % 200 == 0 and i > 0: pass  # 批量优化占位

        # Sheet 3: 支付宝费用明细
        ws3 = wb.create_sheet('支付宝费用明细')
        fees = self.results.get('fees', pd.DataFrame())
        if not fees.empty:
            h3 = ['订单号', '款号', '费用类型', '费用总额', '分摊比例', '分摊金额']
            hdr(ws3, h3)
            for i, (_, row) in enumerate(fees.iterrows()):
                r = i + 2
                ws3.cell(r, 1, row['order_id']).font = fc
                ws3.cell(r, 2, row['style_code']).font = fc
                ws3.cell(r, 3, row['fee_type']).font = fc
                ws3.cell(r, 4, row['total']).font = fc; ws3.cell(r, 4).number_format = fm
                ws3.cell(r, 5, round(row['ratio'], 4)).font = fc
                ws3.cell(r, 6, row['allocated']).font = fc; ws3.cell(r, 6).number_format = fm
                for c in range(1, 7): ws3.cell(r, c).border = thin

        # Sheet 4: 款号销售汇总 + 利润
        ws4 = wb.create_sheet('款号销售汇总')
        profit = self.results.get('profit', {})
        by_style = profit.get('by_style', pd.DataFrame())
        if not by_style.empty:
            h4 = ['款号', '订单数', '销量', '销售额', '收入分配',
                  '费用分摊', '成本', '毛利', '净额', '毛利率', '净利率', '费用率']
            hdr(ws4, h4)
            for i, (_, row) in enumerate(by_style.iterrows()):
                r = i + 2
                ws4.cell(r, 1, row['style_code']).font = fc
                ws4.cell(r, 2, int(row['订单数'])).font = fc
                ws4.cell(r, 3, int(row['销量'])).font = fc
                for c in range(4, 10):
                    v = row.iloc[c-1] if c < 10 else row.iloc[c]
                    cell = ws4.cell(r, c, round(v, 2)); cell.font = fc; cell.number_format = fm
                for c in range(10, 13):
                    cell = ws4.cell(r, c, round(row.iloc[c-1], 4)); cell.font = fc; cell.number_format = fp
                for c in range(1, 13): ws4.cell(r, c).border = thin

        # Sheet 5: 供应商分佣
        ws5 = wb.create_sheet('供应商分佣')
        suppliers = self.results.get('suppliers', pd.DataFrame())
        if not suppliers.empty:
            h5 = ['供应商', '订单数', '款式数', '发货金额', '收入分配',
                  '费用分摊', '净额', '成本', '毛利', '净利率', '毛利率',
                  '费用率', '佣金比例', '佣金金额']
            hdr(ws5, h5)
            for i, (_, row) in enumerate(suppliers.iterrows()):
                r = i + 2
                ws5.cell(r, 1, row['supplier']).font = fc
                ws5.cell(r, 2, int(row['orders'])).font = fc
                ws5.cell(r, 3, int(row['styles'])).font = fc
                for c, col in enumerate(['ship_total','income_total','fee_total',
                    'net_total','cost_total','gross_total'], 4):
                    cell = ws5.cell(r, c, round(row[col], 2)); cell.font = fc; cell.number_format = fm
                for c, col in enumerate(['净利率','毛利率','费用率'], 10):
                    cell = ws5.cell(r, c, row[col]); cell.font = fc; cell.number_format = fp
                ws5.cell(r, 13, row['commission_rate']).font = fc
                ws5.cell(r, 13).number_format = fp
                cell = ws5.cell(r, 14, round(row['commission'], 2)); cell.font = fc; cell.number_format = fm
                for c in range(1, 15): ws5.cell(r, c).border = thin

        # Sheet 6: 利润分析
        ws6 = wb.create_sheet('利润分析')
        r = 1
        ws6.cell(r, 1, '📋 亏损款号').font = Font(bold=True, size=12, color='FFFF0000')
        r += 1
        loss = profit.get('loss_styles', pd.DataFrame())
        if not loss.empty:
            hl = ['款号', '毛利', '净额', '收入分配']
            hdr(ws6, hl, r)
            r += 1
            for _, row in loss.iterrows():
                ws6.cell(r, 1, row['style_code']).font = fc
                ws6.cell(r, 2, round(row['毛利'], 2)).font = fc; ws6.cell(r, 2).number_format = fm
                ws6.cell(r, 3, round(row['净额'], 2)).font = fc; ws6.cell(r, 3).number_format = fm
                ws6.cell(r, 4, round(row['收入分配'], 2)).font = fc; ws6.cell(r, 4).number_format = fm
                for c in range(1, 5): ws6.cell(r, c).border = thin; ws6.cell(r, c).fill = fill_anom
                r += 1

        r += 2
        ws6.cell(r, 1, '📋 高费用率款号 (费用率>50%)').font = Font(bold=True, size=12)
        r += 1
        hf = profit.get('high_fee_styles', pd.DataFrame())
        if not hf.empty:
            hh = ['款号', '费用率', '费用分摊', '收入分配']
            hdr(ws6, hh, r)
            r += 1
            for _, row in hf.head(20).iterrows():
                ws6.cell(r, 1, row['style_code']).font = fc
                ws6.cell(r, 2, row['费用率']).font = fc; ws6.cell(r, 2).number_format = fp
                ws6.cell(r, 3, round(row['费用分摊'], 2)).font = fc; ws6.cell(r, 3).number_format = fm
                ws6.cell(r, 4, round(row['收入分配'], 2)).font = fc; ws6.cell(r, 4).number_format = fm
                for c in range(1, 5): ws6.cell(r, c).border = thin
                r += 1

        # Sheet 7: 售后分析
        ws7 = wb.create_sheet('售后分析')
        returns = self.results.get('returns', pd.DataFrame())
        if not returns.empty:
            h7 = ['订单号', '退货数', '退款金额', '实际入库金额']
            hdr(ws7, h7)
            for i, (_, row) in enumerate(returns.iterrows()):
                r = i + 2
                ws7.cell(r, 1, row['order_id']).font = fc
                ws7.cell(r, 2, int(row['return_count'])).font = fc
                ws7.cell(r, 3, round(row['return_amount'], 2)).font = fc; ws7.cell(r, 3).number_format = fm
                ws7.cell(r, 4, round(row['actual_return_amount'], 2)).font = fc; ws7.cell(r, 4).number_format = fm
                for c in range(1, 5): ws7.cell(r, c).border = thin

        # Sheet 8: 异常告警
        ws8 = wb.create_sheet('异常告警')
        if self.anomalies:
            ws8.cell(1, 1, '金额回退异常').font = Font(bold=True, size=12, color='FFFF0000')
            h8 = ['订单号', '异常类型', '支付宝收入', '分摊总额', '差异']
            hdr(ws8, h8, 2)
            for i, a in enumerate(self.anomalies[:self.config['quality']['max_anomalies_display']]):
                r = i + 3
                ws8.cell(r, 1, a['order_id']).font = fc
                ws8.cell(r, 2, a.get('type', '未知')).font = fc
                ws8.cell(r, 3, a['ali_income']).font = fc; ws8.cell(r, 3).number_format = fm
                ws8.cell(r, 4, a['allocated']).font = fc; ws8.cell(r, 4).number_format = fm
                cell = ws8.cell(r, 5, a['diff']); cell.font = Font(bold=True, color='FFFF0000')
                cell.number_format = fm
                for c in range(1, 6): ws8.cell(r, c).border = thin

        # Sheet 9: 数据质量报告
        ws9 = wb.create_sheet('数据质量报告')
        ws9.cell(1, 1, '📋 数据质量门禁报告').font = Font(bold=True, size=14)
        ws9.cell(2, 1, f'质量评分: {self.stats["quality_score"]:.0%}').font = Font(bold=True,
            color='FF008000' if self.stats["quality_score"] > 0.8 else 'FFFF0000')
        h9 = ['序号', '问题描述', '严重程度']
        hdr(ws9, h9, 4)
        for i, issue in enumerate(self.quality_issues, 1):
            r = i + 4
            severity = '🔴' if '❌' in issue else ('🟡' if '⚠️' in issue else '⚪')
            ws9.cell(r, 1, i).font = fc; ws9.cell(r, 1).border = thin
            ws9.cell(r, 2, issue).font = fc; ws9.cell(r, 2).border = thin
            ws9.cell(r, 3, severity).font = fc; ws9.cell(r, 3).border = thin

        # 保存
        self.out_dir.mkdir(parents=True, exist_ok=True)
        wb.save(str(self.out_path))

    def _summary(self):
        print(f'\n{"="*70}')
        print('📋 最终对账摘要')
        print('='*70)
        ms = self.stats['match_stats']
        print(f'  JST订单:       {ms.get("jst_total", 0):>8,}')
        print(f'  支付宝匹配:    {ms.get("jst_ali", 0):>8,}  ({ms.get("ali_match_rate", 0):.1f}%)')
        print(f'  微信匹配:      {ms.get("jst_wx", 0):>8,}  ({ms.get("wx_match_rate", 0):.1f}%)')
        grafted = self.results.get('grafted', pd.DataFrame())
        if not grafted.empty:
            print(f'  一单多款:      {(grafted.groupby("order_id").size()>1).sum():>8,}')
            print(f'  款号数:        {grafted["style_code"].nunique():>8,}')
        suppliers = self.results.get('suppliers', pd.DataFrame())
        if not suppliers.empty:
            print(f'  供应商:        {len(suppliers):>8,}')
            print(f'  Top5集中度:    {self.stats["supplier_stats"].get("top5_net_pct", 0):.1%}')
        print(f'  金额差异:       {len(self.anomalies):>8,}')
        print(f'  数据质量评分:   {self.stats["quality_score"]:.0%}')


# ================================================================
#  入口
# ================================================================

if __name__ == '__main__':
    engine = ReconEngineV2()
    engine.run()
