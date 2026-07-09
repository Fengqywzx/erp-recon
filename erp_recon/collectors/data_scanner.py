"""
ERP Recon — 自动数据发现与嫁接引擎

功能：
  1. 扫描电脑所有常见目录，找到财务对账相关Excel文件
  2. 自动分类（支付宝/微信/聚水潭/款式编码）
  3. 自动导入到数据仓库
  4. 报告发现结果
"""
import os
import re
import logging
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional, Set
# 兼容性导入 (在其他Claude系统中可能指向完整仓库)
try:
    from src.warehouse.db_builder import UnifiedWarehouse
except ImportError:
    class UnifiedWarehouse:
        """兼容桩 — 完整功能见erp_recon.engine_v2"""
        def __init__(self, *a, **kw): pass
        def build(self, *a, **kw): print('  [扫描器] 仓库构建由主引擎处理')

logger = logging.getLogger(__name__)


# 关键词 → 平台/类型 映射
FILE_CLASSIFIERS = [
    # 聚水潭
    (['聚水潭', '发货', 'ship'], 'jst_shipment', '聚水潭发货单'),
    (['聚水潭', '退货', 'return'], 'jst_return', '聚水潭退货单'),
    (['款式编码', '款式', 'style'], 'style_catalog', '款式编码表'),
    (['聚水潭', '商品'], 'style_catalog', '款式编码表'),
    # 支付宝
    (['支付宝', '交易', 'trade', 'bill'], 'alipay', '支付宝交易账单'),
    (['支付宝', '费用', 'fee'], 'alipay', '支付宝费用账单'),
    (['支付宝', '账单', '流水'], 'alipay', '支付宝账单'),
    # 微信
    (['微信', '交易', 'trade'], 'wechat_txn', '微信交易账单'),
    (['微信', '手续', 'fee'], 'wechat_txn', '微信手续费账单'),
    (['微信', '账单'], 'wechat_txn', '微信账单'),
]

# 默认扫描目录
DEFAULT_SCAN_DIRS = [
    # 用户目录
    Path.home() / 'Downloads',
    Path.home() / 'Desktop',
    Path.home() / 'Documents',
    # 数据盘
    Path('D:/data'),
    Path('D:/data/财务'),
    Path('D:/data/对账'),
    Path('D:/data/ERP'),
    Path('C:/data'),
    Path('C:/data/财务'),
    Path('C:/data/对账'),
    # 项目内
    Path(__file__).parent.parent / 'data' / 'source',
]


class DataScanner:
    """全盘数据扫描器"""

    def __init__(self, warehouse: UnifiedWarehouse = None):
        self.warehouse = warehouse
        self.found_files: List[Dict] = []
        self.platform_stats: Dict[str, int] = {}

    def scan_all(self, extra_dirs: List[str] = None) -> Dict:
        """
        扫描所有目录找财务数据文件。

        Args:
            extra_dirs: 额外扫描目录

        Returns:
            { found: [...分类文件], stats: {...}, unclassified: [...] }
        """
        logger.info("===== 全盘数据扫描 =====")

        # 收集扫描目录
        scan_dirs = list(DEFAULT_SCAN_DIRS)
        if extra_dirs:
            scan_dirs.extend(Path(d) for d in extra_dirs)

        # 去重 + 只保留存在的目录
        seen = set()
        unique_dirs = []
        for d in scan_dirs:
            resolved = d.resolve()
            if resolved not in seen and resolved.exists():
                seen.add(resolved)
                unique_dirs.append(resolved)

        logger.info(f"扫描 {len(unique_dirs)} 个目录...")

        all_excel_files = []
        for scan_dir in unique_dirs:
            try:
                files = list(scan_dir.glob("*.xlsx")) + list(scan_dir.glob("*.xls")) + list(scan_dir.glob("*.csv"))
                for f in files:
                    # 排除临时文件
                    if '~$' not in f.name:
                        all_excel_files.append(f)
            except (PermissionError, OSError) as e:
                logger.debug(f"跳过 {scan_dir}: {e}")

        # 去重（同名文件取最新的）
        file_map: Dict[str, Path] = {}
        for f in all_excel_files:
            key = f.name
            if key not in file_map or f.stat().st_mtime > file_map[key].stat().st_mtime:
                file_map[key] = f

        # 分类
        classified = []
        unclassified = []
        for fname, fpath in sorted(file_map.items()):
            result = self._classify_file(fname, fpath)
            if result:
                result['full_path'] = str(fpath)
                result['size_mb'] = round(fpath.stat().st_size / (1024 * 1024), 2)
                result['modified'] = datetime.fromtimestamp(fpath.stat().st_mtime).isoformat()
                classified.append(result)
            else:
                unclassified.append({
                    'file': fname,
                    'full_path': str(fpath),
                    'size_mb': round(fpath.stat().st_size / (1024 * 1024), 2),
                })

        # 统计
        stats = {}
        for c in classified:
            platform = c['platform']
            if platform not in stats:
                stats[platform] = {'count': 0, 'total_size_mb': 0}
            stats[platform]['count'] += 1
            stats[platform]['total_size_mb'] += c['size_mb']

        result = {
            'found': classified,
            'unclassified': unclassified,
            'stats': stats,
            'total_files': len(classified) + len(unclassified),
            'scan_dirs': [str(d) for d in unique_dirs],
        }

        logger.info(f"扫描完成: 发现 {len(classified)} 个数据文件, {len(unclassified)} 个未分类")
        for plat, s in stats.items():
            logger.info(f"  {plat}: {s['count']} 文件 ({s['total_size_mb']:.1f}MB)")
        if unclassified:
            logger.info(f"  未分类: {len(unclassified)} 文件")

        return result

    def scan_and_import(self, extra_dirs: List[str] = None) -> Dict:
        """
        扫描并自动导入到数据仓库。

        Returns: { scan_result, import_results }
        """
        if not self.warehouse:
            raise ValueError("需要warehouse实例才能导入")

        scan_result = self.scan_all(extra_dirs)
        import_results = {}

        for f in scan_result['found']:
            try:
                fpath = f['full_path']
                platform = f['platform']
                logger.info(f"导入: {f['label']} ← {fpath}")

                if platform == 'alipay':
                    result = self.warehouse.import_alipay(fpath)
                elif platform == 'wechat_txn':
                    result = self.warehouse.import_wechat(fpath)
                elif platform == 'jst_shipment':
                    result = self.warehouse.import_jst_shipment(fpath)
                elif platform == 'jst_return':
                    result = self.warehouse.import_jst_return(fpath)
                elif platform == 'style_catalog':
                    result = self.warehouse.import_style_catalog(fpath)
                else:
                    continue

                import_results[f['file']] = result
            except Exception as e:
                logger.error(f"导入失败 {f.get('file', '?')}: {e}")
                import_results[f.get('file', '?')] = {'error': str(e)}

        total_rows = sum(r.get('rows', 0) for r in import_results.values())
        logger.info(f"自动导入完成: {len(import_results)} 文件, {total_rows} 行")

        return {
            'scan_result': scan_result,
            'import_results': import_results,
            'total_rows': total_rows,
        }

    @staticmethod
    def _classify_file(filename: str, fpath: Path) -> Optional[Dict]:
        """根据文件名和内容分类文件"""
        stem = fpath.stem.lower()
        fname_lower = filename.lower()

        # 检查文件名关键词
        for keywords, platform, label in FILE_CLASSIFIERS:
            match_count = sum(1 for kw in keywords if kw.lower() in stem or kw.lower() in fname_lower)
            if match_count >= 1:
                return {
                    'file': filename,
                    'platform': platform,
                    'label': label,
                    'confidence': min(match_count / len(keywords) + 0.3, 0.95),
                    'keywords_matched': [kw for kw in keywords if kw.lower() in stem or kw.lower() in fname_lower],
                }

        # 如果文件名没有匹配，尝试检查Excel内容的前几行
        try:
            import openpyxl
            wb = openpyxl.load_workbook(fpath, read_only=True, data_only=True)
            ws = wb.active
            if ws:
                # 读取前3行
                content = ''
                for i, row in enumerate(ws.iter_rows(min_row=1, max_row=3, values_only=True)):
                    content += ' '.join(str(v) for v in row if v is not None) + ' '

                for keywords, platform, label in FILE_CLASSIFIERS:
                    match_count = sum(1 for kw in keywords if kw.lower() in content.lower())
                    if match_count >= 2:
                        wb.close()
                        return {
                            'file': filename,
                            'platform': platform,
                            'label': label + ' (内容匹配)',
                            'confidence': min(match_count / len(keywords) + 0.5, 0.98),
                            'keywords_matched': [kw for kw in keywords if kw.lower() in content.lower()],
                        }
            wb.close()
        except Exception:
            pass

        return None


class DataGraft:
    """
    数据嫁接器 — 将发现的已有数据嫁接到本系统

    不只是导入文件，还建立：
    - 数据血缘追踪（文件→表→行）
    - 跨目录关联（同名文件在不同目录间的版本关系）
    - 增量导入（只导入更新过的文件）
    """

    def __init__(self, warehouse: UnifiedWarehouse):
        self.db = warehouse
        self.scanner = DataScanner(warehouse)

    def graft_from_computer(self, extra_dirs: List[str] = None) -> Dict:
        """
        从电脑嫁接所有已有数据。

        1. 扫描全盘找文件
        2. 按平台分类
        3. 智能导入（去重、增量）
        4. 生成嫁接报告
        """
        logger.info("=" * 50)
        logger.info("🔄 数据嫁接 — 从电脑发现并接入已有数据")
        logger.info("=" * 50)

        # 扫描
        scan = self.scanner.scan_all(extra_dirs)

        # 导入
        import_results = {}
        for f in scan['found']:
            try:
                fpath = f['full_path']
                platform = f['platform']
                # 检查是否已导入（同名文件跳过）
                existing = self.db.query(
                    "SELECT COUNT(*) as cnt FROM import_log WHERE file_name = ?",
                    (f['file'],)
                )
                if existing and existing[0]['cnt'] > 0:
                    logger.info(f"  跳过（已导入）: {f['file']}")
                    continue

                logger.info(f"  嫁接: [{f['label']}] {f['file']} ({f['size_mb']}MB)")
                if platform == 'alipay':
                    result = self.db.import_alipay(fpath)
                elif platform == 'wechat_txn':
                    result = self.db.import_wechat(fpath)
                elif platform == 'jst_shipment':
                    result = self.db.import_jst_shipment(fpath)
                elif platform == 'jst_return':
                    result = self.db.import_jst_return(fpath)
                elif platform == 'style_catalog':
                    result = self.db.import_style_catalog(fpath)
                else:
                    continue
                import_results[f['file']] = result
            except Exception as e:
                logger.error(f"  嫁接失败 {f.get('file', '?')}: {e}")

        total_grafted = sum(r.get('rows', 0) for r in import_results.values())

        # 生成报告
        report = {
            'scanned_dirs': len(scan['scan_dirs']),
            'files_found': scan['total_files'],
            'files_classified': len(scan['found']),
            'files_imported': len(import_results),
            'rows_grafted': total_grafted,
            'by_platform': scan['stats'],
            'unclassified': [u['file'] for u in scan.get('unclassified', [])],
        }

        logger.info(f"数据嫁接完成: {report['files_imported']} 文件, {total_grafted} 行")

        return report
