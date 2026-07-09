# ERP Recon — Multi-platform financial reconciliation engine
# 多平台财务对账引擎
__version__ = "2.1.0"
__author__ = "万子轩"

from .pipeline import ERPReconPipeline
from .auto_recon import AutoRecon
from .engine_v2 import ReconEngineV2
from .collectors import JushuitanCollector, AlipayCollector, WechatCollector, data_scanner
