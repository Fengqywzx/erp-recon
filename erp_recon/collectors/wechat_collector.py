"""
ERP Recon — 微信支付商户平台 数据采集器
Playwright 自动登录/扫码 → 下载交易账单 + 手续费账单
"""
import logging
from typing import Optional, List
from src.collector.base_collector import BaseCollector

logger = logging.getLogger(__name__)


class WechatCollector(BaseCollector):
    """微信支付商户平台采集器"""

    def platform_name(self) -> str:
        return "微信支付"

    async def login(self, wait_qrcode: bool = True, timeout: int = 120000) -> bool:
        """
        微信支付登录。只支持扫码登录。
        Args:
            wait_qrcode: 是否等待用户扫码
            timeout: 等待超时(ms)
        """
        cfg = self._get_platform_cfg()
        login_url = cfg.get("login_url", "https://pay.weixin.qq.com/index.php/core/login")
        await self.goto(login_url)
        await self.page.wait_for_timeout(3000)

        if wait_qrcode:
            logger.info("=== 请在浏览器中用微信扫描二维码登录 ===")
            logger.info(f"等待扫码，最长 {timeout//1000} 秒...")
            try:
                await self.page.wait_for_url(
                    lambda url: "login" not in url.lower(),
                    timeout=timeout
                )
                logger.info("微信扫码登录成功")
                return True
            except Exception:
                logger.error("微信登录超时")
                await self.screenshot("wechat_login_fail")
                return False
        return False

    async def download_trade_bills(self, year: int, month: int,
                                   wait_timeout: int = 60000) -> list:
        """
        下载交易账单。
        导航: 交易中心 → 交易账单 → 下载
        """
        logger.info(f"===== 下载微信交易账单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        url = cfg.get("bill_download_url", "https://pay.weixin.qq.com/index.php/core/bill")
        await self.goto(url)
        await self.page.wait_for_timeout(3000)

        # 选择交易账单tab
        try:
            tabs = await self.page.query_selector_all('a:has-text("交易"), span:has-text("交易"), [class*="tab"]')
            for tab in tabs:
                text = await tab.inner_text()
                if "交易" in text:
                    await tab.click()
                    await self.page.wait_for_timeout(1000)
                    break
        except Exception:
            pass

        await self._set_month(year, month)
        await self._click_download(wait_timeout)
        return self._downloads

    async def download_fee_bills(self, year: int, month: int,
                                 wait_timeout: int = 60000) -> list:
        """
        下载手续费账单。
        """
        logger.info(f"===== 下载微信手续费账单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        url = cfg.get("bill_download_url", "https://pay.weixin.qq.com/index.php/core/bill")
        await self.goto(url)
        await self.page.wait_for_timeout(3000)

        # 选手续费tab
        try:
            for tab in await self.page.query_selector_all('a, span, [class*="tab"]'):
                text = await tab.inner_text()
                if "手续费" in text:
                    await tab.click()
                    await self.page.wait_for_timeout(1000)
                    break
        except Exception:
            pass

        await self._set_month(year, month)
        await self._click_download(wait_timeout)
        return self._downloads

    async def download_all(self, year: int, month: int) -> dict:
        """一键下载微信所有账单"""
        logger.info(f"===== 微信全量下载: {year}-{month:02d} =====")
        results = {"trade_bills": [], "fee_bills": []}
        try:
            results["trade_bills"] = await self.download_trade_bills(year, month)
        except Exception as e:
            logger.error(f"交易账单失败: {e}")
        try:
            files = await self.download_fee_bills(year, month)
            results["fee_bills"] = files
        except Exception as e:
            logger.error(f"手续费账单失败: {e}")
        self._rename_downloads(year, month)
        return results

    async def _set_month(self, year: int, month: int):
        """设置年月"""
        month_str = self._month_param(year, month)
        selectors = [
            'input[placeholder*="月份"]', 'input[placeholder*="日期"]',
            '.bill-date input', 'input[type="text"][class*="date"]',
        ]
        for sel in selectors:
            try:
                el = await self.page.query_selector(sel)
                if el:
                    await el.fill(month_str)
                    return
            except Exception:
                continue
        # fallback: select
        try:
            for sel in await self.page.query_selector_all("select"):
                for opt in await sel.query_selector_all("option"):
                    val = await opt.get_attribute("value")
                    if val and (str(year) in val or str(month) in val):
                        await sel.select_option(val)
                        return
        except Exception:
            pass

    async def _click_download(self, wait_timeout: int = 60000):
        """点击下载"""
        for sel in [
            'button:has-text("下载")', 'a:has-text("下载")',
            'button:has-text("导出")', '[class*="download"]'
        ]:
            try:
                btn = await self.page.query_selector(sel)
                if btn and await btn.is_visible():
                    await btn.click()
                    await self.page.wait_for_timeout(3000)
                    # 确认
                    for cs in ['button:has-text("确定")', 'button:has-text("确认")', 'button:has-text("下载")']:
                        try:
                            cb = await self.page.query_selector(cs)
                            if cb and await cb.is_visible():
                                await cb.click()
                                await self.page.wait_for_timeout(2000)
                                break
                        except Exception:
                            continue
                    if self._downloads:
                        await self.wait_for_downloads(wait_timeout)
                    else:
                        for _ in range(wait_timeout // 2000):
                            await self.page.wait_for_timeout(2000)
                            if self._downloads:
                                await self.wait_for_downloads(wait_timeout)
                                break
                    return
            except Exception:
                continue
        logger.error("找不到微信下载按钮")
        await self.screenshot("wechat_dl_fail")

    def _rename_downloads(self, year: int, month: int):
        month_tag = f"{year}{month:02d}"
        name_map = {
            "交易": f"微信交易账单_{month_tag}.xlsx",
            "手续费": f"微信手续费账单_{month_tag}.xlsx",
            "账单": f"微信账单_{month_tag}.xlsx",
        }
        from pathlib import Path
        for file in self.data_dir.glob("*.xlsx"):
            for kw, nn in name_map.items():
                if kw in file.stem:
                    np_ = file.parent / nn
                    if not np_.exists():
                        file.rename(np_)
                    break
