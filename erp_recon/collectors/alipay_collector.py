"""
ERP Recon — 支付宝商家中心 数据采集器
Playwright 自动登录 → 下载交易账单 + 费用账单
"""
import logging
from typing import Optional, List
from src.collector.base_collector import BaseCollector

logger = logging.getLogger(__name__)


class AlipayCollector(BaseCollector):
    """支付宝商家中心采集器"""

    def platform_name(self) -> str:
        return "支付宝"

    async def login(self, account: str = None, password: str = None) -> bool:
        """
        支付宝登录。
        注意：支付宝强制短信验证码，无法绕过。
        流程：输入账号 → 输入密码 → 等待用户输入短信验证码
        """
        cfg = self._get_platform_cfg()
        login_url = cfg.get("login_url", "https://b.alipay.com/sign-in.htm")
        await self.goto(login_url)
        await self.page.wait_for_timeout(3000)

        # 切换到账密登录
        try:
            pwd_tab = await self.page.query_selector('a:has-text("账号登录"), span:has-text("账号登录")')
            if pwd_tab:
                await pwd_tab.click()
                await self.page.wait_for_timeout(1000)
        except Exception:
            pass

        # 输入账号
        await self.fill('input[placeholder*="账号"], input[id*="account"]', account or "")
        await self.fill('input[type="password"], input[placeholder*="密码"]', password or "")

        # 点击登录
        await self.wait_and_click('button:has-text("登录"), input[type="submit"]', timeout=5000)

        logger.info("=== 请在浏览器中完成短信验证码验证（手动输入） ===")
        logger.info("等待验证完成，最长3分钟...")

        try:
            await self.page.wait_for_url(
                lambda url: "sign-in" not in url.lower() and "login" not in url.lower(),
                timeout=180000
            )
            logger.info("支付宝登录成功")
            return True
        except Exception:
            logger.warning("支付宝登录超时或失败")
            await self.screenshot("alipay_login_fail")
            return False

    async def download_trade_bills(self, year: int, month: int,
                                   wait_timeout: int = 60000) -> list:
        """
        下载交易账单。
        导航: 对账中心 → 交易账单下载
        """
        logger.info(f"===== 下载支付宝交易账单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        url = cfg.get("order_download_url", "https://b.alipay.com/order/tradeDownload.htm")
        await self.goto(url)
        await self.page.wait_for_timeout(3000)

        # 设置月份
        await self._set_month(year, month)
        await self._click_download(wait_timeout)
        return self._downloads

    async def download_fee_bills(self, year: int, month: int,
                                 wait_timeout: int = 60000) -> list:
        """
        下载费用账单。
        导航: 对账中心 → 费用账单下载
        """
        logger.info(f"===== 下载支付宝费用账单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        url = cfg.get("fee_download_url", "https://b.alipay.com/order/feeDownload.htm")
        await self.goto(url)
        await self.page.wait_for_timeout(3000)

        await self._set_month(year, month)
        await self._click_download(wait_timeout)
        return self._downloads

    async def download_all(self, year: int, month: int) -> dict:
        """一键下载支付宝所有账单"""
        logger.info(f"===== 支付宝全量下载: {year}-{month:02d} =====")
        results = {"trade_bills": [], "fee_bills": []}
        try:
            results["trade_bills"] = await self.download_trade_bills(year, month)
        except Exception as e:
            logger.error(f"交易账单下载失败: {e}")
        try:
            results["fee_bills"] = await self.download_fee_bills(year, month)
        except Exception as e:
            logger.error(f"费用账单下载失败: {e}")
        self._rename_downloads(year, month)
        return results

    async def _set_month(self, year: int, month: int):
        """设置年月选择器"""
        month_str = self._month_param(year, month)
        # 尝试各种日期选择器
        selectors = [
            'input[placeholder*="月份"]',
            'input[placeholder*="日期"]',
            '.date-selector input',
            'select:has(option)',
        ]
        for sel in selectors:
            try:
                el = await self.page.query_selector(sel)
                if el:
                    await el.fill(month_str)
                    logger.info(f"设置月份: {month_str}")
                    return
            except Exception:
                continue
        # fallback: 找下拉框
        try:
            selects = await self.page.query_selector_all("select")
            for s in selects:
                options = await s.query_selector_all("option")
                for opt in options:
                    val = await opt.get_attribute("value")
                    if val and (str(year) in val or str(month) in val):
                        await s.select_option(val)
                        return
        except Exception:
            pass
        logger.info(f"月份选择器未匹配，手动设置: {month_str}")

    async def _click_download(self, wait_timeout: int = 60000):
        """点击下载按钮"""
        download_selectors = [
            'button:has-text("下载")',
            'button:has-text("导出")',
            'a:has-text("下载")',
            'span:has-text("下载")',
            '[class*="download"] button',
            'button:has-text("生成账单")',
        ]
        for sel in download_selectors:
            try:
                btn = await self.page.query_selector(sel)
                if btn and await btn.is_visible():
                    await btn.click()
                    logger.info(f"点击下载: {sel}")
                    # 等待可能的确认对话框
                    await self.page.wait_for_timeout(3000)
                    for confirm in [
                        'button:has-text("确定")', 'button:has-text("确认")',
                        'button:has-text("开始下载")'
                    ]:
                        try:
                            cb = await self.page.query_selector(confirm)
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
        logger.error("找不到下载按钮")
        await self.screenshot("alipay_dl_fail")

    def _rename_downloads(self, year: int, month: int):
        """重命名文件"""
        month_tag = f"{year}{month:02d}"
        name_map = {
            "交易": f"支付宝交易账单_{month_tag}.xlsx",
            "费用": f"支付宝费用账单_{month_tag}.xlsx",
            "账单": f"支付宝账单_{month_tag}.xlsx",
        }
        from pathlib import Path
        for file in self.data_dir.glob("*.xlsx"):
            for keyword, new_name in name_map.items():
                if keyword in file.stem:
                    new_path = file.parent / new_name
                    if not new_path.exists():
                        file.rename(new_path)
                        break
