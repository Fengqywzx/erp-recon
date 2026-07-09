"""
ERP Recon — Base Browser Collector
所有平台采集器的基类，封装Playwright浏览器自动化核心功能。
"""
import os
import json
import time
import logging
from pathlib import Path
from abc import ABC, abstractmethod
from typing import Optional, Dict, List, Callable

logger = logging.getLogger(__name__)


class BaseCollector(ABC):
    """采集器基类 — 封装Playwright浏览器自动化"""

    def __init__(self, config: dict, data_dir: str = "data/source"):
        self.config = config
        self.data_dir = Path(data_dir)
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.browser = None
        self.context = None
        self.page = None
        self._downloads = []

    @abstractmethod
    def platform_name(self) -> str:
        """返回平台名称"""
        ...

    def _get_platform_cfg(self) -> dict:
        """获取当前平台配置"""
        key = self.__class__.__name__.lower().replace("collector", "")
        for pk, pc in self.config.get("platforms", {}).items():
            if pk in key or key in pk:
                return pc
        return {}

    # ====== 浏览器生命周期 ======

    async def launch_browser(self, headless: bool = False, channel: str = "msedge",
                             user_data_dir: Optional[str] = None) -> None:
        """
        启动浏览器。
        如果提供了 user_data_dir，可复用已有登录会话（如Edge的登录态）。

        Args:
            headless: 是否无头模式（登录场景必须False）
            channel: 浏览器通道 msedge/chrome
            user_data_dir: 用户数据目录路径（复用登录态）
        """
        from playwright.async_api import async_playwright

        self._pw = await async_playwright().start()

        launch_options = {
            "headless": headless,
            "channel": channel,
        }

        if user_data_dir:
            # 复用已有用户数据（保持登录态）
            self.context = await self._pw.chromium.launch_persistent_context(
                user_data_dir=user_data_dir,
                **launch_options
            )
            pages = self.context.pages
            self.page = pages[0] if pages else await self.context.new_page()
        else:
            self.browser = await self._pw.chromium.launch(**launch_options)
            self.context = await self.browser.new_context(
                viewport={"width": 1920, "height": 1080},
                locale="zh-CN",
                timezone_id="Asia/Shanghai",
            )
            self.page = await self.context.new_page()

        # 监听下载事件
        self.page.on("download", self._on_download)
        logger.info(f"[{self.platform_name()}] 浏览器已启动, channel={channel}")

    async def connect_to_existing_browser(self, port: int = 9222) -> None:
        """
        连接到已运行的浏览器实例（CDP模式）。
        用户先在 Edge 登录好，Playwright 直接连接复用会话。

        Args:
            port: 浏览器远程调试端口 (Edge需用 --remote-debugging-port=9222 启动)
        """
        from playwright.async_api import async_playwright

        self._pw = await async_playwright().start()
        self.browser = await self._pw.chromium.connect_over_cdp(
            f"http://127.0.0.1:{port}"
        )
        self.context = self.browser.contexts[0] if self.browser.contexts else await self.browser.new_context()
        pages = self.context.pages
        self.page = pages[0] if pages else await self.context.new_page()
        self.page.on("download", self._on_download)
        logger.info(f"[{self.platform_name()}] 已连接到现有浏览器, port={port}")

    def _on_download(self, download):
        """下载事件处理 — 自动保存文件"""
        self._downloads.append(download)
        logger.info(f"[{self.platform_name()}] 检测到下载: {download.suggested_filename}")

    async def wait_for_downloads(self, timeout: int = 60000) -> List[str]:
        """
        等待所有下载完成。
        Returns: 已保存的文件路径列表
        """
        saved = []
        for d in self._downloads:
            try:
                path = await d.path()
                suggested = d.suggested_filename
                save_path = self.data_dir / suggested
                import shutil
                shutil.copy2(path, save_path)
                saved.append(str(save_path))
                logger.info(f"[{self.platform_name()}] 已保存: {save_path}")
            except Exception as e:
                logger.error(f"[{self.platform_name()}] 下载保存失败: {e}")
        self._downloads.clear()
        return saved

    async def close(self):
        """关闭浏览器"""
        try:
            if self.context:
                await self.context.close()
            if self.browser:
                await self.browser.close()
            if self._pw:
                await self._pw.stop()
        except Exception as e:
            logger.warning(f"关闭浏览器: {e}")

    # ====== 页面操作工具 ======

    async def goto(self, url: str, wait_until: str = "networkidle", timeout: int = 30000):
        """导航到URL并等待加载完成"""
        logger.info(f"导航: {url}")
        await self.page.goto(url, wait_until=wait_until, timeout=timeout)

    async def click(self, selector: str, timeout: int = 10000):
        """点击元素"""
        await self.page.click(selector, timeout=timeout)
        logger.debug(f"点击: {selector}")

    async def fill(self, selector: str, value: str, timeout: int = 10000):
        """填写输入框（先清空）"""
        await self.page.fill(selector, value, timeout=timeout)
        logger.debug(f"填写: {selector} = {value[:20]}...")

    async def wait_and_click(self, selector: str, timeout: int = 15000):
        """等待元素出现后点击"""
        await self.page.wait_for_selector(selector, timeout=timeout, state="visible")
        await self.page.click(selector, timeout=timeout)

    async def wait_for_text(self, text: str, timeout: int = 15000):
        """等待文本出现在页面中"""
        await self.page.wait_for_function(
            f'document.body.innerText.includes("{text}")',
            timeout=timeout
        )

    async def screenshot(self, name: str = "screenshot"):
        """截图保存"""
        path = self.data_dir / f"{name}_{int(time.time())}.png"
        await self.page.screenshot(path=str(path), full_page=True)
        logger.info(f"截图: {path}")
        return str(path)

    async def evaluate(self, js: str):
        """执行JS"""
        return await self.page.evaluate(js)

    async def get_text(self, selector: str) -> str:
        """获取元素文本"""
        el = await self.page.wait_for_selector(selector, timeout=5000)
        return await el.inner_text() if el else ""

    async def select_option(self, selector: str, value: str):
        """选择下拉选项"""
        await self.page.select_option(selector, value)

    async def wait_for_element(self, selector: str, state="visible", timeout=15000):
        """等待元素到指定状态"""
        await self.page.wait_for_selector(selector, state=state, timeout=timeout)

    @staticmethod
    def _month_param(year: int, month: int) -> str:
        """生成月份参数 YYYY-MM"""
        return f"{year:04d}-{month:02d}"

    @staticmethod
    def _month_range(year: int, month: int) -> tuple:
        """生成月份起止日期"""
        import calendar
        start = f"{year:04d}-{month:02d}-01"
        last_day = calendar.monthrange(year, month)[1]
        end = f"{year:04d}-{month:02d}-{last_day:02d}"
        return start, end
