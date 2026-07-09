"""
ERP Recon — 聚水潭ERP 数据采集器
Playwright 自动登录/复用会话 → 导航到各模块 → 导出Excel
"""
import os
import re
import json
import time
import logging
from pathlib import Path
from datetime import datetime
from typing import Optional, List, Dict
from src.collector.base_collector import BaseCollector

logger = logging.getLogger(__name__)


class JushuitanCollector(BaseCollector):
    """
    聚水潭ERP数据采集器

    两种模式:
    1. 复用Edge登录态: connect_to_existing_browser(port=9222)
       （推荐：用户先在Edge登录好，Playwright直接连接）
    2. 自动登录: launch_browser() → login()
    """

    def platform_name(self) -> str:
        return "聚水潭ERP"

    # ====== 登录 ======

    async def login(self, account: str = None, password: str = None,
                    use_qrcode: bool = False) -> bool:
        """
        登录聚水潭。
        如果 use_qrcode=True 则等用户扫码；否则用账号密码。

        Returns: 是否登录成功
        """
        cfg = self._get_platform_cfg()
        account = account or cfg.get("account", "")
        login_url = cfg.get("login_url", "https://caihua.jushuitan.com/login")

        await self.goto(login_url)
        await self.page.wait_for_timeout(2000)

        if use_qrcode:
            logger.info("等待扫码登录...")
            try:
                await self.page.wait_for_url(
                    lambda url: "login" not in url.lower(),
                    timeout=120000
                )
                logger.info("扫码登录成功")
                return True
            except Exception:
                logger.error("扫码登录超时")
                return False
        else:
            # 账号密码登录 (erp321.com 新版登录页)
            logger.info(f"登录聚水潭 (erp321.com)...")

            # 等待登录表单加载
            await self.page.wait_for_timeout(2000)

            # 多选择器尝试输入账号
            account_selectors = [
                '#login_id',
                'input[placeholder*="邮箱"]',
                'input[placeholder*="手机"]',
                'input[type="text"]',
                'input[name*="account"]',
            ]
            account_filled = False
            for sel in account_selectors:
                try:
                    el = await self.page.query_selector(sel)
                    if el and await el.is_visible():
                        await el.fill(account)
                        logger.info(f"已输入账号: {sel}")
                        account_filled = True
                        break
                except Exception:
                    continue

            if not account_filled:
                logger.warning("未找到账号输入框")

            # 输入密码
            password_selectors = [
                '#password',
                'input[type="password"]',
                'input[name*="password"]',
                'input[placeholder*="密码"]',
            ]
            pwd_filled = False
            for sel in password_selectors:
                try:
                    el = await self.page.query_selector(sel)
                    if el and await el.is_visible():
                        await el.fill(password)
                        logger.info(f"已输入密码: {sel}")
                        pwd_filled = True
                        break
                except Exception:
                    continue

            # 勾选协议
            try:
                cb = await self.page.query_selector('.ant-checkbox-input')
                if cb:
                    await cb.check()
                    logger.info("已勾选协议")
            except Exception:
                pass

            # 点击登录按钮
            login_btn_selectors = [
                'button:has-text("立即登录")',
                'button:has-text("登录")',
                'button[type="submit"]',
                'input[type="submit"]',
            ]
            login_clicked = False
            for sel in login_btn_selectors:
                try:
                    el = await self.page.query_selector(sel)
                    if el and await el.is_visible():
                        await el.click()
                        logger.info(f"点击登录: {sel}")
                        login_clicked = True
                        await self.page.wait_for_timeout(3000)
                        break
                except Exception:
                    continue

            # 检查是否登录成功
            try:
                await self.page.wait_for_function(
                    '() => !window.location.href.includes("login")',
                    timeout=20000
                )
                logger.info("✅ 账号登录成功")
                await self.screenshot("jst_logged_in")
                return True
            except Exception:
                current_url = self.page.url
                logger.warning(f"登录可能需要验证码, 当前URL: {current_url}")
                await self.screenshot("jst_need_verify")
                return False

    # ====== 数据下载 ======

    async def download_ship_orders(self, year: int, month: int,
                                   wait_timeout: int = 60000) -> List[str]:
        """
        下载发货单。
        导航: 订单 → 发货管理 → 发货单 → 导出

        Args:
            year: 年份
            month: 月份
            wait_timeout: 等待导出完成的超时时间(ms)

        Returns: 已保存文件路径列表
        """
        logger.info(f"===== 下载发货单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        ship_path = cfg.get("menus", {}).get("ship_order", {}).get("path", "/shipment/list")
        base_url = cfg.get("base_url", "https://caihua.jushuitan.com")

        # 导航到发货单页面
        await self.goto(f"{base_url}{ship_path}")
        await self.page.wait_for_timeout(3000)
        await self.screenshot("jst_ship_page")

        # 设置时间范围
        start_date, end_date = self._month_range(year, month)
        await self._set_date_range(start_date, end_date)

        # 点击搜索/查询
        await self._click_search()

        # 等待列表加载
        await self.page.wait_for_timeout(3000)

        # 点击导出
        await self._click_export(wait_timeout)

        logger.info("发货单导出完成")
        return self._downloads

    async def download_style_codes(self, wait_timeout: int = 60000) -> List[str]:
        """
        下载款式编码表。
        导航: 商品 → 款式管理 → 款式编码 → 导出
        """
        logger.info("===== 下载款式编码表 =====")
        cfg = self._get_platform_cfg()
        style_path = cfg.get("menus", {}).get("style_code", {}).get("path", "/style/list")
        base_url = cfg.get("base_url", "https://caihua.jushuitan.com")

        await self.goto(f"{base_url}{style_path}")
        await self.page.wait_for_timeout(3000)
        await self.screenshot("jst_style_page")

        await self._click_export(wait_timeout)
        logger.info("款式编码表导出完成")
        return self._downloads

    async def download_return_orders(self, year: int, month: int,
                                     wait_timeout: int = 60000) -> List[str]:
        """
        下载退货单。
        导航: 售后 → 退货管理 → 退货单 → 导出
        """
        logger.info(f"===== 下载退货单: {year}-{month:02d} =====")
        cfg = self._get_platform_cfg()
        return_path = cfg.get("menus", {}).get("return_order", {}).get("path", "/return/list")
        base_url = cfg.get("base_url", "https://caihua.jushuitan.com")

        await self.goto(f"{base_url}{return_path}")
        await self.page.wait_for_timeout(3000)

        start_date, end_date = self._month_range(year, month)
        await self._set_date_range(start_date, end_date)
        await self._click_search()
        await self.page.wait_for_timeout(3000)

        await self._click_export(wait_timeout)
        logger.info("退货单导出完成")
        return self._downloads

    # ====== 一键下载全部 ======

    async def download_all(self, year: int, month: int) -> Dict[str, List[str]]:
        """
        一键下载聚水潭所有所需数据。

        Returns:
            { "ship_orders": [...文件路径], "style_codes": [...], "return_orders": [...] }
        """
        logger.info(f"===== 聚水潭全量下载: {year}-{month:02d} =====")

        results = {
            "ship_orders": [],
            "style_codes": [],
            "return_orders": [],
        }

        try:
            files = await self.download_ship_orders(year, month)
            results["ship_orders"] = files
            logger.info(f"  发货单: {len(files)} 文件")
        except Exception as e:
            logger.error(f"发货单下载失败: {e}")

        try:
            files = await self.download_style_codes()
            results["style_codes"] = files
            logger.info(f"  款式编码: {len(files)} 文件")
        except Exception as e:
            logger.error(f"款式编码下载失败: {e}")

        try:
            files = await self.download_return_orders(year, month)
            results["return_orders"] = files
            logger.info(f"  退货单: {len(files)} 文件")
        except Exception as e:
            logger.error(f"退货单下载失败: {e}")

        # 重命名文件，加时间前缀
        self._rename_downloads(year, month)

        return results

    # ====== 私有方法 ======

    async def _set_date_range(self, start: str, end: str):
        """设置日期范围选择器"""
        try:
            # 尝试找日期范围输入框
            date_inputs = await self.page.query_selector_all(
                'input[type="text"][placeholder*="日期"], '
                'input[type="text"][placeholder*="时间"], '
                '.date-range input, '
                '.el-date-editor input'
            )
            if len(date_inputs) >= 2:
                await date_inputs[0].fill(start)
                await date_inputs[1].fill(end)
                logger.info(f"设置日期: {start} ~ {end}")
            else:
                # 尝试点击日期选择器
                date_pickers = await self.page.query_selector_all(
                    '.date-range, .el-date-picker, [class*="date"]'
                )
                if date_pickers:
                    await date_pickers[0].click()
                    await self.page.wait_for_timeout(1000)
                    # 快速选择"本月"或手动输入
                    await self.page.keyboard.press("Tab")
                    await self.page.keyboard.type(start)
                    await self.page.keyboard.press("Tab")
                    await self.page.keyboard.type(end)
                    logger.info(f"键盘输入日期: {start} ~ {end}")
        except Exception as e:
            logger.warning(f"日期设置方式不适用: {e}")

    async def _click_search(self):
        """点击搜索/查询按钮"""
        search_selectors = [
            'button:has-text("查询")',
            'button:has-text("搜索")',
            'button:has-text("筛选")',
            'button:has-text("查找")',
            '[class*="search"] button, [class*="query"] button',
            'button[type="submit"]',
        ]
        for sel in search_selectors:
            try:
                btn = await self.page.query_selector(sel)
                if btn:
                    await btn.click()
                    logger.info(f"点击搜索: {sel}")
                    await self.page.wait_for_timeout(2000)
                    return
            except Exception:
                continue
        logger.warning("未找到搜索按钮")

    async def _click_export(self, wait_timeout: int = 60000):
        """点击导出按钮并等待下载"""
        export_selectors = [
            'button:has-text("导出")',
            'span:has-text("导出")',
            '[class*="export"] button',
            'button:has-text("Excel")',
            '[class*="download"] button',
            'a:has-text("导出")',
            'button:has-text("下载")',
        ]
        for sel in export_selectors:
            try:
                btn = await self.page.query_selector(sel)
                if btn and await btn.is_visible():
                    await btn.click()
                    logger.info(f"点击导出: {sel}")
                    await self.page.wait_for_timeout(3000)

                    # 如果弹出了确认对话框
                    confirm_selectors = [
                        'button:has-text("确定")',
                        'button:has-text("确认")',
                        'button:has-text("开始导出")',
                        '.el-message-box button:has-text("确定")',
                        '.dialog-footer button:has-text("确定")',
                    ]
                    for cs in confirm_selectors:
                        try:
                            cbtn = await self.page.query_selector(cs)
                            if cbtn and await cbtn.is_visible():
                                await cbtn.click()
                                logger.info(f"确认导出: {cs}")
                                await self.page.wait_for_timeout(2000)
                                break
                        except Exception:
                            continue

                    # 等待下载完成
                    if self._downloads:
                        await self.wait_for_downloads(wait_timeout)
                    else:
                        # 可能下载需要时间，轮询等待
                        for _ in range(wait_timeout // 2000):
                            await self.page.wait_for_timeout(2000)
                            if self._downloads:
                                await self.wait_for_downloads(wait_timeout)
                                break

                    return
            except Exception as e:
                logger.debug(f"导出按钮无效 {sel}: {e}")
                continue

        logger.warning("未找到导出按钮，尝试右键或快捷键")
        # 最后的fallback: Ctrl+E (聚水潭常用导出快捷键)
        try:
            await self.page.keyboard.press("Control+e")
            await self.page.wait_for_timeout(5000)
        except Exception:
            logger.error("导出失败：找不到任何导出方式")
            await self.screenshot("jst_export_fail")

    def _rename_downloads(self, year: int, month: int):
        """重命名下载文件，统一格式"""
        month_tag = f"{year}{month:02d}"
        name_map = {
            "发货": f"聚水潭发货单_{month_tag}.xlsx",
            "款式": f"款式编码表.xlsx",
            "退货": f"聚水潭退货单_{month_tag}.xlsx",
        }
        for file in self.data_dir.glob("*.xlsx"):
            for keyword, new_name in name_map.items():
                if keyword in file.stem:
                    new_path = file.parent / new_name
                    if not new_path.exists():
                        file.rename(new_path)
                        logger.info(f"重命名: {file.name} → {new_name}")
                    break
