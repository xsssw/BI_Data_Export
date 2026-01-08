# ========== 统一导入区 ==========
import pyautogui
import ctypes
import ctypes.wintypes
import time
import datetime
import os
import glob
import warnings
import schedule
import psutil
import subprocess
import sys
import shutil
from pathlib import Path
import logging
import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows
import threading
import atexit
# Selenium相关导入
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.action_chains import ActionChains
# Excel相关导入
from openpyxl import load_workbook, Workbook
from dotenv import load_dotenv
from datetime import datetime

# ========== 日志配置 ==========
logging.basicConfig(
    level=logging.INFO,
    format='[%(asctime)s] %(levelname)s: %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    handlers=[
        logging.FileHandler('bi_export.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)
log_lock = threading.Lock()

# ========== 核心配置 ==========
WIFI_LIBRARY = {
    "虞芮的OPPO N5": "",
    "BGGC-STAFF": ""
}
TEST_MODE = True  # True 为测试-立即执行, False 为定时执行
BI_LOGIN_URL = "https://bi.biaoguoworks.com/auth/index"
EDGE_DRIVER_PATH = r"D:\daima\BI_Data_Export\msedgedriver.exe"  # 浏览器驱动
SCHEDULE_TIME = "08:05"  # 执行时间
RETRY_TIMES = 3  # 单个看板的重试次数
CORPLINK_EXE_PATH = r"C:\Program Files\CorpLink\current\Client\CorpLink.exe"  # 飞连安装路径
EXCEL_BACKUP_ROOT = r"D:\Download\MDchulijieguobiao\excel_backup"  # 自定义备份目录

# ========== 全局浏览器实例管理 ==========
global_driver = None  # 全局浏览器实例
power_state_set = False  # 电源状态标记

# ========== 看板配置 ==========
KANBAN_CONFIGS = [
    {
        "name": "执行管理日复盘",
        "url": "https://bi.biaoguoworks.com/page/ob483e8c95e0d496c9e6f7f3",
        "download_path": r"D:\Download\DGerkai",
        "need_panel_click": True,
        "panel_id": "panel_BJHtFF",
        "select_icon_xpath": "//*[@id='cd_g11f057bdcf7b464f80371c8']/div[4]/i",
        "scroll_down_times": 0,
        "scroll_back_top": False,
        "scroll_step": 85
    },
    {
        "name": "绩效看板",
        "url": "https://bi.biaoguoworks.com/page/c21840ace30564b0687667bf",
        "download_path": r"D:\Download\DGjixiao\绩效看板",
        "need_panel_click": False,
        "select_icon_xpath": "//*[@id='cd_g3ce42f595648430cbd599a7']/div[4]/i",
        "scroll_down_times": 2,
        "scroll_back_top": False,
        "scroll_step": 90
    },
    {
        "name": "拜访数量看板",
        "url": "https://bi.biaoguoworks.com/page/nac69588f135545ff9f01104",
        "download_path": r"D:\Download\DGjixiao\拜访数量看板",
        "need_panel_click": False,
        "select_icon_xpath": "//*[@id='cd_c5f6de5c15b674c84ab74e85']/div[4]/i",
        "scroll_down_times": 3,
        "scroll_back_top": False,
        "scroll_step": 80
    },
    {
        "name": "出勤人员数判断看板",
        "url": "https://bi.biaoguoworks.com/page/nac69588f135545ff9f01104",
        "download_path": r"D:\Download\MDduopinkanban\出勤人员数判断",
        "need_panel_click": False,
        "select_icon_xpath": "//*[@id='cd_gb78dbaac61ec470b93b37aa']/div[4]/i",
        "scroll_down_times": 6,
        "scroll_back_top": False,
        "scroll_step": 100
    },
    {
        "name": "考核品类数据套表-片区",
        "url": "https://bi.biaoguoworks.com/page/s6e4f6a253a2f46c1b748af1",
        "download_path": r"D:\Download\MDduopinkanban\品类考核-片区",
        "need_panel_click": True,
        "panel_id": "panel_zzXptu",
        "select_icon_xpath": "//*[@id='cd_g5f2b344d23614a4e991cbf8']/div[4]/i",
        "scroll_down_times": 0,
        "scroll_back_top": False,
        "scroll_step": 85
    },
    {
        "name": "考核品类数据套表-bd",
        "url": "https://bi.biaoguoworks.com/page/s6e4f6a253a2f46c1b748af1",
        "download_path": r"D:\Download\MDduopinkanban\品类考核-BD",
        "need_panel_click": True,
        "panel_id": "panel_miiBbZ",
        "select_icon_xpath": "//*[@id='cd_re3b303a1209f401a9779df0']/div[4]/i",
        "scroll_down_times": 0,
        "scroll_back_top": False,
        "scroll_step": 85
    },
    {
        "name": "考核品类数据套表-门店",
        "url": "https://bi.biaoguoworks.com/page/s6e4f6a253a2f46c1b748af1",
        "download_path": r"D:\Download\MDduopinkanban\品类考核-门店",
        "need_panel_click": True,
        "panel_id": "panel_RqoWLk",
        "select_icon_xpath": "//*[@id='cd_fa7a5d40d5d1245f39dd1a64']/div[4]/i",
        "scroll_down_times": 0,
        "scroll_back_top": False,
        "scroll_step": 85
    }
]

# ========== 看板-Excel映射 ==========
KANBAN_EXCEL_MAPPING = {
    "绩效看板": {
        "target_excel": r"D:\Download\MDchulijieguobiao\【广东】门店业务-26年xxMxxW周PDCA.xlsx",
        "target_sheet": "绩效表"
    },
    "拜访数量看板": {
        "target_excel": r"D:\Download\MDchulijieguobiao\【广东】门店业务-26年xxMxxW周PDCA.xlsx",
        "target_sheet": "拜访数量"
    },
    "出勤人员数判断看板": {
        "target_excel": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
        "target_sheet": "出勤人员数判断"
    },
    "考核品类数据套表-片区": {
        "target_excel": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
        "target_sheet": "考核品类_商城粒度+片区"
    },
    "考核品类数据套表-bd": {
        "target_excel": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
        "target_sheet": "考核品类_商城粒度+片区+BD"
    },
    "考核品类数据套表-门店": {
        "target_excel": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
        "target_sheet": "考核品门店"
    }
}

# ========== 亮屏/不休眠核心逻辑 ==========
ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
ES_DISPLAY_REQUIRED = 0x00000002


def keep_screen_awake():
    """强制保持屏幕常亮、系统不休眠"""
    global power_state_set
    try:
        kernel32 = ctypes.WinDLL('kernel32.dll', use_last_error=True)
        SetThreadExecutionState = kernel32.SetThreadExecutionState
        SetThreadExecutionState.argtypes = [ctypes.wintypes.DWORD]
        SetThreadExecutionState.restype = ctypes.wintypes.DWORD

        new_state = ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED
        result = SetThreadExecutionState(new_state)
        if result:
            power_state_set = True
            logger.info("✅ 已生效：代码运行期间电脑不会熄屏、不休眠")
        else:
            logger.warning("⚠️ 设置亮屏失败（不影响后续脚本）")
    except Exception as e:
        logger.warning(f"⚠️ 设置亮屏失败（不影响后续脚本）：{e}")


def restore_power_settings():
    """恢复系统原始电源设置"""
    global power_state_set
    if power_state_set:
        try:
            kernel32 = ctypes.WinDLL('kernel32.dll', use_last_error=True)
            SetThreadExecutionState = kernel32.SetThreadExecutionState
            SetThreadExecutionState.argtypes = [ctypes.wintypes.DWORD]
            SetThreadExecutionState.restype = ctypes.wintypes.DWORD

            SetThreadExecutionState(ES_CONTINUOUS)
            power_state_set = False
            logger.info("✅ 已恢复：系统可正常熄屏/休眠")
        except Exception as e:
            logger.warning(f"⚠️ 恢复电源设置失败：{e}")


atexit.register(restore_power_settings)

# ========== 环境变量校验 ==========
load_dotenv()
BI_USERNAME = os.getenv("BI_USERNAME")
BI_PASSWORD = os.getenv("BI_PASSWORD")
if not BI_USERNAME or not BI_PASSWORD:
    raise ValueError("BI账号/密码未配置，请检查.env文件")

# ========== 屏蔽警告 ==========
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=DeprecationWarning)

# ========== 初始化文件夹 ==========
for cfg in KANBAN_CONFIGS:
    Path(cfg["download_path"]).mkdir(parents=True, exist_ok=True)
    with log_lock:
        logger.info(f"文件夹已就绪：{cfg['download_path']}")


# ========== 网络工具函数 ==========
def ping_host(host: str) -> bool:
    try:
        param = "-n" if os.name == 'nt' else "-c"
        result = subprocess.run(
            ["ping", param, "2", host],
            capture_output=True,
            text=True,
            timeout=10
        )
        return result.returncode == 0
    except Exception as e:
        with log_lock:
            logger.error(f"Ping {host}失败：{str(e)}")
        return False


def is_any_wifi_connected() -> bool:
    try:
        result = subprocess.run(
            'netsh wlan show interfaces',
            shell=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore"
        )
        if not result.stdout:
            return False
        return "已连接" in result.stdout or "connected" in result.stdout.lower()
    except Exception:
        return False


def get_available_wifi_list() -> list:
    try:
        result = subprocess.run(
            'netsh wlan show networks mode=Bssid',
            shell=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore"
        )
        if not result.stdout:
            return []
        wifi_list = []
        for line in result.stdout.split('\n'):
            if "SSID" in line and ":" in line:
                ssid = line.split(":", 1)[1].strip()
                if ssid and ssid not in wifi_list:
                    wifi_list.append(ssid)
        return wifi_list
    except Exception as e:
        with log_lock:
            logger.error(f"获取WiFi列表失败：{str(e)}")
        return []


def connect_wifi_by_name(ssid: str) -> bool:
    try:
        if ssid not in get_available_wifi_list():
            with log_lock:
                logger.warning(f"附近无WiFi：{ssid}")
            return False
        result = subprocess.run(
            f'netsh wlan connect name="{ssid}" interface="WLAN"',
            shell=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore"
        )
        start_time = time.time()
        while time.time() - start_time < 10:
            if is_any_wifi_connected() and ping_host("baidu.com"):
                with log_lock:
                    logger.info(f"✅ 成功连接WiFi：{ssid}")
                return True
            time.sleep(1)
        with log_lock:
            logger.warning(f"❌ 连接WiFi {ssid}超时")
        return False
    except Exception as e:
        with log_lock:
            logger.error(f"连接WiFi {ssid}失败：{str(e)}")
        return False


def ensure_network_available() -> bool:
    if ping_host("baidu.com"):
        with log_lock:
            logger.info("✅ 当前网络已连通")
        return True
    with log_lock:
        logger.warning("⚠️ 网络不通，开始尝试连接指定WiFi")
    for ssid in WIFI_LIBRARY.keys():
        if connect_wifi_by_name(ssid):
            return True
    with log_lock:
        logger.error("❌ 无可用网络，终止任务")
    return False


# ========== 飞连VPN工具函数 ==========
def wait_for_corplink_window(timeout=30) -> bool:
    """智能等待飞连窗口"""
    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            if hasattr(pyautogui, 'getWindowsWithTitle'):
                windows = pyautogui.getWindowsWithTitle("飞连") or pyautogui.getWindowsWithTitle("CorpLink")
                if windows:
                    windows[0].activate()
                    return True
            for window in pyautogui.listWindows():
                if "飞连" in window.title or "CorpLink" in window.title:
                    return True
        except AttributeError:
            return any("CorpLink" in p.info.get('name', '') for p in psutil.process_iter(['name']))
        time.sleep(0.5)
    return False


def restart_corplink(corplink_exe_path=CORPLINK_EXE_PATH, max_retry=3):
    """增强版飞连重启函数"""
    retry_count = 0
    while retry_count < max_retry:
        try:
            # 清理残留进程
            corplink_pids = []
            for proc in psutil.process_iter(['pid', 'name']):
                try:
                    proc_name = proc.info.get('name')
                    if proc_name and 'CorpLink' in proc_name:
                        corplink_pids.append(proc.info.get('pid'))
                except (psutil.NoSuchProcess, psutil.AccessDenied):
                    continue

            if corplink_pids:
                with log_lock:
                    logger.info(f"检测到飞连残留进程：{corplink_pids}，强制关闭")
                for pid in corplink_pids:
                    try:
                        p = psutil.Process(pid)
                        p.terminate()
                        time.sleep(2)
                        if p.is_running():
                            p.kill()
                        with log_lock:
                            logger.info(f"✅ 成功关闭飞连进程 {pid}")
                    except (psutil.NoSuchProcess, psutil.AccessDenied) as e:
                        with log_lock:
                            logger.warning(f"⚠️ 关闭进程 {pid} 失败：{str(e)}")
                time.sleep(3)

            # 启动飞连
            if not os.path.exists(corplink_exe_path):
                raise FileNotFoundError(f"飞连程序不存在：{corplink_exe_path}")

            current_corplink = [p for p in psutil.process_iter(['name']) if
                                p.info.get('name') and 'CorpLink' in p.info.get('name')]
            if not current_corplink:
                with log_lock:
                    logger.info(f"✅ 启动飞连客户端：{corplink_exe_path}")
                try:
                    subprocess.Popen(
                        corplink_exe_path,
                        creationflags=subprocess.CREATE_NEW_CONSOLE | subprocess.CREATE_NO_WINDOW
                    )
                except Exception:
                    subprocess.Popen(corplink_exe_path, creationflags=subprocess.CREATE_NEW_CONSOLE)
                time.sleep(8)

            # 等待窗口加载
            with log_lock:
                logger.info("🔍 等待飞连窗口加载（若需要手动登录，请在30秒内完成）")
            if not wait_for_corplink_window(timeout=30):
                raise RuntimeError("飞连窗口加载超时（30秒）")
            time.sleep(5)

            # 检测VPN状态
            with log_lock:
                logger.info("🔍 检测飞连VPN状态")
            vpn_switch_x = 1387
            vpn_switch_y = 519
            off_color = (201, 205, 211)
            vpn_operate_success = False

            try:
                pixel_color = pyautogui.pixel(vpn_switch_x, vpn_switch_y)
                color_match = (abs(pixel_color[0] - off_color[0]) < 10 and
                               abs(pixel_color[1] - off_color[1]) < 10 and
                               abs(pixel_color[2] - off_color[2]) < 10)
                if color_match:
                    with log_lock:
                        logger.info("❌ VPN未开启，尝试点击开启")
                    pyautogui.click(vpn_switch_x, vpn_switch_y, duration=0.5)
                    time.sleep(8)
                    vpn_operate_success = True
                else:
                    with log_lock:
                        logger.info("✅ VPN已开启，无需操作")
                    vpn_operate_success = True
            except Exception as e:
                with log_lock:
                    logger.warning(f"⚠️ VPN开关操作失败：{str(e)}，跳过该步骤")
                vpn_operate_success = True

            # 验证BI连通性
            bi_connect_success = False
            for _ in range(3):
                if ping_host("bi.biaoguoworks.com"):
                    bi_connect_success = True
                    break
                time.sleep(3)

            if bi_connect_success:
                with log_lock:
                    logger.info("✅ 飞连重启+VPN验证成功")
                return True
            else:
                raise RuntimeError("VPN开启后仍无法访问BI服务器")

        except Exception as e:
            retry_count += 1
            with log_lock:
                logger.error(f"❌ 飞连操作第 {retry_count} 次失败：{str(e)}")
            if retry_count < max_retry:
                with log_lock:
                    logger.info(f"🔄 等待10秒后重试（剩余重试次数：{max_retry - retry_count}）")
                time.sleep(10)
            else:
                with log_lock:
                    logger.error(f"❌ 飞连操作重试 {max_retry} 次均失败，跳过飞连操作")
                logger.info("⚠️ 请手动启动飞连并连接VPN，脚本将继续尝试执行后续操作")
                time.sleep(15)
                return False

    return False


# ========== 文件清理工具函数 ==========
def clean_history_files(download_path: str, keep_latest: bool = True) -> str:
    try:
        history_dir = Path(download_path) / "历史留存" / datetime.datetime.now().strftime("%Y%m%d")
        history_dir.mkdir(parents=True, exist_ok=True)

        excel_files = []
        for ext in [".xlsx", ".xls"]:
            excel_files.extend(glob.glob(str(Path(download_path) / f"*{ext}")))
        if not excel_files:
            return ""

        excel_files.sort(key=lambda x: os.path.getmtime(x), reverse=True)
        latest_file = excel_files[0] if keep_latest else ""

        for file in excel_files:
            if keep_latest and file == latest_file:
                continue
            if "历史留存" in file:
                continue
            try:
                with open(file, 'rb'):
                    pass
                target_path = history_dir / Path(file).name
                if os.path.exists(target_path):
                    os.remove(target_path)
                shutil.move(file, target_path)
            except PermissionError:
                with log_lock:
                    logger.warning(f"文件被占用：{file}")
                continue

        with log_lock:
            logger.info(f"✅ 清理完成，保留最新文件：{Path(latest_file).name if latest_file else '无'}")
        return latest_file
    except Exception as e:
        with log_lock:
            logger.error(f"清理历史文件失败：{str(e)}")
        return ""


# ========== 文件时效性校验函数 ==========
def get_latest_file_with_time(kanban_name, download_path, time_window=2700):
    """获取指定时间窗口内（默认45分钟）的最新文件"""
    excel_files = glob.glob(str(Path(download_path) / "*.xlsx"))
    if not excel_files:
        logger.error(f"❌ 【{kanban_name}】下载目录无Excel文件：{download_path}")
        return ""

    current_time = time.time()
    recent_files = [
        f for f in excel_files
        if (current_time - os.path.getmtime(f)) < time_window
    ]

    if not recent_files:
        latest_history = max(excel_files, key=os.path.getmtime)
        logger.warning(f"❌ 【{kanban_name}】无本次下载的新文件（5分钟内），使用历史文件：{Path(latest_history).name}")
        return latest_history
    else:
        latest_new = max(recent_files, key=os.path.getmtime)
        logger.info(f"✅ 【{kanban_name}】找到本次下载的新文件：{Path(latest_new).name}")
        return latest_new


# ========== Excel写入工具函数 ==========
def append_to_excel_fast(kanban_name, download_path, target_excel, target_sheet):
    """快速追加看板数据到Excel（保留公式/宏/格式）"""

    def clean_old_backups(backup_dir, days=7):
        """清理指定目录下days天前的备份文件"""
        try:
            cutoff = time.time() - days * 86400
            for file in glob.glob(os.path.join(backup_dir, "*.*")):
                if os.path.isfile(file) and os.path.getmtime(file) < cutoff:
                    os.remove(file)
                    logger.info(f"🗑️ 清理{days}天前的旧备份：{file}")
        except Exception as e:
            logger.warning(f"⚠️ 清理旧备份失败：{str(e)}")

    try:
        # 校验文件时效性
        latest_file = get_latest_file_with_time(kanban_name, download_path)
        if not latest_file:
            logger.error(f"❌ 【{kanban_name}】无有效文件，写入失败")
            return False

        # 读取源文件
        source_df = pd.read_excel(latest_file, header=None).dropna(how='all')
        source_rows = len(source_df)
        if source_rows == 0:
            with log_lock:
                logger.warning(f"【{kanban_name}】源文件无有效数据")
            return False

        with log_lock:
            logger.info(f"【{kanban_name}】读取到有效数据：{source_rows}行")

        # 备份目标文件
        kanban_backup_dir = os.path.join(EXCEL_BACKUP_ROOT, kanban_name)
        os.makedirs(kanban_backup_dir, exist_ok=True)
        backup_suffix = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        original_filename = os.path.basename(target_excel)
        backup_path = os.path.join(kanban_backup_dir, f"{original_filename}.bak_{backup_suffix}")
        shutil.copy2(target_excel, backup_path)
        logger.info(f"✅ 备份原文件到：{backup_path}")

        # 加载工作簿
        is_xlsm = target_excel.endswith(".xlsm")
        target_wb = load_workbook(
            target_excel,
            data_only=False,
            keep_vba=is_xlsm,
            keep_links=True,
            read_only=False
        )
        target_wb.calculation.calc_mode = 'manual'

        # 定位工作表
        if target_sheet not in target_wb.sheetnames:
            target_ws = target_wb.create_sheet(target_sheet)
            logger.info(f"✅ 【{kanban_name}】创建新工作表：{target_sheet}")
        else:
            target_ws = target_wb[target_sheet]

        # 计算起始行
        last_row = 0
        for row in range(target_ws.max_row, 0, -1):
            for col in range(1, 4):
                cell_val = target_ws.cell(row=row, column=col).value
                if cell_val is not None and str(cell_val).strip() != "":
                    last_row = row
                    break
            if last_row > 0:
                break
        start_row = last_row + 2 if last_row > 0 else 1
        logger.info(f"✅ 【{kanban_name}】写入起始行：{start_row}")

        # 批量写入数据
        rows = dataframe_to_rows(source_df, index=False, header=False)
        for r_idx, row in enumerate(rows, start=start_row):
            for c_idx, value in enumerate(row, start=1):
                current_cell = target_ws.cell(row=r_idx, column=c_idx)
                if current_cell.value is None:
                    current_cell.value = value

        # 保存文件
        target_wb.calculation.calc_mode = 'automatic'
        target_wb.save(target_excel)
        target_wb.close()
        logger.info(f"✅ 【{kanban_name}】文件保存成功（保留公式/宏）")

        # 备份看板文件
        kanban_file_backup_dir = os.path.join(kanban_backup_dir, "kanban_files")
        os.makedirs(kanban_file_backup_dir, exist_ok=True)
        backup_filename = f"{kanban_name}_{backup_suffix}.xlsx"
        shutil.copy2(latest_file, os.path.join(kanban_file_backup_dir, backup_filename))

        # 清理旧备份
        clean_old_backups(kanban_backup_dir, days=7)

        with log_lock:
            logger.info(
                f"✅ 【{kanban_name}】数据写入完成："
                f"文件={target_excel}，起始行={start_row}"
            )
        return True

    except Exception as e:
        error_msg = f"【{kanban_name}】写入Excel失败：{str(e)}"
        with log_lock:
            logger.error(error_msg)
        # 恢复备份
        try:
            if 'backup_path' in locals() and os.path.exists(backup_path):
                shutil.copy2(backup_path, target_excel)
                logger.info(f"✅ 已恢复备份文件：{backup_path} → {target_excel}")
        except:
            logger.warning("⚠️ 备份文件恢复失败，请手动还原")
        return False


# ========== 浏览器管理函数 ==========
def init_global_browser():
    """初始化全局浏览器实例（所有看板复用）"""
    global global_driver
    if global_driver is None:
        # 强制清理Edge残留进程
        try:
            for proc in psutil.process_iter(['pid', 'name']):
                try:
                    proc_name = proc.info.get('name')
                    if proc_name and ('msedge.exe' in proc_name.lower() or 'edgedriver.exe' in proc_name.lower()):
                        proc.kill()
                except (psutil.NoSuchProcess, psutil.AccessDenied):
                    continue
            time.sleep(2)
        except Exception as e:
            logger.warning(f"⚠️ 清理Edge进程失败：{e}")

        edge_options = webdriver.EdgeOptions()
        edge_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        edge_options.add_experimental_option('useAutomationExtension', False)
        edge_options.add_argument("--disable-blink-features=AutomationControlled")
        edge_options.add_argument("--disable-gpu")
        edge_options.add_argument("--no-sandbox")
        edge_options.add_argument("--disable-dev-shm-usage")
        edge_options.add_experimental_option("prefs", {
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
            "credentials_enable_service": False,
            "profile.password_manager_enabled": False
        })
        edge_options.add_argument("--start-maximized")

        service = Service(executable_path=EDGE_DRIVER_PATH)
        global_driver = webdriver.Edge(service=service, options=edge_options)
        global_driver.set_page_load_timeout(60)
        global_driver.implicitly_wait(15)
        # 统一登录BI（仅登录一次）
        login_bi(global_driver)
    return global_driver


def close_global_browser():
    """关闭全局浏览器实例"""
    global global_driver
    if global_driver:
        try:
            global_driver.quit()
            global_driver = None
            logger.info("✅ 全局浏览器已关闭")
        except Exception as e:
            logger.warning(f"⚠️ 关闭全局浏览器失败：{e}")


# ========== BI操作核心函数 ==========
def login_bi(driver):
    """标果BI登录（仅登录一次）"""
    try:
        driver.get(BI_LOGIN_URL)
        driver.maximize_window()

        # 输入账号
        username_input = WebDriverWait(driver, 40).until(
            EC.element_to_be_clickable((By.ID, "loginId"))
        )
        username_input.clear()
        username_input.send_keys(BI_USERNAME)
        time.sleep(1)
        with log_lock:
            logger.info("✅ 输入账号完成")

        # 输入密码
        password_input = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.ID, "password"))
        )
        password_input.clear()
        password_input.send_keys(BI_PASSWORD)
        time.sleep(1)
        with log_lock:
            logger.info("✅ 输入密码完成")

        # 点击登录
        login_button = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.ID, "loginBtn"))
        )
        try:
            login_button.click()
        except:
            driver.execute_script("arguments[0].click();", login_button)

        # 延长等待确保登录态生效
        time.sleep(10)
        with log_lock:
            logger.info("✅ 点击登录按钮完成，等待页面跳转（无验证）")

        return True

    except Exception as e:
        error_msg = f"登录操作执行失败：{str(e)}"
        with log_lock:
            logger.error(error_msg)
        driver.save_screenshot(f"login_operate_error_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
        raise Exception(error_msg)


def download_kanban(kanban_config):
    """单个看板下载（复用全局浏览器）"""
    kanban_name = kanban_config["name"]
    download_path = kanban_config["download_path"]

    try:
        # 复用全局浏览器
        driver = init_global_browser()
        # 设置下载路径
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {
            "behavior": "allow",
            "downloadPath": download_path,
            "eventsEnabled": True
        })
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】复用全局浏览器实例，下载路径：{download_path}")

        # 访问看板页面
        driver.get(kanban_config["url"])
        WebDriverWait(driver, 30).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        time.sleep(2)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】打开看板页面")

        # 点击分看板
        if kanban_config.get("need_panel_click"):
            panel_btn = WebDriverWait(driver, 20).until(
                EC.element_to_be_clickable((By.XPATH, f"//*[@id='{kanban_config['panel_id']}']"))
            )
            panel_btn.click()
            time.sleep(3)
            with log_lock:
                logger.info(f"✅ 【{kanban_name}】点击分看板")

        # 滚动条操作
        scroll_bar_x = 2865
        scroll_bar_start_y = 957
        for i in range(kanban_config["scroll_down_times"]):
            pyautogui.dragTo(
                scroll_bar_x,
                scroll_bar_start_y + (i + 1) * kanban_config["scroll_step"],
                duration=0.5
            )
            time.sleep(1)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】完成滚动条操作")

        # 点击导出按钮
        export_btn = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, "//*[@id='pageHeader_header']/div[2]/div[2]/div/span"))
        )
        export_btn.click()
        time.sleep(2)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】点击导出按钮")

        # 批量导出Excel
        batch_export_btn = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, "//*[contains(text(), '批量导出Excel')]"))
        )
        batch_export_btn.click()
        WebDriverWait(driver, 15).until(
            EC.invisibility_of_element_located((By.CLASS_NAME, "ant-modal-wrap"))
        )
        time.sleep(2)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】点击批量导出Excel（等待遮罩层消失）")

        # 选择图标
        select_icon_btn = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, kanban_config["select_icon_xpath"]))
        )
        try:
            driver.execute_script("arguments[0].scrollIntoView(true);", select_icon_btn)
            ActionChains(driver).move_to_element(select_icon_btn).click().perform()
        except:
            driver.execute_script("arguments[0].click();", select_icon_btn)
            logger.warning(f"⚠️ 【{kanban_name}】原生点击被拦截，使用JS点击选择图标")
        time.sleep(2)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】选择导出图标（防拦截修复）")

        # 再次点击批量导出
        batch_export_btn = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH,
                                        "//button[not(@disabled)]//span[contains(text(), '批量导出Excel')]/parent::button"
                                        ))
        )
        batch_export_btn.click()
        time.sleep(4)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】确认批量导出")

        # 等待导出设置弹窗
        WebDriverWait(driver, 20).until(
            EC.visibility_of_element_located((By.XPATH, "//div[contains(text(), '导出设置')]"))
        )
        time.sleep(4)
        logger.info(f"✅ 【{kanban_name}】导出设置弹窗已加载完成")

        # 激活窗口
        driver.switch_to.window(driver.current_window_handle)
        driver.execute_script("window.focus();")
        pyautogui.moveTo(100, 100)

        # 屏幕缩放校准
        def get_screen_scale():
            """获取屏幕缩放比例"""
            try:
                user32 = ctypes.windll.user32
                user32.SetProcessDPIAware()
                physical_width = user32.GetSystemMetrics(0)
                logical_width = user32.GetSystemMetrics(78)
                scale = physical_width / logical_width if logical_width != 0 else 1.0
                return scale
            except:
                return 1.0

        screen_scale = get_screen_scale()
        logger.info(f"📱 屏幕缩放比例：{screen_scale:.2f}")

        # 计算校准后的最终坐标
        BASE_EXCEL_X = 1457
        BASE_EXCEL_Y = 736
        final_excel_x = int(BASE_EXCEL_X / screen_scale)
        final_excel_y = int(BASE_EXCEL_Y / screen_scale)
        logger.info(f"✅ 目标坐标：校准后({final_excel_x}, {final_excel_y})（原始{BASE_EXCEL_X}, {BASE_EXCEL_Y}）")

        # 关闭pyautogui的鼠标滑动动画
        pyautogui.MINIMUM_DURATION = 0
        pyautogui.MINIMUM_SLEEP = 0
        pyautogui.PAUSE = 0.01

        # 精准兜底点击
        click_offsets = [(0, 0), (1, 0), (-1, 0), (0, 1), (0, -1)]
        for idx, (dx, dy) in enumerate(click_offsets):
            click_x = final_excel_x + dx
            click_y = final_excel_y + dy
            pyautogui.moveTo(click_x, click_y, duration=0)
            pyautogui.click(click_x, click_y, clicks=2, interval=0.1, duration=0)
            logger.info(f"🔍 兜底点击第{idx + 1}次：({click_x}, {click_y})（无滑动跳转）")
            time.sleep(0.2)

        # 恢复pyautogui默认配置
        pyautogui.MINIMUM_DURATION = 0.1
        pyautogui.MINIMUM_SLEEP = 0.05
        pyautogui.PAUSE = 0.1

        time.sleep(1.5)
        logger.info(f"✅ Excel按钮点击完成（识别状态：兜底）")

        # 点击确定
        confirm_btn = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, "//*[contains(text(), '确定')]"))
        )
        confirm_btn.click()
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】点击确定按钮，开始等待30秒（给足下载时间）")

        # 等待下载
        time.sleep(30)
        with log_lock:
            logger.info(f"✅ 【{kanban_name}】30秒等待完成")

        # 清理历史文件
        clean_history_files(download_path)

        with log_lock:
            logger.info(f"🎉 【{kanban_name}】下载完成")
        return True

    except Exception as e:
        with log_lock:
            logger.error(f"❌ 【{kanban_name}】下载失败：{str(e)}")
        return False


# ========== 飞书同步函数 ==========
def trigger_feishu_sync():
    """启动飞书同步脚本"""
    # 1. 定义同步脚本的绝对路径
    sync_script_path = r"D:\daima\BI_Data_Export\excel_to_feishu.py"
    # 2. 获取当前正在运行的 Python 解释器路径
    python_exe = sys.executable

    logger.info("=" * 30)
    logger.info("🔔 BI数据处理完毕，开始启动飞书同步程序...")

    try:
        # 3. 运行同步脚本
        result = subprocess.run(
            [python_exe, sync_script_path],
            capture_output=True,
            text=True,
            encoding='utf-8',
            errors='ignore'
        )

        # 4. 记录同步结果
        if result.stdout:
            logger.info(f"📈 同步程序输出内容：\n{result.stdout}")

        if result.returncode == 0:
            logger.info("✨ 【最终结果】所有数据已成功同步至飞书表格！")
        else:
            logger.error(f"❌ 同步程序运行异常，错误信息：\n{result.stderr}")

    except Exception as e:
        logger.error(f"💥 无法调起同步脚本，请检查路径是否正确: {e}")
    logger.info("=" * 30)


# ========== 主执行函数（核心修复） ==========
def main_process():
    """
    主执行流程（严格按顺序）：
    1. 网络检查 → 2. 飞连启动 → 3. 批量下载所有看板 → 4. 批量写入所有Excel → 5. 飞书同步 → 6. 收尾
    """
    try:
        # 阶段1：前置准备
        logger.info("\n========== 开始前置准备工作 ==========")
        # 1.1 网络检查
        if not ensure_network_available():
            logger.error("❌ 网络连接失败，终止任务")
            return

        # 1.2 启动飞连
        restart_corplink()

        # 1.3 保持屏幕常亮
        keep_screen_awake()

        # 阶段2：批量下载所有看板
        logger.info("\n========== 开始批量下载所有看板 ==========")
        # 2.1 初始化浏览器
        init_global_browser()

        # 2.2 逐个下载看板
        download_results = {}
        CRITICAL_KANBANS = ["绩效看板"]
        all_download_success = True

        for kanban_cfg in KANBAN_CONFIGS:
            kanban_name = kanban_cfg["name"]
            logger.info(f"\n---------- 开始下载【{kanban_name}】 ----------")

            # 下载当前看板
            success = download_kanban(kanban_cfg)
            download_results[kanban_name] = success

            if success:
                logger.info(f"✅ 【{kanban_name}】下载成功")
            else:
                logger.error(f"❌ 【{kanban_name}】下载失败")
                # 关键看板失败则终止
                if kanban_name in CRITICAL_KANBANS:
                    all_download_success = False
                    logger.error(f"❌ 关键看板【{kanban_name}】下载失败，终止任务")
                    break

            time.sleep(5)  # 看板间间隔

        # 2.3 关闭浏览器
        close_global_browser()

        # 关键看板失败则终止后续操作
        if not all_download_success:
            logger.error("❌ 批量下载失败，终止后续操作")
            return

        # 阶段3：批量写入所有Excel
        logger.info("\n========== 开始批量写入所有Excel ==========")
        write_results = {}
        all_write_success = True

        for kanban_cfg in KANBAN_CONFIGS:
            kanban_name = kanban_cfg["name"]
            # 只处理有Excel映射的看板
            if kanban_name not in KANBAN_EXCEL_MAPPING:
                logger.info(f"ℹ️ 【{kanban_name}】无Excel映射配置，跳过写入")
                continue

            logger.info(f"\n---------- 开始写入【{kanban_name}】 ----------")
            excel_cfg = KANBAN_EXCEL_MAPPING[kanban_name]

            # 写入Excel
            success = append_to_excel_fast(
                kanban_name=kanban_name,
                download_path=kanban_cfg["download_path"],
                target_excel=excel_cfg["target_excel"],
                target_sheet=excel_cfg["target_sheet"]
            )

            write_results[kanban_name] = success

            if success:
                logger.info(f"✅ 【{kanban_name}】写入成功")
            else:
                logger.error(f"❌ 【{kanban_name}】写入失败")
                all_write_success = False

        # 阶段4：执行飞书同步
        logger.info("\n========== 开始执行飞书同步 ==========")
        trigger_feishu_sync()

        # 阶段5：任务总结
        logger.info("\n========== 任务执行总结 ==========")
        logger.info(f"📊 下载结果：{download_results}")
        logger.info(f"📊 写入结果：{write_results}")

        if all_download_success and all_write_success:
            logger.info("🎉 所有任务执行成功！")
        else:
            logger.warning("⚠️ 部分任务执行失败，请检查日志")

    except Exception as e:
        logger.error(f"❌ 主流程执行失败：{str(e)}", exc_info=True)
    finally:
        # 收尾工作
        restore_power_settings()
        logger.info("\n========== 任务执行完毕 ==========")


# ========== 启动入口 ==========
if __name__ == "__main__":
    if TEST_MODE:
        # 测试模式：立即执行
        logger.info("🚀 测试模式启动，立即执行全流程")
        main_process()
    else:
        # 定时模式：按指定时间执行
        schedule.every().day.at(SCHEDULE_TIME).do(main_process)
        logger.info(f"⏰ 定时模式启动，每日 {SCHEDULE_TIME} 自动执行")
        while True:
            schedule.run_pending()
            time.sleep(1)