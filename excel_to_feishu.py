import pandas as pd
import requests
import sys
import urllib3
import numpy as np
import json
from datetime import datetime

# 禁用安全警报
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ===================== 1. 基础凭证 =====================
APP_ID = "cli_a9d7801deab8dcd0"
APP_SECRET = "t2SF2CumpVjXyNQjSQO3GeDdMd4bbYr0"

# ===================== 2. 多任务配置列表 =====================
SYNC_TASKS = [
    {"name": "东莞绩效同步", "local_file": r"D:\Download\MDchulijieguobiao\【广东】门店业务-26年xxMxxW周PDCA.xlsx",
     "local_sheet": "业绩达成", "feishu_token": "EjrhsPRj4hunCCtKHvXcfgfDn9f", "feishu_sheet_id": "4e6d87"},
    {"name": "多品-省区指标", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "省区指标观测", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "020d7b"},
    {"name": "多品-片区指标", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "片区指标观测", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "2VR3Ss"},
    {"name": "多品-BD指标", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "BD指标观测", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "qwh53X"},
    {"name": "多品-省区原始", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "省区", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "hFbEAZ"},
    {"name": "多品-片区原始", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "片区", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "y4Oc81"},
    {"name": "多品-BD原始", "local_file": r"D:\Download\MDchulijieguobiao\多品执行沙盘-2026-xxMxxW.xlsm",
     "local_sheet": "bd", "feishu_token": "LVsfskoFWhk1KVteYSNcJzqbn6b", "feishu_sheet_id": "9euDQf"}
]


class MultiFeishuSync:
    def __init__(self):
        self.token = self._get_tenant_access_token()
        self.headers = {"Authorization": f"Bearer {self.token}", "Content-Type": "application/json; charset=utf-8"}

    def _get_tenant_access_token(self):
        url = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"
        payload = {"app_id": APP_ID, "app_secret": APP_SECRET}
        res = requests.post(url, json=payload, verify=False).json()
        return res.get("tenant_access_token")

    def _get_column_name(self, n):
        res = ""
        while n > 0:
            n, rem = divmod(n - 1, 26)
            res = chr(65 + rem) + res
        return res

    def run_single_task(self, task):
        print(f"\n🚀 正在同步: {task['name']}")
        try:
            # 读取 Excel (xlsm 建议指定 engine)
            df = pd.read_excel(task['local_file'], sheet_name=task['local_sheet'])
            df = df.replace({np.nan: None})

            # 数据转换 (处理日期)
            data_list = [[str(c) for c in df.columns.tolist()]]
            for row in df.values.tolist():
                data_list.append(
                    [item.strftime('%Y-%m-%d %H:%M:%S') if isinstance(item, (datetime, pd.Timestamp)) else item for item
                     in row])

            if len(data_list) <= 1: return print(f"⚠️ {task['name']} 为空，跳过。")

            # 1. 清空旧数据 (给一个超大范围)
            clear_url = f"https://open.feishu.cn/open-apis/sheets/v2/spreadsheets/{task['feishu_token']}/values_batch_clear"
            requests.post(clear_url, headers=self.headers, json={"ranges": [f"{task['feishu_sheet_id']}!A1:DZ30000"]},
                          verify=False)

            # 2. 分块写入 (每 2000 行一组)
            chunk_size = 2000
            col_letter = self._get_column_name(len(df.columns))
            success = True

            for i in range(0, len(data_list), chunk_size):
                chunk = data_list[i: i + chunk_size]
                start_row = i + 1
                end_row = i + len(chunk)
                range_str = f"{task['feishu_sheet_id']}!A{start_row}:{col_letter}{end_row}"

                update_url = f"https://open.feishu.cn/open-apis/sheets/v2/spreadsheets/{task['feishu_token']}/values?valueInputOption=USER_ENTERED"
                payload = {"valueRange": {"range": range_str, "values": chunk}}

                res = requests.put(update_url, headers=self.headers, data=json.dumps(payload), verify=False,
                                   timeout=60).json()
                if res.get("code") != 0:
                    print(f"❌ {task['name']} 分段写入失败 ({range_str}): {res.get('msg')}")
                    success = False
                    break
                else:
                    print(f"  - 已上传第 {start_row} 至 {end_row} 行")

            if success: print(f"✅ {task['name']} 全部同步成功！")

        except Exception as e:
            print(f"💥 {task['name']} 运行报错: {e}")


if __name__ == "__main__":
    bot = MultiFeishuSync()
    for task in SYNC_TASKS:
        bot.run_single_task(task)
    print("\n✨ 所有任务执行完毕！")