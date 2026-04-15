import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment
import sys
# ================= 配置路径 =================
EXCEL_PATH = r"G:\data\TEST.xlsx"
LOG_ROOT_DIR = r"G:\data\tp1x"
START_ROW = 9    # 起始行（原D9）
END_ROW = 38     # 结束行（新增D93）

# ================= WIFI表列映射 =================
WIFI_CONFIG = [
    (26, 5, 6, 7),    (27, 8, 9, 10),   (28, 11, 12, 13),
    (37, 14, None, None), (30, 15, 16, 17), (31, 18, 19, 20),
    (32, 21, 22, 23), (33, 24, 25, 26), (34, 27, 28, 29)
]

# ================= BT表列映射 =================
BT_CONFIG = [
    (35, "BT BLE Tx Verify Summary", 5, 6, 7, 8, None, None),
    (36, "BT BLE Tx Verify Summary", 10, 11, 12, 13, None, None),
    (39, "BT PER Verify Summary", None, None, None, None, 9, lambda x: x/100),
    (40, "BT PER Verify Summary", None, None, None, None, 14, lambda x: x/100)
]

# ================= 查找LOG文件 =================
def find_log_file(target_mac):
    for root, dirs, files in os.walk(LOG_ROOT_DIR):
        for file in files:
            if not file.endswith(".log"):
                continue
            parts = os.path.splitext(file)[0].split('_')
            if len(parts)>=2 and parts[1].upper() == target_mac.upper():
                return os.path.join(root, file)
    return None

# ================= 解析逻辑 =================
def parse_log(file_path):
    log_data = {
        "Tx Verify Summary": {}, "Rx Verify Summary": {},
        "BT BLE Tx Verify Summary": {}, "BT PER Verify Summary": {}
    }
    current_module = None
    parsed_35 = False
    parsed_36 = False

    # 正则：BT BLE Tx专用（匹配35/36行）
    ble_tx_pattern = re.compile(r'\s*(35|36)\s+ANT\d+\s+\d+\s+\d+\s+\S+\s+([-\d.]+)dBm\s+([-\d.]+)KHz\s+([\d.]+)KHz\s+([\d.]+)KHz', re.IGNORECASE)
    # 其他正则不变
    tx_pattern = re.compile(r'\s*(\d+)\s+ANT\d+\s+\d+\s+\d+\s+\S+\s+([-\d.]+)dB\s+([-\d.]+)dBm\s+([-\d.]+)ppm')
    rx_pattern = re.compile(r'\s*(\d+)\s+ANT\d+\s+\d+\s+\d+\s+\S+\s+([\d.]+)%\s+([-\d.]+)dBm')
    ble_per_pattern = re.compile(r'\s*(\d+)\s+ANT\d+\s+\d+\s+\d+\s+\S+\s+([\d.]+)%\s+([-\d.]+)dBm')

    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
        for line in f:
            line = line.strip()
            # 优先识别BT BLE模块
            if "BT BLE Tx Verify Summary" in line:
                current_module = "BT BLE Tx Verify Summary"
                parsed_35 = False
                parsed_36 = False
                continue
            elif "BT PER Verify Summary" in line:
                current_module = "BT PER Verify Summary"
                continue
            elif "Rx Verify Summary" in line:
                current_module = "Rx Verify Summary"
                continue
            elif "Tx Verify Summary" in line:
                current_module = "Tx Verify Summary"
                continue

            # 跳过无关行
            if line.startswith("ItemNo.") or "====" in line or "----" in line or not line or "FnMax" in line:
                continue

            # 强制捕获BT 35/36数据
            ble_match = ble_tx_pattern.match(line)
            if ble_match:
                item_no = int(ble_match.group(1))
                if (item_no == 35 and not parsed_35) or (item_no == 36 and not parsed_36):
                    log_data["BT BLE Tx Verify Summary"][item_no] = {
                        "Pow": float(ble_match.group(2)),
                        "FreqErr": float(ble_match.group(3)),
                        "dF1": float(ble_match.group(4)),
                        "dF2": float(ble_match.group(5))
                    }
                    if item_no ==35:
                        parsed_35=True
                    if item_no ==36:
                        parsed_36=True
                continue

            # 原有解析逻辑
            if current_module == "Tx Verify Summary":
                match = tx_pattern.match(line)
                if match:
                    item_no = int(match.group(1))
                    log_data[current_module][item_no] = {
                        "EVM": float(match.group(2)), "Power": float(match.group(3)), "FreqErr": float(match.group(4))
                    }
            elif current_module == "Rx Verify Summary":
                match = rx_pattern.match(line)
                if match:
                    item_no = int(match.group(1))
                    log_data[current_module][item_no] = {"PER": float(match.group(2)), "Pwr": float(match.group(3))}
            elif current_module == "BT PER Verify Summary":
                match = ble_per_pattern.match(line)
                if match:
                    item_no = int(match.group(1))
                    log_data[current_module][item_no] = {"PER": float(match.group(2)), "Pwr": float(match.group(3))}

    # print("\n[DEBUG] 解析结果：", log_data["BT BLE Tx Verify Summary"])
    return log_data

# ================= 写入Excel（支持动态行号） =================
def write_to_excel(log_data, ws_wifi, ws_bt, target_row):
    # 写入WIFI
    for item_no, evm_col, power_col, freq_col in WIFI_CONFIG:
        if item_no == 37 and item_no in log_data["Rx Verify Summary"]:
            val = log_data["Rx Verify Summary"][item_no]["PER"]/100
            cell = ws_wifi.cell(row=target_row, column=evm_col, value=val)
            cell.alignment = Alignment(horizontal='center', vertical='center')
        elif item_no in log_data["Tx Verify Summary"]:
            data = log_data["Tx Verify Summary"][item_no]
            # 写入EVM
            cell_evm = ws_wifi.cell(row=target_row, column=evm_col, value=data["EVM"])
            cell_evm.alignment = Alignment(horizontal='center', vertical='center')
            # 写入Power
            if power_col:
                cell_power = ws_wifi.cell(row=target_row, column=power_col, value=data["Power"])
                cell_power.alignment = Alignment(horizontal='center', vertical='center')
            # 写入FreqErr
            if freq_col:
                cell_freq = ws_wifi.cell(row=target_row, column=freq_col, value=data["FreqErr"])
                cell_freq.alignment = Alignment(horizontal='center', vertical='center')

    # 写入BT
    for item_no, module, pow_col, freq_col, dF1_col, dF2_col, per_col, func in BT_CONFIG:
        if item_no in log_data[module]:
            data = log_data[module][item_no]
            # 写入PWR
            if pow_col:
                cell_pow = ws_bt.cell(row=target_row, column=pow_col, value=data["Pow"])
                cell_pow.alignment = Alignment(horizontal='center', vertical='center')
            # 写入Init Freq Err
            if freq_col:
                cell_freq = ws_bt.cell(row=target_row, column=freq_col, value=data["FreqErr"])
                cell_freq.alignment = Alignment(horizontal='center', vertical='center')
            # 写入dF1
            if dF1_col:
                cell_dF1 = ws_bt.cell(row=target_row, column=dF1_col, value=data["dF1"])
                cell_dF1.alignment = Alignment(horizontal='center', vertical='center')
            # 写入dF2
            if dF2_col:
                cell_dF2 = ws_bt.cell(row=target_row, column=dF2_col, value=data["dF2"])
                cell_dF2.alignment = Alignment(horizontal='center', vertical='center')
            # 写入PER
            if per_col:
                val = func(data["PER"]) if func else data["PER"]
                cell_per = ws_bt.cell(row=target_row, column=per_col, value=val)
                cell_per.alignment = Alignment(horizontal='center', vertical='center')

# ================= 主程序（批量处理9-93行） =================
def main():
    # 一次性打开Excel文件，避免重复IO，提升速度
    try:
        wb = load_workbook(EXCEL_PATH)
        ws_wifi = wb["WIFI"]
        ws_bt = wb["BT"]
        print("✅ Excel文件打开成功，开始批量处理行...")
    except Exception as e:
        print(f"❌ Excel文件打开失败：{e}")
        return

    # 循环处理 9 ~ 93 行
    for current_row in range(START_ROW, END_ROW + 1):
        print(f"\n------------------- 处理第 {current_row} 行 -------------------")
        
        # 1. 读取当前行D列（第4列）的MAC数据
        mac_cell = ws_wifi.cell(row=current_row, column=4)
        mac_cell_value = mac_cell.value
        if not mac_cell_value:
            print(f"第{current_row}行D列为空，跳过")
            continue

        # 2. 正则提取MAC地址
        try:
            mac_match = re.search(r"MAC\(W\):\s*([A-F0-9]+)", str(mac_cell_value), re.I)
            if not mac_match:
                print(f"第{current_row}行未匹配到MAC，跳过")
                continue
            target_mac = mac_match.group(1)
            print(f"提取MAC：{target_mac}")
        except Exception as e:
            print(f"MAC提取失败：{e}，跳过")
            continue

        # 3. 查找对应的日志文件
        log_path = find_log_file(target_mac)
        if not log_path:
            print(f"未找到MAC对应的日志文件，跳过")
            continue
        print(f"找到日志：{log_path}")

        # 4. 解析日志
        try:
            log_data = parse_log(log_path)
        except Exception as e:
            print(f"日志解析失败：{e}，跳过")
            continue

        # 5. 写入当前行数据
        try:
            write_to_excel(log_data, ws_wifi, ws_bt, current_row)
            print(f"✅ 第{current_row}行数据写入完成！")
        except Exception as e:
            print(f"❌ 数据写入失败：{e}")

    # 所有行处理完成，统一保存关闭
    wb.save(EXCEL_PATH)
    wb.close()
    print(f"\n=================== 全部处理完成！行范围：{START_ROW}~{END_ROW} ===================")

if __name__ == "__main__":
    main()