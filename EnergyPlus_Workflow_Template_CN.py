"""
EnergyPlus 建筑能耗 / 碳排放 / 电费 全流程工作流模板
==========================================================


四个阶段串联执行：
  阶段1  EnergyPlus 批量并行模拟（多 IDF × 多气候时期）
  阶段2  年度能耗 / 50年累计 / 动态碳排放汇总
  阶段3  月度净用电量提取（自动兼容有无光伏自产能源的 IDF）
  阶段4  50年阶梯电价电费计算

依赖
----
  Python 包: eppy, pandas, numpy, openpyxl
      pip install eppy pandas numpy openpyxl
  外部软件: EnergyPlus 9.4（本研究建模用 DesignBuilder 7.0.2.006，对应引擎 9.4）

【使用者三步走】拿到本模板后，请依次完成：
  1. 填写下方 ENERGYPLUS_DIR —— 唯一必须手动修改的路径。
  2. 把本脚本、IDFs/ 文件夹、.epw 气象文件、电价 CSV 放在同一个文件夹里，
     并把三个 .epw 的真实文件名填进 WEATHER_FILENAMES。
  3. ⚠️ 核对 BUILDING_AREA_M2 —— 换了 IDF 就等于换了建筑，此值必须跟着改，
     脚本不会自动校验（详见该常量处的说明）。

另外，若你不在中国大陆使用本模板，请检查所有标有「⚠️ 地区专属」的常量
（碳排放因子、阶梯电价档位），它们是按中国 / 湖南本地政策设定的。
"""

import os
import re
import sys
import time
import traceback
import subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import numpy as np
import pandas as pd
from eppy import modeleditor
from eppy.modeleditor import IDF

# Windows 控制台默认代码页（GBK）无法编码 ✓/✗/📁 等符号，会导致 print() 直接崩溃中断流程；
# 强制标准输出/错误流使用 UTF-8，无法显示的字符替换而不是抛异常。
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

# ============================================================
# CONFIG —— 所有路径 / 常量集中在这里，其余代码不再出现硬编码
# ============================================================

# --- 项目根目录：默认取脚本自身所在文件夹 ---
# 把本脚本和 IDFs/ 、.epw 、电价 CSV 放在同一个文件夹里即可开箱运行；
# 若数据放在别处，把 BASE_DIR 改成绝对路径，例如 Path(r"D:\MyProject")。
SCRIPT_DIR = Path(__file__).resolve().parent
BASE_DIR = SCRIPT_DIR

# --- EnergyPlus 安装目录（⚠️ 唯一必须手动修改的路径）---
# 注意用命令行程序 energyplus.exe，不是 EP-Launch.exe（后者是 GUI，不接受 -w/-d/-r 参数）。
# 常见默认安装位置：
#   Windows: C:\EnergyPlusV9-4-0
#   macOS:   /Applications/EnergyPlus-9-4-0
#   Linux:   /usr/local/EnergyPlus-9-4-0
ENERGYPLUS_DIR = Path(r"YOUR_ENERGYPLUS_INSTALL_DIR")
ENERGYPLUS_EXE = str(ENERGYPLUS_DIR / ("energyplus.exe" if os.name == "nt" else "energyplus"))
IDD_FILE = str(ENERGYPLUS_DIR / "Energy+.idd")

# --- 子目录 / 数据文件（均相对 BASE_DIR，一般无需修改）---
IDF_FOLDER = str(BASE_DIR / "IDFs")          # 输入：待模拟的 .idf 模型
WEATHER_DIR = BASE_DIR                       # 输入：.epw 气象文件所在目录
RESULTS_FOLDER = str(BASE_DIR / "RESULTS")   # 输出：模拟结果与汇总表（不存在会自动创建）

# 输入：分年阶梯电价表。列格式必须严格如下（阶段4 按位置硬赋列名，列数不对会静默错位）：
#   Year, first_tier (CYN/kWh), second_tier (CYN/kWh), third_tier (CYN/kWh)
# 首列 Year 作索引，后面恰好 3 列档位电价，年份需覆盖 2026-2075。
PRICE_CSV_PATH = str(BASE_DIR / "Predicted electricity price.csv")

# --- 气象文件（三个代表时期）---
# 把你自己的 .epw 文件名填进来（文件放在 WEATHER_DIR 下）。
# 本研究所用示例（长沙，当前 / SSP2-4.5 2050 / SSP2-4.5 2080）：
#   "CHN_HN_Changsha-Huanghua.AP.592871_TMYx.2009-2023.epw"
#   "CHN_HN_Changsha-Huanghua.AP_Ensemble_ssp245_2050.epw"
#   "CHN_HN_Changsha-Huanghua.AP_Ensemble_ssp245_2080.epw"
# ⚠️ 若时期划分与本模板不同，PERIOD_YEAR_MAPPING 和 PERIOD_LABEL_MAP 必须同步修改。
WEATHER_FILENAMES = {
    "2026-2035": "YOUR_PRESENT_WEATHER.epw",
    "2036-2065": "YOUR_MID_CENTURY_WEATHER.epw",
    "2066-2075": "YOUR_END_CENTURY_WEATHER.epw",
}
WEATHER_FILES = {p: str(WEATHER_DIR / fn) for p, fn in WEATHER_FILENAMES.items()}

# --- 输出文件（均位于 RESULTS_FOLDER 下）---
# 中文版统一使用中文文件名；英文版（_EN.py）对应为
# Annual_Energy_Summary.xlsx / Monthly_Net_Electricity.xlsx / Electricity_Cost_50yr.xlsx。
ANNUAL_SUMMARY_XLSX = os.path.join(RESULTS_FOLDER, "年度能耗汇总.xlsx")
MONTHLY_XLSX = os.path.join(RESULTS_FOLDER, "月度净用电量对比.xlsx")
COST_XLSX = os.path.join(RESULTS_FOLDER, "50年电费.xlsx")

# --- 建筑参数 ---
# ⚠️⚠️⚠️ 此值必须与 IDF_FOLDER 里模型的实际建筑面积一致，换了 IDF 就必须跟着改！
# 脚本不会从 IDF 自动读取或校验这个值——填错了不会报错，只会让所有
# "能耗强度 kWh/m²" 与 "碳排放强度 kg CO2-eq/m²" 类结果悄悄算错。
BUILDING_AREA_M2 = 149

# --- 模拟并发 ---
MAX_WORKERS = 16
SIM_TIMEOUT_SECONDS = 3600

# --- 碳排放强度锚点（kg CO2-eq/kWh），中间年份线性插值，2035年后保持不变 ---
# ⚠️ 地区专属：以下为中国电网脱碳路径的锚点值。其他国家/地区请替换为当地电网排放因子预测。
# 插值与外推逻辑见 build_carbon_intensity_series()。
CARBON_INTENSITY_TARGETS = {2025: 0.60, 2030: 0.45, 2035: 0.30}

# --- 阶梯电价：月份分组与标准月份顺序 ---
MONTHS = ["January", "February", "March", "April", "May", "June",
          "July", "August", "September", "October", "November", "December"]
# ⚠️ 地区专属：以下月份分组对应中国湖南居民阶梯电价的"春秋季/冬夏季"划分。
SPRING_AUTUMN_MONTHS = ["March", "April", "May", "September", "October", "November"]
WINTER_SUMMER_MONTHS = ["January", "February", "June", "July", "August", "December"]

# --- 阶梯电价档位上限（kWh/月）---
# ⚠️ 地区专属：湖南居民阶梯电价规则——
#   一档：月用电 ≤ 200 kWh
#   二档上限：春秋季 350 kWh / 冬夏季 450 kWh
#   三档：超出二档上限的部分
# 其他地区请按当地政策修改这三个数值（对应电价从 PRICE_CSV_PATH 读取）。
TIER1_CAP_KWH = 200
TIER2_CAP_SPRING_AUTUMN = 350
TIER2_CAP_WINTER_SUMMER = 450

# --- 时期 → 50年周期中对应的具体年份列表 ---
PERIOD_YEAR_MAPPING = {
    "2026-2035": list(range(2026, 2036)),   # 10 年
    "2036-2065": list(range(2036, 2066)),   # 30 年
    "2066-2075": list(range(2066, 2076)),   # 10 年
}

# --- 时期区间 → 阶段2 展示用的标签 ---
PERIOD_LABEL_MAP = {
    "2026-2035": "Current",
    "2036-2065": "2050",
    "2066-2075": "2080",
}

# --- 阶段开关：改成 False 可跳过对应阶段（例如模拟已跑过，只想重跑数据处理）---
RUN_STAGE_1_SIMULATION = True
RUN_STAGE_2_ANNUAL_SUMMARY = True
RUN_STAGE_3_MONTHLY = True
RUN_STAGE_4_COST = True


# ============================================================
# 共享工具函数
# ============================================================

def parse_scenario_and_period(label):
    """从 '{场景}_{YYYY-YYYY}' 中解析场景前缀和时期区间，供阶段2、阶段4共用。"""
    m = re.match(r"^(?P<prefix>.+)_(?P<period>\d{4}-\d{4})$", str(label))
    if not m:
        return label, None
    return m.group("prefix"), m.group("period")


# ============================================================
# 阶段1：EnergyPlus 批量模拟
# ============================================================

class EnergyPlusEppyBatchSimulator:
    def __init__(self):
        self.energyplus_exe = ENERGYPLUS_EXE
        self.weather_files = WEATHER_FILES
        self.idf_folder = IDF_FOLDER
        self.results_base_folder = RESULTS_FOLDER
        self.idd_file = IDD_FILE

        self._validate_paths()
        self._initialize_eppy()

    def _validate_paths(self):
        """验证所有必要的路径是否存在"""
        print("正在验证路径...")

        if not os.path.exists(self.energyplus_exe):
            raise FileNotFoundError(f"EnergyPlus可执行文件未找到: {self.energyplus_exe}")
        print(f"✓ EnergyPlus可执行文件: {self.energyplus_exe}")

        if not os.path.exists(self.idd_file):
            raise FileNotFoundError(f"IDD文件未找到: {self.idd_file}")
        print(f"✓ IDD文件: {self.idd_file}")

        for period, weather_file in self.weather_files.items():
            if not os.path.exists(weather_file):
                raise FileNotFoundError(f"气候文件未找到 ({period}): {weather_file}")
            print(f"✓ 气候文件 ({period}): {weather_file}")

        if not os.path.exists(self.idf_folder):
            raise FileNotFoundError(f"IDF文件夹未找到: {self.idf_folder}")
        print(f"✓ IDF文件夹: {self.idf_folder}")

        os.makedirs(self.results_base_folder, exist_ok=True)
        print(f"✓ 结果文件夹: {self.results_base_folder}")

    def _initialize_eppy(self):
        """初始化eppy"""
        try:
            IDF.setiddname(self.idd_file)
            print("✓ Eppy初始化成功")
        except modeleditor.IDDAlreadySetError:
            print("✓ Eppy已经初始化")
        except Exception as e:
            raise RuntimeError(f"Eppy初始化失败: {str(e)}")

    def get_idf_files(self):
        """获取所有IDF文件并验证"""
        idf_files = []
        invalid_files = []

        for file in os.listdir(self.idf_folder):
            if file.lower().endswith('.idf'):
                idf_path = os.path.join(self.idf_folder, file)
                try:
                    idf = IDF(idf_path)  # 验证
                    idf_files.append(idf_path)
                    print(f"✓ 有效IDF文件: {file}")
                except Exception as e:
                    invalid_files.append((file, str(e)))
                    print(f"✗ 无效IDF文件: {file} - {str(e)}")

        if not idf_files:
            raise FileNotFoundError(f"在{self.idf_folder}中未找到任何有效的IDF文件")

        print(f"\n找到 {len(idf_files)} 个有效IDF文件")
        if invalid_files:
            print(f"发现 {len(invalid_files)} 个无效IDF文件")

        return idf_files

    def analyze_idf_file(self, idf_path):
        """分析IDF文件的基本信息"""
        try:
            idf = IDF(idf_path)
            buildings = idf.idfobjects['BUILDING']
            building_name = buildings[0].Name if buildings else "未知建筑"
            sim_controls = idf.idfobjects['SIMULATIONCONTROL']
            run_simulation = sim_controls[0].Run_Simulation_for_Weather_File_Run_Periods if sim_controls else "Yes"
            zones = len(idf.idfobjects.get('ZONE', []))
            surfaces = len(idf.idfobjects.get('BUILDINGSURFACE:DETAILED', []))
            return {
                'file_path': idf_path,
                'building_name': building_name,
                'run_simulation': run_simulation,
                'zones_count': zones,
                'surfaces_count': surfaces
            }
        except Exception as e:
            print(f"分析IDF文件失败 {os.path.basename(idf_path)}: {str(e)}")
            return None

    def prepare_idf_for_simulation(self, idf_path, output_dir):
        """为模拟准备IDF文件（可选的预处理）"""
        try:
            idf = IDF(idf_path)
            sim_controls = idf.idfobjects['SIMULATIONCONTROL']
            if sim_controls:
                sim_controls[0].Run_Simulation_for_Weather_File_Run_Periods = "Yes"
            temp_idf_path = os.path.join(output_dir, 'temp_model.idf')
            idf.saveas(temp_idf_path)
            return temp_idf_path
        except Exception as e:
            print(f"准备IDF文件失败: {str(e)}")
            return idf_path

    def run_single_simulation(self, idf_file, weather_file, period, output_dir):
        """运行单个EnergyPlus模拟"""
        try:
            os.makedirs(output_dir, exist_ok=True)
            prepared_idf = self.prepare_idf_for_simulation(idf_file, output_dir)
            cmd = [
                self.energyplus_exe,
                "-w", weather_file,
                "-d", output_dir,
                "-r",
                prepared_idf
            ]
            idf_name = os.path.basename(idf_file)
            print(f"开始模拟: {idf_name} - {period}")
            start_time = time.time()
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=SIM_TIMEOUT_SECONDS)
            duration = time.time() - start_time
            if prepared_idf != idf_file and os.path.exists(prepared_idf):
                os.remove(prepared_idf)
            if result.returncode == 0:
                print(f"✓ 模拟完成: {idf_name} - {period} (耗时: {duration:.1f}秒)")
                self._post_process_results(output_dir, idf_name, period)
                return True, f"Success: {idf_name} - {period}"
            else:
                print(f"✗ 模拟失败: {idf_name} - {period}")
                print(f"错误输出: {result.stderr}")
                return False, f"Fail: {idf_name} - {period}"
        except subprocess.TimeoutExpired:
            return False, f"超时: {os.path.basename(idf_file)} - {period}"
        except Exception as e:
            return False, f"异常: {os.path.basename(idf_file)} - {period} - {str(e)}"

    def _post_process_results(self, output_dir, idf_name, period):
        """后处理模拟结果"""
        try:
            key_files = ['eplustbl.htm', 'eplusout.csv', 'eplusout.err', 'eplusout.eso']
            missing = [f for f in key_files if not os.path.exists(os.path.join(output_dir, f))]
            if missing:
                print(f"⚠️ 缺少输出文件 {idf_name} - {period}: {missing}")
            info_file = os.path.join(output_dir, 'simulation_info.txt')
            with open(info_file, 'w', encoding='utf-8') as f:
                f.write(f"模拟信息\n{'='*40}\n")
                f.write(f"IDF文件: {idf_name}\n")
                f.write(f"时间段: {period}\n")
                f.write(f"模拟时间: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"输出目录: {output_dir}\n")
        except Exception as e:
            print(f"后处理失败: {str(e)}")

    def create_simulation_tasks(self):
        """创建所有模拟任务"""
        idf_files = self.get_idf_files()
        tasks = []
        print("\n分析IDF文件...")
        for idf_file in idf_files:
            info = self.analyze_idf_file(idf_file)
            if info:
                idf_name = os.path.splitext(os.path.basename(idf_file))[0]
                print(f"  📁 {idf_name}: {info['building_name']}, {info['zones_count']}个区域, {info['surfaces_count']}个表面")
                for period, wf in self.weather_files.items():
                    tasks.append({
                        'idf_file': idf_file,
                        'weather_file': wf,
                        'period': period,
                        'output_dir': os.path.join(self.results_base_folder, f"{idf_name}_{period}"),
                        'idf_name': idf_name,
                        'idf_info': info
                    })
        return tasks

    def run_batch_simulation(self, max_workers=MAX_WORKERS):
        """运行批量模拟"""
        print(f"\n开始批量模拟 (并发数={max_workers})")
        tasks = self.create_simulation_tasks()
        print(f"总任务数: {len(tasks)}")

        success, fail = [], []
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_to_task = {
                executor.submit(self.run_single_simulation,
                                 t['idf_file'], t['weather_file'], t['period'], t['output_dir']): t
                for t in tasks
            }
            for i, future in enumerate(as_completed(future_to_task), 1):
                t = future_to_task[future]
                try:
                    ok, msg = future.result()
                    if ok:
                        success.append(msg)
                    else:
                        fail.append(msg)
                except Exception as e:
                    fail.append(f"异常: {t['idf_name']} - {t['period']} - {str(e)}")
                print(f"进度: {i}/{len(tasks)} ({i/len(tasks)*100:.1f}%)")

        self.print_summary(success, fail, len(tasks))
        self.generate_detailed_report(success, fail, tasks)

    def print_summary(self, success, fail, total):
        print("\n" + "="*60)
        print("模拟完成摘要")
        print("="*60)
        print(f"总任务数: {total}")
        print(f"成功: {len(success)}")
        print(f"失败: {len(fail)}")
        print(f"成功率: {len(success)/total*100:.1f}%")

    def generate_detailed_report(self, success, fail, tasks):
        try:
            report = os.path.join(self.results_base_folder, "simulation_report.txt")
            with open(report, 'w', encoding='utf-8') as f:
                f.write("EnergyPlus批量模拟详细报告\n" + "="*60 + "\n")
                f.write(f"生成时间: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"总任务数: {len(tasks)}\n成功: {len(success)}\n失败: {len(fail)}\n")
        except Exception as e:
            print(f"生成报告失败: {str(e)}")

    def check_results(self):
        print("\n检查模拟结果...")
        if not os.path.exists(self.results_base_folder):
            print("结果文件夹不存在")
            return
        folders = [f for f in os.listdir(self.results_base_folder) if os.path.isdir(os.path.join(self.results_base_folder, f))]
        print(f"找到 {len(folders)} 个结果文件夹")
        total_size = 0
        for folder in sorted(folders):
            path = os.path.join(self.results_base_folder, folder)
            size = sum(os.path.getsize(os.path.join(path, f)) for f in os.listdir(path) if os.path.isfile(os.path.join(path, f)))
            total_size += size
            print(f"  📁 {folder}: {size/1024/1024:.1f} MB")
        print(f"\n总存储空间: {total_size/1024/1024:.1f} MB")


def stage1_run_simulations():
    print("\n" + "=" * 60)
    print("阶段1：EnergyPlus 批量模拟")
    print("=" * 60)
    simulator = EnergyPlusEppyBatchSimulator()
    print(f"\n即将开始批量模拟，并发数: {MAX_WORKERS}")
    simulator.run_batch_simulation(max_workers=MAX_WORKERS)
    simulator.check_results()


# ============================================================
# 阶段2：年度 / 50年 / 碳排放数据汇总
# ============================================================

def extract_energy_data_from_eplustbl(file_path):
    """
    提取 'Total Energy [kWh]' 所在行的下一行中 'Net Site Energy' 的值。
    返回 (total_energy, energy_intensity)
    """
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()

        for idx, line in enumerate(lines):
            if 'Total Energy [kWh]' in line:
                if idx + 2 < len(lines):
                    target_line = lines[idx + 2].strip().split(',')
                    if len(target_line) >= 3 and 'Net Site Energy' in target_line[1]:
                        total_energy = float(target_line[2])
                        energy_intensity = total_energy / BUILDING_AREA_M2
                        return round(total_energy, 2), round(energy_intensity, 2)
        return None, None
    except Exception as e:
        print(f"读取文件出错：{file_path}\n错误信息：{e}")
        return None, None


def extract_internal_and_hvac(file_path):
    """
    从 EnergyPlus eplustbl.csv 文件中，基于 'Electricity [kWh]' 表头下的 End Uses 表格，
    提取 Interior Lighting、Interior Equipment、Heating、Cooling、Fans、Pumps 的数据。
    返回：lighting, equipment, hvac_total
    """
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()

        target_keys = {
            "heating": None,
            "cooling": None,
            "fans": None,
            "pumps": None,
            "interior lighting": None,
            "interior equipment": None
        }

        # 定位 'Electricity [kWh]' 表头的起始行
        start_idx = None
        for idx, line in enumerate(lines):
            if 'electricity [kwh]' in line.lower():
                start_idx = idx
                break

        if start_idx is None:
            return 0.0, 0.0, 0.0  # 没有找到目标表头

        # 从表格开始部分提取目标值
        for line in lines[start_idx + 1:]:
            if not line.strip():
                break  # 空行表示表格结束

            parts = line.strip().split(',')
            if len(parts) < 3:
                continue

            label = parts[1].strip().lower()
            value_str = parts[2].strip()

            for key in target_keys:
                if key in label and target_keys[key] is None:
                    try:
                        target_keys[key] = float(value_str)
                    except ValueError:
                        target_keys[key] = 0.0

        # 处理空值为 0.0
        for k in target_keys:
            if target_keys[k] is None:
                target_keys[k] = 0.0

        lighting = target_keys["interior lighting"]
        equipment = target_keys["interior equipment"]
        hvac = (
            target_keys["heating"] +
            target_keys["cooling"] +
            target_keys["fans"] +
            target_keys["pumps"]
        )

        return lighting, equipment, hvac

    except Exception as e:
        print(f"读取 HVAC 和设备数据出错：{file_path}\n错误信息：{e}")
        return 0.0, 0.0, 0.0


def find_eplustbl_files(root_directory):
    return [str(fp) for fp in Path(root_directory).rglob("*eplustbl*.csv")]


def build_carbon_intensity_series():
    """生成逐年碳因子：2025-2030-2035锚点线性插值，2035年后保持不变"""
    ci_targets = CARBON_INTENSITY_TARGETS
    years = list(range(2026, 2076))
    ci_series = {}

    def lin_interp(y, y0, v0, y1, v1):
        return v0 + (v1 - v0) * ((y - y0) / (y1 - y0))

    for y in years:
        if y <= 2030:
            ci_series[y] = lin_interp(y, 2025, ci_targets[2025], 2030, ci_targets[2030])
        elif y <= 2035:
            ci_series[y] = lin_interp(y, 2030, ci_targets[2030], 2035, ci_targets[2035])
        else:
            ci_series[y] = ci_targets[2035]
    return ci_series


def batch_extract_energy_data(root_directory, output_file):
    print("开始搜索 eplustbl.csv 文件...")
    eplustbl_files = find_eplustbl_files(root_directory)
    print(f"找到 {len(eplustbl_files)} 个文件")

    if len(eplustbl_files) == 0:
        raise RuntimeError(f"未找到 eplustbl 文件，请检查路径: {root_directory}")

    data_list = []
    print("\n开始提取数据...")
    for i, file_path in enumerate(eplustbl_files, 1):
        print(f"处理文件 {i}/{len(eplustbl_files)}: {file_path}")
        folder_name = os.path.basename(os.path.dirname(file_path))

        total_energy, energy_intensity = extract_energy_data_from_eplustbl(file_path)
        lighting, equipment, hvac_raw = extract_internal_and_hvac(file_path)

        # 时期标签直接从文件夹名后缀（如 "..._2026-2035"）解析，不再按遍历顺序循环分配
        _, period_key = parse_scenario_and_period(folder_name)
        time_label = PERIOD_LABEL_MAP.get(period_key, "Unknown")

        if total_energy is not None:
            hvac = hvac_raw / BUILDING_AREA_M2
            # non-hvac 等于总能耗强度减去HVAC能耗强度
            non_hvac = energy_intensity - hvac
            status = "成功"
        else:
            non_hvac = None
            hvac = None
            status = "失败"

        data_list.append({
            '序号': i,
            '场景名称': folder_name,
            '时间': time_label,
            'Total Energy [kWh]': total_energy,
            'Energy intensity [kWh/m²]': energy_intensity,
            'Interior Lighting [kWh]': round(lighting, 2),
            'Interior Equipment [kWh]': round(equipment, 2),
            'Non-HVAC energy use [kWh/m²]': round(non_hvac, 2) if non_hvac is not None else None,
            'HVAC energy use [kWh/m²]': round(hvac, 2) if hvac is not None else None,
            '提取状态': status
        })

    df = pd.DataFrame(data_list)

    print("\n数据提取完成，开始进行50年周期计算...")

    try:
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # 1. 完整逐场景数据
            df.to_excel(writer, index=False, sheet_name='EnergyPlus Results')

            # 场景分组：从"场景名称"解析出去掉时期后缀的前缀，兼容任意模型命名
            grouped = df.groupby(df["场景名称"].apply(lambda s: parse_scenario_and_period(s)[0]))

            # === 50年总能耗 ===
            results = []
            for scen, group in grouped:
                try:
                    current_val = group.loc[group['时间'] == 'Current', 'Total Energy [kWh]'].values[0]
                    val_2050 = group.loc[group['时间'] == '2050', 'Total Energy [kWh]'].values[0]
                    val_2080 = group.loc[group['时间'] == '2080', 'Total Energy [kWh]'].values[0]
                    total_50yrs = current_val * 10 + val_2050 * 30 + val_2080 * 10
                    intensity_50yrs = total_50yrs / BUILDING_AREA_M2
                    results.append({
                        "Scenario": scen,
                        "50yr Energy Use [kWh]": round(total_50yrs, 2),
                        "50yr Energy Intensity [kWh/m²]": round(intensity_50yrs, 2)
                    })
                except IndexError:
                    print(f"警告：场景 '{scen}' 数据不完整（缺少Current, 2050或2080），已跳过50年计算。")
                except Exception as e:
                    print(f"计算50年总能耗失败: {scen}, 错误: {e}")

            summary_df = pd.DataFrame(results)
            summary_df.to_excel(writer, sheet_name='50yr Summary', index=False)

            # === 动态碳因子计算 ===
            ci_series = build_carbon_intensity_series()
            results_carbon = []
            annual_carbon_data = []
            for scen, group in grouped:
                try:
                    current_val = group.loc[group['时间'] == 'Current', 'Total Energy [kWh]'].values[0]
                    val_2050 = group.loc[group['时间'] == '2050', 'Total Energy [kWh]'].values[0]
                    val_2080 = group.loc[group['时间'] == '2080', 'Total Energy [kWh]'].values[0]

                    total_emissions = 0.0
                    total_energy = 0.0
                    for y in range(2026, 2076):
                        if 2026 <= y <= 2035:
                            annual_kwh = current_val
                        elif 2036 <= y <= 2065:
                            annual_kwh = val_2050
                        else:
                            annual_kwh = val_2080

                        ci = ci_series[y]
                        annual_emission = annual_kwh * ci
                        total_emissions += annual_emission
                        total_energy += annual_kwh

                        annual_carbon_data.append({
                            "Scenario": scen,
                            "Year": y,
                            "Annual Energy [kWh]": round(annual_kwh, 2),
                            "Carbon Intensity [kg CO2-eq/kWh]": round(ci, 4),
                            "Annual Carbon Emission [kg CO2-eq]": round(annual_emission, 2)
                        })

                    results_carbon.append({
                        "Scenario": scen,
                        "50yr Total Energy [kWh]": round(total_energy, 2),
                        "50yr Total Carbon Emission [kg CO2-eq]": round(total_emissions, 2),
                        "50yr Carbon Intensity [kg CO2-eq/m²]": round(total_emissions / BUILDING_AREA_M2, 2)
                    })
                except IndexError:
                    pass
                except Exception as e:
                    print(f"碳排放计算失败: {scen}, 错误: {e}")

            summary_carbon_df = pd.DataFrame(results_carbon)
            summary_carbon_df.to_excel(writer, sheet_name='50yr Carbon Summary', index=False)

            annual_carbon_df = pd.DataFrame(annual_carbon_data)
            annual_carbon_df.to_excel(writer, sheet_name='Annual Carbon Emissions', index=False)

        print(f"\n结果已成功保存到: {output_file}")
        print("文件包含四个工作表: 'EnergyPlus Results', '50yr Summary', '50yr Carbon Summary', 'Annual Carbon Emissions'")

    except Exception as e:
        print(f"保存Excel文件时出错: {str(e)}")
        csv_file = output_file.replace('.xlsx', '.csv')
        df.to_csv(csv_file, index=False, encoding='utf-8-sig', float_format="%.2f")
        print(f"已改为保存CSV文件: {csv_file}")


def stage2_build_annual_summary():
    print("\n" + "=" * 60)
    print("阶段2：年度 / 50年 / 碳排放数据汇总")
    print("=" * 60)
    print(f"根目录: {RESULTS_FOLDER}")
    print(f"输出文件: {ANNUAL_SUMMARY_XLSX}")

    if not os.path.exists(RESULTS_FOLDER):
        raise FileNotFoundError(f"结果目录不存在: {RESULTS_FOLDER}")

    batch_extract_energy_data(RESULTS_FOLDER, ANNUAL_SUMMARY_XLSX)


# ============================================================
# 阶段3：月度净用电量提取
# ============================================================

def extract_monthly_energy_consumption(base_path, output_file):
    """
    提取每种情况每月的净电力用电量数据 (电力消耗 - 电力生产)
    生成清晰的月度电力对比表（全部单位统一为 kWh）

    兼容两类 IDF：
      - 有自产能源（如光伏）的 IDF：会输出发电量列，净用电量 = 消耗 - 发电。
      - 没有自产能源的 IDF：不会输出发电量列，此时按发电量=0处理，净用电量=消耗。
    发电量列名取决于 IDF 里用 Output:Meter 还是 Output:Variable 请求，两种命名都兼容。
    """
    consumption_col = 'Electricity:Facility [J](Monthly)'
    production_col_candidates = [
        'ElectricityProduced:Facility [J](Monthly)',
        'Whole Building:Facility Total Produced Electricity Energy [J](Monthly)',
    ]

    results = {}
    print("开始提取月度净电力用电量数据...")

    for folder_name in sorted(os.listdir(base_path)):
        folder_path = os.path.join(base_path, folder_name)

        if not os.path.isdir(folder_path):
            continue

        eplusout_file = os.path.join(folder_path, "eplusout.csv")

        if not os.path.exists(eplusout_file):
            print(f"跳过: {folder_name} (未找到 eplusout.csv)")
            continue

        try:
            df = pd.read_csv(eplusout_file)

            if consumption_col not in df.columns:
                print(f"跳过: {folder_name} (缺少列: ['{consumption_col}'])")
                print("  提示：请确认该 IDF 内已包含以下输出请求：")
                print("    Output:Meter, Electricity:Facility, Monthly;")
                continue

            production_col = next((c for c in production_col_candidates if c in df.columns), None)
            if production_col is None:
                print(f"提示: {folder_name} 未检测到自产能源(如光伏)数据列，按发电量=0处理")

            monthly_energy = {}

            for _, row in df.iterrows():
                month = row['Date/Time']

                electricity_consumption = row[consumption_col] if pd.notna(row[consumption_col]) else 0
                electricity_production = (
                    row[production_col] if production_col and pd.notna(row[production_col]) else 0
                )

                net_electricity_j = electricity_consumption - electricity_production
                monthly_energy[month] = net_electricity_j / 3_600_000

            results[folder_name] = monthly_energy
            print(f"✓ {folder_name}: {len(monthly_energy)} 个月")

        except Exception as e:
            print(f"错误: {folder_name} - {str(e)}")

    if not results:
        raise RuntimeError(f"未找到任何有效的月度用电量数据（请检查 eplusout.csv 是否包含 '{consumption_col}' 列）")

    generate_monthly_comparison_excel(results, output_file, MONTHS)
    print_monthly_statistics(results, MONTHS)


def generate_monthly_comparison_excel(results, output_file, months):
    """生成月度净电力对比 Excel 文件 (单位 kWh)"""

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:

        # Sheet 1: 月度净电力用电量 (kWh)
        electricity_kwh_data = []
        for scenario in sorted(results.keys()):
            row = {'情况': scenario}
            annual_total = 0

            for month in months:
                if month in results[scenario]:
                    value = results[scenario][month]
                    row[month] = round(value, 2)
                    annual_total += value
                else:
                    row[month] = 0

            row['年度总计(kWh)'] = round(annual_total, 2)
            electricity_kwh_data.append(row)

        pd.DataFrame(electricity_kwh_data).to_excel(writer, sheet_name='月度净电力(kWh)', index=False)

        # Sheet 2: 年度净电力汇总 (kWh)
        annual_summary = []
        for scenario in sorted(results.keys()):
            annual_electricity = sum(results[scenario][m] for m in months if m in results[scenario])
            annual_summary.append({
                '情况': scenario,
                '年度净电力(kWh)': round(annual_electricity, 2)
            })

        pd.DataFrame(annual_summary).to_excel(writer, sheet_name='年度汇总(kWh)', index=False)

        # Sheet 3: 月度总用电量 (kWh) - 名称保持不变，但数值已是净值
        total_kwh_data = []
        for scenario in sorted(results.keys()):
            row = {'情况': scenario}
            for month in months:
                if month in results[scenario]:
                    row[month] = round(results[scenario][month], 2)
                else:
                    row[month] = 0
            total_kwh_data.append(row)

        pd.DataFrame(total_kwh_data).to_excel(writer, sheet_name='月度总用电量(kWh)', index=False)

    print(f"✓ Excel 文件已创建: {output_file}")


def print_monthly_statistics(results, months):
    """打印月度净电力用电统计信息 (kWh)"""

    print(f"\n=== 月度净电力用电量统计 (单位: kWh) ===")
    print(f"处理的情况数量: {len(results)}")

    monthly_averages = {}
    for month in months:
        values = [data[month] for data in results.values() if month in data]
        if values:
            monthly_averages[month] = {
                'avg': np.mean(values),
                'max': max(values),
                'min': min(values),
                'max_scenario': max(results.items(), key=lambda x: x[1].get(month, 0))[0],
                'min_scenario': min(results.items(), key=lambda x: x[1].get(month, float('inf')))[0],
            }

    print(f"\n月度净电力用电量统计 (kWh):")
    print(f"{'月份':<12} {'平均值':<12} {'最高值':<12} {'最低值':<12} {'最高情况':<20} {'最低情况':<20}")
    print("-" * 90)
    for month in months:
        if month in monthly_averages:
            stats = monthly_averages[month]
            print(f"{month:<12} {stats['avg']:<12.1f} {stats['max']:<12.1f} {stats['min']:<12.1f} {stats['max_scenario']:<20} {stats['min_scenario']:<20}")

    annual_totals = {
        scenario: sum(data[m] for m in months if m in data)
        for scenario, data in results.items()
    }

    if annual_totals:
        max_annual = max(annual_totals, key=annual_totals.get)
        min_annual = min(annual_totals, key=annual_totals.get)
        avg_annual = np.mean(list(annual_totals.values()))

        print(f"\n年度净用电量统计 (kWh):")
        print(f"平均年度净电力用电量: {avg_annual:.1f} kWh")
        print(f"最高年度: {max_annual} ({annual_totals[max_annual]:.1f} kWh)")
        print(f"最低年度: {min_annual} ({annual_totals[min_annual]:.1f} kWh)")


def stage3_build_monthly_summary():
    print("\n" + "=" * 60)
    print("阶段3：月度净用电量提取")
    print("=" * 60)

    if not os.path.exists(RESULTS_FOLDER):
        raise FileNotFoundError(f"结果目录不存在: {RESULTS_FOLDER}")

    extract_monthly_energy_consumption(RESULTS_FOLDER, MONTHLY_XLSX)


# ============================================================
# 阶段4：50年电费计算
# ============================================================

def monthly_cost_kwh(kwh, month, year, price_df):
    """计算某月电费（元），严格按年份分档规则"""
    if pd.isna(kwh):
        return np.nan

    try:
        annual_prices = price_df.loc[year]
        p1 = annual_prices['first_tier']
        p2 = annual_prices['second_tier']
        p3 = annual_prices['third_tier']
    except KeyError:
        print(f"警告：找不到 {year} 年的电价，将使用0。")
        return 0

    if month in SPRING_AUTUMN_MONTHS:
        cap2 = TIER2_CAP_SPRING_AUTUMN
    elif month in WINTER_SUMMER_MONTHS:
        cap2 = TIER2_CAP_WINTER_SUMMER
    else:
        return kwh * p1

    if kwh <= TIER1_CAP_KWH:
        return kwh * p1
    elif kwh <= cap2:
        return TIER1_CAP_KWH * p1 + (kwh - TIER1_CAP_KWH) * p2
    else:
        return TIER1_CAP_KWH * p1 + (cap2 - TIER1_CAP_KWH) * p2 + (kwh - cap2) * p3


def stage4_calculate_cost():
    print("\n" + "=" * 60)
    print("阶段4：50年电费计算")
    print("=" * 60)

    if not os.path.exists(MONTHLY_XLSX):
        raise FileNotFoundError(f"找不到月度用电量文件: {MONTHLY_XLSX}（请先运行阶段3）")
    if not os.path.exists(PRICE_CSV_PATH):
        raise FileNotFoundError(f"找不到电价文件: {PRICE_CSV_PATH}")

    price_df = pd.read_csv(PRICE_CSV_PATH)
    price_df.set_index('Year', inplace=True)
    price_df.columns = ['first_tier', 'second_tier', 'third_tier']

    sheet_name = "月度总用电量(kWh)"
    df = pd.read_excel(MONTHLY_XLSX, sheet_name=sheet_name)
    cols_keep = ["情况"] + [m for m in MONTHS if m in df.columns]
    df = df[cols_keep].copy()

    df[["情景", "时期"]] = df["情况"].apply(lambda s: pd.Series(parse_scenario_and_period(s)))

    records = []
    monthly_costs_records = []

    for _, row in df.iterrows():
        scenario = row["情景"]
        period = row["时期"]
        years = PERIOD_YEAR_MAPPING.get(period, [])

        for year in years:
            annual_cost = 0
            monthly_costs = {'情况': row['情况'], '年份': year}
            for m in MONTHS:
                if m in df.columns:
                    kwh = row[m]
                    cost = monthly_cost_kwh(kwh, m, year, price_df)
                    monthly_costs[m] = cost
                    if not pd.isna(cost):
                        annual_cost += cost

            monthly_costs['年度总电费(元)'] = annual_cost
            monthly_costs_records.append(monthly_costs)
            records.append((scenario, year, annual_cost))

    annual_cost_df = pd.DataFrame(records, columns=["情景", "年份", "当年电费"])
    annual_cost_df["当年电费"] = annual_cost_df["当年电费"].round(2)

    all_years = list(range(2026, 2076))
    annual_actual_cost_table = (
        annual_cost_df.pivot(index="年份", columns="情景", values="当年电费")
        .reindex(all_years)
        .reset_index()
    )

    summary_total = (
        annual_cost_df.groupby("情景", as_index=False)["当年电费"]
        .sum()
        .rename(columns={"当年电费": "总电费(元)"})
    )
    summary_total["总电费(元)"] = summary_total["总电费(元)"].round(2)

    df_monthly_costs = pd.DataFrame(monthly_costs_records)
    df_monthly_costs = df_monthly_costs[['情况', '年份'] + MONTHS + ['年度总电费(元)']]

    with pd.ExcelWriter(COST_XLSX, engine="openpyxl") as writer:
        summary_total.to_excel(writer, sheet_name="总电费汇总", index=False)
        annual_actual_cost_table.to_excel(writer, sheet_name="年度实际电费(元)", index=False)
        df_monthly_costs.to_excel(writer, sheet_name="每年月度电费(元)", index=False)

    print("✅ 电费计算完成！结果文件：", COST_XLSX)


# ============================================================
# 主流程编排
# ============================================================

def print_config_banner():
    print("当前模板配置")
    print(f"  IDF文件夹: {IDF_FOLDER}")
    print(f"  结果目录: {RESULTS_FOLDER}")
    print(f"  ⚠️ 建筑面积 BUILDING_AREA_M2 = {BUILDING_AREA_M2} m²")
    print(f"     换过 IDF_FOLDER 的话，请确认这个面积是否也要跟着改——脚本不会自动校验，")
    print(f"     算错了不会报错，只会让能耗/碳排放强度类结果悄悄算错。")
    print(f"  气候时期: {list(WEATHER_FILES.keys())}")


def main():
    overall_start = time.time()
    print("EnergyPlus 全流程工作流：模拟 → 年度汇总 → 月度提取 → 电费计算")
    print("=" * 60)
    print_config_banner()
    print("=" * 60)

    stages = [
        ("阶段1 EnergyPlus模拟", RUN_STAGE_1_SIMULATION, stage1_run_simulations),
        ("阶段2 年度/50年/碳排放汇总", RUN_STAGE_2_ANNUAL_SUMMARY, stage2_build_annual_summary),
        ("阶段3 月度净用电量", RUN_STAGE_3_MONTHLY, stage3_build_monthly_summary),
        ("阶段4 50年电费计算", RUN_STAGE_4_COST, stage4_calculate_cost),
    ]

    stage_status = {}
    for name, enabled, func in stages:
        if not enabled:
            print(f"\n跳过 {name}（开关已关闭）")
            stage_status[name] = "已跳过"
            continue
        try:
            func()
            stage_status[name] = "成功"
        except Exception as e:
            print(f"\n✗ {name} 失败: {e}")
            traceback.print_exc()
            stage_status[name] = f"失败: {e}"

    total_duration = time.time() - overall_start
    print("\n" + "=" * 60)
    print("工作流执行完毕")
    print("=" * 60)
    for name, status in stage_status.items():
        print(f"  {name}: {status}")
    print(f"总耗时: {total_duration/60:.1f} 分钟")


if __name__ == "__main__":
    main()
