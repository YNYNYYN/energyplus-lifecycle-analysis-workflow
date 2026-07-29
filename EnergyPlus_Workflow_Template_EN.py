"""
EnergyPlus Building Energy / Carbon / Electricity-Cost Workflow Template
==================================================================================


Four stages run in sequence:
  Stage 1  Batch parallel EnergyPlus simulation (multiple IDFs x multiple climate periods)
  Stage 2  Annual energy / 50-year cumulative / dynamic carbon emission summary
  Stage 3  Monthly net electricity extraction (works with or without on-site generation)
  Stage 4  50-year tiered-tariff electricity cost calculation

Requirements
------------
  Python packages: eppy, pandas, numpy, openpyxl
      pip install eppy pandas numpy openpyxl
  External software: EnergyPlus 9.4 (this study modelled in DesignBuilder 7.0.2.006,
                     which targets engine version 9.4)

[Three steps to get started] After downloading this template:
  1. Set ENERGYPLUS_DIR below -- the only path you MUST edit by hand.
  2. Put this script, the IDFs/ folder, the .epw weather files and the price CSV in the
     same folder, then enter the three real .epw filenames in WEATHER_FILENAMES.
  3. WARNING: check BUILDING_AREA_M2 -- a new IDF means a new building, so this value
     must change with it. The script never validates it (see the note at that constant).

Also, if you are not applying this template in mainland China, review every constant
marked "REGION-SPECIFIC" (grid carbon factors, tiered-tariff thresholds); they follow
Chinese / Hunan provincial policy.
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

# The default Windows console code page (GBK) cannot encode symbols such as OK/X marks,
# which makes print() raise and abort the run outright; force UTF-8 on stdout/stderr and
# replace unencodable characters instead of throwing.
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

# ============================================================
# CONFIG -- every path / constant lives here; no hardcoding elsewhere
# ============================================================

# --- Project root: defaults to the folder containing this script ---
# Put this script, IDFs/, the .epw files and the price CSV in one folder and it runs
# as-is; if your data lives elsewhere, set BASE_DIR to an absolute path,
# e.g. Path(r"D:\MyProject").
SCRIPT_DIR = Path(__file__).resolve().parent
BASE_DIR = SCRIPT_DIR

# --- EnergyPlus installation directory (WARNING: the only path you must edit) ---
# Use the command-line executable energyplus.exe, NOT EP-Launch.exe (that one is the GUI
# and does not accept the -w/-d/-r arguments).
# Common default locations:
#   Windows: C:\EnergyPlusV9-4-0
#   macOS:   /Applications/EnergyPlus-9-4-0
#   Linux:   /usr/local/EnergyPlus-9-4-0
ENERGYPLUS_DIR = Path(r"YOUR_ENERGYPLUS_INSTALL_DIR")
ENERGYPLUS_EXE = str(ENERGYPLUS_DIR / ("energyplus.exe" if os.name == "nt" else "energyplus"))
IDD_FILE = str(ENERGYPLUS_DIR / "Energy+.idd")

# --- Sub-folders / data files (all relative to BASE_DIR; normally no change needed) ---
IDF_FOLDER = str(BASE_DIR / "IDFs")          # Input: the .idf models to simulate
WEATHER_DIR = BASE_DIR                       # Input: folder holding the .epw weather files
RESULTS_FOLDER = str(BASE_DIR / "RESULTS")   # Output: simulation results and summary workbooks
                                             #         (created automatically if missing)

# Input: year-by-year tiered electricity price table. The column layout must be exactly:
#   Year, first_tier (CYN/kWh), second_tier (CYN/kWh), third_tier (CYN/kWh)
# Stage 4 assigns column names positionally, so a different column count silently
# misaligns the data. The first column Year becomes the index, followed by exactly three
# tier-price columns, and the years must cover 2026-2075.
PRICE_CSV_PATH = str(BASE_DIR / "Predicted electricity price.csv")

# --- Weather files (three representative periods) ---
# Enter your own .epw filenames here (the files live in WEATHER_DIR).
# Example used in this study (Changsha; present / SSP2-4.5 2050 / SSP2-4.5 2080):
#   "CHN_HN_Changsha-Huanghua.AP.592871_TMYx.2009-2023.epw"
#   "CHN_HN_Changsha-Huanghua.AP_Ensemble_ssp245_2050.epw"
#   "CHN_HN_Changsha-Huanghua.AP_Ensemble_ssp245_2080.epw"
# WARNING: if your period split differs from this template, PERIOD_YEAR_MAPPING and
# PERIOD_LABEL_MAP must be updated to match.
WEATHER_FILENAMES = {
    "2026-2035": "YOUR_PRESENT_WEATHER.epw",
    "2036-2065": "YOUR_MID_CENTURY_WEATHER.epw",
    "2066-2075": "YOUR_END_CENTURY_WEATHER.epw",
}
WEATHER_FILES = {p: str(WEATHER_DIR / fn) for p, fn in WEATHER_FILENAMES.items()}

# --- Output files (all inside RESULTS_FOLDER) ---
# The English edition uses English filenames throughout; the Chinese edition (_CN.py)
# writes 年度能耗汇总.xlsx / 月度净用电量对比.xlsx / 50年电费.xlsx instead.
ANNUAL_SUMMARY_XLSX = os.path.join(RESULTS_FOLDER, "Annual_Energy_Summary.xlsx")
MONTHLY_XLSX = os.path.join(RESULTS_FOLDER, "Monthly_Net_Electricity.xlsx")
COST_XLSX = os.path.join(RESULTS_FOLDER, "Electricity_Cost_50yr.xlsx")

# --- Building parameters ---
# WARNING: this must match the actual floor area of the models in IDF_FOLDER. Change the
# IDFs and you must change this too. The script never reads or validates it against the
# IDF -- a wrong value raises no error, it just silently corrupts every
# "energy intensity kWh/m2" and "carbon intensity kg CO2-eq/m2" result.
BUILDING_AREA_M2 = 149

# --- Simulation concurrency ---
MAX_WORKERS = 16
SIM_TIMEOUT_SECONDS = 3600

# --- Grid carbon intensity anchors (kg CO2-eq/kWh); linear interpolation in between,
#     held constant after 2035 ---
# REGION-SPECIFIC: these anchor values follow China's grid decarbonisation pathway.
# Replace them with your local grid emission factor projection.
# See build_carbon_intensity_series() for the interpolation and extrapolation logic.
CARBON_INTENSITY_TARGETS = {2025: 0.60, 2030: 0.45, 2035: 0.30}

# --- Tiered tariff: month groupings and the canonical month order ---
MONTHS = ["January", "February", "March", "April", "May", "June",
          "July", "August", "September", "October", "November", "December"]
# REGION-SPECIFIC: these groupings mirror the "spring/autumn" vs "winter/summer" split
# used by Hunan's residential tiered electricity tariff.
SPRING_AUTUMN_MONTHS = ["March", "April", "May", "September", "October", "November"]
WINTER_SUMMER_MONTHS = ["January", "February", "June", "July", "August", "December"]

# --- Tiered tariff thresholds (kWh/month) ---
# REGION-SPECIFIC: Hunan residential tiered tariff rules --
#   Tier 1: monthly consumption <= 200 kWh
#   Tier 2 ceiling: 350 kWh in spring/autumn, 450 kWh in winter/summer
#   Tier 3: whatever exceeds the tier 2 ceiling
# Adjust these three numbers to your local policy (the matching prices are read from
# PRICE_CSV_PATH).
TIER1_CAP_KWH = 200
TIER2_CAP_SPRING_AUTUMN = 350
TIER2_CAP_WINTER_SUMMER = 450

# --- Period -> the concrete years it covers within the 50-year horizon ---
PERIOD_YEAR_MAPPING = {
    "2026-2035": list(range(2026, 2036)),   # 10 years
    "2036-2065": list(range(2036, 2066)),   # 30 years
    "2066-2075": list(range(2066, 2076)),   # 10 years
}

# --- Period -> the label Stage 2 displays ---
PERIOD_LABEL_MAP = {
    "2026-2035": "Current",
    "2036-2065": "2050",
    "2066-2075": "2080",
}

# --- Stage switches: set to False to skip a stage (e.g. simulations already done and you
#     only want to re-run the data processing) ---
RUN_STAGE_1_SIMULATION = True
RUN_STAGE_2_ANNUAL_SUMMARY = True
RUN_STAGE_3_MONTHLY = True
RUN_STAGE_4_COST = True


# ============================================================
# Shared helpers
# ============================================================

def parse_scenario_and_period(label):
    """Split '{scenario}_{YYYY-YYYY}' into its scenario prefix and period; used by Stages 2 and 4."""
    m = re.match(r"^(?P<prefix>.+)_(?P<period>\d{4}-\d{4})$", str(label))
    if not m:
        return label, None
    return m.group("prefix"), m.group("period")


# ============================================================
# Stage 1: batch EnergyPlus simulation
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
        """Check that every required path exists."""
        print("Validating paths...")

        if not os.path.exists(self.energyplus_exe):
            raise FileNotFoundError(f"EnergyPlus executable not found: {self.energyplus_exe}")
        print(f"[OK] EnergyPlus executable: {self.energyplus_exe}")

        if not os.path.exists(self.idd_file):
            raise FileNotFoundError(f"IDD file not found: {self.idd_file}")
        print(f"[OK] IDD file: {self.idd_file}")

        for period, weather_file in self.weather_files.items():
            if not os.path.exists(weather_file):
                raise FileNotFoundError(f"Weather file not found ({period}): {weather_file}")
            print(f"[OK] Weather file ({period}): {weather_file}")

        if not os.path.exists(self.idf_folder):
            raise FileNotFoundError(f"IDF folder not found: {self.idf_folder}")
        print(f"[OK] IDF folder: {self.idf_folder}")

        os.makedirs(self.results_base_folder, exist_ok=True)
        print(f"[OK] Results folder: {self.results_base_folder}")

    def _initialize_eppy(self):
        """Initialise eppy."""
        try:
            IDF.setiddname(self.idd_file)
            print("[OK] Eppy initialised")
        except modeleditor.IDDAlreadySetError:
            print("[OK] Eppy already initialised")
        except Exception as e:
            raise RuntimeError(f"Eppy initialisation failed: {str(e)}")

    def get_idf_files(self):
        """Collect and validate every IDF file."""
        idf_files = []
        invalid_files = []

        for file in os.listdir(self.idf_folder):
            if file.lower().endswith('.idf'):
                idf_path = os.path.join(self.idf_folder, file)
                try:
                    idf = IDF(idf_path)  # validation
                    idf_files.append(idf_path)
                    print(f"[OK] Valid IDF: {file}")
                except Exception as e:
                    invalid_files.append((file, str(e)))
                    print(f"[X] Invalid IDF: {file} - {str(e)}")

        if not idf_files:
            raise FileNotFoundError(f"No valid IDF files found in {self.idf_folder}")

        print(f"\nFound {len(idf_files)} valid IDF file(s)")
        if invalid_files:
            print(f"Found {len(invalid_files)} invalid IDF file(s)")

        return idf_files

    def analyze_idf_file(self, idf_path):
        """Read basic information out of an IDF file."""
        try:
            idf = IDF(idf_path)
            buildings = idf.idfobjects['BUILDING']
            building_name = buildings[0].Name if buildings else "Unknown building"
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
            print(f"Failed to analyse IDF {os.path.basename(idf_path)}: {str(e)}")
            return None

    def prepare_idf_for_simulation(self, idf_path, output_dir):
        """Pre-process an IDF before simulation (optional)."""
        try:
            idf = IDF(idf_path)
            sim_controls = idf.idfobjects['SIMULATIONCONTROL']
            if sim_controls:
                sim_controls[0].Run_Simulation_for_Weather_File_Run_Periods = "Yes"
            temp_idf_path = os.path.join(output_dir, 'temp_model.idf')
            idf.saveas(temp_idf_path)
            return temp_idf_path
        except Exception as e:
            print(f"Failed to prepare IDF: {str(e)}")
            return idf_path

    def run_single_simulation(self, idf_file, weather_file, period, output_dir):
        """Run one EnergyPlus simulation."""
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
            print(f"Starting simulation: {idf_name} - {period}")
            start_time = time.time()
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=SIM_TIMEOUT_SECONDS)
            duration = time.time() - start_time
            if prepared_idf != idf_file and os.path.exists(prepared_idf):
                os.remove(prepared_idf)
            if result.returncode == 0:
                print(f"[OK] Simulation complete: {idf_name} - {period} ({duration:.1f}s)")
                self._post_process_results(output_dir, idf_name, period)
                return True, f"Success: {idf_name} - {period}"
            else:
                print(f"[X] Simulation failed: {idf_name} - {period}")
                print(f"stderr: {result.stderr}")
                return False, f"Fail: {idf_name} - {period}"
        except subprocess.TimeoutExpired:
            return False, f"Timeout: {os.path.basename(idf_file)} - {period}"
        except Exception as e:
            return False, f"Exception: {os.path.basename(idf_file)} - {period} - {str(e)}"

    def _post_process_results(self, output_dir, idf_name, period):
        """Post-process the simulation outputs."""
        try:
            key_files = ['eplustbl.htm', 'eplusout.csv', 'eplusout.err', 'eplusout.eso']
            missing = [f for f in key_files if not os.path.exists(os.path.join(output_dir, f))]
            if missing:
                print(f"WARNING: missing output files for {idf_name} - {period}: {missing}")
            info_file = os.path.join(output_dir, 'simulation_info.txt')
            with open(info_file, 'w', encoding='utf-8') as f:
                f.write(f"Simulation info\n{'='*40}\n")
                f.write(f"IDF file: {idf_name}\n")
                f.write(f"Period: {period}\n")
                f.write(f"Run at: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Output directory: {output_dir}\n")
        except Exception as e:
            print(f"Post-processing failed: {str(e)}")

    def create_simulation_tasks(self):
        """Build the full list of simulation tasks."""
        idf_files = self.get_idf_files()
        tasks = []
        print("\nAnalysing IDF files...")
        for idf_file in idf_files:
            info = self.analyze_idf_file(idf_file)
            if info:
                idf_name = os.path.splitext(os.path.basename(idf_file))[0]
                print(f"  {idf_name}: {info['building_name']}, "
                      f"{info['zones_count']} zone(s), {info['surfaces_count']} surface(s)")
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
        """Run the batch of simulations."""
        print(f"\nStarting batch simulation (workers={max_workers})")
        tasks = self.create_simulation_tasks()
        print(f"Total tasks: {len(tasks)}")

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
                    fail.append(f"Exception: {t['idf_name']} - {t['period']} - {str(e)}")
                print(f"Progress: {i}/{len(tasks)} ({i/len(tasks)*100:.1f}%)")

        self.print_summary(success, fail, len(tasks))
        self.generate_detailed_report(success, fail, tasks)

    def print_summary(self, success, fail, total):
        print("\n" + "="*60)
        print("Simulation summary")
        print("="*60)
        print(f"Total tasks: {total}")
        print(f"Succeeded: {len(success)}")
        print(f"Failed: {len(fail)}")
        print(f"Success rate: {len(success)/total*100:.1f}%")

    def generate_detailed_report(self, success, fail, tasks):
        try:
            report = os.path.join(self.results_base_folder, "simulation_report.txt")
            with open(report, 'w', encoding='utf-8') as f:
                f.write("EnergyPlus batch simulation report\n" + "="*60 + "\n")
                f.write(f"Generated at: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Total tasks: {len(tasks)}\nSucceeded: {len(success)}\nFailed: {len(fail)}\n")
        except Exception as e:
            print(f"Failed to write report: {str(e)}")

    def check_results(self):
        print("\nChecking simulation results...")
        if not os.path.exists(self.results_base_folder):
            print("Results folder does not exist")
            return
        folders = [f for f in os.listdir(self.results_base_folder) if os.path.isdir(os.path.join(self.results_base_folder, f))]
        print(f"Found {len(folders)} result folder(s)")
        total_size = 0
        for folder in sorted(folders):
            path = os.path.join(self.results_base_folder, folder)
            size = sum(os.path.getsize(os.path.join(path, f)) for f in os.listdir(path) if os.path.isfile(os.path.join(path, f)))
            total_size += size
            print(f"  {folder}: {size/1024/1024:.1f} MB")
        print(f"\nTotal disk usage: {total_size/1024/1024:.1f} MB")


def stage1_run_simulations():
    print("\n" + "=" * 60)
    print("Stage 1: batch EnergyPlus simulation")
    print("=" * 60)
    simulator = EnergyPlusEppyBatchSimulator()
    print(f"\nStarting batch simulation with {MAX_WORKERS} workers")
    simulator.run_batch_simulation(max_workers=MAX_WORKERS)
    simulator.check_results()


# ============================================================
# Stage 2: annual / 50-year / carbon emission summary
# ============================================================

def extract_energy_data_from_eplustbl(file_path):
    """
    Pull the 'Net Site Energy' value from the second line after the row containing
    'Total Energy [kWh]'.
    Returns (total_energy, energy_intensity).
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
        print(f"Error reading file: {file_path}\nDetails: {e}")
        return None, None


def extract_internal_and_hvac(file_path):
    """
    From an EnergyPlus eplustbl.csv, read the End Uses table under the
    'Electricity [kWh]' header and pull out Interior Lighting, Interior Equipment,
    Heating, Cooling, Fans and Pumps.
    Returns: lighting, equipment, hvac_total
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

        # Locate the row where the 'Electricity [kWh]' header starts
        start_idx = None
        for idx, line in enumerate(lines):
            if 'electricity [kwh]' in line.lower():
                start_idx = idx
                break

        if start_idx is None:
            return 0.0, 0.0, 0.0  # header not found

        # Read the target values from the start of the table
        for line in lines[start_idx + 1:]:
            if not line.strip():
                break  # a blank line marks the end of the table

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

        # Treat anything still missing as 0.0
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
        print(f"Error reading HVAC and equipment data: {file_path}\nDetails: {e}")
        return 0.0, 0.0, 0.0


def find_eplustbl_files(root_directory):
    return [str(fp) for fp in Path(root_directory).rglob("*eplustbl*.csv")]


def build_carbon_intensity_series():
    """Build the year-by-year carbon factor: linear interpolation between the 2025-2030-2035
    anchors, held constant after 2035."""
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
    print("Searching for eplustbl.csv files...")
    eplustbl_files = find_eplustbl_files(root_directory)
    print(f"Found {len(eplustbl_files)} file(s)")

    if len(eplustbl_files) == 0:
        raise RuntimeError(f"No eplustbl files found; check the path: {root_directory}")

    data_list = []
    print("\nExtracting data...")
    for i, file_path in enumerate(eplustbl_files, 1):
        print(f"Processing file {i}/{len(eplustbl_files)}: {file_path}")
        folder_name = os.path.basename(os.path.dirname(file_path))

        total_energy, energy_intensity = extract_energy_data_from_eplustbl(file_path)
        lighting, equipment, hvac_raw = extract_internal_and_hvac(file_path)

        # The period label comes straight from the folder-name suffix (e.g. "..._2026-2035")
        # rather than being assigned cyclically in traversal order.
        _, period_key = parse_scenario_and_period(folder_name)
        time_label = PERIOD_LABEL_MAP.get(period_key, "Unknown")

        if total_energy is not None:
            hvac = hvac_raw / BUILDING_AREA_M2
            # non-HVAC is total energy intensity minus HVAC energy intensity
            non_hvac = energy_intensity - hvac
            status = "Success"
        else:
            non_hvac = None
            hvac = None
            status = "Failed"

        data_list.append({
            'No.': i,
            'Scenario Name': folder_name,
            'Period': time_label,
            'Total Energy [kWh]': total_energy,
            'Energy intensity [kWh/m²]': energy_intensity,
            'Interior Lighting [kWh]': round(lighting, 2),
            'Interior Equipment [kWh]': round(equipment, 2),
            'Non-HVAC energy use [kWh/m²]': round(non_hvac, 2) if non_hvac is not None else None,
            'HVAC energy use [kWh/m²]': round(hvac, 2) if hvac is not None else None,
            'Extraction Status': status
        })

    df = pd.DataFrame(data_list)

    print("\nExtraction complete; starting the 50-year calculations...")

    try:
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # 1. Full per-case data
            df.to_excel(writer, index=False, sheet_name='EnergyPlus Results')

            # Group by scenario: strip the period suffix off the case name so any model
            # naming convention works.
            grouped = df.groupby(df['Scenario Name'].apply(lambda s: parse_scenario_and_period(s)[0]))

            # === 50-year total energy ===
            results = []
            for scen, group in grouped:
                try:
                    current_val = group.loc[group['Period'] == 'Current', 'Total Energy [kWh]'].values[0]
                    val_2050 = group.loc[group['Period'] == '2050', 'Total Energy [kWh]'].values[0]
                    val_2080 = group.loc[group['Period'] == '2080', 'Total Energy [kWh]'].values[0]
                    total_50yrs = current_val * 10 + val_2050 * 30 + val_2080 * 10
                    intensity_50yrs = total_50yrs / BUILDING_AREA_M2
                    results.append({
                        "Scenario": scen,
                        "50yr Energy Use [kWh]": round(total_50yrs, 2),
                        "50yr Energy Intensity [kWh/m²]": round(intensity_50yrs, 2)
                    })
                except IndexError:
                    print(f"Warning: scenario '{scen}' is incomplete (missing Current, 2050 or 2080); "
                          f"skipped in the 50-year calculation.")
                except Exception as e:
                    print(f"50-year total energy failed for {scen}: {e}")

            summary_df = pd.DataFrame(results)
            summary_df.to_excel(writer, sheet_name='50yr Summary', index=False)

            # === Dynamic carbon factor calculation ===
            ci_series = build_carbon_intensity_series()
            results_carbon = []
            annual_carbon_data = []
            for scen, group in grouped:
                try:
                    current_val = group.loc[group['Period'] == 'Current', 'Total Energy [kWh]'].values[0]
                    val_2050 = group.loc[group['Period'] == '2050', 'Total Energy [kWh]'].values[0]
                    val_2080 = group.loc[group['Period'] == '2080', 'Total Energy [kWh]'].values[0]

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
                    print(f"Carbon calculation failed for {scen}: {e}")

            summary_carbon_df = pd.DataFrame(results_carbon)
            summary_carbon_df.to_excel(writer, sheet_name='50yr Carbon Summary', index=False)

            annual_carbon_df = pd.DataFrame(annual_carbon_data)
            annual_carbon_df.to_excel(writer, sheet_name='Annual Carbon Emissions', index=False)

        print(f"\nResults saved to: {output_file}")
        print("The workbook contains four sheets: 'EnergyPlus Results', '50yr Summary', "
              "'50yr Carbon Summary', 'Annual Carbon Emissions'")

    except Exception as e:
        print(f"Error writing the Excel file: {str(e)}")
        csv_file = output_file.replace('.xlsx', '.csv')
        df.to_csv(csv_file, index=False, encoding='utf-8-sig', float_format="%.2f")
        print(f"Saved as CSV instead: {csv_file}")


def stage2_build_annual_summary():
    print("\n" + "=" * 60)
    print("Stage 2: annual / 50-year / carbon emission summary")
    print("=" * 60)
    print(f"Root directory: {RESULTS_FOLDER}")
    print(f"Output file: {ANNUAL_SUMMARY_XLSX}")

    if not os.path.exists(RESULTS_FOLDER):
        raise FileNotFoundError(f"Results directory does not exist: {RESULTS_FOLDER}")

    batch_extract_energy_data(RESULTS_FOLDER, ANNUAL_SUMMARY_XLSX)


# ============================================================
# Stage 3: monthly net electricity extraction
# ============================================================

def extract_monthly_energy_consumption(base_path, output_file):
    """
    Extract each case's monthly net electricity (consumption - on-site generation) and
    build a clear monthly comparison table (everything in kWh).

    Handles both kinds of IDF:
      - With on-site generation (e.g. PV): a generation column is present, so
        net = consumption - generation.
      - Without on-site generation: no generation column, so generation is treated as 0
        and net = consumption.
    The generation column name depends on whether the IDF requests it via Output:Meter or
    Output:Variable; both spellings are accepted.
    """
    consumption_col = 'Electricity:Facility [J](Monthly)'
    production_col_candidates = [
        'ElectricityProduced:Facility [J](Monthly)',
        'Whole Building:Facility Total Produced Electricity Energy [J](Monthly)',
    ]

    results = {}
    print("Extracting monthly net electricity data...")

    for folder_name in sorted(os.listdir(base_path)):
        folder_path = os.path.join(base_path, folder_name)

        if not os.path.isdir(folder_path):
            continue

        eplusout_file = os.path.join(folder_path, "eplusout.csv")

        if not os.path.exists(eplusout_file):
            print(f"Skipped: {folder_name} (no eplusout.csv)")
            continue

        try:
            df = pd.read_csv(eplusout_file)

            if consumption_col not in df.columns:
                print(f"Skipped: {folder_name} (missing column: ['{consumption_col}'])")
                print("  Hint: make sure the IDF requests the following output:")
                print("    Output:Meter, Electricity:Facility, Monthly;")
                continue

            production_col = next((c for c in production_col_candidates if c in df.columns), None)
            if production_col is None:
                print(f"Note: {folder_name} has no on-site generation (e.g. PV) column; "
                      f"treating generation as 0")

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
            print(f"[OK] {folder_name}: {len(monthly_energy)} month(s)")

        except Exception as e:
            print(f"Error: {folder_name} - {str(e)}")

    if not results:
        raise RuntimeError(f"No valid monthly electricity data found "
                           f"(check that eplusout.csv contains the '{consumption_col}' column)")

    generate_monthly_comparison_excel(results, output_file, MONTHS)
    print_monthly_statistics(results, MONTHS)


def generate_monthly_comparison_excel(results, output_file, months):
    """Write the monthly net electricity comparison workbook (kWh)."""

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:

        # Sheet 1: monthly net electricity (kWh)
        electricity_kwh_data = []
        for scenario in sorted(results.keys()):
            row = {'Case': scenario}
            annual_total = 0

            for month in months:
                if month in results[scenario]:
                    value = results[scenario][month]
                    row[month] = round(value, 2)
                    annual_total += value
                else:
                    row[month] = 0

            row['Annual Total (kWh)'] = round(annual_total, 2)
            electricity_kwh_data.append(row)

        pd.DataFrame(electricity_kwh_data).to_excel(
            writer, sheet_name='Monthly Net Electricity (kWh)', index=False)

        # Sheet 2: annual net electricity summary (kWh)
        annual_summary = []
        for scenario in sorted(results.keys()):
            annual_electricity = sum(results[scenario][m] for m in months if m in results[scenario])
            annual_summary.append({
                'Case': scenario,
                'Annual Net Electricity (kWh)': round(annual_electricity, 2)
            })

        pd.DataFrame(annual_summary).to_excel(writer, sheet_name='Annual Summary (kWh)', index=False)

        # Sheet 3: monthly total electricity (kWh) -- name kept for continuity, but the
        # values are already net. This is the sheet Stage 4 reads.
        total_kwh_data = []
        for scenario in sorted(results.keys()):
            row = {'Case': scenario}
            for month in months:
                if month in results[scenario]:
                    row[month] = round(results[scenario][month], 2)
                else:
                    row[month] = 0
            total_kwh_data.append(row)

        pd.DataFrame(total_kwh_data).to_excel(writer, sheet_name='Monthly Total Electricity (kWh)', index=False)

    print(f"[OK] Excel file created: {output_file}")


def print_monthly_statistics(results, months):
    """Print monthly net electricity statistics (kWh)."""

    print(f"\n=== Monthly net electricity statistics (kWh) ===")
    print(f"Cases processed: {len(results)}")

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

    print(f"\nMonthly net electricity (kWh):")
    print(f"{'Month':<12} {'Mean':<12} {'Max':<12} {'Min':<12} {'Max case':<20} {'Min case':<20}")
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

        print(f"\nAnnual net electricity statistics (kWh):")
        print(f"Mean annual net electricity: {avg_annual:.1f} kWh")
        print(f"Highest: {max_annual} ({annual_totals[max_annual]:.1f} kWh)")
        print(f"Lowest: {min_annual} ({annual_totals[min_annual]:.1f} kWh)")


def stage3_build_monthly_summary():
    print("\n" + "=" * 60)
    print("Stage 3: monthly net electricity extraction")
    print("=" * 60)

    if not os.path.exists(RESULTS_FOLDER):
        raise FileNotFoundError(f"Results directory does not exist: {RESULTS_FOLDER}")

    extract_monthly_energy_consumption(RESULTS_FOLDER, MONTHLY_XLSX)


# ============================================================
# Stage 4: 50-year electricity cost calculation
# ============================================================

def monthly_cost_kwh(kwh, month, year, price_df):
    """Cost for one month (local currency), applying that year's tier prices strictly."""
    if pd.isna(kwh):
        return np.nan

    try:
        annual_prices = price_df.loc[year]
        p1 = annual_prices['first_tier']
        p2 = annual_prices['second_tier']
        p3 = annual_prices['third_tier']
    except KeyError:
        print(f"Warning: no price found for year {year}; using 0.")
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
    print("Stage 4: 50-year electricity cost calculation")
    print("=" * 60)

    if not os.path.exists(MONTHLY_XLSX):
        raise FileNotFoundError(f"Monthly electricity file not found: {MONTHLY_XLSX} "
                                f"(run Stage 3 first)")
    if not os.path.exists(PRICE_CSV_PATH):
        raise FileNotFoundError(f"Price file not found: {PRICE_CSV_PATH}")

    price_df = pd.read_csv(PRICE_CSV_PATH)
    price_df.set_index('Year', inplace=True)
    price_df.columns = ['first_tier', 'second_tier', 'third_tier']

    sheet_name = "Monthly Total Electricity (kWh)"
    df = pd.read_excel(MONTHLY_XLSX, sheet_name=sheet_name)
    cols_keep = ["Case"] + [m for m in MONTHS if m in df.columns]
    df = df[cols_keep].copy()

    df[["Scenario", "Period"]] = df["Case"].apply(lambda s: pd.Series(parse_scenario_and_period(s)))

    records = []
    monthly_costs_records = []

    for _, row in df.iterrows():
        scenario = row["Scenario"]
        period = row["Period"]
        years = PERIOD_YEAR_MAPPING.get(period, [])

        for year in years:
            annual_cost = 0
            monthly_costs = {'Case': row['Case'], 'Year': year}
            for m in MONTHS:
                if m in df.columns:
                    kwh = row[m]
                    cost = monthly_cost_kwh(kwh, m, year, price_df)
                    monthly_costs[m] = cost
                    if not pd.isna(cost):
                        annual_cost += cost

            monthly_costs['Annual Total Cost (CNY)'] = annual_cost
            monthly_costs_records.append(monthly_costs)
            records.append((scenario, year, annual_cost))

    annual_cost_df = pd.DataFrame(records, columns=["Scenario", "Year", "Annual Cost"])
    annual_cost_df["Annual Cost"] = annual_cost_df["Annual Cost"].round(2)

    all_years = list(range(2026, 2076))
    annual_actual_cost_table = (
        annual_cost_df.pivot(index="Year", columns="Scenario", values="Annual Cost")
        .reindex(all_years)
        .reset_index()
    )

    summary_total = (
        annual_cost_df.groupby("Scenario", as_index=False)["Annual Cost"]
        .sum()
        .rename(columns={"Annual Cost": "Total Cost (CNY)"})
    )
    summary_total["Total Cost (CNY)"] = summary_total["Total Cost (CNY)"].round(2)

    df_monthly_costs = pd.DataFrame(monthly_costs_records)
    df_monthly_costs = df_monthly_costs[['Case', 'Year'] + MONTHS + ['Annual Total Cost (CNY)']]

    with pd.ExcelWriter(COST_XLSX, engine="openpyxl") as writer:
        summary_total.to_excel(writer, sheet_name="Total Cost Summary", index=False)
        annual_actual_cost_table.to_excel(writer, sheet_name="Annual Cost (CNY)", index=False)
        df_monthly_costs.to_excel(writer, sheet_name="Monthly Cost by Year (CNY)", index=False)

    print("Cost calculation complete. Result file:", COST_XLSX)


# ============================================================
# Main orchestration
# ============================================================

def print_config_banner():
    print("Current template configuration")
    print(f"  IDF folder: {IDF_FOLDER}")
    print(f"  Results directory: {RESULTS_FOLDER}")
    print(f"  WARNING: BUILDING_AREA_M2 = {BUILDING_AREA_M2} m²")
    print(f"     If you changed IDF_FOLDER, confirm this area changed with it -- the script")
    print(f"     never validates it, and a wrong value silently corrupts every energy and")
    print(f"     carbon intensity result without raising an error.")
    print(f"  Climate periods: {list(WEATHER_FILES.keys())}")


def main():
    overall_start = time.time()
    print("EnergyPlus workflow: simulate -> annual summary -> monthly extraction -> cost")
    print("=" * 60)
    print_config_banner()
    print("=" * 60)

    stages = [
        ("Stage 1 EnergyPlus simulation", RUN_STAGE_1_SIMULATION, stage1_run_simulations),
        ("Stage 2 annual/50yr/carbon summary", RUN_STAGE_2_ANNUAL_SUMMARY, stage2_build_annual_summary),
        ("Stage 3 monthly net electricity", RUN_STAGE_3_MONTHLY, stage3_build_monthly_summary),
        ("Stage 4 50yr cost calculation", RUN_STAGE_4_COST, stage4_calculate_cost),
    ]

    stage_status = {}
    for name, enabled, func in stages:
        if not enabled:
            print(f"\nSkipping {name} (switch is off)")
            stage_status[name] = "Skipped"
            continue
        try:
            func()
            stage_status[name] = "Succeeded"
        except Exception as e:
            print(f"\n[X] {name} failed: {e}")
            traceback.print_exc()
            stage_status[name] = f"Failed: {e}"

    total_duration = time.time() - overall_start
    print("\n" + "=" * 60)
    print("Workflow finished")
    print("=" * 60)
    for name, status in stage_status.items():
        print(f"  {name}: {status}")
    print(f"Total time: {total_duration/60:.1f} min")


if __name__ == "__main__":
    main()
