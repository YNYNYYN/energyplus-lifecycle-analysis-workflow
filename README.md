[中文说明](README_CN.md) | **English**

# Future-Oriented Operational Energy, Carbon, and Cost Analysis Workflow for Vernacular Building Retrofits

This repository provides a Python workflow for the operational energy, operational carbon, and electricity-cost analyses used in:

> **Future-Oriented LCA and LCC Analysis for Retrofitting of Vernacular Buildings: A Case Study in Liuyang, China**

The study evaluates energy-efficiency retrofit strategies for a rammed-earth vernacular dwelling in Liuyang, China, under future dynamic conditions. The overall research framework considers climate change, grid decarbonisation, electricity-price changes, envelope insulation, heat-pump systems, and photovoltaic generation.

This English README documents `EnergyPlus_Workflow_Template_EN.py`. A Chinese edition of both the script and this documentation is also provided: `EnergyPlus_Workflow_Template_CN.py` and [README_CN.md](README_CN.md). The two scripts share identical calculation logic and produce identical numerical results; they differ only in the language of their comments, console output, Excel sheet/column names, and output filenames. Their Excel outputs are therefore not interchangeable — pick one edition and use it for the whole workflow, because Stage 4 reads Stage 3's workbook by sheet name and column name.

## Repository Scope

The script automates the EnergyPlus simulation and operational-stage analysis within the broader LCA–LCC framework. It runs four stages in sequence:

1. Batch EnergyPlus simulations for multiple IDF models and multiple climate periods;
2. Annual energy extraction, 50-year cumulative energy calculations, and dynamic operational-carbon calculations;
3. Monthly net-electricity extraction for models with or without on-site generation;
4. A 50-year electricity-cost calculation using annual electricity prices and a tiered tariff.

The script does **not** calculate the complete embodied-carbon or capital-cost components reported in the paper. Material-production impacts, retrofit material quantities, initial investment, maintenance, replacement, residual value, and other life-cycle inventory data must be recorded and calculated separately when reproducing the complete LCA–LCC framework.

### Important Modelling Assumptions

- Stage 2 extracts `Net Site Energy` from each `eplustbl.csv` file and applies the grid carbon-intensity factor to that entire energy value. The calculation therefore assumes that this energy can be represented by an electricity-grid factor. Confirm that this assumption is valid for the model; if gas or another fuel is consumed, the carbon calculation must be extended to treat each fuel separately.
- Stage 3 calculates net electricity as facility electricity consumption minus on-site electricity generation.
- Net electricity is not clamped to zero. If monthly generation exceeds consumption, Stage 4 treats the negative value as a negative cost at the first-tier price. The current script does not implement a separate feed-in tariff, export limit, or net-metering rule.
- The default carbon factors and tariff thresholds are specific to the study context in China and Hunan Province. They must be reviewed before applying the workflow elsewhere.

## Analysis Period

The default analysis period is **2026–2075**, represented by three climate periods:

| Climate period | Analysis years | Stage 2 label |
|---|---:|---|
| Present climate | 2026–2035 | `Current` |
| Mid-century climate | 2036–2065 | `2050` |
| End-century climate | 2066–2075 | `2080` |

The default 50-year cumulative energy value is calculated as:

```text
Present-climate simulation result × 10 years
+ Mid-century simulation result × 30 years
+ End-century simulation result × 10 years
```

`WEATHER_FILENAMES`, `PERIOD_YEAR_MAPPING`, and `PERIOD_LABEL_MAP` define the default weather files and period mappings. However, the Stage 2 labels (`Current`, `2050`, and `2080`), the 10/30/10-year weighting, and the 2026–2075 carbon-calculation range are also used explicitly inside `batch_extract_energy_data()` and `build_carbon_intensity_series()`. Changing the analysis horizon therefore requires corresponding code changes in those functions and in the Stage 4 output-year range; changing only the configuration dictionaries is not sufficient.

## Recommended Repository Structure

```text
energyplus-lifecycle-analysis-workflow/
├── EnergyPlus_Workflow_Template_EN.py
├── EnergyPlus_Workflow_Template_CN.py
├── README.md
├── README_CN.md
├── IDFs/
│   ├── Scenario_01.idf
│   ├── Scenario_02.idf
│   └── ...
├── CHN_HN_Changsha_present.epw
├── CHN_HN_Changsha_ssp245_2050.epw
├── CHN_HN_Changsha_ssp245_2080.epw
├── Predicted electricity price.csv
├── RESULTS/
└── LICENSE
```

When Stage 1 is enabled, the script creates `RESULTS/` if it does not already exist. If Stage 1 is disabled, the folder and the outputs required by the enabled post-processing stages must already exist.

## Requirements

### Software

- Python 3
- EnergyPlus 9.4
- The EnergyPlus IDD file matching the IDF version

The case-study models were created with:

- DesignBuilder 7.0.2.006
- EnergyPlus 9.4

IDF files may need to be upgraded or converted before they can be used with another EnergyPlus version.

### Python Packages

Install the required packages with:

```bash
pip install eppy pandas numpy openpyxl
```

## Input Files

### 1. EnergyPlus IDF Files

Place the IDF files for all retrofit scenarios in:

```text
IDFs/
```

The script uses each IDF filename, without the `.idf` extension, as the scenario name. It creates one result folder for every IDF–weather-file combination using:

```text
<scenario_name>_<YYYY-YYYY>
```

For example:

```text
GSHP_PV_2026-2035
GSHP_PV_2036-2065
GSHP_PV_2066-2075
```

The period must remain the final underscore-delimited `YYYY-YYYY` suffix because Stages 2 and 4 parse result-folder names with this convention. A scenario must have valid results for all three default periods to be included in the 50-year energy and carbon summaries.

Before running a simulation, the script creates a temporary copy of each IDF and sets `Run_Simulation_for_Weather_File_Run_Periods` to `Yes`.

### 2. Weather Files

Unless `WEATHER_DIR` is changed, place the three EPW files in the same directory as the Python script.

Set their filenames in `EnergyPlus_Workflow_Template_EN.py`:

```python
WEATHER_FILENAMES = {
    "2026-2035": "YOUR_PRESENT_WEATHER.epw",
    "2036-2065": "YOUR_MID_CENTURY_WEATHER.epw",
    "2066-2075": "YOUR_END_CENTURY_WEATHER.epw",
}
```

The original study used weather data representing the present climate, SSP2-4.5 mid-century climate, and SSP2-4.5 end-century climate for Changsha, Hunan.

Some weather files may be subject to third-party licensing or redistribution restrictions and may therefore need to be obtained separately by the user.

### 3. Electricity-Price File

The default electricity-price input is:

```text
Predicted electricity price.csv
```

It should cover every year from 2026 through 2075 and contain one column named `Year` followed by exactly three price columns:

```csv
Year,first_tier (CNY/kWh),second_tier (CNY/kWh),third_tier (CNY/kWh)
2026,0.00,0.00,0.00
2027,0.00,0.00,0.00
...
2075,0.00,0.00,0.00
```

Replace the example values with the annual tariff assumptions used in the study. Prices are interpreted as CNY/kWh.

The code requires the exact `Year` header. After setting it as the index, Stage 4 positionally renames the remaining three columns to `first_tier`, `second_tier`, and `third_tier`. Those three column headings may therefore be named however you like — the unit suffixes above are only labels — but the CSV must contain exactly three non-`Year` columns, in first-tier, second-tier, third-tier order. If a year is missing, the script prints a warning and assigns zero cost to that year.

### 4. Required EnergyPlus Outputs

Stage 2 recursively searches `RESULTS/` for filenames matching `*eplustbl*.csv`. It expects the tabular output to contain:

- the `Total Energy [kWh]` section and its `Net Site Energy` row; and
- an `Electricity [kWh]` end-use table for the lighting, equipment, heating, cooling, fan, and pump values.

Stage 3 requires each IDF to request monthly facility electricity:

```text
Output:Meter,
    Electricity:Facility,
    Monthly;
```

For scenarios with photovoltaic or other on-site generation, the script recognises either of these exact monthly CSV column names:

```text
ElectricityProduced:Facility [J](Monthly)
```

or:

```text
Whole Building:Facility Total Produced Electricity Energy [J](Monthly)
```

Monthly net electricity is calculated as:

```text
net electricity = facility electricity consumption − on-site generation
```

If neither generation column is found, on-site generation is treated as zero. The script also expects the `Date/Time` values in `eplusout.csv` to match the English month names from `January` through `December`.

## Configuration

Open `EnergyPlus_Workflow_Template_EN.py` and review its configuration section before running it.

### EnergyPlus Installation Directory

This is normally the only path that must be edited manually:

```python
ENERGYPLUS_DIR = Path(r"YOUR_ENERGYPLUS_INSTALL_DIR")
```

Typical locations include:

```text
Windows: C:\EnergyPlusV9-4-0
macOS:   /Applications/EnergyPlus-9-4-0
Linux:   /usr/local/EnergyPlus-9-4-0
```

The script calls the EnergyPlus command-line executable, not `EP-Launch.exe`. The latter is a GUI application and does not accept the command-line arguments used by the workflow.

### Building Floor Area

Set this value to the actual floor area represented by the IDF models:

```python
BUILDING_AREA_M2 = 149
```

The default value of **149 m²** corresponds to the case-study building. The script does not read or validate the floor area from the IDF. An incorrect value will produce incorrect energy- and carbon-intensity results without necessarily raising an error.

All IDFs processed in one run are assumed to represent the same floor area.

### Simulation Concurrency and Timeout

Set the maximum number of simultaneous EnergyPlus processes with:

```python
MAX_WORKERS = 16
```

Reduce this value on computers with limited processor or memory resources.

Each individual simulation has a default timeout of 3,600 seconds:

```python
SIM_TIMEOUT_SECONDS = 3600
```

### Grid Carbon-Intensity Pathway

The default operational grid carbon-intensity anchors are:

```python
CARBON_INTENSITY_TARGETS = {
    2025: 0.60,
    2030: 0.45,
    2035: 0.30,
}
```

The unit is:

```text
kg CO2-eq/kWh
```

The script uses linear interpolation between the anchors. From 2036 through 2075, it continues to use the 2035 value.

These parameters are region- and scenario-specific. Replace them with the appropriate pathway when applying the workflow to another region or electricity-grid scenario.

### Tiered Tariff

The default monthly consumption thresholds follow the Hunan case-study assumptions:

```python
TIER1_CAP_KWH = 200
TIER2_CAP_SPRING_AUTUMN = 350
TIER2_CAP_WINTER_SUMMER = 450
```

The seasonal month groups are:

```python
SPRING_AUTUMN_MONTHS = [
    "March", "April", "May",
    "September", "October", "November"
]

WINTER_SUMMER_MONTHS = [
    "January", "February", "June",
    "July", "August", "December"
]
```

For other regions, update both the month groupings and the tier thresholds to match the local tariff.

### Stage Switches

Each stage can be enabled or disabled independently:

```python
RUN_STAGE_1_SIMULATION = True
RUN_STAGE_2_ANNUAL_SUMMARY = True
RUN_STAGE_3_MONTHLY = True
RUN_STAGE_4_COST = True
```

For example, after the EnergyPlus simulations have finished successfully, Stage 1 can be disabled while the post-processing stages are rerun. Stage dependencies still apply:

- Stage 2 requires the simulation `eplustbl.csv` files;
- Stage 3 requires the simulation `eplusout.csv` files;
- Stage 4 requires `Monthly_Net_Electricity.xlsx`, normally produced by Stage 3.

## Running the Workflow

From the repository directory, run:

```bash
python EnergyPlus_Workflow_Template_EN.py
```

With all stages enabled, the workflow:

1. validates the configured EnergyPlus executable, IDD, weather files, and IDF directory;
2. identifies valid IDF files;
3. creates one task for every IDF–weather-file combination;
4. runs EnergyPlus tasks in parallel;
5. extracts annual and monthly results;
6. calculates 50-year operational energy and operational carbon;
7. calculates annual and cumulative electricity costs; and
8. writes all outputs under `RESULTS/`.

An exception in one top-level stage is reported in the console, after which the workflow attempts the next enabled stage. Individual simulation failures are recorded in the simulation report, but Stage 1 can still finish and allow later stages to process the successful simulation outputs.

## Outputs

### `Annual_Energy_Summary.xlsx`

This workbook contains:

- `EnergyPlus Results`
- `50yr Summary`
- `50yr Carbon Summary`
- `Annual Carbon Emissions`

It reports annual net site energy, energy intensity, interior lighting and equipment electricity, HVAC and non-HVAC energy intensity, 50-year cumulative energy, annual grid carbon intensity, annual operational-carbon emissions, and the 50-year operational-carbon summary.

If writing this workbook fails, Stage 2 attempts to save the per-case table as `Annual_Energy_Summary.csv`.

### `Monthly_Net_Electricity.xlsx`

This workbook contains:

- `Monthly Net Electricity (kWh)`
- `Annual Summary (kWh)`
- `Monthly Total Electricity (kWh)`

All three worksheets contain net-electricity values. The third worksheet retains the “Total Electricity” name for workflow continuity and is the worksheet read by Stage 4.

### `Electricity_Cost_50yr.xlsx`

This workbook contains:

- `Total Cost Summary`
- `Annual Cost (CNY)`
- `Monthly Cost by Year (CNY)`

It reports monthly, annual, and 50-year electricity costs using the configured annual prices and tiered-tariff rules.

### EnergyPlus Simulation Results

Each EnergyPlus run is stored in:

```text
RESULTS/<scenario_name>_<YYYY-YYYY>/
```

After a successful simulation, that folder also contains:

```text
simulation_info.txt
```

The batch-level report is written to:

```text
RESULTS/simulation_report.txt
```

The script checks for the principal EnergyPlus outputs `eplustbl.htm`, `eplusout.csv`, `eplusout.err`, and `eplusout.eso` and prints a warning if any are missing.

## Reproducibility Checklist

Before applying the workflow to another building, region, or study:

- confirm that the EnergyPlus and IDF versions match;
- enter the correct building floor area;
- prepare all three weather files;
- provide all required climate-period results for every retrofit scenario;
- ensure the electricity-price CSV covers the complete analysis period;
- verify the grid carbon-intensity pathway;
- verify the local tiered-tariff rules;
- ensure the IDFs request the EnergyPlus monthly outputs required by the script;
- confirm that applying a grid factor to total net site energy is valid for the model's fuel mix;
- define how exported electricity should be valued if monthly net use can be negative; and
- maintain separate, study-consistent embodied-carbon and non-energy LCC inputs.

This is a configurable research workflow. Its default constants include assumptions specific to the case study and should not be transferred to another building or region without verification.

## Citation

When using this repository, please cite:

```text
Nie, Y., et al. “Future-Oriented LCA and LCC Analysis for Retrofitting
of Vernacular Buildings: A Case Study in Liuyang, China.”
DOI: 10.1016/j.jobe.2026.116792
```

## Licence

This repository is intended for non-commercial research and educational use under:

```text
PolyForm Noncommercial License 1.0.0
```

Commercial use, commercial redistribution, or incorporation of the code into a commercial product requires prior written permission from the copyright holder.

## Contact

**Yao Nie**  
ynieh29@gmail.com

For reproducibility questions, technical issues, or suggestions, please use the repository's GitHub Issues page.

## Acknowledgements

This workflow uses:

- EnergyPlus
- Eppy
- pandas
- NumPy
- openpyxl

EnergyPlus and DesignBuilder are third-party software governed by their respective licences.
