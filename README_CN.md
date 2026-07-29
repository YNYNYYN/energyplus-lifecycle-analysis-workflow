**中文** | [English](README.md)

# 乡土建筑改造的未来导向能耗、碳排放与成本分析工作流

本仓库提供一套 Python 工作流，用于支持以下研究中的运行能耗、运行碳排放和电费分析：

> **Future-Oriented LCA and LCC Analysis for Retrofitting of Vernacular Buildings: A Case Study in Liuyang, China**

该研究以中国浏阳一栋夯土乡土住宅为案例，在未来动态条件下评估不同节能改造策略。整体研究框架综合考虑未来气候变化、电网脱碳、电价变化、围护结构保温、热泵系统及光伏发电等因素。

本中文说明对应 `EnergyPlus_Workflow_Template_CN.py`。仓库同时提供英文版脚本与说明：`EnergyPlus_Workflow_Template_EN.py` 与 [README.md](README.md)。两个脚本计算逻辑完全一致、数值结果相同，仅注释、控制台输出、Excel 工作表名与列名、输出文件名的语言不同。因此两版产出的 Excel **不可混用**——请选定一个版本贯穿整个流程，因为阶段4 是按工作表名和列名读取阶段3 的产物的。

## 仓库内容与适用范围

本仓库中的脚本用于自动完成整体 LCA–LCC 研究框架中的 EnergyPlus 模拟和运行阶段分析。

工作流依次包含四个阶段：

1. 对多个 IDF 模型和多个气候时期进行 EnergyPlus 批量模拟；
2. 提取年度能耗，汇总 50 年累计能耗，并计算动态运行碳排放；
3. 提取月度净用电量，并兼容包含或不包含光伏发电的模型；
4. 根据逐年电价及阶梯电价规则计算 50 年电费。

本脚本不单独计算论文中的完整隐含碳和资本成本部分，例如材料生产阶段环境影响、改造材料用量、初始投资、维护、更换、残值及其他全生命周期清单数据。复现完整 LCA–LCC 框架时，应对这些部分另行记录和计算。

### 重要建模假设

- 阶段2 从每个 `eplustbl.csv` 中提取 `Net Site Energy`，并对该能耗**全量**施加电网碳排放因子。也就是说，该计算假定这部分能耗可以用电网排放因子表征。使用前请确认该假设对你的模型成立；若模型消耗燃气或其他非电燃料，碳排放计算必须扩展为按燃料分别处理。
- 阶段3 的净用电量定义为：建筑总用电量减去现场发电量。
- **净用电量不会被截断为 0。** 若某月发电量超过用电量，该月净值为负，阶段4 会按一档电价把它计为负电费。当前脚本没有实现独立的上网电价、上网限额或净计量（net metering）规则。
- 默认的碳排放因子与阶梯电价阈值均为本研究在中国湖南的情景专属参数，用于其他地区前必须逐项复核。

## 分析周期

默认分析周期为 **2026—2075 年**，并采用三个代表性气候时期：

| 气候时期 | 对应分析年份 | 阶段2 显示标签 |
|---|---:|---|
| 当前气候 | 2026—2035 | `Current` |
| 世纪中期气候 | 2036—2065 | `2050` |
| 世纪末气候 | 2066—2075 | `2080` |

50 年累计值按照以下方式计算：

```text
当前气候模拟结果 × 10 年
+ 世纪中期模拟结果 × 30 年
+ 世纪末模拟结果 × 10 年
```

`WEATHER_FILENAMES`、`PERIOD_YEAR_MAPPING` 和 `PERIOD_LABEL_MAP` 定义了默认的气象文件与时期映射。但请注意：阶段2 的标签（`Current`、`2050`、`2080`）、10/30/10 的年数加权、以及 2026—2075 的碳排放计算区间，同时**硬编码在 `batch_extract_energy_data()` 和 `build_carbon_intensity_series()` 函数内部**，阶段4 的输出年份区间同样如此。因此，修改分析周期时必须同步修改这些函数中的代码——**只改配置字典是不够的**，那样不会报错，但 50 年汇总结果会是错的。

## 推荐仓库结构

建议采用以下文件结构：

```text
energyplus-lifecycle-analysis-workflow/
├── EnergyPlus_Workflow_Template_CN.py
├── EnergyPlus_Workflow_Template_EN.py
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

启用阶段1 时，若 `RESULTS/` 文件夹不存在，脚本会自动创建。若关闭阶段1，则该文件夹以及所启用的后处理阶段所需的产物必须已经存在。

## 运行环境

### 软件要求

- Python 3
- EnergyPlus 9.4
- 与 IDF 版本匹配的 EnergyPlus IDD 文件

本研究中的案例模型使用以下软件建立：

- DesignBuilder 7.0.2.006
- EnergyPlus 9.4

使用其他版本的 EnergyPlus 时，可能需要先升级或转换 IDF 文件。

### Python 依赖包

使用以下命令安装依赖：

```bash
pip install eppy pandas numpy openpyxl
```

## 输入文件

### 1. EnergyPlus IDF 文件

将所有改造情景的 IDF 文件放入：

```text
IDFs/
```

脚本会将 IDF 文件名（去掉 `.idf` 扩展名）作为情景名称，并为每一个「IDF × 气象文件」组合创建一个结果文件夹：

```text
<情景名称>_<YYYY-YYYY>
```

例如：

```text
GSHP_PV_2026-2035
GSHP_PV_2036-2065
GSHP_PV_2066-2075
```

时期必须保持为以下划线分隔的、位于末尾的 `YYYY-YYYY` 后缀，因为阶段2 和阶段4 都按此约定解析结果文件夹名。每个情景必须包含三个默认时期的有效模拟结果，才能参与 50 年能耗与碳排放汇总计算。

运行模拟前，脚本会先创建每个 IDF 的临时副本，并把 `Run_Simulation_for_Weather_File_Run_Periods` 设为 `Yes`。

### 2. 气象文件

除非修改 `WEATHER_DIR`，三个 EPW 文件应与 Python 脚本放在同一目录。

在 `EnergyPlus_Workflow_Template_CN.py` 中修改：

```python
WEATHER_FILENAMES = {
    "2026-2035": "YOUR_PRESENT_WEATHER.epw",
    "2036-2065": "YOUR_MID_CENTURY_WEATHER.epw",
    "2066-2075": "YOUR_END_CENTURY_WEATHER.epw",
}
```

原研究采用了代表湖南长沙当前气候、SSP2-4.5 世纪中期气候和 SSP2-4.5 世纪末气候的气象数据。

部分气象文件可能受到第三方许可或再分发限制，因此可能需要由使用者自行获取。

### 3. 电价文件

默认的电价输入文件为：

```text
Predicted electricity price.csv
```

该文件应包含 2026—2075 年每一年的数据，并含一列名为 `Year` 的列，后接恰好三列电价：

```csv
Year,first_tier (CNY/kWh),second_tier (CNY/kWh),third_tier (CNY/kWh)
2026,0.00,0.00,0.00
2027,0.00,0.00,0.00
...
2075,0.00,0.00,0.00
```

请将示例数值替换为研究中采用的逐年电价假设。电价单位按 CNY/kWh 解释。

代码要求首列表头必须恰好是 `Year`。将其设为索引后，阶段4 会**按位置**把剩余三列重命名为 `first_tier`、`second_tier`、`third_tier`。因此后三列的表头可以自行命名（上面的单位后缀只是标注），但 CSV 必须恰好含三列非 `Year` 列，且顺序必须是一档、二档、三档。若某一年缺失，脚本会打印警告并把该年电费记为 0。

### 4. EnergyPlus 输出要求

阶段2 会在 `RESULTS/` 下递归搜索文件名匹配 `*eplustbl*.csv` 的文件，并要求该表格输出包含：

- `Total Energy [kWh]` 段落及其中的 `Net Site Energy` 行；以及
- `Electricity [kWh]` 末端用能表，用于提取照明、设备、供暖、供冷、风机和水泵数值。

阶段3 要求每个 IDF 请求月度建筑总用电量：

```text
Output:Meter,
    Electricity:Facility,
    Monthly;
```

对于包含光伏或其他现场发电系统的情景，脚本可以识别以下任一 EnergyPlus 月度输出列名：

```text
ElectricityProduced:Facility [J](Monthly)
```

或：

```text
Whole Building:Facility Total Produced Electricity Energy [J](Monthly)
```

月度净用电量按照以下方式计算：

```text
净用电量 = 建筑总用电量 − 现场发电量
```

如果两个发电列都未检测到，脚本将现场发电量视为 0。此外，脚本要求 `eplusout.csv` 中的 `Date/Time` 取值为英文月份名 `January` 至 `December`。

## 参数配置

运行前，请打开 `EnergyPlus_Workflow_Template_CN.py` 并检查配置区域。

### EnergyPlus 安装目录

通常只需要手动修改这一项路径：

```python
ENERGYPLUS_DIR = Path(r"YOUR_ENERGYPLUS_INSTALL_DIR")
```

常见安装位置包括：

```text
Windows: C:\EnergyPlusV9-4-0
macOS:   /Applications/EnergyPlus-9-4-0
Linux:   /usr/local/EnergyPlus-9-4-0
```

脚本调用的是 EnergyPlus 命令行可执行程序，不能使用 `EP-Launch.exe`。后者是图形界面程序，不接受本工作流所用的命令行参数。

### 建筑面积

将其设置为 IDF 模型所代表的实际建筑面积：

```python
BUILDING_AREA_M2 = 149
```

默认值 **149 m²** 对应本研究案例建筑。脚本不会从 IDF 中自动读取或校验建筑面积。若该数值填写错误，能耗强度和碳排放强度将随之计算错误，但程序未必会报错。

同一次运行中处理的所有 IDF 都被假定代表同一建筑面积。

### 并行数量与超时

设置同时运行的 EnergyPlus 进程数：

```python
MAX_WORKERS = 16
```

如果计算机内存或处理器性能有限，应适当调低该数值。

每个单独模拟的默认超时为 3600 秒：

```python
SIM_TIMEOUT_SECONDS = 3600
```

### 电网碳排放因子路径

默认运行阶段电网碳排放因子锚点为：

```python
CARBON_INTENSITY_TARGETS = {
    2025: 0.60,
    2030: 0.45,
    2035: 0.30,
}
```

单位为：

```text
kg CO2-eq/kWh
```

锚点之间采用线性插值。2036 年至 2075 年继续沿用 2035 年的数值。

这些参数具有地区性和情景性。将工作流用于其他地区或其他电网脱碳路径时，应替换为相应参数。

### 阶梯电价规则

默认阶梯电量上限对应湖南案例中的设定：

```python
TIER1_CAP_KWH = 200
TIER2_CAP_SPRING_AUTUMN = 350
TIER2_CAP_WINTER_SUMMER = 450
```

月份分组如下：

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

用于其他地区时，应根据当地电价制度修改月份分组和阶梯阈值。

### 阶段开关

各阶段可以独立启用或关闭：

```python
RUN_STAGE_1_SIMULATION = True
RUN_STAGE_2_ANNUAL_SUMMARY = True
RUN_STAGE_3_MONTHLY = True
RUN_STAGE_4_COST = True
```

例如，已经完成 EnergyPlus 模拟后，可以关闭阶段 1，仅重新运行后处理阶段。但阶段之间的依赖关系依然成立：

- 阶段2 需要模拟产生的 `eplustbl.csv` 文件；
- 阶段3 需要模拟产生的 `eplusout.csv` 文件；
- 阶段4 需要 `月度净用电量对比.xlsx`，该文件通常由阶段3 生成。

## 运行方法

在仓库目录下运行：

```bash
python EnergyPlus_Workflow_Template_CN.py
```

在全部阶段启用的情况下，工作流会依次执行：

1. 校验配置的 EnergyPlus 可执行文件、IDD 文件、气象文件和 IDF 目录；
2. 识别有效 IDF 文件；
3. 为每一个「IDF × 气象文件」组合创建模拟任务；
4. 并行运行 EnergyPlus 任务；
5. 提取年度和月度结果；
6. 计算 50 年运行能耗和运行碳排放；
7. 计算逐年及累计电费；
8. 将全部结果保存至 `RESULTS/`。

某个顶层阶段抛出异常时，程序会在控制台报告错误，然后尝试执行下一个已启用阶段。单个模拟失败会被记录在模拟报告中，但阶段1 仍可正常结束，使后续阶段能够处理那些成功的模拟结果。

## 输出文件

### `年度能耗汇总.xlsx`

包含以下工作表：

- `EnergyPlus Results`
- `50yr Summary`
- `50yr Carbon Summary`
- `Annual Carbon Emissions`

该文件包括年度净场地能耗、能耗强度、室内照明与设备用电、HVAC 与非 HVAC 能耗强度、50 年累计能耗、逐年电网碳排放因子、逐年运行碳排放和 50 年运行碳排放汇总。

若该工作簿写入失败，阶段2 会尝试把逐情景数据表另存为 `年度能耗汇总.csv`。

### `月度净用电量对比.xlsx`

包含以下工作表：

- `月度净电力(kWh)`
- `年度汇总(kWh)`
- `月度总用电量(kWh)`

三个工作表记录的都是净用电量数值。第三个工作表沿用「总用电量」这一名称是为了保持流程连贯，它也是**阶段4 实际读取的工作表**。

### `50年电费.xlsx`

包含以下工作表：

- `总电费汇总`
- `年度实际电费(元)`
- `每年月度电费(元)`

该文件根据设定的逐年电价和阶梯电价规则，汇总月度、年度及 50 年电费。

### EnergyPlus 模拟结果文件夹

每次 EnergyPlus 模拟结果保存在独立文件夹中：

```text
RESULTS/<情景名称>_<YYYY-YYYY>/
```

模拟成功后，该文件夹内还会包含：

```text
simulation_info.txt
```

批次级别的汇总报告则写在：

```text
RESULTS/simulation_report.txt
```

脚本会检查 EnergyPlus 的主要输出文件 `eplustbl.htm`、`eplusout.csv`、`eplusout.err` 和 `eplusout.eso`，缺失时打印警告。

## 可复现性注意事项

将该工作流用于其他建筑、地区或研究前，应逐项确认：

- EnergyPlus 版本与 IDF 版本一致；
- 建筑面积填写正确；
- 三个时期的气象文件均已准备；
- 每个改造情景均包含所有要求时期的模拟结果；
- 电价 CSV 覆盖全部分析年份；
- 电网碳排放因子路径符合研究情景；
- 阶梯电价规则符合当地制度；
- IDF 已请求脚本所需的 EnergyPlus 月度输出；
- 对该模型的燃料构成而言，把电网因子施加于净场地能耗总量是成立的；
- 若月度净用电量可能为负，已明确规定上网电量如何计价；
- 隐含碳及非能源类 LCC 输入与相关研究保持一致。

该脚本是一套可配置的研究工作流。默认常量包含案例研究专属假设，不能在未经核验的情况下直接用于其他地区或建筑。

## 引用方式

使用本仓库时，请引用对应论文：

```text
Nie, Y., et al. “Future-Oriented LCA and LCC Analysis for Retrofitting
of Vernacular Buildings: A Case Study in Liuyang, China.”
DOI: 10.1016/j.jobe.2026.116792
```

## 许可证

本仓库仅供非商业科研和教育用途使用：

```text
PolyForm Noncommercial License 1.0.0
```

商业使用、商业再分发或将本代码纳入商业产品，均需事先取得版权所有者的书面许可。

## 联系方式

**Yao Nie**  
ynieh29@gmail.com

如有复现问题、技术问题或改进建议，可通过本仓库的 GitHub Issues 页面提交。

## 致谢

本工作流使用了以下软件和 Python 包：

- EnergyPlus
- Eppy
- pandas
- NumPy
- openpyxl

EnergyPlus 和 DesignBuilder 均为第三方软件，其使用受各自许可证约束。
