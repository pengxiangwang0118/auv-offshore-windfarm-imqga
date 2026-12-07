# 浅滩海上风电场水下无人航行器多目标路径规划（IMQGA v5 严谨修订版）

本项目包含论文《基于改进多目标量子遗传算法的浅滩海上风电场水下无人航行器路径规划方法》的完整可复现实验代码、30 次配对统计数据、论文图表生成脚本、Word 论文自动构建脚本以及审稿修订与验证记录。

## 目录结构

```text
.
├── 00_Revised_Paper/                  # 最终修订版 Word 论文（运行 revise_paper_docx.py 生成）
├── 01_Paper_Figures/                  # 论文三张主图 PDF/PNG（运行 plot_windfarm_figures.py 可完整复现）
├── 02_Experiment_Data/                # 30 次配对实验原始与汇总数据（CSV 已同步，.npz/.xlsx 运行脚本生成）
│   ├── windfarm_summary_30runs.csv
│   ├── windfarm_results_30runs.csv
│   └── windfarm_pairwise_wilcoxon.csv
├── 03_Source_Code/                    # 零硬编码、全相对路径源码
│   ├── run_windfarm_benchmark.py      # 30 次配对基准与消融实验主程序（Seed 1000–1029, MaxNFEs=4000）
│   ├── plot_windfarm_figures.py       # 论文图 1–图 3 绘图脚本（600 dpi，图 2(b) Median+IQR，图 3 含均值菱形）
│   └── revise_paper_docx.py           # 数据驱动的论文 .docx 自动生成脚本
├── 04_Review_and_Changelog/           # 审稿修订清单与全链路验证记录
│   ├── v4_changelog_and_verification.md
│   └── v5_changelog_and_verification.md
├── requirements.txt
└── .gitignore
```

## 快速复现

```bash
pip install -r requirements.txt

# 1. 运行 30 次配对基准与消融实验（严格 4000 NFE 与零泄露校验，生成 02_Experiment_Data/）
python3 03_Source_Code/run_windfarm_benchmark.py

# 2. 生成论文图 1–图 3（PDF + 600 dpi PNG，输出至 01_Paper_Figures/）
python3 03_Source_Code/plot_windfarm_figures.py

# 3. 基于实验数据自动生成论文 Word 文档（需本地放置 03_Source_Code/manuscript_template.docx）
python3 03_Source_Code/revise_paper_docx.py
```

## v5 严谨版核心指标汇总（30 次独立配对运行，MaxNFEs = 4000，统一边界 [25, 975] m）

| 算法 | HV (Mean ± SD) | HV Median (IQR) | $\mathrm{HV}_{20}$ (Mean ± SD) | IGD (Mean ± SD) | 航程 $L$ (m) | 水阻能耗 $E_{\mathrm{drag}}$ (kJ) | 静态风险 $R$ | 低 HV 运行数 ($\mathrm{HV}<0.50$) | 南侧走廊数 |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| A* (单次) | — | — | — | — | 1231.27 | 31.34 | 0.3344 | — | — |
| NSGA-II (Deb 有界 SBX) | 0.6264 ± 0.1923 | 0.7252 (0.3035) | 0.5906 ± 0.1835 | 0.2591 ± 0.0992 | 1224.47 ± 9.69 | 26.02 ± 2.15 | 0.1669 ± 0.0216 | 10/30 | 4/30 |
| NSGA-II+Refine | 0.6369 ± 0.1966 | 0.7508 (0.2995) | 0.5966 ± 0.1800 | 0.2549 ± 0.1027 | 1224.24 ± 9.26 | 25.86 ± 2.23 | 0.1694 ± 0.0253 | 10/30 | 4/30 |
| MOPSO (含多项式变异与阻尼) | 0.4525 ± 0.2141 | 0.4583 (0.4564) | 0.4359 ± 0.2091 | 0.3809 ± 0.1111 | 1230.86 ± 19.75 | 27.46 ± 2.45 | 0.1680 ± 0.0298 | 20/30 | 11/30 |
| QGA-Base | 0.6314 ± 0.1114 | 0.6431 (0.1262) | 0.6069 ± 0.1116 | 0.2470 ± 0.0452 | 1225.99 ± 9.70 | 25.44 ± 1.05 | 0.1676 ± 0.0229 | 3/30 | 0/30 |
| IMQGA-v1 | 0.6592 ± 0.0902 | 0.6607 (0.1285) | 0.6386 ± 0.0915 | 0.2398 ± 0.0335 | 1222.84 ± 11.17 | 25.53 ± 1.30 | 0.1742 ± 0.0320 | 2/30 | 1/30 |
| IMQGA-v2 | 0.6537 ± 0.0907 | 0.6557 (0.1050) | 0.6308 ± 0.0878 | 0.2446 ± 0.0373 | 1220.36 ± 4.75 | 25.09 ± 0.68 | 0.1789 ± 0.0227 | 2/30 | 0/30 |
| **IMQGA** | **0.6943 ± 0.0764** | **0.6940 (0.1020)** | **0.6628 ± 0.0756** | **0.2089 ± 0.0338** | **1221.86 ± 6.35** | **24.76 ± 0.40** | **0.1709 ± 0.0221** | **0/30** | **0/30** |

## 说明

- 本仓库默认设为 **Private（私有）** 以保护未发表稿件。
- 所有源码、CSV 统计数据与审稿/修订文档均已同步至 GitHub；`.docx`、`.pdf`、`.png`、`.xlsx`、`.npz` 等二进制产物可直接运行上述脚本一键本地复现。
