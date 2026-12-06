# 浅滩海上风电场水下无人航行器多目标路径规划（IMQGA v4 严谨修订版）

本项目包含论文《基于改进多目标量子遗传算法的浅滩海上风电场水下无人航行器路径规划方法》的完整可复现实验代码、30 次配对统计数据、论文图表生成脚本、Word 论文自动构建脚本以及顶刊审稿审查与修订日志。

## 目录结构

```text
.
├── 00_Revised_Paper/                  # 最终修订版 Word 论文（本地压缩包内含 .docx）
├── 01_Paper_Figures/                  # 论文三张主图 PDF/PNG（运行 plot_windfarm_figures.py 可完整复现）
├── 02_Experiment_Data/                # 30 次配对实验原始与汇总数据（CSV 已同步，.npz/.xlsx 运行脚本生成）
│   ├── windfarm_summary_30runs.csv
│   ├── windfarm_results_30runs.csv
│   └── windfarm_pairwise_wilcoxon.csv
├── 03_Source_Code/                    # 零硬编码、全相对路径源码
│   ├── run_windfarm_benchmark.py      # 30 次配对基准与消融实验主程序（Seed 1000–1029, MaxNFEs=4000）
│   ├── plot_windfarm_figures.py       # 论文图 1–图 3 绘图脚本（600 dpi）
│   └── revise_paper_docx.py           # 数据驱动的论文 .docx 自动生成脚本
├── 04_Review_and_Changelog/           # 顶刊审稿报告、写作逻辑报告与 v4 修订校验记录
│   ├── audit_report.md
│   ├── writing_logic_audit_report.md
│   └── v4_changelog_and_verification.md
├── requirements.txt
└── .gitignore
```

## 快速复现

```bash
pip install -r requirements.txt

# 1. 运行 30 次配对基准与消融实验（严格 4000 NFE 校验，生成 02_Experiment_Data/）
python3 03_Source_Code/run_windfarm_benchmark.py

# 2. 生成论文图 1–图 3（PDF + 600 dpi PNG，输出至 01_Paper_Figures/）
python3 03_Source_Code/plot_windfarm_figures.py

# 3. 基于实验数据自动生成论文 Word 文档（需本地放置 03_Source_Code/manuscript_template.docx）
python3 03_Source_Code/revise_paper_docx.py
```

## v4 严谨版核心指标汇总（30 次独立配对运行，MaxNFEs = 4000）

| 算法 | HV (Mean ± SD) | HV20 (Mean ± SD) | IGD (Mean ± SD) | 航程 L (m) | 水阻能耗 E_drag (kJ) | 静态风险 R | 走廊陷落 (HV < 0.50) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| A* (单次) | — | — | — | 1231.27 | 31.34 | 0.3344 | — |
| NSGA-II (标准 Deb 有界 SBX) | 0.6381 ± 0.1578 | 0.6033 ± 0.1538 | 0.2293 ± 0.0758 | 1231.06 ± 14.92 | 25.70 ± 1.67 | 0.1633 ± 0.0261 | 6/30 |
| NSGA-II+Refine | 0.6485 ± 0.1591 | 0.6144 ± 0.1585 | 0.2203 ± 0.0766 | 1226.63 ± 16.26 | 25.54 ± 1.76 | 0.1710 ± 0.0218 | 6/30 |
| MOPSO (含速度阻尼) | 0.4623 ± 0.2347 | 0.4462 ± 0.2247 | 0.3706 ± 0.1659 | 1231.23 ± 25.34 | 27.61 ± 2.83 | 0.1685 ± 0.0214 | 18/30 |
| QGA-Base | 0.5740 ± 0.0756 | 0.5658 ± 0.0744 | 0.2367 ± 0.0386 | 1232.14 ± 12.59 | 25.44 ± 0.81 | 0.1706 ± 0.0369 | 4/30 |
| IMQGA-v1 | 0.6436 ± 0.0666 | 0.6143 ± 0.0624 | 0.1916 ± 0.0334 | 1233.04 ± 30.53 | 25.01 ± 0.70 | 0.1699 ± 0.0256 | 1/30 |
| IMQGA-v2 | 0.6556 ± 0.0631 | 0.6241 ± 0.0685 | 0.1948 ± 0.0336 | 1231.10 ± 8.68 | 25.24 ± 0.67 | 0.1566 ± 0.0239 | 1/30 |
| **IMQGA** | **0.7093 ± 0.0603** | **0.6771 ± 0.0652** | **0.1684 ± 0.0400** | **1227.08 ± 8.34** | **24.97 ± 0.55** | **0.1556 ± 0.0217** | **0/30** |

## 说明

- 本仓库默认设为 **Private（私有）** 以保护未发表稿件。
- 所有源码、CSV 统计数据与审稿/修订文档均已直接推送至 GitHub；`.docx`、`.pdf`、`.png`、`.xlsx`、`.npz` 等二进制产物完整收录于同步交付的本地压缩包中，亦可直接运行上述脚本一键本地复现。
