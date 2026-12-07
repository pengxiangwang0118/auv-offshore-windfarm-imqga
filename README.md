# 浅滩海上风电场水下无人航行器多目标路径规划（IMQGA v5 极简严谨版）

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
│   ├── run_windfarm_benchmark.py      # 30 次配对基准与消融实验主程序（6 类多目标算法 + A*，Seed 1000–1029, MaxNFEs=4000）
│   ├── plot_windfarm_figures.py       # 论文图 1–图 3 绘图脚本（600 dpi，图 2(b) Median+IQR，图 3 五子图含均值菱形）
│   └── revise_paper_docx.py           # 数据驱动的论文 .docx 自动生成脚本（含 OMML 式 (5) 修复与复合下标斜体渲染）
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

## v5 极简严谨版（方案 A）核心指标汇总（30 次配对运行，MaxNFEs = 4000，统一边界 [25, 975] m）

| 算法 | HV (Mean ± SD) | HV Median (IQR) | IGD (Mean ± SD) | 航程 $L$ (m) | 水阻能耗 $E_{\mathrm{drag}}$ (kJ) | 静态风险 $R$ | 三指标 TOPSIS ($C_{\mathrm{ent}}$ / $C_{\mathrm{eq}}$) | 低 HV ($\mathrm{HV}<0.50$) | Holm $p_{\mathrm{HV}}^{\mathrm{adj}}$ / $p_{\mathrm{IGD}}^{\mathrm{adj}}$ |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| A* (单次) | — | — | — | 1231.27 | 31.34 | 0.3344 | 0.2045 / 0.1736 | — | — |
| NSGA-II (Deb 有界 SBX) | 0.6427 ± 0.1885 | 0.7371 (0.2986) | 0.2481 ± 0.1036 | 1224.47 ± 9.69 | 26.02 ± 2.15 | 0.1669 ± 0.0216 | 0.9240 / 0.9202 | 9/30 | 0.809 / 0.304 |
| NSGA-II+Refine | 0.6535 ± 0.1928 | 0.7624 (0.2939) | 0.2433 ± 0.1074 | 1224.24 ± 9.26 | 25.86 ± 2.23 | 0.1694 ± 0.0253 | 0.9404 / 0.9361 | 7/30 | 0.809 / 0.309 |
| MOPSO (15% 多项式变异 + 阻尼) | 0.5119 ± 0.2200 | 0.4877 (0.3726) | 0.3536 ± 0.1418 | 1234.86 ± 20.30 | 26.97 ± 2.52 | 0.1647 ± 0.0234 | 0.4786 / 0.5414 | 17/30 | **2.50e-6** / **7.82e-8** |
| QGA-Base | 0.6470 ± 0.1088 | 0.6592 (0.1217) | 0.2411 ± 0.0429 | 1225.99 ± 9.70 | 25.44 ± 1.05 | 0.1676 ± 0.0229 | — | 3/30 | **1.04e-3** / **3.45e-4** |
| IMQGA-noRefine | 0.6534 ± 0.1206 | 0.6792 (0.1372) | 0.2479 ± 0.0501 | 1223.78 ± 12.20 | 25.41 ± 1.10 | 0.1791 ± 0.0232 | — | 4/30 | **1.12e-8** / **1.14e-6** |
| **IMQGA** | **0.6885 ± 0.1165** | **0.7121 (0.1537)** | **0.2131 ± 0.0471** | **1223.94 ± 6.80** | **25.21 ± 1.12** | **0.1722 ± 0.0212** | **0.9777 / 0.9749** | **2/30** | — |

> 注：决策级三指标 TOPSIS 综合评价基于主对照 5 类算法的 5×3 均值决策矩阵（$L, E_{\mathrm{drag}}, R$ 均为成本型指标，极差归一化），客观熵权为 $w_L=0.3938, w_E=0.3078, w_R=0.2985$；两套权重（熵权与等权 $1/3$）下 5 类算法排序完全一致：`IMQGA > NSGA-II+Refine > NSGA-II > MOPSO > A*`。

## 说明

- 本仓库默认设为 **Private（私有）** 以保护未发表稿件。
- 所有源码、CSV 统计数据与审稿/修订文档均已同步至 GitHub；`.docx`、`.pdf`、`.png`、`.xlsx`、`.npz` 等二进制产物可直接运行上述脚本一键本地复现。
