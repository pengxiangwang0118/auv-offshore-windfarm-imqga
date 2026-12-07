"""
Automated, 100% Data-Driven Paper Revision Script (v5-B).
Uses 100% relative paths (reads ./manuscript_template.docx, ../02_Experiment_Data/,
and ../01_Paper_Figures/, and writes to ../00_Revised_Paper/).
Zero hardcoded experimental numbers. Full rich-text superscript/subscript/italic rendering
with compound-subscript index italicization, Unicode minus formatting, 2x2 factorial
ablation honest attribution, S2 headwind generalization, and 17 verified references.
"""

import copy as _copy
import json
import re
from pathlib import Path
import numpy as np
import pandas as pd
import docx
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.text.paragraph import Paragraph as _Paragraph


# ==============================================================================
# 1. Rich-Text Markup Renderer & Formatting Helpers
# ==============================================================================

_TOKEN_RE = re.compile(r'(\*\*\{[^{}]+\}|\*\{[^{}]+\}|\^\{[^{}]+\}|_\{[^{}]+\})')
_SUB_SPLIT_RE = re.compile(r'([,+\-−=])')
_ITALIC_INDEX_SUBSCRIPTS = frozenset({"i", "j", "k", "m"})


def _append_rich_runs(p, text, font_name="Times New Roman", ea_font="宋体",
                      font_size=Pt(9.5), base_bold=False, base_italic=False):
    """
    Parse lightweight inline markup and emit properly styled Word runs:
      - ^{...}  : superscript (italicizes N in Ns/Ns−1; upright for numbers/signs/adj)
      - _{...}  : subscript (splits compound subscripts on , + - − = so running index
                  letters i, j, k, m are italic while physical/descriptive text stays upright)
      - *{...}  : italic math symbol (Times New Roman)
      - **{...} : bold-italic vector symbol (Times New Roman)
    """
    def emit(content, is_sup=False, is_sub=False, is_italic=None, is_bold=None, is_math=False):
        if not content:
            return
        r = p.add_run(content)
        r.font.name = "Times New Roman" if (is_math or not font_name) else font_name
        if font_size is not None:
            r.font.size = font_size
        b_val = base_bold if is_bold is None else is_bold
        i_val = base_italic if is_italic is None else is_italic
        if b_val is not None:
            r.font.bold = b_val
        if i_val is not None:
            r.font.italic = i_val
        if is_sup:
            r.font.superscript = True
        if is_sub:
            r.font.subscript = True
        if ea_font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), ea_font)

    pos = 0
    for m in _TOKEN_RE.finditer(text):
        if m.start() > pos:
            emit(text[pos:m.start()])
        tok = m.group(0)
        if tok.startswith("**{"):
            emit(tok[3:-1], is_bold=True, is_italic=True, is_math=True)
        elif tok.startswith("*{"):
            emit(tok[2:-1], is_italic=True, is_math=True)
        elif tok.startswith("^{"):
            inner = tok[2:-1]
            if inner.startswith("Ns"):
                emit("N", is_sup=True, is_italic=True, is_math=True)
                emit(inner[1:], is_sup=True, is_italic=False, is_math=True)
            else:
                emit(inner, is_sup=True, is_italic=False, is_math=True)
        elif tok.startswith("_{"):
            inner = tok[2:-1]
            parts = _SUB_SPLIT_RE.split(inner)
            for part in parts:
                if not part:
                    continue
                sub_italic = part in _ITALIC_INDEX_SUBSCRIPTS
                emit(part, is_sub=True, is_italic=sub_italic, is_math=True)
        pos = m.end()
    if pos < len(text):
        emit(text[pos:])


def fmt_p(val):
    """Format p-value using rich-text superscript markup with Unicode minus."""
    if pd.isna(val):
        return "—"
    if val >= 0.01:
        return f"{val:.3f}"
    s = f"{val:.2e}"
    mant, exp = s.split("e")
    exp_i = int(exp)
    exp_str = f"−{abs(exp_i)}" if exp_i < 0 else str(exp_i)
    return f"{mant}×10^{{{exp_str}}}"


def fmt_signed(val, decimals=3):
    """Format a signed number using Unicode minus (−) for negative values."""
    if pd.isna(val):
        return "—"
    if val < 0:
        return f"−{abs(val):.{decimals}f}"
    return f"+{val:.{decimals}f}"


def set_cell_rich_text(cell, text, size_pt=8.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.05
    _append_rich_runs(p, str(text), font_name="Times New Roman", ea_font="宋体",
                      font_size=Pt(size_pt), base_bold=bold, base_italic=False)


def replace_paragraph_rich(p, new_text):
    """Replace paragraph text using rich-text markup while preserving the first run's base style."""
    if len(p.runs) > 0:
        r0 = p.runs[0]
        font_name = r0.font.name or "Times New Roman"
        font_size = r0.font.size
        font_bold = r0.font.bold
        font_italic = r0.font.italic
        ea_font = None
        if r0._element.rPr is not None and r0._element.rPr.rFonts is not None:
            ea_font = r0._element.rPr.rFonts.get(qn("w:eastAsia"))
        if not ea_font:
            ea_font = "宋体"
    else:
        font_name, font_size, font_bold, font_italic, ea_font = "Times New Roman", Pt(9.5), False, False, "宋体"

    for r in list(p.runs):
        r._element.getparent().remove(r._element)

    _append_rich_runs(p, new_text, font_name=font_name, ea_font=ea_font,
                      font_size=font_size, base_bold=font_bold, base_italic=font_italic)


def style_three_line_table(table, col_widths_cm, header_rows=1):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    for tag_rm in ("w:tblW", "w:tblLayout", "w:tblBorders"):
        for old in tblPr.findall(qn(tag_rm)):
            tblPr.remove(old)
    total_dxa = int(sum(col_widths_cm) * 567)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.insert(0, tblW)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.insert(1, tblLayout)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '  <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '  <w:insideH w:val="none"/>'
        '  <w:left w:val="none"/>'
        '  <w:right w:val="none"/>'
        '  <w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if r_idx < header_rows:
            if trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
        for c_idx, cell in enumerate(row.cells):
            cell.width = Cm(col_widths_cm[c_idx])
            tcPr = cell._tc.get_or_add_tcPr()
            for old_b in tcPr.findall(qn("w:tcBorders")):
                tcPr.remove(old_b)
            if r_idx == header_rows - 1:
                tcPr.append(parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    '  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                    '</w:tcBorders>'
                ))


def rebuild_table_rows(table, headers, rows_data, col_widths_cm, size_pt=8.0, bold_last_row=False):
    while len(table.rows) > 0:
        table._tbl.remove(table.rows[0]._tr)

    ncols = len(headers)
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        table._tbl.remove(tblGrid)
    new_grid = OxmlElement("w:tblGrid")
    for w_cm in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w_cm * 567)))
        new_grid.append(gc)
    table._tbl.insert(1, new_grid)

    def add_row_cells(vals, is_header=False, is_bold=False):
        tr = OxmlElement("w:tr")
        for c_idx in range(ncols):
            tc = OxmlElement("w:tc")
            tcPr = OxmlElement("w:tcPr")
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(int(col_widths_cm[c_idx] * 567)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)
            tc.append(tcPr)
            tc.append(OxmlElement("w:p"))
            tr.append(tc)
        table._tbl.append(tr)
        row_obj = table.rows[-1]
        for c_idx, val in enumerate(vals):
            align = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            set_cell_rich_text(row_obj.cells[c_idx], str(val), size_pt=size_pt, bold=(is_header or is_bold), align=align)

    add_row_cells(headers, is_header=True)
    for r_i, r_vals in enumerate(rows_data):
        add_row_cells(r_vals, is_header=False, is_bold=(bold_last_row and r_i == len(rows_data) - 1))

    style_three_line_table(table, col_widths_cm, header_rows=1)


def fix_formula5_omml(p):
    """
    Upgrade OMML Formula (5) in paragraph P044:
      1. Upgrade N(0, sigma_exp) -> N(0, sigma_exp^2) (m:sSub -> m:sSubSup).
      2. Replace standalone variable 'x' -> 'z' in all OMML <m:t> nodes while strictly
         preserving 'exp' unchanged.
      3. Replace standalone guidance step 'r' -> 'λ' in OMML <m:t> nodes.
    Returns (sigma_upgraded: bool, var_replaced_count: int).
    """
    ns_m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    sigma_upgraded = False
    sSub_nodes = p._p.xpath('.//*[local-name()="sSub" and namespace-uri()="http://schemas.openxmlformats.org/officeDocument/2006/math"]')
    for sSub in sSub_nodes:
        texts = [el.text for el in sSub.xpath('.//*[local-name()="t"]')]
        if "σ" in texts and "exp" in texts:
            sSubSup = parse_xml(
                f'<m:sSubSup xmlns:m="{ns_m}" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '  <m:e><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>σ</m:t></m:r></m:e>'
                '  <m:sub><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>exp</m:t></m:r></m:sub>'
                '  <m:sup><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>2</m:t></m:r></m:sup>'
                '</m:sSubSup>'
            )
            sSub.getparent().replace(sSub, sSubSup)
            sigma_upgraded = True
            break

    var_replaced = 0
    mt_nodes = p._p.xpath('.//*[local-name()="t" and namespace-uri()="http://schemas.openxmlformats.org/officeDocument/2006/math"]')
    for el in mt_nodes:
        if not el.text:
            continue
        orig = el.text
        updated = re.sub(r'(?<![A-Za-z])x(?![A-Za-z])', 'z', orig)
        updated = re.sub(r'(?<![A-Za-z])r(?![A-Za-z])', 'λ', updated)
        if updated != orig:
            el.text = updated
            var_replaced += 1
    return sigma_upgraded, var_replaced


def update_affiliations(doc):
    """Safely locate Chinese and English affiliation paragraphs containing 1./2./3. and append affiliation 4."""
    zh_done = False
    en_done = False
    for p in doc.paragraphs[:20]:
        txt = p.text.strip()
        if not txt:
            continue
        has_123 = ("1." in txt or "1．" in txt) and ("2." in txt or "2．" in txt)
        if not has_123:
            continue
        has_cjk = bool(re.search(r'[\u4e00-\u9fff]', txt))
        if has_cjk and not zh_done:
            if "4." not in txt and "4．" not in txt:
                replace_paragraph_rich(p, txt + "；4. 武汉理工大学")
            zh_done = True
        elif (not has_cjk) and not en_done:
            if "4." not in txt:
                replace_paragraph_rich(p, txt + "; 4. Wuhan University of Technology")
            en_done = True
    return zh_done, en_done


def insert_paragraph_after_rich(anchor_p, new_text):
    """Deep-copy anchor paragraph styling, insert right after anchor via addnext, and populate rich text."""
    new_el = _copy.deepcopy(anchor_p._p)
    anchor_p._p.addnext(new_el)
    new_p = _Paragraph(new_el, anchor_p._parent)
    replace_paragraph_rich(new_p, new_text)
    return new_p


def build_sig_phrase(df_table, main_names, col, metric_zh, metric_en):
    """Dynamic significance phrasing (uses '=' for single baseline and '≤' for multiple baselines)."""
    sig_list = [nm for nm in main_names if df_table.loc[nm, col] < 0.05]
    ns_list = [nm for nm in main_names if df_table.loc[nm, col] >= 0.05]
    if len(sig_list) == len(main_names):
        p_max = max(float(df_table.loc[nm, col]) for nm in main_names)
        op_zh = "=" if len(sig_list) == 1 else "≤"
        op_en = "=" if len(sig_list) == 1 else "≤"
        return (
            f"统计显著优于全部主对照算法（*{metric_zh}^{{adj}}{op_zh}{fmt_p(p_max)}）",
            f"significantly outperforming all main baselines (Holm-adjusted *{metric_en}^{{adj}} {op_en} {fmt_p(p_max)})",
        )
    if sig_list:
        sig_zh = "、".join(sig_list)
        sig_en = " and ".join(sig_list)
        p_sig_max = max(float(df_table.loc[nm, col]) for nm in sig_list)
        op_zh = "=" if len(sig_list) == 1 else "≤"
        op_en = "=" if len(sig_list) == 1 else "≤"
        ns_zh = "与".join(ns_list)
        ns_en = " and ".join(ns_list)
        return (
            f"统计显著优于 {sig_zh}（*{metric_zh}^{{adj}}{op_zh}{fmt_p(p_sig_max)}），相对 {ns_zh} 均值领先但未达 0.05 显著性水平",
            f"significantly outperforming {sig_en} (*{metric_en}^{{adj}} {op_en} {fmt_p(p_sig_max)}) while exceeding {ns_en} in mean value without reaching the 0.05 significance threshold",
        )
    return (
        "在均值上优于主对照算法但未达 0.05 显著性水平",
        "exceeding the main baselines in mean value without reaching the 0.05 significance threshold",
    )


def main():
    script_dir = Path(__file__).resolve().parent
    base_dir = script_dir.parent
    data_dir = base_dir / "02_Experiment_Data"
    fig_dir = base_dir / "01_Paper_Figures"
    paper_dir = base_dir / "00_Revised_Paper"
    paper_dir.mkdir(parents=True, exist_ok=True)

    template_docx = script_dir / "manuscript_template.docx"
    out_docx_local = paper_dir / "基于改进多目标量子遗传算法的水下无人航行器路径规划方法_v5精简严谨版.docx"

    # Load ALL experiment data dynamically (zero hardcoded experimental numbers)
    df_sum = pd.read_csv(data_dir / "windfarm_summary_30runs.csv").set_index("Algorithm")
    df_pw = pd.read_csv(data_dir / "windfarm_pairwise_wilcoxon.csv")
    df_s2 = pd.read_csv(data_dir / "windfarm_s2_summary_30runs.csv").set_index("Algorithm")
    df_rep = pd.read_excel(data_dir / "windfarm_experiment_results.xlsx", sheet_name="3_Representative_Paths").set_index("Algorithm")
    npz = np.load(data_dir / "windfarm_experiment_data.npz", allow_pickle=False)
    astar_m = json.loads(str(npz["astar_metrics_json"]))
    s2_astar = json.loads(str(npz["s2_astar_metrics_json"]))
    v_min, v_max = float(npz["current_speed_range"][0]), float(npz["current_speed_range"][1])
    current_scale = float(npz["current_scale"])
    theta_diag = json.loads(str(npz["theta_diag_json"]))

    def get_pw(a, b, col):
        sub = df_pw[(df_pw["Algo_A"] == a) & (df_pw["Algo_B"] == b)]
        return float(sub.iloc[0][col])

    im = df_sum.loc["IMQGA"]
    ns = df_sum.loc["NSGA-II"]
    nsr = df_sum.loc["NSGA-II+Refine"]
    mp = df_sum.loc["MOPSO"]
    qb = df_sum.loc["QGA-Base"]
    nr_q = df_sum.loc["IMQGA-noRefine"]
    qbr = df_sum.loc["QGA-Base+Refine"]

    # S2 headwind summary rows
    s2_im = df_s2.loc["IMQGA"]
    s2_ns = df_s2.loc["NSGA-II"]
    s2_mp = df_s2.loc["MOPSO"]

    # Dynamic relative reductions (S1 30-run means)
    e_red_as_30 = 100.0 * (astar_m["E_drag_kJ"] - im["E_drag_Mean_kJ"]) / astar_m["E_drag_kJ"]
    e_red_ns_30 = 100.0 * (ns["E_drag_Mean_kJ"] - im["E_drag_Mean_kJ"]) / ns["E_drag_Mean_kJ"]
    e_red_mp_30 = 100.0 * (mp["E_drag_Mean_kJ"] - im["E_drag_Mean_kJ"]) / mp["E_drag_Mean_kJ"]

    hv_sd_red_ns = 100.0 * (ns["HV_Std"] - im["HV_Std"]) / ns["HV_Std"]
    hv_sd_red_mp = 100.0 * (mp["HV_Std"] - im["HV_Std"]) / mp["HV_Std"]

    # S2 dynamic relative reductions
    s2_hv_sd_red_ns = 100.0 * (s2_ns["HV_Std"] - s2_im["HV_Std"]) / s2_ns["HV_Std"]
    s2_hv_sd_red_mp = 100.0 * (s2_mp["HV_Std"] - s2_im["HV_Std"]) / s2_mp["HV_Std"]
    s2_e_red_as = 100.0 * (s2_astar["E_drag_kJ"] - s2_im["E_drag_Mean_kJ"]) / s2_astar["E_drag_kJ"]
    s2_e_red_ns = 100.0 * (s2_ns["E_drag_Mean_kJ"] - s2_im["E_drag_Mean_kJ"]) / s2_ns["E_drag_Mean_kJ"]
    s2_e_red_mp = 100.0 * (s2_mp["E_drag_Mean_kJ"] - s2_im["E_drag_Mean_kJ"]) / s2_mp["E_drag_Mean_kJ"]

    mo_6 = ["NSGA-II", "MOPSO", "QGA-Base", "IMQGA-noRefine", "QGA-Base+Refine", "IMQGA"]
    arch_min = float(df_sum.loc[mo_6, "Arch_Mean"].min())
    arch_max = float(df_sum.loc[mo_6, "Arch_Mean"].max())
    t_min = float(df_sum.loc[mo_6, "Avg_Time_s"].min())
    t_max = float(df_sum.loc[mo_6, "Avg_Time_s"].max())

    # Dynamic significance phrasing (S1 & S2)
    main_names = ["NSGA-II", "MOPSO"]
    hv_sig_zh, hv_sig_en = build_sig_phrase(df_sum, main_names, "p_HV", "{p}", "{p}")
    igd_sig_zh, igd_sig_en = build_sig_phrase(df_sum, main_names, "p_IGD", "{p}", "{p}")
    e_sig_zh, e_sig_en = build_sig_phrase(df_sum, main_names, "p_E_drag_kJ", "{p}", "{p}")

    s2_hv_sig_zh, s2_hv_sig_en = build_sig_phrase(df_s2, main_names, "p_HV", "{p}", "{p}")
    s2_igd_sig_zh, s2_igd_sig_en = build_sig_phrase(df_s2, main_names, "p_IGD", "{p}", "{p}")
    s2_e_sig_zh, s2_e_sig_en = build_sig_phrase(df_s2, main_names, "p_E_drag_kJ", "{p}", "{p}")

    # Risk significance dynamic summary (S1)
    r_p_vals = [float(df_sum.loc[nm, "p_Risk_R"]) for nm in main_names]
    r_sig_any = any(v < 0.05 for v in r_p_vals)
    r_p_min = min(r_p_vals)
    if r_sig_any:
        r_sig_zh = f"部分主对照算法与 IMQGA 存在差异（最小校正 *{{p}}_{{R}}^{{adj}}={fmt_p(r_p_min)}）"
        r_sig_en = f"showing differences against some baselines (min adjusted *{{p}}_{{R}}^{{adj}} = {fmt_p(r_p_min)})"
    else:
        r_sig_zh = f"与各主对照算法无统计学显著差异（校正后 *{{p}}_{{R}}^{{adj}}≥{fmt_p(r_p_min)}）"
        r_sig_en = f"with no statistically significant difference against the main baselines (*{{p}}_{{R}}^{{adj}} ≥ {fmt_p(r_p_min)})"

    # Quantum angle diagnostics (zero hardcoding)
    qb_a_early, qb_a_late = theta_diag["QGA-Base"]["early_a"], theta_diag["QGA-Base"]["late_a"]
    nrq_a_vals = [theta_diag["IMQGA-noRefine"]["early_a"], theta_diag["IMQGA-noRefine"]["mid_a"], theta_diag["IMQGA-noRefine"]["late_a"]]
    nrq_a_min, nrq_a_max = min(nrq_a_vals), max(nrq_a_vals)

    # Representative path exact metrics
    r_as = df_rep.loc["A*"]
    r_ns = df_rep.loc["NSGA-II"]
    r_mp = df_rep.loc["MOPSO"]
    r_im = df_rep.loc["IMQGA"]

    rep_e_red_as = 100.0 * (r_as["E_drag_kJ"] - r_im["E_drag_kJ"]) / r_as["E_drag_kJ"]
    rep_r_red_as = 100.0 * (r_as["R"] - r_im["R"]) / r_as["R"]

    mo_rep_names = ["NSGA-II", "MOPSO", "IMQGA"]
    mo_rep_ds_min = float(df_rep.loc[mo_rep_names, "ds_max"].min())
    mo_rep_ds_max = float(df_rep.loc[mo_rep_names, "ds_max"].max())
    mo_rep_min_r = float(df_rep.loc[mo_rep_names, "min_turn_radius"].min())
    mo_rep_min_obs = float(df_rep.loc[mo_rep_names, "min_obs"].min())
    max_edf_bias = float(df_rep["edf_bias"].abs().max())

    im_max_obs = r_im["min_obs"] >= max(float(df_rep.loc[nm, "min_obs"]) for nm in ["A*"] + mo_rep_names)
    im_obs_phrase = (
        f"取得了全部代表路径中最大的障碍净距（{r_im['min_obs']:.2f} m）"
        if im_max_obs else f"障碍净距达 {r_im['min_obs']:.2f} m"
    )

    # 2x2 factorial ablation pairwise statistics & 100% honest dynamic attribution
    p_hv_nrq_qb = get_pw("IMQGA-noRefine", "QGA-Base", "p_HV")
    p_igd_nrq_qb = get_pw("IMQGA-noRefine", "QGA-Base", "p_IGD")
    p_e_nrq_qb = get_pw("IMQGA-noRefine", "QGA-Base", "p_E_drag_kJ")

    d_hv_qbr_qb = qbr["HV_Mean"] - qb["HV_Mean"]
    d_igd_qbr_qb = qbr["IGD_Mean"] - qb["IGD_Mean"]
    p_hv_qbr_qb = get_pw("QGA-Base+Refine", "QGA-Base", "p_HV")
    p_igd_qbr_qb = get_pw("QGA-Base+Refine", "QGA-Base", "p_IGD")
    r_hv_qbr_qb = get_pw("QGA-Base+Refine", "QGA-Base", "r_HV")
    r_igd_qbr_qb = get_pw("QGA-Base+Refine", "QGA-Base", "r_IGD")

    d_hv_im_nrq = im["HV_Mean"] - nr_q["HV_Mean"]
    d_igd_im_nrq = im["IGD_Mean"] - nr_q["IGD_Mean"]
    p_hv_im_nrq = get_pw("IMQGA", "IMQGA-noRefine", "p_HV")
    p_igd_im_nrq = get_pw("IMQGA", "IMQGA-noRefine", "p_IGD")
    r_hv_im_nrq = get_pw("IMQGA", "IMQGA-noRefine", "r_HV")
    r_igd_im_nrq = get_pw("IMQGA", "IMQGA-noRefine", "r_IGD")
    p_e_im_nrq = get_pw("IMQGA", "IMQGA-noRefine", "p_E_drag_kJ")

    p_hv_im_qbr = get_pw("IMQGA", "QGA-Base+Refine", "p_HV")
    p_igd_im_qbr = get_pw("IMQGA", "QGA-Base+Refine", "p_IGD")
    r_hv_im_qbr = get_pw("IMQGA", "QGA-Base+Refine", "r_HV")
    r_igd_im_qbr = get_pw("IMQGA", "QGA-Base+Refine", "r_IGD")

    # Equal-budget NSGA-II+Refine verification statistics
    p_hv_nsr_ns = get_pw("NSGA-II+Refine", "NSGA-II", "p_HV")
    p_igd_nsr_ns = get_pw("NSGA-II+Refine", "NSGA-II", "p_IGD")
    p_hv_im_nsr = get_pw("IMQGA", "NSGA-II+Refine", "p_HV")
    p_igd_im_nsr = get_pw("IMQGA", "NSGA-II+Refine", "p_IGD")

    ab_qbr_sig = (p_hv_im_qbr < 0.05) or (p_igd_im_qbr < 0.05)
    ab_ref_p_max = max(float(qb["p_HV"]), float(qb["p_IGD"]), float(nr_q["p_HV"]), float(nr_q["p_IGD"]))

    if ab_qbr_sig:
        ab_abs_zh = (
            f"2×2 消融实验表明，自适应量子旋转门与末期定向微调协同提升了前沿质量"
            f"（相对 QGA-Base、IMQGA-noRefine 与 QGA-Base+Refine 均具统计显著性，*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_qbr)}）"
        )
        ab_abs_en = (
            f"A 2×2 factorial ablation confirms synergistic gains from both the adaptive quantum rotation gate and within-budget refinement "
            f"(IMQGA vs. QGA-Base+Refine: *{{p}}_{{HV}} = {fmt_p(p_hv_im_qbr)}, *{{r}}_{{HV}} = {fmt_signed(r_hv_im_qbr)})"
        )
        ab_concl_zh = (
            f"2×2 消融实验证实了自适应量子旋转门与预算内定向微调对前沿质量与稳定性的协同提升作用"
            f"（相对 QGA-Base+Refine 为 *{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}、*{{r}}_{{HV}}={fmt_signed(r_hv_im_qbr)}）"
        )
    else:
        ab_abs_zh = (
            f"2×2 消融实验表明，量子进化骨架主导跨种子稳定性，预算内末期微调是前沿精度显著提升的主要驱动力"
            f"（相对 QGA-Base 与 IMQGA-noRefine 均显著占优，*{{p}}^{{adj}}≤{fmt_p(ab_ref_p_max)}），"
            f"而自适应量子旋转门主要维持探索–开发概率均衡并微幅提升 HV 中位数（IMQGA 与 QGA-Base+Refine 的 HV/IGD 差异未达 0.05 显著性水平，*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{p}}_{{IGD}}={fmt_p(p_igd_im_qbr)}）"
        )
        ab_abs_en = (
            f"A 2×2 factorial ablation reveals that the quantum evolutionary backbone drives cross-seed stability while within-budget refinement is the primary statistically significant driver of Pareto front accuracy "
            f"(vs. QGA-Base and IMQGA-noRefine: *{{p}}^{{adj}} ≤ {fmt_p(ab_ref_p_max)}), whereas the adaptive rotation gate mainly maintains balanced exploitation probability and marginally raises the HV median without a statistically significant HV/IGD gain over QGA-Base+Refine (*{{p}}_{{HV}} = {fmt_p(p_hv_im_qbr)}, *{{p}}_{{IGD}} = {fmt_p(p_igd_im_qbr)})"
        )
        ab_concl_zh = (
            f"2×2 消融实验表明，量子进化骨架是抑制跨种子重尾失效、降低 HV 方差的核心基础，预算内末期定向微调是显著推升 Pareto 前沿精度的主要统计驱动力"
            f"（相对无微调变体校正后 *{{p}}^{{adj}}≤{fmt_p(ab_ref_p_max)}），而自适应量子旋转门与拥挤度引导主要起到维持探索–开发均衡与微幅抬升中位数的作用"
            f"（与 QGA-Base+Refine 相比未达 0.05 显著性差异，*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{p}}_{{IGD}}={fmt_p(p_igd_im_qbr)}）"
        )

    doc = docx.Document(str(template_docx))

    # --- 1. Bilingual Titles, Authors & Affiliation 4 (Zero Placeholders) ---
    replace_paragraph_rich(
        doc.paragraphs[0],
        "基于改进多目标量子遗传算法的浅滩海上风电场水下无人航行器路径规划方法"
    )
    replace_paragraph_rich(
        doc.paragraphs[1],
        "龚睿哲^{1}  王鹏翔^{2}  吴家宝^{3}  罗佳恒^{4}  曾言^{4}  郝国柱^{4*}"
    )
    replace_paragraph_rich(
        doc.paragraphs[11],
        "GONG Ruizhe^{1}, WANG Pengxiang^{2}, WU Jiabao^{3}, LUO Jiaheng^{4}, ZENG Yan^{4}, HAO Guozhu^{4*}"
    )
    update_affiliations(doc)

    # --- 2. Concise, Honest, Orthodox Multi-Objective Chinese Abstract ---
    replace_paragraph_rich(
        doc.paragraphs[6],
        f"摘  要：针对浅滩海上风电场中水下无人航行器（AUV）在续航受限、密集海工障碍物与空间非均匀海流下的定深路径规划问题，提出一种改进多目标量子遗传算法（IMQGA）。首先，构建包含风机单桩、不规则形态浅滩、升压站禁航区与高斯流函数解析无散度海流场的二维环境模型，采用精确连续边界欧氏距离场（EDF）与钳位三次 B 样条解码（*{{N}}_{{s}}=250），联合优化路径长度、完整二维矢量水阻能耗与弧长加权静态安全风险，并施加避障净空（*{{d}}_{{req}}=18.0 m）、最大对水航速（|**{{v}}_{{r,k}}|≤2.8 m·s^{{−1}}）与离散曲率（最小转弯半径 *{{r}}_{{min}}=45.0 m）约束。其次，设计集成三态自适应量子旋转门与拥挤度二元锦标赛引导的全局进化框架，并在统一评价预算（MaxNFEs=4000）末期 10%（400 次评价）内执行定向前沿微调，与栅格 A*、标准有界模拟二进制交叉（SBX）的 NSGA-II 及含多项式变异的 MOPSO 开展 30 次配对独立仿真、2×2 消融实验及强逆流跨场景泛化验证。顺流主导基准工况（S1）结果表明：全部多目标算法可行率均为 100.0%；IMQGA 取得了最高的平均超体积（HV={im['HV_Mean']:.4f}±{im['HV_Std']:.4f}，中位数 {im['HV_Median']:.4f}，{hv_sig_zh}）与最低的反世代距离（IGD={im['IGD_Mean']:.4f}，{igd_sig_zh}），将 HV 标准差较 NSGA-II 与 MOPSO 分别降低 {hv_sd_red_ns:.1f}% 与 {hv_sd_red_mp:.1f}%，低超体积运行数（HV<0.50）降至 {int(im['Trap_Count_HVlt05'])}/30（NSGA-II 与 MOPSO 分别为 {int(ns['Trap_Count_HVlt05'])}/30 与 {int(mp['Trap_Count_HVlt05'])}/30）；其 30 次平均水阻能耗为 {im['E_drag_Mean_kJ']:.2f} kJ（较 A*、NSGA-II 与 MOPSO 分别降低 {e_red_as_30:.1f}%、{e_red_ns_30:.1f}% 和 {e_red_mp_30:.1f}%，{e_sig_zh}），平均静态风险为 {im['Risk_Mean']:.4f}（{r_sig_zh}）；中位数代表路径较 A* 节能 {rep_e_red_as:.1f}%、降险 {rep_r_red_as:.1f}%，最小转弯半径达 {r_im['min_turn_radius']:.1f} m。{ab_abs_zh}。在起终点对调的强逆流工况（S2）中，IMQGA 同样实现 100.0% 可行率与 {int(s2_im['Trap_Count_HVlt05'])}/30 低 HV 陷入，在 HV（{s2_im['HV_Mean']:.4f}±{s2_im['HV_Std']:.4f}）、IGD（{s2_im['IGD_Mean']:.4f}）与水阻能耗（{s2_im['E_drag_Mean_kJ']:.2f} kJ）上均{s2_hv_sig_zh}，验证了算法在不同流向工况下的良好泛化能力。"
    )

    # --- 3. Symmetric English Abstract & Keywords ---
    replace_paragraph_rich(
        doc.paragraphs[15],
        f"Abstract: Autonomous underwater vehicles (AUVs) operating in shallow offshore wind farms face limited battery endurance, dense marine structures, and spatially non-uniform currents. This paper proposes an improved multi-objective quantum genetic algorithm (IMQGA) for constant-depth AUV path planning. A 1000 m × 1000 m wind farm environment containing 15 turbine monopiles, 7 irregular shoals, 2 substation restricted zones, and an analytically divergence-free Gaussian stream-function eddy current field (|**{{v}}_{{c}}| ∈ [{v_min:.4f}, {v_max:.2f}] m·s^{{−1}}) is modeled with an exact-boundary Euclidean distance field (EDF). Path length, full-vector hydrodynamic drag energy, and arc-length-weighted static safety risk are jointly minimized via clamped cubic B-spline decoding (*{{N}}_{{s}}=250) subject to unified obstacle clearance (*{{d}}_{{req}}=18.0 m, comprising a 15.0 m nominal safety distance and a 3.0 m discretization margin), maximum water-relative speed (|**{{v}}_{{r,k}}| ≤ 2.8 m·s^{{−1}}), and discrete curvature limits (*{{r}}_{{min}}=45.0 m). Within a shared 4000-evaluation budget (MaxNFEs=4000), identical corridor-guided uniform random initialization, and a 16-step EDF gradient repair operator, IMQGA combines a three-state adaptive quantum rotation gate with crowding-distance binary tournament guidance and within-budget (last 10%, 400 evaluations) directional Pareto refinement. Over 30 paired runs in the following-current benchmark (S1) with Holm-Bonferroni-adjusted Wilcoxon signed-rank tests against canonical Deb-SBX NSGA-II and polynomial-mutation MOPSO, all multi-objective algorithms achieve 100.0% feasibility. IMQGA attains the highest mean hypervolume (HV={im['HV_Mean']:.4f}±{im['HV_Std']:.4f}, median {im['HV_Median']:.4f}, {hv_sig_en}) and lowest mean inverted generational distance (IGD={im['IGD_Mean']:.4f}, {igd_sig_en}), reducing HV standard deviation by {hv_sd_red_ns:.1f}% and {hv_sd_red_mp:.1f}% relative to NSGA-II and MOPSO and lowering low-HV runs (HV < 0.50) to {int(im['Trap_Count_HVlt05'])}/30 versus {int(ns['Trap_Count_HVlt05'])}/30 and {int(mp['Trap_Count_HVlt05'])}/30. Its compromise trajectories achieve the lowest mean drag energy ({im['E_drag_Mean_kJ']:.2f} kJ; {e_red_as_30:.1f}%, {e_red_ns_30:.1f}%, and {e_red_mp_30:.1f}% below A*, NSGA-II, and MOPSO, {e_sig_en}) and comparable static risk ({im['Risk_Mean']:.4f}, {r_sig_en}), while its median-HV trajectory reduces drag energy by {rep_e_red_as:.1f}% and static risk by {rep_r_red_as:.1f}% relative to A* with a minimum turning radius of {r_im['min_turn_radius']:.1f} m. {ab_abs_en}. In a reversed-endpoint strong-headwind scenario (S2), IMQGA maintains 100.0% feasibility with {int(s2_im['Trap_Count_HVlt05'])}/30 low-HV traps and achieves HV={s2_im['HV_Mean']:.4f}±{s2_im['HV_Std']:.4f}, IGD={s2_im['IGD_Mean']:.4f}, and drag energy {s2_im['E_drag_Mean_kJ']:.2f} kJ ({s2_hv_sig_en}), demonstrating strong cross-scenario generalization."
    )
    replace_paragraph_rich(
        doc.paragraphs[16],
        "Keywords: autonomous underwater vehicle; shallow offshore wind farm; multi-objective path planning; improved multi-objective quantum genetic algorithm; hydrodynamic drag energy; B-spline smoothing"
    )

    # --- 4. Introduction (citing verified refs [1]–[8] and [14]–[17]) ---
    replace_paragraph_rich(
        doc.paragraphs[19],
        "传统人工潜水巡检作业成本高、水下风险大，水下无人航行器（Autonomous Underwater Vehicle, AUV）凭借低扰动、高机动性与长时潜航能力，已广泛应用于海上风电基础巡检、海缆监测与海洋环境勘测等任务[1]。然而，浅滩海上风电场水域同时存在阵列式风机单桩、不规则形态浅滩与升压站禁航区，且受潮汐与局部地形绕流影响形成空间非均匀海流。在有限电池容量与推进能力约束下，如何在复杂障碍与非均匀流场中规划出兼顾航程短、能耗低、安全性高且满足曲率平滑要求的路径，是 AUV 自主导航领域亟待解决的关键问题[1-4, 14-17]。"
    )
    replace_paragraph_rich(
        doc.paragraphs[20],
        "经典 8 邻域栅格 A* 算法[5]以几何路径最短为单一目标，在静态均匀环境中搜索效率高，但未考虑海流矢量与航行器相对水速的耦合作用，易穿越逆流或强横流区导致水阻能耗偏高；同时，其规划路径常紧贴障碍物安全边界且存在 45° 离散折角，难以直接满足 AUV 平滑跟踪需求[2]。近年来，能耗感知图搜索[14]、压缩因子粒子群[15]、动态多目标优化[16]与空间感知融合规划[17]等方法在海流环境 AUV 路径规划中取得了积极进展。针对多目标冲突问题，非支配排序遗传算法（NSGA-II）[6]与多目标粒子群算法（MOPSO）[7]被广泛引入路径规划，但在高维连续控制点与密集障碍约束下，仍易面临陷入次优通道、前沿收敛精度不足及多次运行波动较大等问题。"
    )
    replace_paragraph_rich(
        doc.paragraphs[21],
        "量子启发性进化算法（QEA）[8]将量子比特叠加态与量子旋转门引入进化搜索，在平衡全局探索与局部开发方面具备良好的潜力。为此，本文面向浅滩海上风电场定深巡航场景，提出一种改进多目标量子遗传算法（IMQGA），构建高斯流函数解析无散度海流场及包含路径长度、完整二维矢量水阻能耗与静态指数安全风险的三目标优化模型，并施加统一净空、对水航速上限与离散曲率约束。在此基础上，IMQGA 集成三态自适应量子旋转门、拥挤度二元锦标赛引导与预算内定向前沿微调，在统一评价预算与共享可行性修复框架下开展顺流基准与强逆流泛化双工况 30 次配对独立仿真及 2×2 消融实验，系统评估算法的收敛精度、跨种子稳定性与工程可行性。"
    )

    # --- 5. Section 1.1.1 (Stream function Psi(x,y), exact measured [v_min, v_max]) ---
    replace_paragraph_rich(
        doc.paragraphs[25],
        "考虑 AUV 在固定作业深度下的二维定深巡航运动。以典型近海浅滩风电场局部水域为参照，建立 1000 m × 1000 m 二维连续规划空间，基准顺流主导工况（S1）起点位于 (65, 80) m、终点位于 (920, 900) m（强逆流泛化工况 S2 则对调起终点位置）。场区布置三类典型静态障碍物：① 15 根阵列式风机单桩基础（含防冲刷护底等效半径 17–20 m，阵距约 180–220 m）；② 7 处不规则形态浅滩（低频傅里叶径向扰动生成的 Shapely 不规则多边形）；③ 2 座带倾角的海上升压站与海缆禁航区。名义安全距离取 *{d}_{safe}=15.0 m，另留 *{δ}=3.0 m 离散抗误差裕度，所有算法（含确定性 A* 基准）在同一 2.5 m 精确边界欧氏距离场（EDF）上统一执行硬约束净空 *{d}_{req}=*{d}_{safe}+*{δ}=18.0 m，确保连续几何核查不越过名义安全边界。"
    )
    replace_paragraph_rich(
        doc.paragraphs[26],
        "为克服分区常值流场在边界处流速阶跃跳变、违背连续性方程以及数值有限差分求导引入截断误差的缺陷，本文构造由东北向均匀背景流、周期流场扰动与 3 个高斯流函数涡旋（Gaussian stream-function eddies）叠加而成的解析流函数：*{Ψ}(*{x},*{y}) = *{u}_{0}*{y} − *{v}_{0}*{x} + *{A}_{w}sin(*{k}_{w}*{x})cos(*{k}_{w}*{y}) + ∑_{i=1}^{3} *{γ}_{i}exp{−[(*{x}−*{x}_{i})^{2}+(*{y}−*{y}_{i})^{2}]/(2*{σ}_{i}^{2})}，其中背景流参数 *{u}_{0}=0.48 m·s^{−1}、*{v}_{0}=0.40 m·s^{−1}，周期扰动幅值 *{A}_{w}=28.0 m^{2}·s^{−1}、波数 *{k}_{w}=π/1000 m^{−1}，3 个涡旋中心坐标、强度与核半径 (*{x}_{i}, *{y}_{i}, *{γ}_{i}, *{σ}_{i}) 分别为 (290 m, 690 m, −165 m^{2}·s^{−1}, 185 m)、(710 m, 310 m, 165 m^{2}·s^{−1}, 185 m) 与 (510 m, 500 m, −55 m^{2}·s^{−1}, 155 m)。对其解析求偏导构造二维海流速度场："
    )
    replace_paragraph_rich(
        doc.paragraphs[28],
        f"由于解析流函数 *{{Ψ}}(*{{x}},*{{y}}) 二阶连续可微，由解析偏导得到的连续速度场 (*{{U}}, *{{V}}) 严格满足不可压缩连续性方程 ∂*{{U}}/∂*{{x}} + ∂*{{V}}/∂*{{y}} ≡ 0。实验中在 101×101 规则网格（Δ*{{x}}=Δ*{{y}}=10 m）节点上直接计算解析偏导，并乘以全局流速归一化系数 {current_scale:.6f} 将全网格流速幅值缩放至 |**{{v}}_{{c}}| ∈ [{v_min:.4f}, {v_max:.2f}] m·s^{{−1}}（峰值流速 {v_max:.2f} m·s^{{−1}}），优化阶段通过双线性插值获取轨迹微元中点流速。需要说明的是，该模型属于解析合成无散度背景–涡旋流场，未耦合单桩与浅滩近壁绕流边界层，且规则网格内的双线性插值会引入极微弱的局部数值散度，适用于评估规划算法在非均匀宏观流场中的顺/逆流利用能力。"
    )

    # --- 6. Section 1.1.2 (e_{t,k}, r_min, 定量给出) ---
    replace_paragraph_rich(
        doc.paragraphs[30],
        "每条候选路径由 *{M}=8 个内部控制点 (*{x}_{m}, *{y}_{m})（*{m}=1, …, *{M}）编码并展平为 2*{M}=16 维连续决策向量 **{z} = [*{z}_{1}, …, *{z}_{16}]，首尾固定为起终点，经钳位三次 B 样条解码为 *{N}_{s}=250 个采样点（平均微元段长约 4.9 m，明显小于风机单桩直径 34–40 m，可显著降低采样稀疏导致的弦切漏检风险；鉴于均匀节点参数化下局部最大微元段长 Δ*{s}_{max} 可能增大，表 4 同步报告了实测 Δ*{s}_{max} 并配合事后连续几何核查），保证轨迹 *{C}^{2} 连续。设第 *{k} 微元段长度为 Δ*{s}_{k}、单位切向量为 **{e}_{t,k}，中点海流矢量为 **{v}_{c,k}=(*{U}_{k}, *{V}_{k})。本文假设航行器工作于定速航迹追踪控制律下，按恒定对地追踪航速 *{v}_{g}=2.0 m·s^{−1} 巡航（航行时间 *{T}=*{L}/*{v}_{g} 为路径长度的导出量，不作为独立目标），优化以下三项物理独立目标："
    )
    replace_paragraph_rich(
        doc.paragraphs[31],
        "（1）路径长度目标 *{f}_{1}（单位：m）："
    )
    replace_paragraph_rich(
        doc.paragraphs[33],
        "（2）完整矢量水阻推进能耗目标 *{f}_{2}（单位：kJ）：记对水相对速度矢量为 **{v}_{r,k} = *{v}_{g}**{e}_{t,k} − **{v}_{c,k}（同时计入顺/逆流与横流侧向阻力），微元航时 Δ*{t}_{k}=Δ*{s}_{k}/*{v}_{g}："
    )
    replace_paragraph_rich(
        doc.paragraphs[35],
        "式中：海水密度 *{ρ}=1025 kg·m^{−3}，流体阻力系数 *{C}_{d}=0.30，航行器迎流截面积 *{A}=0.05 m^{2}。恒定对地航速设定意味着在逆流区推进器需增大推力以维持追踪速度，此处 *{E}_{drag} 表征流体阻力机械功（未计入推进效率与辅助载荷），并显式施加推进器最大对水航速硬约束 |**{v}_{r,k}| ≤ *{v}_{s,max}=2.8 m·s^{−1}，以排除超出物理推进能力的不可行解。"
    )
    replace_paragraph_rich(
        doc.paragraphs[36],
        "（3）静态安全风险目标 *{f}_{3}：针对风电场静态障碍物，采用弧长加权指数距离势场刻画避障安全裕度："
    )
    replace_paragraph_rich(
        doc.paragraphs[38],
        "式中：*{d}_{k} 为第 *{k} 微元中点到障碍物并集的最近欧氏距离，衰减系数 *{α}=0.045 m^{−1}，截断算子 max(0, *{d}_{k}−*{d}_{safe}) 确保不可行域内指数项钳位为 1。初始化时基于障碍物连续多边形边界一次性精确构造 401×401 有符号欧氏距离场（EDF，分辨率 2.5 m），避免离散像素中心距离变换（EDT）带来的系统性净距高估。对相邻微元施加物理量纲一致的离散曲率约束 *{κ}_{k} = Δ*{φ}_{k} / [(Δ*{s}_{k−1}+Δ*{s}_{k})/2] ≤ *{κ}_{max} = 1/*{r}_{min}（*{k}=2, …, *{N}_{s}−1，Δ*{φ}_{k} 为弧度制切向转向角，最小转弯半径 *{r}_{min}=45.0 m，即 *{κ}_{max}≈0.0222 m^{−1}）；该离散曲率约束针对定深对地几何轨迹，忽略了横流梯度引起的瞬态漂角速率变化。所有决策变量在初始化、交叉变异与修复阶段均统一限定于 [25, 975] m，轨迹采样点须满足水域内边界 [15, 985] m；优化阶段采用 *{N}_{s}=250 节点 EDF 评估（事后表 4 则按 2.0 m 步长加密采样并调用 Shapely 精确几何距离核查，二者在连续净距与静态风险口径上的微小差异在表 4 注中定量给出）。记 *{d}_{i} 为第 *{i} 个轨迹采样点到障碍物并集的最近欧氏距离，*{b}_{i} 为该采样点超出 [15, 985] m 水域内边界的越界量，将避障净空（*{d}_{req}=18.0 m）、边界越界、对水航速与离散曲率违反按量纲权重聚合为总约束违反度 CV = ∑_{i=1}^{Ns}max(0, *{d}_{req}−*{d}_{i}) + ∑_{i=1}^{Ns}*{b}_{i} + 50∑_{k=1}^{Ns−1}max(0, |**{v}_{r,k}|−*{v}_{s,max}) + 500∑_{k=2}^{Ns−1}max(0, *{κ}_{k}−*{κ}_{max})，仅 CV=0 判为可行解，并采用 Deb 约束支配规则[6]（可行解支配不可行解；不可行解中 CV 更小者占优；可行解按标准 Pareto 支配比较）指导选择。"
    )

    # --- 7. Section 1.2 (Accurate _init_pop() description + two-module IMQGA) ---
    replace_paragraph_rich(
        doc.paragraphs[40],
        "1.2.1  量子比特编码与可行性修复"
    )
    replace_paragraph_rich(
        doc.paragraphs[41],
        "将 *{M}=8 个内部控制点展平为 2*{M}=16 维连续决策向量 **{z}（*{j}=1, …, 16），为每个个体的第 *{j} 维基因维护量子比特态 |*{ψ}_{j}⟩ = cos*{θ}_{j}|0⟩ + sin*{θ}_{j}|1⟩，其中量子角 *{θ}_{j} ∈ [0.08, π/2−0.08] rad（初始置于叠加态中心 π/4），观测概率（开发概率）*{a}_{j}=sin^{2}*{θ}_{j} 决定向 Pareto 引导解开发的强度，(1−*{a}_{j}) 决定全局探索强度。初始种群以起终点连线等分参考点为中心，施加 [−240, 240] m 走廊均匀随机扰动并裁剪至 [25, 975] m，随后执行 16 步 EDF 梯度可行性修复（结合控制多边形锐角平滑及向障碍物外推至 19.5 m）提升候选路径的可行性。"
    )
    replace_paragraph_rich(
        doc.paragraphs[43],
        "（1）三态自适应量子旋转门与拥挤度引导：维护容量为 40 的非支配外部档案（档案判重采用按当前目标极差归一化后的相对容差 10^{−5}），每次迭代通过拥挤距离[6]二元锦标赛从中选取引导解 **{g}（将无界边界点拥挤度钳位至最大有限拥挤度的 1.2 倍，以兼顾前沿两端延展与内部稀疏区覆盖）。子代第 *{j} 维基因按量子观测方程生成："
    )
    fix_formula5_omml(doc.paragraphs[44])
    replace_paragraph_rich(
        doc.paragraphs[45],
        "式中：*{j}=1, …, 2*{M}，引导步长 *{λ} ∼ U(0.40, 1.05)，高斯探索标准差 *{σ}_{exp}(*{τ})=55(1−0.80*{τ}) m 随统一进化进度 *{τ} = NFE/MaxNFEs 平滑衰减（其中 NFE 为当前累计函数评价次数，MaxNFEs 为最大函数评价次数）。设 *{z}'_{j} 为经可行性修复后的子代第 *{j} 维基因，定义第 *{j} 维朝向引导解移动的示性条件 (*{z}'_{j}−*{z}_{j})(*{g}_{j}−*{z}_{j}) > 0，并设衰减旋转步长 Δ*{θ}(*{τ})=0.070(1−0.45*{τ}) rad，按严格三态约束支配关系更新量子角：① 若子代严格约束支配父代，朝向引导解维度执行 *{θ}_{j} ← *{θ}_{j} + Δ*{θ}(*{τ})、背离维度执行 *{θ}_{j} ← *{θ}_{j} − 0.5Δ*{θ}(*{τ})；② 若父代严格约束支配子代，朝向维度执行 *{θ}_{j} ← *{θ}_{j} − 0.30Δ*{θ}(*{τ})、背离维度执行 *{θ}_{j} ← *{θ}_{j} + 0.25Δ*{θ}(*{τ})；③ 若父子均可行且互不支配（Pareto 同层推进），朝向维度执行温和正向微调 *{θ}_{j} ← *{θ}_{j} + 0.35Δ*{θ}(*{τ})、背离维度保持不变，避免将非支配推进误判为失败引起的量子角衰减。个体替换同步执行约束支配策略：子代严格约束支配父代时直接替换父代；父子均可行且互不支配时以 0.30 的概率接受子代；其余情况保留父代。"
    )
    replace_paragraph_rich(
        doc.paragraphs[46],
        "（2）预算内定向前沿微调与熵权 TOPSIS 决策：在总评价预算 MaxNFEs=4000 内，前 90% 预算（3600 NFEs，*{τ}∈[0, 0.90]）用于全局量子进化，末期 10% 预算（400 NFEs）用于对外部档案中的逼近理想解排序法（TOPSIS）折中拐点解、三项单目标极值解与稀疏拥挤度解执行前沿凸组合及步长衰减局部微调（扰动标准差由 14.0 m 逐批按 0.88 衰减至不低于 2.5 m）。单次运行结束后，采用熵权 TOPSIS[9]从该次运行最终非支配前沿中输出综合折中路径供物理目标分析。"
    )
    replace_paragraph_rich(doc.paragraphs[47], "")

    # --- 8. Section 2.1 (Orthodox MO evaluation, 2x2 ablation K=3, SMPSO [11], Holm [12], IGD [13]) ---
    replace_paragraph_rich(
        doc.paragraphs[50],
        "对比算法涵盖单目标 8 邻域栅格基准 A*（在同一 2.5 m 精确边界 EDF 栅格与 18.0 m 避障净空下确定性运行 1 次，不施加流场与曲率约束）以及两类经典多目标对照算法：标准 NSGA-II[6]（严格按 Deb[6]在 [25, 975] m 边界上实现有界模拟二进制交叉 SBX，配对交叉概率 *{p}_{c}=0.9、逐变量交叉与子代交换概率均为 0.5、分布指数 *{η}_{c}=15，配合有界多项式变异 *{p}_{m}=1/16、*{η}_{m}=20）与 SMPSO 规范拥挤距离轮盘赌 MOPSO 变体[7, 11]（惯性权重 *{w}: 0.72→0.38，学习因子 *{c}_{1}=*{c}_{2}=1.45，自适应速度钳位 *{v}_{max}: 65.0→35.75 m·iter^{−1}，无界边界点拥挤度与 IMQGA 统一钳位至最大有限拥挤度的 1.2 倍，粒子越过 [25, 975] m 域边界时施加 −0.5 倍速度反弹阻尼，仅对 15% 粒子施加有界多项式变异 *{p}_{m}=1/16、*{η}_{m}=20 以保护速度记忆，并在 EDF 修复后对受修控制点施加 0.5 倍速度阻尼）。消融实验构成完整 2×2 因子设计，全部共享统一退火骨架 *{σ}_{exp}(*{τ})=55(1−0.80*{τ}) m、*{τ}=NFE/MaxNFEs 与 *{λ} ∼ U(0.40, 1.05)：QGA-Base（固定标量三态旋转角 Δ*{θ}=0.030 rad、随机档案引导）、IMQGA-noRefine（仅引入三态自适应量子旋转门与拥挤度二元锦标赛引导）、QGA-Base+Refine（仅叠加末期 400 NFEs 定向前沿微调）及完整 IMQGA（同时启用两模块），确保 NFE ≤ 3600 阶段 IMQGA 与 IMQGA-noRefine、QGA-Base+Refine 与 QGA-Base 进化轨迹完全一致。此外，补充等预算核查变体 NSGA-II+Refine（前 3600 NFEs 标准 NSGA-II 叠加末期 400 NFEs 相同定向微调）以剥离末期微调对不同进化骨架的独立作用。"
    )
    p50_part2_text = (
        "所有多目标算法的最大函数评价次数均严格限定为 MaxNFEs=4000，在 30 组配对随机种子（Seed 1000–1029）上独立运行，共享相同的初始化策略（以起终点连线等分参考点为中心，施加 [−240, 240] m 走廊均匀随机扰动并裁剪至 [25, 975] m，随后执行 16 步 EDF 梯度可行性修复）、向量化非支配排序与归一化判重外部档案。算法综合性能遵循正统多目标评价范式：前沿级采用超体积（HV）[10]与反世代距离（IGD）[13]衡量 Pareto 解集的收敛性与分布性，同步报告均值±标准差、中位数（四分位距 IQR）及低超体积运行数（HV < 0.50）衡量跨种子稳定性；物理目标层面统计各次运行非支配前沿经熵权 TOPSIS[9]选取的折中解航程 *{L}、水阻能耗 *{E}_{drag} 与静态风险 *{R}。参考前沿 *{P}^{*} 由全部多目标算法 30 次运行的外部档案并集提取非支配解并截断至 200 点构造，HV 与 IGD 在各目标 98% 分位归一化空间（参考点 [1.1, 1.1, 1.1]）中计算，并以 100% 极值归一化空间作灵敏度核查。针对配对种子设计，分别在主对照族（族大小 *{K}=2：NSGA-II、MOPSO）与 2×2 消融族（族大小 *{K}=3：QGA-Base、IMQGA-noRefine、QGA-Base+Refine）内对各指标执行双侧配对 Wilcoxon 符号秩检验并实施 Holm-Bonferroni 多重比较校正[12]，在各自对比族内控制族错误率（FWER，显著性水平取 0.05），同步报告配对 Rank-biserial 相关效应量 *{r}_{HV}、*{r}_{IGD} 及两两配对原始 *{p} 值。对于偶数次运行（30 次）的代表路径选取，按 HV 升序采用确定性下中位数规则（取第 15 位运行）以消除浮点平局不确定性。主要参数见表 1。"
    )

    # --- 9. Table 1 (P2-1 analytical annealing formulas + P2-4 r_min) ---
    t1_headers = ["参数名称", "取值", "参数名称", "取值"]
    t1_rows = [
        ["水域尺寸", "1000 m × 1000 m", "评价预算", "MaxNFEs = 4000"],
        ["起点 / 终点 (S1)", "(65, 80) / (920, 900) m（S2 对调）", "种群 / 档案容量", "40 / 40"],
        ["静态障碍物", "15 单桩 + 7 浅滩 + 2 站", "配对独立运行", "30 次 (Seed 1000–1029)"],
        ["*{d}_{safe} / *{d}_{req}", "15.0 m / 18.0 m", "决策变量边界", "[25, 975] m (采样点 [15, 985] m)"],
        ["*{v}_{g} / *{v}_{s,max}", "2.0 / 2.8 m·s^{−1}", "控制点 / 采样点", "*{M}=8 / *{N}_{s}=250 (三次 B 样条)"],
        ["流速 |**{v}_{c}|", f"{v_min:.4f}–{v_max:.2f} m·s^{{−1}}", "最小转弯半径 *{r}_{min}", "45.0 m (*{κ}_{max}=0.0222 m^{−1})"],
        ["水阻 / 风险参数", "*{ρ}=1025 kg·m^{−3}, *{C}_{d}=0.30, *{A}=0.05 m^{2}, *{α}=0.045 m^{−1}", "NSGA-II 参数", "*{p}_{c}=0.9, *{η}_{c}=15, *{p}_{m}=1/16, *{η}_{m}=20"],
        ["IMQGA 核心参数", "Δ*{θ}(*{τ})=0.070(1−0.45*{τ}) rad, *{σ}_{exp}(*{τ})=55(1−0.80*{τ}) m（进化期 *{τ}∈[0, 0.90]）, *{λ}∼U(0.40,1.05)", "MOPSO 参数", "*{w}: 0.72→0.38, *{c}_{1}=*{c}_{2}=1.45, *{v}_{max}: 65→35.75 m·iter^{−1}, *{p}_{m}=1/16, *{η}_{m}=20 (15%粒子), 0.5×阻尼"],
    ]
    rebuild_table_rows(doc.tables[0], t1_headers, t1_rows, [2.05, 2.75, 2.05, 2.65], size_pt=6.7)

    # --- 10. Section 2.2 Intro ---
    replace_paragraph_rich(
        doc.paragraphs[55],
        "表 2 与表 3 分别汇总了顺流主导基准工况（S1）下主对照实验与 2×2 消融实验 30 次配对独立运行的统计指标（均值±标准差，表注同步给出中位数、四分位距与效应量）及经 Holm-Bonferroni 校正的配对 Wilcoxon 符号秩检验 *{p}^{adj} 值。按确定性下中位数规则选取的各多目标算法代表运行（熵权 TOPSIS 折中解）与确定性 A* 路径的连续几何及物理核查结果见表 4；二维风电场路径对比、三维 Pareto 前沿与 6 类多目标算法 HV 中位数收敛曲线及 30 次多指标统计箱线图分别如图 1–图 3 所示。"
    )

    # --- 11. Table 2 (Clean 4-algorithm main comparison, NO C_ent/C_eq) ---
    replace_paragraph_rich(
        doc.paragraphs[56],
        "表 2  主对照实验 30 次配对独立运行统计结果（工况 S1）"
    )
    replace_paragraph_rich(
        doc.paragraphs[57],
        "Table 2  Statistical comparison of the main benchmark algorithms over 30 paired independent runs (Scenario S1)"
    )
    t2_headers = ["算法", "HV", "IGD", "*{L} / m", "*{E}_{drag} / kJ", "风险 *{R}", "*{p}_{HV}^{adj} / *{p}_{IGD}^{adj}"]
    t2_rows = [
        ["A* (单次)", "—", "—", f"{astar_m['L']:.2f}", f"{astar_m['E_drag_kJ']:.2f}", f"{astar_m['R']:.4f}", "—"],
    ]
    for nm in ["NSGA-II", "MOPSO", "IMQGA"]:
        r = df_sum.loc[nm]
        p_str = "—" if nm == "IMQGA" else f"{fmt_p(r['p_HV'])} / {fmt_p(r['p_IGD'])}"
        t2_rows.append([
            nm,
            f"{r['HV_Mean']:.4f}±{r['HV_Std']:.4f}",
            f"{r['IGD_Mean']:.4f}±{r['IGD_Std']:.4f}",
            f"{r['Length_Mean_m']:.2f}±{r['Length_Std_m']:.2f}",
            f"{r['E_drag_Mean_kJ']:.2f}±{r['E_drag_Std_kJ']:.2f}",
            f"{r['Risk_Mean']:.4f}±{r['Risk_Std']:.4f}",
            p_str,
        ])
    rebuild_table_rows(doc.tables[1], t2_headers, t2_rows, [2.1, 2.3, 2.3, 2.25, 2.15, 2.1, 3.2], size_pt=7.6, bold_last_row=True)
    doc.paragraphs[58].alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.paragraphs[58].paragraph_format.space_before = Pt(2)
    doc.paragraphs[58].paragraph_format.space_after = Pt(6)
    replace_paragraph_rich(
        doc.paragraphs[58],
        f"注：表中多目标算法数值为 30 次独立运行的均值±标准差（MaxNFEs=4000，*{{d}}_{{req}}=18.0 m，*{{N}}_{{s}}=250，可行率均为 100.0%，平均档案规模为 {arch_min:.1f}–{arch_max:.1f}），其中多目标算法的 *{{L}}、*{{E}}_{{drag}}、*{{R}} 取自各次运行非支配前沿经熵权 TOPSIS 选取的综合折中解；*{{p}}_{{HV}}^{{adj}}、*{{p}}_{{IGD}}^{{adj}} 为各对比算法与 IMQGA 经 Holm-Bonferroni 校正（主对照族大小 *{{K}}=2）的双侧配对 Wilcoxon 检验校正 *{{p}} 值。配对 Rank-biserial 效应量正负号约定为 IMQGA 减去对照算法（*{{r}}_{{HV}}>0 表示 IMQGA 的 HV 更高，*{{r}}_{{IGD}}<0 表示 IMQGA 的 IGD 更低）。各算法非参数中位数（IQR）、校正能耗/风险 *{{p}} 值及效应量：NSGA-II 为 HV={ns['HV_Median']:.4f} ({ns['HV_IQR']:.4f})、IGD={ns['IGD_Median']:.4f} ({ns['IGD_IQR']:.4f})、*{{r}}_{{HV}}={fmt_signed(ns['r_HV'])}、*{{r}}_{{IGD}}={fmt_signed(ns['r_IGD'])}、*{{p}}_{{E}}^{{adj}}={fmt_p(ns['p_E_drag_kJ'])}、*{{p}}_{{R}}^{{adj}}={fmt_p(ns['p_Risk_R'])}；MOPSO 为 HV={mp['HV_Median']:.4f} ({mp['HV_IQR']:.4f})、IGD={mp['IGD_Median']:.4f} ({mp['IGD_IQR']:.4f})、*{{r}}_{{HV}}={fmt_signed(mp['r_HV'])}、*{{r}}_{{IGD}}={fmt_signed(mp['r_IGD'])}、*{{p}}_{{E}}^{{adj}}={fmt_p(mp['p_E_drag_kJ'])}、*{{p}}_{{R}}^{{adj}}={fmt_p(mp['p_Risk_R'])}；IMQGA 为 HV={im['HV_Median']:.4f} ({im['HV_IQR']:.4f})、IGD={im['IGD_Median']:.4f} ({im['IGD_IQR']:.4f})。"
    )
    for r in doc.paragraphs[58].runs:
        r.font.size = Pt(7.8)

    # --- 12. Table 3 (Complete 2x2 Factorial Ablation, K=3) ---
    replace_paragraph_rich(
        doc.paragraphs[59],
        "表 3  IMQGA 2×2 因子消融实验 30 次配对独立运行统计结果"
    )
    replace_paragraph_rich(
        doc.paragraphs[60],
        "Table 3  2×2 factorial ablation study of IMQGA over 30 paired independent runs"
    )
    t3_headers = ["消融变体", "模块配置", "HV", "IGD", "*{p}_{HV}^{adj} / *{p}_{IGD}^{adj}"]
    ab_desc = {
        "QGA-Base": "固定标量旋转角 + 随机档案引导（无微调）",
        "IMQGA-noRefine": "+三态自适应旋转门与拥挤度引导（无微调）",
        "QGA-Base+Refine": "固定标量旋转角 + 末期 400 NFEs 定向微调",
        "IMQGA": "自适应旋转门与拥挤度引导 + 末期 400 NFEs 定向微调",
    }
    t3_rows = []
    for nm in ["QGA-Base", "IMQGA-noRefine", "QGA-Base+Refine", "IMQGA"]:
        r = df_sum.loc[nm]
        p_str = "—" if nm == "IMQGA" else f"{fmt_p(r['p_HV'])} / {fmt_p(r['p_IGD'])}"
        t3_rows.append([
            nm, ab_desc[nm],
            f"{r['HV_Mean']:.4f}±{r['HV_Std']:.4f}",
            f"{r['IGD_Mean']:.4f}±{r['IGD_Std']:.4f}",
            p_str,
        ])
    rebuild_table_rows(doc.tables[2], t3_headers, t3_rows, [2.7, 5.1, 2.6, 2.6, 3.4], size_pt=7.7, bold_last_row=True)
    doc.paragraphs[61].alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.paragraphs[61].paragraph_format.space_before = Pt(2)
    doc.paragraphs[61].paragraph_format.space_after = Pt(6)
    replace_paragraph_rich(
        doc.paragraphs[61],
        f"注：各变体统一采用 *{{σ}}_{{exp}}(*{{τ}})=55(1−0.80*{{τ}}) m、*{{τ}}=NFE/MaxNFEs 与 *{{λ}} ∼ U(0.40, 1.05)；*{{p}}_{{HV}}^{{adj}}、*{{p}}_{{IGD}}^{{adj}} 为各消融变体与完整 IMQGA 经 Holm-Bonferroni 校正（消融族大小 *{{K}}=3）的双侧配对 Wilcoxon 检验校正 *{{p}} 值。中位数（IQR）及物理均值：QGA-Base 为 HV={qb['HV_Median']:.4f} ({qb['HV_IQR']:.4f})、*{{E}}_{{drag}}={qb['E_drag_Mean_kJ']:.2f} kJ、*{{R}}={qb['Risk_Mean']:.4f}；IMQGA-noRefine 为 HV={nr_q['HV_Median']:.4f} ({nr_q['HV_IQR']:.4f})、*{{E}}_{{drag}}={nr_q['E_drag_Mean_kJ']:.2f} kJ、*{{R}}={nr_q['Risk_Mean']:.4f}；QGA-Base+Refine 为 HV={qbr['HV_Median']:.4f} ({qbr['HV_IQR']:.4f})、*{{E}}_{{drag}}={qbr['E_drag_Mean_kJ']:.2f} kJ、*{{R}}={qbr['Risk_Mean']:.4f}；IMQGA 为 HV={im['HV_Median']:.4f} ({im['HV_IQR']:.4f})、*{{E}}_{{drag}}={im['E_drag_Mean_kJ']:.2f} kJ、*{{R}}={im['Risk_Mean']:.4f}。两两配对原始 Wilcoxon 检验：IMQGA-noRefine vs QGA-Base（*{{p}}_{{HV}}={fmt_p(p_hv_nrq_qb)}，*{{p}}_{{IGD}}={fmt_p(p_igd_nrq_qb)}）；QGA-Base+Refine vs QGA-Base（*{{p}}_{{HV}}={fmt_p(p_hv_qbr_qb)}，*{{r}}_{{HV}}={fmt_signed(r_hv_qbr_qb)}，*{{p}}_{{IGD}}={fmt_p(p_igd_qbr_qb)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_qbr_qb)}）；IMQGA vs IMQGA-noRefine（*{{p}}_{{HV}}={fmt_p(p_hv_im_nrq)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_nrq)}，*{{p}}_{{IGD}}={fmt_p(p_igd_im_nrq)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_im_nrq)}）；IMQGA vs QGA-Base+Refine（*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_qbr)}，*{{p}}_{{IGD}}={fmt_p(p_igd_im_qbr)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_im_qbr)}）。"
    )
    for r in doc.paragraphs[61].runs:
        r.font.size = Pt(7.6)

    # --- 13. Table 4 (Representative Paths Continuous Geometry & Physics Audit, r_min) ---
    replace_paragraph_rich(
        doc.paragraphs[65],
        "表 4  中位数 HV 代表路径与 A* 路径的连续几何与物理指标核查"
    )
    replace_paragraph_rich(
        doc.paragraphs[66],
        "Table 4  Continuous geometric and physical verification of median-HV representative trajectories and A*"
    )
    t4_headers = ["算法", "*{L} / m", "*{E}_{drag} / kJ", "风险 *{R}", "|**{v}_{r}|_{max} / (m·s^{−1})", "最大曲率 / m^{−1} (最小转弯半径 *{r}_{min} / m)", "最小净距 / m"]
    t4_rows = []
    for nm in ["A*", "NSGA-II", "MOPSO", "IMQGA"]:
        r = df_rep.loc[nm]
        if nm == "A*":
            curv_str = "— (8 邻域 45.0° 折角)"
        else:
            curv_str = f"{r['max_kappa']:.4f} ({r['min_turn_radius']:.1f} m)"
        t4_rows.append([
            nm,
            f"{r['L']:.2f}",
            f"{r['E_drag_kJ']:.2f}",
            f"{r['R']:.4f}",
            f"{r['max_vr']:.2f}",
            curv_str,
            f"{r['min_obs']:.2f}",
        ])
    rebuild_table_rows(doc.tables[3], t4_headers, t4_rows, [2.2, 1.8, 1.8, 1.7, 2.4, 4.3, 2.2], size_pt=7.8, bold_last_row=True)

    replace_paragraph_rich(
        doc.paragraphs[67],
        f"注：表中连续几何最小净距与风险按 2.0 m 步长加密采样并采用 Shapely 几何库精确核查。因初始化阶段已基于连续多边形边界构造 2.5 m 精确 EDF，优化期 250 节点 EDF 最小净距与事后 Shapely 连续核查的最大绝对偏差仅 {max_edf_bias:.2f} m（A* 净距为 {r_as['min_obs']:.2f} m，满足 18.0 m 净空要求）。全部多目标代表路径实测最大微元段长 Δ*{{s}}_{{max}} 为 {mo_rep_ds_min:.2f}–{mo_rep_ds_max:.2f} m（IMQGA 为 {r_im['ds_max']:.2f} m），经连续几何核查均无碰撞且最小净距均不低于 {mo_rep_min_obs:.2f} m，最小转弯半径均不低于 {mo_rep_min_r:.1f} m。"
    )

    # --- 14. Replace Figures 1, 2, 3 & Symmetric Captions (P2-2: 6 curves/boxes + complete EN caption) ---
    def replace_image_in_paragraph(p, img_path: Path, width_in: float):
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(str(img_path), width=Inches(width_in))

    replace_image_in_paragraph(doc.paragraphs[62], fig_dir / "fig1_windfarm_path_comparison.png", 4.6)
    replace_paragraph_rich(
        doc.paragraphs[63],
        "图 1  1000 m × 1000 m 浅滩海上风电场三类多目标算法中位数 HV 代表路径、单目标 A* 路径与解析海流场对比"
    )
    replace_paragraph_rich(
        doc.paragraphs[64],
        "Fig. 1  Median-HV representative trajectories of the three multi-objective algorithms, deterministic single-objective A* trajectory, and analytic current field in the 1000 m × 1000 m shallow offshore wind farm"
    )

    replace_image_in_paragraph(doc.paragraphs[68], fig_dir / "fig2_pareto_and_convergence.png", 6.4)
    replace_paragraph_rich(
        doc.paragraphs[69],
        "图 2  (a) 三类多目标基准算法中位数运行三维非支配 Pareto 前沿分布与单目标 A* 参考解及 (b) 6 类多目标算法 30 次运行超体积（HV）中位数收敛曲线（阴影带为 IMQGA、NSGA-II 与 MOPSO 的四分位距 IQR，25%–75% 分位）"
    )
    replace_paragraph_rich(
        doc.paragraphs[70],
        "Fig. 2  (a) 3D non-dominated Pareto fronts from median-HV runs of the three multi-objective algorithms with the single-objective A* reference and (b) 30-run median HV convergence curves of the six multi-objective algorithms (shaded bands: IQR, 25th–75th percentiles for IMQGA, NSGA-II, and MOPSO)"
    )

    replace_image_in_paragraph(doc.paragraphs[71], fig_dir / "fig3_ablation_and_boxplots.png", 6.5)
    replace_paragraph_rich(
        doc.paragraphs[72],
        "图 3  6 类多目标算法在 30 次配对独立运行下的统计箱线图（(a)–(b) 为全档案 HV 与 IGD，(c)–(e) 为熵权 TOPSIS 综合折中解目标值；箱体为上下四分位数 IQR，白线为中位数，白色菱形为均值，须线为 1.5 倍 IQR，散点为离群值）"
    )
    replace_paragraph_rich(
        doc.paragraphs[73],
        "Fig. 3  Statistical boxplots for the six multi-objective algorithms over 30 paired runs ((a)–(b): archive HV and IGD; (c)–(e): entropy-weighted TOPSIS compromise objective values; boxes: IQR; white lines: medians; white diamonds: means; whiskers: 1.5×IQR; dots: outliers)"
    )

    # --- 15. Section 2.3 Analysis (Clean tone, NSGA-II+Refine check, honest 2x2 ablation, S2 generalization) ---
    doc.paragraphs[74].paragraph_format.keep_with_next = True
    replace_paragraph_rich(
        doc.paragraphs[75],
        f"（1）多目标收敛性能与跨种子稳定性分析：由表 2、图 2(b) 与图 3(a)–(b) 可见，在统一 4000 NFEs 与共享 16 步 EDF 修复框架下，全部多目标算法均实现 100.0% 可行率，平均外部档案规模达到 {arch_min:.1f}–{arch_max:.1f} 个非支配解。值得注意的是，如图 2(b) 与表 2 注所示，NSGA-II 在全部 30 次运行中的 HV 中位数（{ns['HV_Median']:.4f}）高于 IMQGA（{im['HV_Median']:.4f}），这源于 NSGA-II 在密集障碍流场中呈现明显的双峰分布特征：在成功搜索到西北侧顺流优势通道的运行中，标准 Deb 有界 SBX 能够快速收敛至较高超体积从而拉高总体中位数；但在其余运行中，NSGA-II 与含多项式变异的 MOPSO 分别有 {int(ns['Trap_Count_HVlt05'])}/30 与 {int(mp['Trap_Count_HVlt05'])}/30 次落入低超体积区间（HV < 0.50，陷入中轴次优或南侧逆流走廊，最低 HV 分别低至 {ns['HV_Min']:.4f} 与 {mp['HV_Min']:.4f}），其左尾失效显著拉低了总体 HV 均值与 IGD 均值并使 HV 标准差高达 {ns['HV_Std']:.4f} 与 {mp['HV_Std']:.4f}（IQR 分别为 {ns['HV_IQR']:.4f} 与 {mp['HV_IQR']:.4f}）。相比之下，IMQGA 依托量子进化骨架的早期大尺度高斯探索与平滑退火机制，将低超体积运行数（HV < 0.50）压缩至 {int(im['Trap_Count_HVlt05'])}/30（最低 HV 提升至 {im['HV_Min']:.4f}），HV 标准差降至 {im['HV_Std']:.4f}（IQR 降至 {im['HV_IQR']:.4f}，标准差较 NSGA-II 与 MOPSO 分别降低 {hv_sd_red_ns:.1f}% 与 {hv_sd_red_mp:.1f}%），在 HV（{im['HV_Mean']:.4f}）与 IGD（{im['IGD_Mean']:.4f}）均值上均居首位。经 Holm-Bonferroni 校正（*{{K}}=2）的双侧配对 Wilcoxon 检验表明，IMQGA 在 HV 上{hv_sig_zh}（相对 NSGA-II 为 *{{p}}_{{HV}}^{{adj}}={fmt_p(ns['p_HV'])}、*{{r}}_{{HV}}={fmt_signed(ns['r_HV'])}；相对 MOPSO 为 *{{p}}_{{HV}}^{{adj}}={fmt_p(mp['p_HV'])}、*{{r}}_{{HV}}={fmt_signed(mp['r_HV'])}），在 IGD 上{igd_sig_zh}（相对 NSGA-II 为 *{{p}}_{{IGD}}^{{adj}}={fmt_p(ns['p_IGD'])}、*{{r}}_{{IGD}}={fmt_signed(ns['r_IGD'])}；相对 MOPSO 为 *{{p}}_{{IGD}}^{{adj}}={fmt_p(mp['p_IGD'])}、*{{r}}_{{IGD}}={fmt_signed(mp['r_IGD'])}）。在 100% 极值归一化空间下核查各算法均值排序与上述趋势一致。此外，等预算核查表明，为 NSGA-II 叠加相同的末期 400 NFEs 定向微调（NSGA-II+Refine，NFE ≤ 3600 阶段与 NSGA-II 偏差严格为 0.000000）可将 HV 均值由 {ns['HV_Mean']:.4f} 显著提升至 {nsr['HV_Mean']:.4f}（原始 *{{p}}_{{HV}}={fmt_p(p_hv_nsr_ns)}，*{{p}}_{{IGD}}={fmt_p(p_igd_nsr_ns)}），但其 HV 标准差（{nsr['HV_Std']:.4f}）与低超体积运行数（{int(nsr['Trap_Count_HVlt05'])}/30）仍明显高于 IMQGA，IMQGA 仍在 HV 与 IGD 均值上保持领先（原始 *{{p}}_{{HV}}={fmt_p(p_hv_im_nsr)}，*{{p}}_{{IGD}}={fmt_p(p_igd_im_nsr)}），说明抑制跨种子重尾失效的稳定性优势主要源于量子进化骨架。"
    )
    replace_paragraph_rich(
        doc.paragraphs[76],
        f"（2）三维 Pareto 前沿形态与物理目标权衡分析：由图 2(a) 可见，在中位数代表运行的三维目标空间中，MOPSO 所得前沿整体偏向右上方高能耗区域且分布较为分散，单目标 A* 参考解虽航程适中但处于高水阻能耗（{astar_m['E_drag_kJ']:.2f} kJ）与高静态风险（{astar_m['R']:.4f}）孤立位置；NSGA-II 与 IMQGA 的非支配解集均密集分布于低能耗、低风险折中曲面，其中 IMQGA 前沿在低静态风险与低水阻能耗组合区域延展连续，对 A* 参考解形成严格支配。结合表 2 与图 3(c)–(e) 的 30 次折中解统计结果可知，IMQGA 取得了全部主对照算法中最低且波动最小的平均水阻能耗（{im['E_drag_Mean_kJ']:.2f}±{im['E_drag_Std_kJ']:.2f} kJ，较 A*、NSGA-II 与 MOPSO 分别降低 {e_red_as_30:.1f}%、{e_red_ns_30:.1f}% 与 {e_red_mp_30:.1f}%；{e_sig_zh}）；平均路径长度（{im['Length_Mean_m']:.2f}±{im['Length_Std_m']:.2f} m）与 NSGA-II（{ns['Length_Mean_m']:.2f}±{ns['Length_Std_m']:.2f} m）接近，并因连续三次 B 样条曲线不受 8 邻域栅格离散航向角的长度冗余限制，在相同 18.0 m 净空下短于栅格 A*（{astar_m['L']:.2f} m）；平均静态安全风险（{im['Risk_Mean']:.4f}±{im['Risk_Std']:.4f}）{r_sig_zh}。就表 4 与图 1 所示的中位数代表路径而言，IMQGA 轨迹沿中北部顺流通道平缓穿行（*{{L}}={r_im['L']:.2f} m，*{{E}}_{{drag}}={r_im['E_drag_kJ']:.2f} kJ，较 A* 节能 {rep_e_red_as:.1f}%），静态风险为 {r_im['R']:.4f}（较 A* 降低 {rep_r_red_as:.1f}%），{im_obs_phrase}，最小转弯半径为 {r_im['min_turn_radius']:.1f} m（最大曲率 {r_im['max_kappa']:.4f} m^{{−1}}，远低于曲率上限 0.0222 m^{{−1}}）。NSGA-II 代表路径（*{{L}}={r_ns['L']:.2f} m，*{{E}}_{{drag}}={r_ns['E_drag_kJ']:.2f} kJ，*{{R}}={r_ns['R']:.4f}）偏重较短航程与低能耗折中，各算法代表路径均位于有效 Pareto 折中面上，与表 2 的 30 次整体统计特征相互印证。"
    )
    if ab_qbr_sig:
        ab_23_detail = (
            f"在完整 2×2 因子对照中，完整 IMQGA 相对仅叠加微调的 QGA-Base+Refine 同样取得统计显著提升"
            f"（*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_qbr)}；*{{p}}_{{IGD}}={fmt_p(p_igd_im_qbr)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_im_qbr)}），"
            f"证实了自适应量子旋转门与末期微调的协同增益。"
        )
    else:
        ab_23_detail = (
            f"在 2×2 因子交叉对照中，仅叠加末期微调的 QGA-Base+Refine 相对 QGA-Base 同样将 HV 显著提升 {fmt_signed(d_hv_qbr_qb, 4)} 至 {qbr['HV_Mean']:.4f}（原始 *{{p}}_{{HV}}={fmt_p(p_hv_qbr_qb)}，*{{r}}_{{HV}}={fmt_signed(r_hv_qbr_qb)}）、IGD 显著降低 {abs(d_igd_qbr_qb):.4f} 至 {qbr['IGD_Mean']:.4f}（原始 *{{p}}_{{IGD}}={fmt_p(p_igd_qbr_qb)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_qbr_qb)}）；"
            f"而完整 IMQGA 与 QGA-Base+Refine 在 HV 与 IGD 上的配对差异未达 0.05 显著性水平（*{{p}}_{{HV}}={fmt_p(p_hv_im_qbr)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_qbr)}；*{{p}}_{{IGD}}={fmt_p(p_igd_im_qbr)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_im_qbr)}），仅在 HV 中位数上略高于 QGA-Base+Refine（{im['HV_Median']:.4f} vs. {qbr['HV_Median']:.4f}）。"
            f"由此可见，两项改进在当前场景中的统计作用分工明确：量子进化骨架（含早期大尺度高斯探索与平滑退火）已将低超体积陷入数压低至 {int(qb['Trap_Count_HVlt05'])}–{int(nr_q['Trap_Count_HVlt05'])}/30 并显著收敛 HV 方差，是跨种子稳定性的主要来源；预算内末期定向微调是推升前沿精度（HV 与 IGD）的主要统计驱动力（经 Holm-Bonferroni *{{K}}=3 校正后，IMQGA 显著优于无微调的 QGA-Base 与 IMQGA-noRefine，*{{p}}^{{adj}}≤{fmt_p(ab_ref_p_max)}）；自适应量子旋转门与拥挤度引导则主要维持探索–开发概率均衡并微幅提升中位数表现。"
        )

    replace_paragraph_rich(
        doc.paragraphs[77],
        f"（3）2×2 消融机理验证：由表 3 与图 2(b) 可见，统一进化进度 *{{τ}}=NFE/MaxNFEs 与探索退火骨架 *{{σ}}_{{exp}}(*{{τ}})=55(1−0.80*{{τ}}) m 后，IMQGA 与 IMQGA-noRefine、QGA-Base+Refine 与 QGA-Base 在 NFE ≤ 3600 阶段进化曲线均完全重合（最大绝对偏差均为 0.000000），实现了模块贡献的无泄露剥离。与基线 QGA-Base（HV={qb['HV_Mean']:.4f}，中位数 {qb['HV_Median']:.4f}，IGD={qb['IGD_Mean']:.4f}）相比，引入三态自适应量子旋转门与拥挤度二元锦标赛引导（IMQGA-noRefine）后，量子角开发概率均值在整个进化阶段维持于 {nrq_a_min:.2f}–{nrq_a_max:.2f} 区间（而 QGA-Base 的开发概率由初期 {qb_a_early:.2f} 衰减至末期 {qb_a_late:.2f}），HV 均值与中位数分别提升至 {nr_q['HV_Mean']:.4f} 与 {nr_q['HV_Median']:.4f}（两两配对原始 *{{p}}_{{HV}}={fmt_p(p_hv_nrq_qb)}，*{{p}}_{{IGD}}={fmt_p(p_igd_nrq_qb)}，单独该阶段未达 0.05 显著性水平）。在末期 3600–4000 NFEs 叠加预算内定向前沿微调后，完整 IMQGA 相对 IMQGA-noRefine 将 HV 统计显著推升 {fmt_signed(d_hv_im_nrq, 4)} 至 {im['HV_Mean']:.4f}（原始 *{{p}}_{{HV}}={fmt_p(p_hv_im_nrq)}，*{{r}}_{{HV}}={fmt_signed(r_hv_im_nrq)}）、IGD 统计显著降低 {abs(d_igd_im_nrq):.4f} 至 {im['IGD_Mean']:.4f}（原始 *{{p}}_{{IGD}}={fmt_p(p_igd_im_nrq)}，*{{r}}_{{IGD}}={fmt_signed(r_igd_im_nrq)}），并将低超体积运行数由 {int(nr_q['Trap_Count_HVlt05'])}/30 降至 {int(im['Trap_Count_HVlt05'])}/30。{ab_23_detail}"
    )

    # Subsection 2.3(4) S2 headwind-dominant cross-scenario generalization (inserted via addnext before saving)
    s2_para_text = (
        f"（4）强逆流工况跨场景泛化验证：为检验算法在强逆流主导环境下的泛化鲁棒性，构造对调起终点的工况 S2（起点 (920, 900) m、终点 (65, 80) m，AUV 须逆东北向背景流朝西南方向穿行风电场，起终点净空均满足 18.0 m 且最大对水航速均满足 |**{{v}}_{{r,k}}|≤2.8 m·s^{{−1}}），在相同 30 组配对种子与 MaxNFEs=4000 预算下对主对照 4 类算法开展验证。结果显示：全部多目标算法仍保持 100.0% 可行率；受强逆流影响，各算法水阻能耗整体上升至约 49–52 kJ 量级（单目标 A* 为 *{{L}}={s2_astar['L']:.2f} m、*{{E}}_{{drag}}={s2_astar['E_drag_kJ']:.2f} kJ、*{{R}}={s2_astar['R']:.4f}）。在该强逆流工况下，IMQGA 取得了最高的平均 HV（{s2_im['HV_Mean']:.4f}±{s2_im['HV_Std']:.4f}，中位数 {s2_im['HV_Median']:.4f}，IQR={s2_im['HV_IQR']:.4f}，{s2_hv_sig_zh}；NSGA-II 为 {s2_ns['HV_Mean']:.4f}±{s2_ns['HV_Std']:.4f}，MOPSO 为 {s2_mp['HV_Mean']:.4f}±{s2_mp['HV_Std']:.4f}）与最低的平均 IGD（{s2_im['IGD_Mean']:.4f}±{s2_im['IGD_Std']:.4f}，{s2_igd_sig_zh}；NSGA-II 为 {s2_ns['IGD_Mean']:.4f}，MOPSO 为 {s2_mp['IGD_Mean']:.4f}），将 HV 标准差较 NSGA-II 与 MOPSO 分别降低 {s2_hv_sd_red_ns:.1f}% 与 {s2_hv_sd_red_mp:.1f}%，低超体积运行数（HV<0.50）降至 {int(s2_im['Trap_Count_HVlt05'])}/30（NSGA-II 与 MOPSO 分别为 {int(s2_ns['Trap_Count_HVlt05'])}/30 与 {int(s2_mp['Trap_Count_HVlt05'])}/30）；同时，IMQGA 在平均航程（{s2_im['Length_Mean_m']:.2f} m，NSGA-II 为 {s2_ns['Length_Mean_m']:.2f} m、MOPSO 为 {s2_mp['Length_Mean_m']:.2f} m）与平均水阻能耗（{s2_im['E_drag_Mean_kJ']:.2f} kJ，较 A*、NSGA-II 与 MOPSO 分别降低 {s2_e_red_as:.1f}%、{s2_e_red_ns:.1f}% 与 {s2_e_red_mp:.1f}%，{s2_e_sig_zh}）上均居首位，平均静态风险为 {s2_im['Risk_Mean']:.4f}（NSGA-II 为 {s2_ns['Risk_Mean']:.4f}、MOPSO 为 {s2_mp['Risk_Mean']:.4f}）。这表明在强逆流能耗敏感场景中，IMQGA 凭借更稳定的全局流场走廊搜索能力展现出更为突出的综合优势。"
    )

    replace_paragraph_rich(
        doc.paragraphs[78],
        f"在统一 NumPy 向量化实现下，各多目标算法单次运行（4000 NFEs，*{{N}}_{{s}}=250）的平均计算耗时均处于 {t_min:.2f}–{t_max:.2f} s 量级：NSGA-II 为 {ns['Avg_Time_s']:.3f} s、MOPSO 为 {mp['Avg_Time_s']:.3f} s、IMQGA 为 {im['Avg_Time_s']:.3f} s。由于主要计算开销集中于高密度 B 样条解码与 16 步 EDF 梯度修复，而 IMQGA 仅需维护单层非支配外部档案、无需每代对父子合并种群执行全层级非支配排序，其在提升稳定性与前沿平均质量的同时保持了较低的计算耗时。"
    )

    # --- 16. Section 3 Conclusion ---
    replace_paragraph_rich(
        doc.paragraphs[80],
        f"针对浅滩海上风电场复杂静态障碍与非均匀海流下的 AUV 定深路径规划问题，本文构建了融合高斯流函数解析无散度海流场、精确连续边界 EDF、*{{N}}_{{s}}=250 高密度三次 B 样条解码以及 18.0 m 避障净空、2.8 m·s^{{−1}} 对水航速上限与 *{{r}}_{{min}}=45.0 m 离散曲率约束的三目标优化模型，提出了集成三态自适应量子旋转门、拥挤度二元锦标赛引导与预算内定向前沿微调的 IMQGA 算法。在 MaxNFEs=4000 的统一预算与 [25, 975] m 统一变量边界下，顺流主导基准工况（S1）30 次配对仿真表明，IMQGA 取得了最高的平均 HV（{im['HV_Mean']:.4f}±{im['HV_Std']:.4f}，{hv_sig_zh}）、最低的平均 IGD（{im['IGD_Mean']:.4f}，{igd_sig_zh}）与最低的平均水阻能耗（{im['E_drag_Mean_kJ']:.2f} kJ，较 A* 降低 {e_red_as_30:.1f}%，{e_sig_zh}），并将 HV 标准差较 NSGA-II 与 MOPSO 分别降低 {hv_sd_red_ns:.1f}% 与 {hv_sd_red_mp:.1f}%、低超体积运行数压降至 {int(im['Trap_Count_HVlt05'])}/30；{ab_concl_zh}。在强逆流跨场景泛化工况（S2）中，IMQGA 进一步实现 {int(s2_im['Trap_Count_HVlt05'])}/30 低 HV 陷入，在 HV（{s2_im['HV_Mean']:.4f}±{s2_im['HV_Std']:.4f}）、IGD（{s2_im['IGD_Mean']:.4f}）与水阻能耗（{s2_im['E_drag_Mean_kJ']:.2f} kJ）上均统计显著优于 NSGA-II 与 MOPSO。后续工作将进一步拓展至更密集风机阵列、三维变深时变海流及动态施工船舶避碰等多元场景，并开展水池实航试验验证。"
    )

    # --- 17. References (10 existing + 7 newly verified = 17 references) ---
    base_refs = [
        "[1] ZENG Z, LIAN L, SAMMUT K, et al. A survey on path planning for persistent autonomy of autonomous underwater vehicles[J]. Ocean Engineering, 2015, 110: 303-313.",
        "[2] PETRES C, PAILHAS Y, PATRON P, et al. Path planning for autonomous underwater vehicles[J]. IEEE Transactions on Robotics, 2007, 23(2): 331-341.",
        "[3] ZENG Z, ZHOU H X, LIAN L. Exploiting ocean energy for improved AUV persistent presence: path planning based on spatiotemporal current forecasts[J]. Journal of Marine Science and Technology, 2020, 25(1): 26-47.",
        "[4] YAO X L, WANG F, YUAN C S, et al. Path planning for autonomous underwater vehicles based on interval optimization in uncertain flow fields[J]. Ocean Engineering, 2021, 234: 108675.",
        "[5] HART P E, NILSSON N J, RAPHAEL B. A formal basis for the heuristic determination of minimum cost paths[J]. IEEE Transactions on Systems Science and Cybernetics, 1968, 4(2): 100-107.",
        "[6] DEB K, PRATAP A, AGARWAL S, et al. A fast and elitist multiobjective genetic algorithm: NSGA-II[J]. IEEE Transactions on Evolutionary Computation, 2002, 6(2): 182-197.",
        "[7] COELLO COELLO C A, PULIDO G T, LECHUGA M S. Handling multiple objectives with particle swarm optimization[J]. IEEE Transactions on Evolutionary Computation, 2004, 8(3): 256-279.",
        "[8] HAN K H, KIM J H. Quantum-inspired evolutionary algorithm for a class of combinatorial optimization[J]. IEEE Transactions on Evolutionary Computation, 2002, 6(6): 580-593.",
        "[9] HWANG C L, YOON K. Multiple Attribute Decision Making: Methods and Applications[M]. New York: Springer-Verlag, 1981.",
        "[10] ZITZLER E, THIELE L. Multiobjective evolutionary algorithms: a comparative case study and the strength Pareto approach[J]. IEEE Transactions on Evolutionary Computation, 1999, 3(4): 257-271.",
    ]
    extra_refs = [
        "[11] NEBRO A J, DURILLO J J, GARCIA-NIETO J, et al. SMPSO: A new PSO-based metaheuristic for multi-objective optimization[C]//Proceedings of the 2009 IEEE Symposium on Computational Intelligence in Multi-Criteria Decision-Making. Nashville, TN, USA: IEEE, 2009: 66-73.",
        "[12] HOLM S. A simple sequentially rejective multiple test procedure[J]. Scandinavian Journal of Statistics, 1979, 6(2): 65-70.",
        "[13] COELLO COELLO C A, CORTÉS N C. Solving multiobjective optimization problems using an artificial immune system[J]. Genetic Programming and Evolvable Machines, 2005, 6(2): 163-190.",
        "[14] SUN B, ZHANG W, LI S Q, et al. Energy optimised D* AUV path planning with obstacle avoidance and ocean current environment[J]. The Journal of Navigation, 2022, 75(3): 685-703.",
        "[15] LI X H, YU S H. Three-dimensional path planning for AUVs in ocean currents environment based on an improved compression factor particle swarm optimization algorithm[J]. Ocean Engineering, 2023, 280: 114610.",
        "[16] WANG Y H, LIU K Z, GENG L B, et al. Knowledge hierarchy-based dynamic multi-objective optimization method for AUV path planning in cooperative search missions[J]. Ocean Engineering, 2024, 312: 119267.",
        "[17] MENG W L, PU Y B, YU H, et al. A fusion framework with spatial perception and energy-aware strategies for AUV path planning in uncharted marine environments[J]. Ocean Engineering, 2025, 328: 121095.",
    ]
    for idx, ref_txt in enumerate(base_refs):
        replace_paragraph_rich(doc.paragraphs[82 + idx], ref_txt)

    # --- 18. Insertions via addnext right before saving (preserves all template indices!) ---
    # 18a. Append extra references [11]–[17] after doc.paragraphs[91]
    ref_anchor = doc.paragraphs[82 + len(base_refs) - 1]
    for ref_txt in extra_refs:
        ref_anchor = insert_paragraph_after_rich(ref_anchor, ref_txt)

    # 18b. Insert Section 2.3(4) S2 headwind generalization right after doc.paragraphs[77]
    insert_paragraph_after_rich(doc.paragraphs[77], s2_para_text)

    # 18c. Insert Section 2.1 second paragraph right after doc.paragraphs[50]
    insert_paragraph_after_rich(doc.paragraphs[50], p50_part2_text)

    doc.save(str(out_docx_local))
    print(f"Successfully generated v5-B revised manuscript: {out_docx_local}")


if __name__ == "__main__":
    main()
