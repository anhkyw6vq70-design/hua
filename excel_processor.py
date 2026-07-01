
import os
import re
import tempfile
from collections import OrderedDict

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Tier Definitions ──
ALL_TIERS = ["清北", "985", "211", "重本", "强基", "本科", "专1", "专2", "艺体"]
TIER_ORDER = {t: i for i, t in enumerate(ALL_TIERS)}

TIER_COLORS = {
    "清北": "B2EBF2",
    "985":  "E1BEE7",
    "211":  "C5CAE9",
    "重本": "FFCDD2",
    "强基": "FFF9C4",
    "本科": "C8E6C9",
    "专1":  "B3E5FC",
    "专2":  "FFF8E1",
    "艺体": "FFE0B2",
}

POSSIBLE_SUBJECTS = [
    "语文", "数学", "英语", "物理", "历史",
    "化学赋分", "生物赋分", "政治赋分", "地理赋分",
]

REQUIRED_COLUMNS = ["班级", "姓名", "中考层次", "总分"]

_FILL_CACHE = {}

def get_fill(hex_color):
    if hex_color not in _FILL_CACHE:
        _FILL_CACHE[hex_color] = PatternFill(
            start_color=hex_color, end_color=hex_color, fill_type="solid"
        )
    return _FILL_CACHE[hex_color]

# ── Parse uploaded Excel ──
def parse_excel(filepath):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    header_map = {}
    col_names_present = set()

    for col_idx, h in enumerate(headers):
        if h is None:
            continue
        h_str = str(h).strip()
        col_names_present.add(h_str)
        if h_str in REQUIRED_COLUMNS:
            header_map[h_str] = col_idx
        if h_str in POSSIBLE_SUBJECTS:
            header_map[h_str] = col_idx

    missing = [c for c in REQUIRED_COLUMNS if c not in header_map]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))

    subject_cols_present = [s for s in POSSIBLE_SUBJECTS if s in header_map]

    data_rows = []
    detected_tiers = set()

    for row_idx in range(2, ws.max_row + 1):
        row_values = [ws.cell(row=row_idx, column=c + 1).value for c in range(len(headers))]
        if all(v is None or (isinstance(v, str) and v.strip() == "") for v in row_values):
            continue

        row_data = {}
        for col_name, col_idx in header_map.items():
            row_data[col_name] = row_values[col_idx]
        row_data["_row_num"] = row_idx

        tier_val = row_data.get("中考层次", "")
        if tier_val is not None and str(tier_val).strip():
            detected_tiers.add(str(tier_val).strip())

        data_rows.append(row_data)

    invalid_tiers = detected_tiers - set(ALL_TIERS)
    if invalid_tiers:
        raise ValueError(
            "Invalid tier values: " + ", ".join(sorted(invalid_tiers)) +
            ". Valid: " + ", ".join(ALL_TIERS)
        )

    return wb, ws, header_map, col_names_present, data_rows, subject_cols_present, detected_tiers

# ── Tier compatibility ──
def get_effective_tier(original_tier, enabled_tiers):
    if original_tier is not None:
        original_tier = str(original_tier).strip()
    if not original_tier or original_tier not in TIER_ORDER:
        return None

    if original_tier in enabled_tiers:
        return original_tier

    orig_idx = TIER_ORDER[original_tier]
    lower_enabled = [t for t in enabled_tiers if TIER_ORDER[t] > orig_idx]
    if lower_enabled:
        return min(lower_enabled, key=lambda t: TIER_ORDER[t])
    return max(enabled_tiers, key=lambda t: TIER_ORDER[t]) if enabled_tiers else None

def get_achieved_tier(score, score_lines):
    if score is None or score == "" or score == "-":
        return None
    try:
        score_val = float(score)
    except (ValueError, TypeError):
        return None

    achieved = []
    for tier, line in score_lines.items():
        if line is not None and line != "" and line != "-":
            try:
                if score_val >= float(line):
                    achieved.append(tier)
            except (ValueError, TypeError):
                pass

    if not achieved:
        return None
    return min(achieved, key=lambda t: TIER_ORDER[t])

# ── Sort classes ──
def _class_sort_key(cls_name):
    nums = re.findall(r"\d+", cls_name)
    if nums:
        return (0, int(nums[0]))
    return (1, cls_name)

# ── Main processing ──
def process_excel(filepath, enabled_tiers, score_lines, subject_cols_present, output_path=None):
    # 1. Parse original file
    wb_orig = openpyxl.load_workbook(filepath)
    ws_orig = wb_orig.active
    orig_headers = [cell.value for cell in ws_orig[1]]

    col_to_idx = {}
    for idx, h in enumerate(orig_headers):
        if h is not None:
            col_to_idx[str(h).strip()] = idx

    data_rows = []
    for row_idx in range(2, ws_orig.max_row + 1):
        values = [ws_orig.cell(row=row_idx, column=c + 1).value for c in range(len(orig_headers))]
        if all(v is None or (isinstance(v, str) and v.strip() == "") for v in values):
            continue
        row_data = {}
        for col_name, col_idx in col_to_idx.items():
            row_data[col_name] = values[col_idx] if col_idx < len(values) else None
        row_data["_row_num"] = row_idx
        data_rows.append(row_data)

    # 2. Pre-compute tier info for each student
    enabled_set = set(enabled_tiers)

    total_score_lines = {}
    subject_score_lines = {}
    for subj in subject_cols_present:
        subject_score_lines[subj] = {}

    for tier in enabled_tiers:
        if tier in score_lines:
            tier_lines = score_lines[tier]
            total_score_lines[tier] = tier_lines.get("总分", None)
            for subj in subject_cols_present:
                subject_score_lines[subj][tier] = tier_lines.get(subj, None)

    for row in data_rows:
        row["_effective_tier"] = get_effective_tier(row.get("中考层次", ""), enabled_set)
        row["_total_tier"] = get_achieved_tier(row.get("总分"), total_score_lines)
        for subj in subject_cols_present:
            row["_tier_" + subj] = get_achieved_tier(row.get(subj), subject_score_lines[subj])

    # 3. Create output workbook
    wb_out = openpyxl.Workbook()
    all_col_names = [h for h in orig_headers if h is not None]
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    # ── 3a. Master sheet ──
    ws_main = wb_out.active
    ws_main.title = "总表"

    for c_idx, h in enumerate(all_col_names, 1):
        cell = ws_main.cell(row=1, column=c_idx, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for r_idx, row in enumerate(data_rows, 2):
        for c_idx, col_name in enumerate(all_col_names, 1):
            val = row.get(col_name)
            cell = ws_main.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = Alignment(horizontal="center")

        # Color total score cell only
        total_tier = row.get("_total_tier")
        if total_tier and total_tier in TIER_COLORS and "总分" in col_to_idx:
            total_fill = get_fill(TIER_COLORS[total_tier])
            ws_main.cell(row=r_idx, column=col_to_idx["总分"] + 1).fill = total_fill

        # Color subject cells
        for subj in subject_cols_present:
            if subj in col_to_idx:
                subj_tier = row.get("_tier_" + subj)
                if subj_tier and subj_tier in TIER_COLORS:
                    subj_fill = get_fill(TIER_COLORS[subj_tier])
                    ws_main.cell(row=r_idx, column=col_to_idx[subj] + 1).fill = subj_fill

    for c_idx in range(1, len(all_col_names) + 1):
        ws_main.column_dimensions[get_column_letter(c_idx)].width = 12

    # ── 3b. Class sheets ──
    class_groups = OrderedDict()
    for row in data_rows:
        cls_name = row.get("班级", "未知班级")
        if cls_name not in class_groups:
            class_groups[cls_name] = []
        class_groups[cls_name].append(row)

    sorted_classes = sorted(class_groups.keys(), key=_class_sort_key)

    for cls_name in sorted_classes:
        students = class_groups[cls_name]
        ws_cls = wb_out.create_sheet(title=cls_name)

        # Write headers
        for c_idx, h in enumerate(all_col_names, 1):
            cell = ws_cls.cell(row=1, column=c_idx, value=h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

        # Write student data with colors
        for r_idx, student in enumerate(students, 2):
            for c_idx, col_name in enumerate(all_col_names, 1):
                val = student.get(col_name)
                cell = ws_cls.cell(row=r_idx, column=c_idx, value=val)
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border

            # Color total score cell only
            total_tier = student.get("_total_tier")
            if total_tier and total_tier in TIER_COLORS and "总分" in col_to_idx:
                total_fill = get_fill(TIER_COLORS[total_tier])
                ws_cls.cell(row=r_idx, column=col_to_idx["总分"] + 1).fill = total_fill

            # Color subject cells
            for subj in subject_cols_present:
                if subj in col_to_idx:
                    subj_tier = student.get("_tier_" + subj)
                    if subj_tier and subj_tier in TIER_COLORS:
                        subj_fill = get_fill(TIER_COLORS[subj_tier])
                        ws_cls.cell(row=r_idx, column=col_to_idx[subj] + 1).fill = subj_fill

        # ── 3c. Analysis table ──
        data_end_row = len(students) + 1
        analysis_start_row = data_end_row + 2

        analysis_cols = ["目标数", "总分"] + subject_cols_present

        # Write analysis header row
        cell = ws_cls.cell(row=analysis_start_row, column=1, value="层次")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        for c_idx, ac in enumerate(analysis_cols, 2):
            cell = ws_cls.cell(row=analysis_start_row, column=c_idx, value=ac)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border

        # Pre-compute stats
        total_students = len(students)
        tier_stats = {}
        for tier in enabled_tiers:
            tier_stats[tier] = {
                "target": 0,
                "total_done": 0,
                "subject_done": {subj: 0 for subj in subject_cols_present},
            }

        for s in students:
            eff_tier = s.get("_effective_tier")
            total_tier = s.get("_total_tier")

            if eff_tier and eff_tier in tier_stats:
                ts = tier_stats[eff_tier]
                ts["target"] += 1

                if total_tier and TIER_ORDER.get(total_tier, 999) <= TIER_ORDER.get(eff_tier, 999):
                    ts["total_done"] += 1

                for subj in subject_cols_present:
                    subj_tier = s.get("_tier_" + subj)
                    if total_tier and subj_tier:
                        eff_idx = TIER_ORDER.get(eff_tier, 999)
                        if TIER_ORDER.get(total_tier, 999) <= eff_idx and TIER_ORDER.get(subj_tier, 999) <= eff_idx:
                            ts["subject_done"][subj] += 1

        # Write tier rows
        for r_offset, tier in enumerate(enabled_tiers):
            r = analysis_start_row + 1 + r_offset
            stats = tier_stats[tier]

            cell = ws_cls.cell(row=r, column=1, value=tier)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border

            cell = ws_cls.cell(row=r, column=2, value=stats["target"])
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border
            if tier in TIER_COLORS:
                cell.fill = get_fill(TIER_COLORS[tier])

            cell = ws_cls.cell(row=r, column=3, value=stats["total_done"])
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border

            for c_offset, subj in enumerate(subject_cols_present, 4):
                cell = ws_cls.cell(row=r, column=c_offset, value=stats["subject_done"][subj])
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border

        # Total row
        total_r = analysis_start_row + 1 + len(enabled_tiers)
        cell = ws_cls.cell(row=total_r, column=1, value="总计")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        cell = ws_cls.cell(row=total_r, column=2, value=total_students)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        total_total_done = sum(ts["total_done"] for ts in tier_stats.values())
        cell = ws_cls.cell(row=total_r, column=3, value=total_total_done)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        for c_offset, subj in enumerate(subject_cols_present, 4):
            total_subj_done = sum(ts["subject_done"][subj] for ts in tier_stats.values())
            cell = ws_cls.cell(row=total_r, column=c_offset, value=total_subj_done)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border

        # Completion rate row
        rate_r = total_r + 1
        cell = ws_cls.cell(row=rate_r, column=1, value="完成率")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        cell = ws_cls.cell(row=rate_r, column=2, value="—")
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

        if total_students > 0:
            cell = ws_cls.cell(row=rate_r, column=3, value="{:.2f}%".format(total_total_done / total_students * 100))
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border
            for c_offset, subj in enumerate(subject_cols_present, 4):
                subj_total = sum(ts["subject_done"][subj] for ts in tier_stats.values())
                cell = ws_cls.cell(row=rate_r, column=c_offset, value="{:.2f}%".format(subj_total / total_students * 100))
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border
        else:
            cell = ws_cls.cell(row=rate_r, column=3, value="—")
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border
            for c_offset in enumerate(subject_cols_present, 4):
                cell = ws_cls.cell(row=rate_r, column=c_offset, value="—")
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border

        # Column widths
        ws_cls.column_dimensions["A"].width = 14
        for c_idx in range(2, len(all_col_names) + 2):
            ws_cls.column_dimensions[get_column_letter(c_idx)].width = 12

    # 4. Save
    if output_path is None:
        output_dir = tempfile.gettempdir()
        output_path = os.path.join(output_dir, "score_analysis_output.xlsx")

    wb_out.save(output_path)
    return output_path
