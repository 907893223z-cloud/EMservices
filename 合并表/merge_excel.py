import pandas as pd
import numpy as np
import re

# ===================== 配置区 =====================

# 文件路径 & sheet 名
ops_file = r"C:\Users\RichardZuoYueming\Desktop\Ops.xlsx"
sop_file = r"C:\Users\RichardZuoYueming\Desktop\SOP.xlsx"
ops_sheet_name = "Ops"
sop_sheet_name = "SOP"

# 输出文件
output_file = r"C:\Users\RichardZuoYueming\Desktop\Ops_SOP_Merged_Final.xlsx"


# ===================== 工具函数 =====================

def normalize_package(pkg):
    """
    将 messy package 文本归类为大类：
    A / B / C / D / E / Piecemeal / OCS / Unknown

    规则（你订正后的最终版）：
    - 含 '+' 的，完全只看 '+' 之前那一部分来判定 A~E
      例如：C1+OCS, C2+Piecemeal, A+P.E. -> 只看前面的 C1/C2/A
    - 没有 '+' 时：
        * 如果包含 piecemeal -> Piecemeal
        * 如果包含 ocs       -> OCS
        * 否则从文本中找 A~E 的字母（含 C1/C2 之类）
    """

    if pd.isna(pkg):
        return "Unknown"

    text = str(pkg).strip()
    text_lower = text.lower()

    # 如果有 +，只取 + 前面的部分
    if "+" in text_lower:
        main_part = text_lower.split("+")[0].strip()
    else:
        main_part = text_lower

    main_up = main_part.upper()

    # 无 + 时才认 Piecemeal/OCS 大类
    if "+" not in text_lower:
        if "PIECEMEAL".upper() in main_up:
            return "Piecemeal"
        if "OCS" in main_up:
            return "OCS"

    # 从 main_part 中找 A~E 类（允许后面带数字，如 C1/C2）
    m = re.search(r"\b([ABCDE])[0-9]*\b", main_up)
    if m:
        return m.group(1)

    return "Unknown"


# ===================== 1. 读取 Excel =====================

ops = pd.read_excel(ops_file, sheet_name=ops_sheet_name)
sop = pd.read_excel(sop_file, sheet_name=sop_sheet_name)

# 记住原始行号，方便回查
ops["Ops_row_no"] = ops.index + 2   # 默认表头在第1行
sop["SOP_row_no"] = sop.index + 2

# ===================== 2. 清理主键 =====================

# Ops 主键
ops["Clean_WO_Ops"] = (
    ops["Clean_WO_Ops"]
    .astype(str)
    .str.strip()
    .replace({"": np.nan})
)

# SOP 主键
sop["Clean_WO_SOP"] = (
    sop["Clean_WO_SOP"]
    .astype(str)
    .str.strip()
    .replace({"": np.nan})
)
sop["Clean_WC_SOP"] = (
    sop["Clean_WC_SOP"]
    .astype(str)
    .str.strip()
    .replace({"": np.nan})
)

# ===================== 3. 重复主键报告 =====================

ops_dup_report = ops[
    ops["Clean_WO_Ops"].notna() &
    ops.duplicated("Clean_WO_Ops", keep=False)
].sort_values("Clean_WO_Ops")

sop_wo_dup_report = sop[
    sop["Clean_WO_SOP"].notna() &
    sop.duplicated("Clean_WO_SOP", keep=False)
].sort_values("Clean_WO_SOP")

sop_wc_dup_report = sop[
    sop["Clean_WC_SOP"].notna() &
    sop.duplicated("Clean_WC_SOP", keep=False)
].sort_values("Clean_WC_SOP")

# ===================== 4. 构造统一 Key & SOP Long 表 =====================

# Ops 用 Clean_WO_Ops
ops["Key"] = ops["Clean_WO_Ops"]

# SOP 拆成 WO 和 WC 两条形式
sop_wo = sop.copy()
sop_wo["Key"] = sop_wo["Clean_WO_SOP"]
sop_wo["SOP_key_type"] = "WO"

sop_wc = sop.copy()
sop_wc["Key"] = sop_wc["Clean_WC_SOP"]
sop_wc["SOP_key_type"] = "WC"

sop_long = pd.concat([sop_wo, sop_wc], ignore_index=True)
sop_long = sop_long.dropna(subset=["Key"])

# ===================== 5. 全外连接合并 =====================

merged = ops.merge(
    sop_long,
    on="Key",
    how="outer",
    suffixes=("_Ops", "_SOP"),
    indicator=True
)

# Match 标记
merged["Match_flag"] = merged["_merge"].map({
    "both": "Matched",
    "left_only": "Ops_only",
    "right_only": "SOP_only"
})

# 匹配类型（WO / WC）
merged["Matched_key_type"] = merged["SOP_key_type"].fillna("")

# WO/WC 分裂的 SOP 行只计 1 条：优先 Matched，再 SOP_only，最后 Ops_only；WO 优先于 WC
match_priority = {"Matched": 0, "SOP_only": 1, "Ops_only": 2}
key_priority = {"WO": 0, "WC": 1}

sop_rows = merged[merged["SOP_row_no"].notna()].copy()
sop_rows["_match_pr"] = sop_rows["Match_flag"].map(match_priority).astype(float).fillna(3)
sop_rows["_key_pr"] = sop_rows["SOP_key_type"].map(key_priority).astype(float).fillna(2)
sop_rows["_priority"] = sop_rows[["_match_pr", "_key_pr"]].apply(tuple, axis=1)
primary_sop_idx = sop_rows.groupby("SOP_row_no")["_priority"].idxmin()

merged["Use_for_counts"] = merged["SOP_row_no"].isna()
merged.loc[primary_sop_idx, "Use_for_counts"] = True

# ===================== 6. Zone 字段合并 =====================

# Zone 优先取 SOP 的 Zone 列，再回退到 Ops
zone_ops_cols = [c for c in merged.columns if c.startswith("Zone") and c.endswith("_Ops")]
zone_sop_cols = [c for c in merged.columns if c.startswith("Zone") and c.endswith("_SOP")]
zone_plain_cols = [c for c in merged.columns if c == "Zone"]

if zone_sop_cols or zone_ops_cols or zone_plain_cols:
    zone_chain = []
    if zone_sop_cols:
        zone_chain.append(merged[zone_sop_cols[0]])
    if zone_ops_cols:
        zone_chain.append(merged[zone_ops_cols[0]])
    if zone_plain_cols:
        zone_chain.append(merged[zone_plain_cols[0]])
    merged["Zone"] = pd.concat(zone_chain, axis=1).bfill(axis=1).iloc[:, 0]
    # drop other Zone* columns
    drop_cols = set(zone_ops_cols + zone_sop_cols + zone_plain_cols)
    drop_cols.discard("Zone")
    merged = merged.drop(columns=list(drop_cols), errors="ignore")

# ===================== 7. Package 归类（只保留一个大类列） =====================

# 原始 package：优先 Ops，其次 SOP
merged["Package_raw"] = merged["PACKAGE_Ops"].combine_first(merged["PACKAGE_SOP"])

# 归类为标准大类
merged["Package_std"] = merged["Package_raw"].apply(normalize_package)

# Package 排序用 rank
package_order = ["A", "B", "C", "D", "E", "Piecemeal", "OCS", "Unknown"]
merged["Package_rank"] = merged["Package_std"].apply(
    lambda x: package_order.index(x) if x in package_order else 999
)

# Match 排序用 rank
match_rank = {"Matched": 0, "Ops_only": 1, "SOP_only": 2}
merged["Match_rank"] = merged["Match_flag"].map(match_rank)

# ===================== 8. 一对多 / 多对一 匹配检测 =====================

matched_rows = merged[merged["Match_flag"] == "Matched"].copy()

# 一个 Ops key 匹配了多条 SOP（看 SOP_row_no 是否 >1）
multi_ops_to_sop = matched_rows[
    matched_rows["Clean_WO_Ops"].notna()
].groupby("Clean_WO_Ops").filter(
    lambda g: g["SOP_row_no"].nunique() > 1
)

# 一个 SOP 行匹配了多条 Ops（按 SOP_row_no 分组）
multi_sop_to_ops = matched_rows[
    matched_rows["SOP_row_no"].notna()
].groupby("SOP_row_no").filter(
    lambda g: g["Clean_WO_Ops"].nunique() > 1
)

# ===================== 9. 合并结果排序 =====================

# Zone 可能是 float/string，这里按升序排，2 会在 4 前
merged = merged.sort_values(
    by=["Zone", "Package_rank", "Match_rank", "Clean_WO_Ops", "Key"],
    ascending=[True, True, True, True, True]
)

# ===================== 10. 按 Package 统计 Match / Only =====================

summary_source = merged[merged["Use_for_counts"]]

pkg_summary = summary_source.pivot_table(
    index="Package_std",
    columns="Match_flag",
    values="Key",
    aggfunc="count",
    fill_value=0
).reset_index()

# 确保所有三个列都存在
for col in ["Matched", "Ops_only", "SOP_only"]:
    if col not in pkg_summary.columns:
        pkg_summary[col] = 0

pkg_summary["Total"] = (
    pkg_summary["Matched"] +
    pkg_summary["Ops_only"] +
    pkg_summary["SOP_only"]
)
pkg_summary["Ops_total"] = pkg_summary["Matched"] + pkg_summary["Ops_only"]
pkg_summary["SOP_total"] = pkg_summary["Matched"] + pkg_summary["SOP_only"]

# 按 package_order 排序
pkg_summary["Package_rank"] = pkg_summary["Package_std"].apply(
    lambda x: package_order.index(x) if x in package_order else 999
)
pkg_summary = pkg_summary.sort_values("Package_rank").drop(columns=["Package_rank"])

# ===================== 11. Match 自检信息（打印在控制台） =====================

pair_count = len(matched_rows)
ops_matched_keys = matched_rows["Clean_WO_Ops"].nunique()
# SOP 侧用 Key 去重（因为 Key 就是 Clean_WO_SOP / Clean_WC_SOP）
sop_matched_keys = matched_rows["Key"].nunique()

print("=== Match 计数自检 ===")
print("匹配对数量（Merged Matched 行数）:", pair_count)
print("Ops 侧去重主键数 (Clean_WO_Ops):  ", ops_matched_keys)
print("SOP 侧去重主键数 (Key):          ", sop_matched_keys)

if ops_matched_keys != sop_matched_keys:
    print("\n⚠ 提示：Ops/SOP 去重主键数不一致，多半存在一对多 / 多对一匹配。")
    print("   请查看 Excel 中的 'Ops_to_Multi_SOP' 与 'SOP_to_Multi_Ops' sheet。")
else:
    print("\n✅ Ops/SOP 去重主键数一致。")

# ===================== 12. 写入 Excel 多个 Sheet =====================

def write_output(path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        merged.to_excel(writer, sheet_name="Merged", index=False)
        ops_dup_report.to_excel(writer, sheet_name="Dup_Ops_Key", index=False)
        sop_wo_dup_report.to_excel(writer, sheet_name="Dup_SOP_WO", index=False)
        sop_wc_dup_report.to_excel(writer, sheet_name="Dup_SOP_WC", index=False)
        multi_ops_to_sop.to_excel(writer, sheet_name="Ops_to_Multi_SOP", index=False)
        multi_sop_to_ops.to_excel(writer, sheet_name="SOP_to_Multi_Ops", index=False)
        pkg_summary.to_excel(writer, sheet_name="Package_Summary", index=False)

try:
    write_output(output_file)
    final_path = output_file
except PermissionError:
    alt_path = output_file.replace(".xlsx", "_new.xlsx")
    write_output(alt_path)
    final_path = alt_path
    print(f"\n⚠️ 原文件被占用，已写入备用文件: {alt_path}")

print("\n🎉 全部完成！结果已保存到：", final_path)
