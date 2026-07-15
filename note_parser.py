#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
备注结构化解析脚本
输入: data/contracts.csv(由 clean_data.py 产出)
输出: data/contracts.csv(原地更新,追加 6 个备注解析列)

从备注自由文本中提取:
1. 付款方式(预付款/分期/一次性)
2. 是否租赁
3. 是否赠送
4. 是否升级
5. 结算比例(百分比)
6. 关联客户(备注中提及的其他客户名)
"""

import re
import csv
from collections import Counter
from pathlib import Path

INPUT_CSV = Path("data/contracts.csv")
OUTPUT_CSV = Path("data/contracts.csv")  # 原地更新


def parse_note_payment(note):
    """提取付款方式"""
    if not note:
        return "未识别"
    if re.search(r"预付款|预付|预存", note):
        if re.search(r"预付款.*扣|扣.*预付款|抵扣", note):
            return "预付款抵扣"
        return "预付款"
    if re.search(r"分期", note):
        return "分期"
    if re.search(r"一次性|全款|全额", note):
        return "一次性"
    if re.search(r"租赁|租用|月租|年租", note):
        return "租赁"
    # 默认
    if re.search(r"合同金额|合同款|已收|款已收|收齐|结清|付清", note):
        return "一次性(推测)"
    return "未识别"


def parse_note_rental(note):
    """是否租赁"""
    if not note:
        return "否"
    if re.search(r"租赁|租用|月租|年租|承租|出租", note):
        return "是"
    return "否"


def parse_note_free(note):
    """是否赠送/免费"""
    if not note:
        return "否"
    if re.search(r"赠送|免费|送(了|的|给)|不收费|免[费缴]", note):
        return "是"
    return "否"


def parse_note_upgrade(note):
    """是否涉及升级"""
    if not note:
        return "否"
    if re.search(r"升级|升(为|到|成)|扩充|加[购够]|新增.*用户|增加.*用户|扩展|扩[展充]", note):
        return "是"
    return "否"


def parse_note_settlement_ratio(note):
    """提取结算比例/折扣"""
    if not note:
        return ""
    # 百分比
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", note)
    if m:
        val = float(m.group(1))
        if 0 < val <= 100:
            # 判断是结算比例还是折扣
            if re.search(r"折", note[:m.start()] if m.start() > 0 else ""):
                pass  # 下面处理
            else:
                return f"{val}%"
    # 折扣表达: X折 / X.X折
    m = re.search(r"(\d+(?:\.\d+)?)\s*折", note)
    if m:
        val = float(m.group(1))
        if 0 < val <= 10:
            return f"{val}折"
        elif 10 < val <= 100:
            return f"{val/10}折"
    # 按比例结算: "按XX%结算" "按照合同金额XX%"
    m = re.search(r"按(?:照)?.*?(\d+(?:\.\d+)?)\s*%", note)
    if m:
        return f"{m.group(1)}%(结算)"
    # 固定金额结算
    m = re.search(r"按\s*(\d+(?:\.\d+)?)\s*[元万]", note)
    if m:
        return f"{m.group(1)}元(结算)"
    return ""


def parse_note_related_customer(note, current_customer_name):
    """提取备注中提到的关联客户名(排除当前客户自身)"""
    if not note:
        return ""
    # 查找"XX公司""XX有限公司""XX集团"等
    # 先清理当前客户名的简称
    curr_short = current_customer_name.replace("有限公司", "").replace("责任公司", "").strip() if current_customer_name else ""

    found = set()
    # 匹配 "XX有限公司" / "XX公司" / "XX集团"
    for m in re.finditer(r"([一-鿿（）\(\)　a-zA-Z]+?(?:有限公司|有限责任公司|集团|厂|店|中心|工作室))", note):
        name = m.group(1).strip()
        if name and len(name) >= 4:
            # 排除自身
            if curr_short and curr_short in name:
                continue
            if current_customer_name and name == current_customer_name:
                continue
            found.add(name)
    return "、".join(sorted(found)[:5])  # 最多取 5 个


def main():
    if not INPUT_CSV.exists():
        print(f"错误: 找不到 {INPUT_CSV}, 请先运行 clean_data.py")
        return

    # 读取
    rows = []
    with open(INPUT_CSV, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        fieldnames = reader.fieldnames
        for row in reader:
            rows.append(row)

    print(f"读取: {len(rows)} 条记录")

    # 新增 6 个解析列
    new_cols = [
        "備註_付款方式",
        "備註_是否租賃",
        "備註_是否贈送",
        "備註_是否升級",
        "備註_結算比例",
        "備註_關聯客戶",
    ]

    # 解析
    stats = {col: Counter() for col in new_cols}
    for row in rows:
        note = row.get("備註", "")
        cust_name = row.get("客戶名稱", "")

        row["備註_付款方式"] = parse_note_payment(note)
        row["備註_是否租賃"] = parse_note_rental(note)
        row["備註_是否贈送"] = parse_note_free(note)
        row["備註_是否升級"] = parse_note_upgrade(note)
        row["備註_結算比例"] = parse_note_settlement_ratio(note)
        row["備註_關聯客戶"] = parse_note_related_customer(note, cust_name)

        for col in new_cols:
            stats[col][row[col]] += 1

    # 输出
    out_fieldnames = list(fieldnames)
    for col in new_cols:
        if col not in out_fieldnames:
            out_fieldnames.append(col)

    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=out_fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)

    print(f"输出: {OUTPUT_CSV} ({len(rows)} 行 × {len(out_fieldnames)} 列)")

    # 统计
    print("\n=== 备注解析统计 ===")
    for col in new_cols:
        print(f"\n{col}:")
        for val, cnt in stats[col].most_common(10):
            if val:
                print(f"  {val}: {cnt}")
            else:
                print(f"  (空): {cnt}")

    # 判断未识别的比例
    total_with_notes = sum(1 for r in rows if r.get("備註", "").strip())
    unrecog = stats["備註_付款方式"].get("未识别", 0)
    print(f"\n备注总数: {total_with_notes}")
    print(f"付款方式未识别: {unrecog} ({100 * unrecog / max(total_with_notes, 1):.1f}%)")
    print("\n✅ 备注解析完成!")


if __name__ == "__main__":
    main()
