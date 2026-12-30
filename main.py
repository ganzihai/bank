#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""消费账单整理工具。

读取微信支付、美团、京东、淘宝、1688 导出的账单文件，完成：

1. 平台账单与微信支付账单去重（重复的微信支付记录清除）；
2. 退款订单与其退款记录一并清除；
3. 标注时间接近、金额接近的疑似重复订单（优惠券导致金额不一致）；
4. 剔除收入（收款/红包）与中性交易（信用卡还款/提现/充值/分付还款）；
5. 按日期输出消费清单，并单独输出金额 >= 100 元的大额清单。

用法：
    python main.py --input /data/input --output /data/output
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import warnings
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

warnings.filterwarnings("ignore")

COLUMNS = ["平台", "时间", "商户", "商品", "金额", "支付方式", "单号", "状态", "备注"]

SIGNATURES = {
    "wechat": {"交易时间", "交易类型", "收/支"},
    "meituan": {"交易创建时间", "交易成功时间", "订单标题"},
    "alibaba": {"订单编号", "货品总价(元)", "实付款(元)"},
    "jd": {"订单号", "订单时间", "店铺名称"},
    "taobao": {"订单号", "订单提交时间", "商品链接"},
}

PLATFORM_NAME = {"wechat": "微信支付", "meituan": "美团", "jd": "京东", "taobao": "淘宝", "alibaba": "1688"}

REFUND_WORDS = ("退款",)
CANCEL_WORDS = ("取消", "关闭", "退款", "失效")


# --------------------------------------------------------------------------- #
# 基础工具
# --------------------------------------------------------------------------- #
def read_text(path: Path) -> str:
    for enc in ("utf-8-sig", "gbk", "gb18030"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"无法识别文件编码：{path}")


def load_rows(path: Path) -> list[list[str]]:
    if path.suffix.lower() == ".csv":
        text = read_text(path)
        return [[(c or "").strip() for c in row] for row in csv.reader(io.StringIO(text))]
    df = pd.read_excel(path, header=None, dtype=str)
    return [["" if pd.isna(v) else str(v).strip() for v in row] for row in df.values]


def detect_kind(rows: list[list[str]]) -> tuple[str | None, int | None]:
    for i, row in enumerate(rows[:60]):
        cells = {c for c in row if c}
        for kind, sig in SIGNATURES.items():
            if sig <= cells:
                return kind, i
    return None, None


def parse_dt(value: str):
    text = str(value or "").strip()
    if not text or text in ("-", "/"):
        return None
    ts = pd.to_datetime(text, errors="coerce")
    return None if pd.isna(ts) else ts.to_pydatetime()


def parse_money(value: str):
    text = str(value or "").strip().replace("¥", "").replace("￥", "").replace(",", "").replace("元", "")
    if not text or text in ("-", "/"):
        return None
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def clean_name(text: str) -> str:
    text = str(text or "")
    text = re.sub(r"-\s*\d{10,}.*$", "", text)          # 去掉美团订单号后缀
    text = re.sub(r"-美团App-.*$", "", text)
    text = re.sub(r"美团收银\d+", "", text)
    text = re.sub(r"订单详情$", "", text)
    text = re.sub(r"[\s\-—_·•()（）【】\[\]/\\:：,，.。|+]", "", text)
    text = re.sub(r"\d+", "", text)
    return text.strip().lower()


def name_sim(a: str, b: str) -> float:
    a, b = clean_name(a), clean_name(b)
    if not a or not b:
        return 0.0
    if a in b or b in a:
        return 0.9
    return SequenceMatcher(None, a, b).ratio()


def cell(row: list[str], header: list[str], name: str, default: str = "") -> str:
    try:
        idx = header.index(name)
    except ValueError:
        return default
    return row[idx] if idx < len(row) else default


# --------------------------------------------------------------------------- #
# 账单解析
# --------------------------------------------------------------------------- #
def parse_wechat(rows: list[list[str]], hidx: int, filename: str) -> pd.DataFrame:
    header = [c.strip() for c in rows[hidx]]
    records = []
    for raw in rows[hidx + 1:]:
        row = list(raw) + [""] * (len(header) - len(raw))
        ts = parse_dt(cell(row, header, "交易时间"))
        amount = parse_money(cell(row, header, "金额(元)"))
        if ts is None or amount is None:
            continue
        records.append({
            "平台": "微信支付",
            "时间": ts,
            "商户": cell(row, header, "交易对方"),
            "商品": cell(row, header, "商品"),
            "金额": amount,
            "支付方式": cell(row, header, "支付方式"),
            "单号": cell(row, header, "交易单号"),
            "状态": cell(row, header, "当前状态"),
            "备注": cell(row, header, "备注"),
            "收支": cell(row, header, "收/支"),
            "类型": cell(row, header, "交易类型"),
            "商户单号": cell(row, header, "商户单号"),
            "来源文件": filename,
        })
    return pd.DataFrame(records)


def parse_meituan(rows: list[list[str]], hidx: int, filename: str) -> pd.DataFrame:
    header = [c.strip() for c in rows[hidx]]
    records = []
    for raw in rows[hidx + 1:]:
        row = list(raw) + [""] * (len(header) - len(raw))
        ts = parse_dt(cell(row, header, "交易成功时间")) or parse_dt(cell(row, header, "交易创建时间"))
        amount = parse_money(cell(row, header, "实付金额")) or parse_money(cell(row, header, "订单金额"))
        if ts is None or amount is None:
            continue
        title = cell(row, header, "订单标题")
        records.append({
            "平台": "美团",
            "时间": ts,
            "商户": re.sub(r"\s*订单详情$", "", re.sub(r"-\d{10,}$", "", title)),
            "商品": title,
            "金额": amount,
            "支付方式": cell(row, header, "支付方式"),
            "单号": cell(row, header, "交易单号"),
            "状态": "",
            "备注": cell(row, header, "备注"),
            "收支": cell(row, header, "收/支"),
            "类型": cell(row, header, "交易类型"),
            "商户单号": cell(row, header, "商家单号"),
            "来源文件": filename,
        })
    return pd.DataFrame(records)


def parse_platform(rows: list[list[str]], hidx: int, kind: str, filename: str) -> pd.DataFrame:
    header = [c.strip() for c in rows[hidx]]
    if kind == "alibaba":
        id_col, time_col, merchant_col, amount_col = "订单编号", "订单付款时间", "卖家公司名", "实付款(元)"
        item_col, status_col = "货品标题", "订单状态"
    elif kind == "jd":
        id_col, time_col, merchant_col, amount_col = "订单号", "订单时间", "店铺名称", "实付金额"
        item_col, status_col = "商品名称", "订单状态"
    else:
        id_col, time_col, merchant_col, amount_col = "订单号", "订单提交时间", "店铺名称", "实付金额"
        item_col, status_col = "商品名称", "订单状态"

    orders = []
    current = None
    for raw in rows[hidx + 1:]:
        row = list(raw) + [""] * (len(header) - len(raw))
        order_id = cell(row, header, id_col)
        item = cell(row, header, item_col)
        if order_id:
            if current:
                orders.append(current)
            current = {
                "id": order_id,
                "time": parse_dt(cell(row, header, time_col)),
                "merchant": cell(row, header, merchant_col),
                "amount": parse_money(cell(row, header, amount_col)),
                "status": cell(row, header, status_col),
                "pay": cell(row, header, "支付方式"),
                "items": [item] if item else [],
            }
        elif current is not None and item:
            current["items"].append(item)
    if current:
        orders.append(current)

    records = []
    for o in orders:
        if o["time"] is None or o["amount"] is None:
            continue
        items = [i for i in dict.fromkeys(o["items"]) if i]
        records.append({
            "平台": PLATFORM_NAME[kind],
            "时间": o["time"],
            "商户": o["merchant"],
            "商品": " | ".join(items)[:200],
            "金额": o["amount"],
            "支付方式": o["pay"] or ("支付宝" if kind in ("taobao", "alibaba") else ""),
            "单号": o["id"],
            "状态": o["status"],
            "备注": "",
            "收支": "支出",
            "类型": "订单",
            "商户单号": "",
            "来源文件": filename,
        })
    return pd.DataFrame(records)


def load_bills(input_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame, list[str], list[str]]:
    wx_frames, plat_frames, used, skipped = [], [], [], []
    files = sorted(
        p for p in input_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".csv") and not p.name.startswith("~$")
    )
    for path in files:
        try:
            rows = load_rows(path)
        except Exception as exc:  # noqa: BLE001
            skipped.append(f"{path.name}（读取失败：{exc}）")
            continue
        kind, hidx = detect_kind(rows)
        if kind is None:
            skipped.append(f"{path.name}（无法识别的账单格式）")
            continue
        if kind == "wechat":
            wx_frames.append(parse_wechat(rows, hidx, path.name))
        elif kind == "meituan":
            plat_frames.append(parse_meituan(rows, hidx, path.name))
        else:
            plat_frames.append(parse_platform(rows, hidx, kind, path.name))
        used.append(path.name)

    def _cat(frames):
        if not frames:
            return pd.DataFrame(columns=COLUMNS + ["收支", "类型", "商户单号", "来源文件"])
        df = pd.concat(frames, ignore_index=True)
        return df[df["时间"].notna()].reset_index(drop=True)

    return _cat(wx_frames), _cat(plat_frames), used, skipped


def infer_period_from_text(texts: list[str]):
    starts, ends = [], []
    for text in texts:
        for m in re.finditer(r"起始时间：\[([^\]]+)\]", text):
            ts = parse_dt(m.group(1))
            if ts:
                starts.append(ts)
        for m in re.finditer(r"终止时间：\[([^\]]+)\]", text):
            ts = parse_dt(m.group(1))
            if ts:
                ends.append(ts)
    if starts and ends:
        return min(starts), max(ends)
    return None


# --------------------------------------------------------------------------- #
# 规则处理
# --------------------------------------------------------------------------- #
def drop_platform_cancelled(plat: pd.DataFrame, removed: list[dict]) -> pd.DataFrame:
    keep = []
    for _, row in plat.iterrows():
        status = str(row["状态"])
        if any(w in status for w in CANCEL_WORDS):
            removed.append(_removed_row(row, f"平台订单状态为「{status}」，不计入消费"))
            continue
        keep.append(row)
    return pd.DataFrame(keep, columns=plat.columns) if keep else plat.iloc[0:0]


def pair_platform_refunds(plat: pd.DataFrame, removed: list[dict]) -> pd.DataFrame:
    refunds = plat[plat["收支"] == "收入"]
    expenses = plat[plat["收支"] != "收入"]
    claimed: set[int] = set()
    for idx, refund in refunds.iterrows():
        best, best_score = None, None
        for jdx, exp in expenses.iterrows():
            if jdx in claimed:
                continue
            diff = refund["金额"] - exp["金额"]
            if abs(diff) > max(0.02, refund["金额"] * 0.012):
                continue
            seconds = (refund["时间"] - exp["时间"]).total_seconds()
            if seconds < 0 or seconds > 7 * 86400:
                continue
            score = (0 if name_sim(refund["商户"], exp["商户"]) >= 0.5 else 1, abs(seconds))
            if best is None or score < best_score:
                best, best_score = jdx, score
        if best is not None:
            claimed.add(best)
    if claimed:
        for jdx in claimed:
            removed.append(_removed_row(expenses.loc[jdx], "已退款：消费记录与退款记录一并清除"))
    for _, refund in refunds.iterrows():
        removed.append(_removed_row(refund, "退款记录，不计入消费"))
    kept = expenses.drop(index=list(claimed), errors="ignore")
    return kept.reset_index(drop=True)


def pair_wechat_refunds(wx: pd.DataFrame, removed: list[dict]) -> pd.DataFrame:
    """剔除退款记录与被退款的消费，返回剩余记录。"""
    refund_rows = wx[(wx["收支"] == "收入") & wx["类型"].astype(str).str.contains("退款")]
    expenses = wx[wx["收支"] == "支出"]
    claimed: set[int] = set()
    for _, refund in refund_rows.iterrows():
        best, best_score = None, None
        for jdx, exp in expenses.iterrows():
            if jdx in claimed:
                continue
            diff = refund["金额"] - exp["金额"]
            if abs(diff) > max(0.02, refund["金额"] * 0.012):
                continue
            seconds = (refund["时间"] - exp["时间"]).total_seconds()
            if seconds < 0 or seconds > 10 * 86400:
                continue
            score = (
                0 if name_sim(refund["商户"], exp["商户"]) >= 0.5 else 1,
                0 if str(exp["状态"]).find("退款") >= 0 else 1,
                abs(seconds),
            )
            if best is None or score < best_score:
                best, best_score = jdx, score
        if best is not None:
            claimed.add(best)

    for jdx in claimed:
        removed.append(_removed_row(expenses.loc[jdx], "已退款：消费与退款记录一并清除"))
    for _, refund in refund_rows.iterrows():
        removed.append(_removed_row(refund, "退款记录，不计入消费"))

    rest = expenses.drop(index=list(claimed), errors="ignore")
    refunded = rest["状态"].astype(str).str.contains("退款")
    for _, row in rest[refunded].iterrows():
        removed.append(_removed_row(row, "订单已全额退款，不计入消费"))

    dropped = refund_rows.index.union(pd.Index(list(claimed))).union(rest[refunded].index)
    keep = wx.drop(index=dropped)
    return keep.sort_values("时间").reset_index(drop=True)


def split_non_consumption(wx: pd.DataFrame, removed: list[dict]) -> pd.DataFrame:
    neutral = wx["收支"] == "/"
    income = wx["收支"] == "收入"
    for _, row in wx[neutral].iterrows():
        removed.append(_removed_row(row, "中性交易（信用卡还款/提现/充值/分付还款），不计入消费"))
    for _, row in wx[income].iterrows():
        removed.append(_removed_row(row, "收入（收款/红包），不计入消费"))
    return wx[~neutral & ~income].reset_index(drop=True)


def wechat_channel(row) -> str:
    ttype = str(row["类型"])
    if "转账" in ttype:
        return "微信转账"
    if "二维码" in ttype:
        return "微信扫码"
    if "商户消费" in ttype:
        return "微信商户"
    return "微信支付"


def product_merchant(product: str) -> str:
    text = str(product)
    text = text.split("-美团App-")[0]
    return text


def match_duplicates(plat: pd.DataFrame, wx: pd.DataFrame):
    """平台账单与微信支付账单去重，返回（保留的微信记录, 重复对列表）。"""
    claimed: set[int] = set()
    pairs = []
    for _, order in plat.iterrows():
        best, best_score = None, None
        for jdx, item in wx.iterrows():
            if jdx in claimed:
                continue
            seconds = abs((item["时间"] - order["时间"]).total_seconds())
            diff = round(order["金额"] - item["金额"], 2)
            if diff < -0.011:
                continue
            if diff > max(6.0, order["金额"] * 0.4):
                continue
            platform = order["平台"]
            sim = name_sim(order["商户"], product_merchant(item["商品"]))
            if platform == "美团":
                if seconds > 15 * 60:
                    continue
                if not (sim >= 0.45 or str(item["商户"]) == "美团"):
                    continue
            elif platform == "京东":
                id_hit = bool(order["单号"]) and (
                    str(order["单号"]) in str(item["商品"]) or str(order["单号"]) in str(item["商户单号"])
                )
                if not id_hit and (seconds > 30 * 60 or abs(diff) > 0.011):
                    continue
            else:  # 淘宝 / 1688
                merchant_hit = ("淘宝" in str(item["商户"])) if platform == "淘宝" else (
                    "阿里巴巴" in str(item["商户"]) or "1688" in str(item["商户"])
                )
                if not merchant_hit or seconds > 3 * 3600 or abs(diff) > 0.011:
                    continue
            score = (abs(diff), seconds)
            if best is None or score < best_score:
                best, best_score, best_diff, best_sim = jdx, score, diff, sim
        if best is not None:
            claimed.add(best)
            item = wx.loc[best]
            pairs.append({
                "platform": order,
                "wechat": item,
                "time_diff": (item["时间"] - order["时间"]).total_seconds() / 60,
                "amount_diff": best_diff,
                "suspected": best_diff > 0.011 or best_sim < 0.5,
            })
    rest = wx.drop(index=list(claimed), errors="ignore").reset_index(drop=True)
    return rest, pairs


def _removed_row(row, reason: str) -> dict:
    return {
        "日期": row["时间"].date() if hasattr(row["时间"], "date") else row["时间"],
        "时间": row["时间"],
        "平台": row.get("平台", ""),
        "商户": row.get("商户", ""),
        "商品": str(row.get("商品", ""))[:100],
        "金额": row.get("金额", 0),
        "收支": row.get("收支", ""),
        "剔除原因": reason,
    }


# --------------------------------------------------------------------------- #
# 输出
# --------------------------------------------------------------------------- #
def build_records(plat: pd.DataFrame, wx: pd.DataFrame, notes: dict | None = None) -> pd.DataFrame:
    notes = notes or {}
    rows = []
    for idx, r in plat.iterrows():
        rows.append({
            "日期": r["时间"].date(),
            "时间": r["时间"],
            "平台": r["平台"],
            "商户": r["商户"],
            "商品": str(r["商品"])[:200],
            "金额": round(float(r["金额"]), 2),
            "支付方式": r["支付方式"] or "—",
            "单号": r["单号"],
            "备注": notes.get(idx, ""),
        })
    for _, r in wx.iterrows():
        note = str(r["备注"])
        rows.append({
            "日期": r["时间"].date(),
            "时间": r["时间"],
            "平台": wechat_channel(r),
            "商户": r["商户"],
            "商品": str(r["商品"])[:200] if str(r["商品"]) not in ("/", "nan") else str(r["类型"]),
            "金额": round(float(r["金额"]), 2),
            "支付方式": r["支付方式"] if str(r["支付方式"]) not in ("/", "nan") else "—",
            "单号": r["单号"],
            "备注": note if note not in ("/", "", "nan") else "",
        })
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.sort_values("时间").reset_index(drop=True)
    df.insert(0, "序号", range(1, len(df) + 1))
    return df


def write_workbook(path: Path, period, consumption: pd.DataFrame, suspected: pd.DataFrame,
                   removed: pd.DataFrame, stats: dict, skipped: list[str], files: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="xlsxwriter", datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        workbook = writer.book
        fmt = {
            "title": workbook.add_format({"bold": True, "font_size": 16, "font_color": "#1F4E79"}),
            "label": workbook.add_format({"bold": True, "font_color": "#1F4E79"}),
            "note": workbook.add_format({"font_color": "#7F7F7F", "font_size": 9}),
            "header": workbook.add_format({
                "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E79",
                "align": "center", "valign": "vcenter", "border": 1, "border_color": "#BFBFBF",
            }),
            "text": workbook.add_format({"border": 1, "border_color": "#D9D9D9", "valign": "vcenter"}),
            "wrap": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "valign": "vcenter", "text_wrap": True,
            }),
            "money": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "#,##0.00", "valign": "vcenter",
            }),
            "pct": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "0.0%", "valign": "vcenter",
            }),
            "date": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "yyyy-mm-dd", "valign": "vcenter",
            }),
            "time": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "hh:mm:ss", "valign": "vcenter",
            }),
            "int": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "valign": "vcenter", "align": "center",
            }),
            "money_b": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "#,##0.00",
                "valign": "vcenter", "bold": True,
            }),
            "diff": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "num_format": "0.00",
                "valign": "vcenter", "font_color": "#C00000",
            }),
            "warn": workbook.add_format({
                "border": 1, "border_color": "#D9D9D9", "valign": "vcenter",
                "bg_color": "#FFF2CC", "text_wrap": True,
            }),
        }
        _write_summary(workbook, fmt, period, consumption, removed, stats, skipped, files)
        _write_list(writer, workbook, fmt, "消费清单", consumption)
        _write_list(
            writer, workbook, fmt, "大额消费(≥100元)",
            consumption[consumption["金额"] >= 100].reset_index(drop=True) if not consumption.empty else consumption,
        )
        _write_suspected(writer, workbook, fmt, suspected)
        _write_removed(writer, workbook, fmt, removed)


def _write_summary(workbook, fmt, period, consumption, removed, stats, skipped, files):
    ws = workbook.add_worksheet("汇总")
    ws.hide_gridlines(2)
    ws.set_column("A:A", 40)
    ws.set_column("B:B", 10)
    ws.set_column("C:C", 14)
    ws.set_column("D:D", 10)
    ws.set_column("E:E", 4)
    ws.set_column("F:F", 12)
    ws.set_column("G:G", 8)
    ws.set_column("H:H", 14)

    ws.write("A1", "消费账单整理汇总", fmt["title"])
    ws.write("A2", "统计周期", fmt["label"])
    ws.write("B2", f"{period[0]:%Y-%m-%d} ~ {period[1]:%Y-%m-%d}")
    ws.write("D2", "生成方式", fmt["note"])
    ws.write("F2", "bank 账单整理镜像", fmt["note"])
    ws.write("A3", "消费合计", fmt["label"])
    ws.write_number("B3", len(consumption), fmt["int"])
    ws.write("C3", "笔", fmt["text"])
    ws.write_number("D3", round(float(consumption["金额"].sum()), 2) if not consumption.empty else 0, fmt["money_b"])

    # 平台分布
    ws.write("A5", "按平台统计", fmt["label"])
    for col, name in enumerate(["平台", "笔数", "金额(元)", "占比"]):
        ws.write(5, col, name, fmt["header"])
    total = float(consumption["金额"].sum()) if not consumption.empty else 0.0
    row = 6
    if not consumption.empty:
        grouped = consumption.groupby("平台", as_index=False).agg(笔数=("金额", "size"), 金额=("金额", "sum"))
        grouped = grouped.sort_values("金额", ascending=False)
        for _, g in grouped.iterrows():
            ws.write(row, 0, g["平台"], fmt["text"])
            ws.write_number(row, 1, int(g["笔数"]), fmt["int"])
            ws.write_number(row, 2, round(float(g["金额"]), 2), fmt["money"])
            ws.write_number(row, 3, round(float(g["金额"]) / total, 4) if total else 0, fmt["pct"])
            row += 1
    ws.write(row, 0, "合计", fmt["money_b"])
    ws.write_number(row, 1, len(consumption), fmt["int"])
    ws.write_number(row, 2, round(total, 2), fmt["money_b"])
    ws.write_number(row, 3, 1 if total else 0, fmt["pct"])

    # 按日汇总（右侧）
    start_col = 5
    ws.write(4, start_col, "按日期统计", fmt["label"])
    for i, name in enumerate(["日期", "笔数", "金额(元)"]):
        ws.write(5, start_col + i, name, fmt["header"])
    drow = 6
    if not consumption.empty:
        daily = consumption.groupby("日期", as_index=False).agg(笔数=("金额", "size"), 金额=("金额", "sum"))
        for _, d in daily.iterrows():
            ws.write_datetime(drow, start_col, pd.Timestamp(d["日期"]).to_pydatetime(), fmt["date"])
            ws.write_number(drow, start_col + 1, int(d["笔数"]), fmt["int"])
            ws.write_number(drow, start_col + 2, round(float(d["金额"]), 2), fmt["money"])
            drow += 1
        ws.write(drow, start_col, "合计", fmt["money_b"])
        ws.write_number(drow, start_col + 1, len(consumption), fmt["int"])
        ws.write_number(drow, start_col + 2, round(total, 2), fmt["money_b"])

    # 剔除统计
    row = max(row + 3, 8)
    ws.write(row, 0, "剔除记录统计", fmt["label"])
    row += 1
    for col, name in enumerate(["剔除类型", "笔数", "金额(元)"]):
        ws.write(row, col, name, fmt["header"])
    row += 1
    if not removed.empty:
        removed_stats = removed.groupby("剔除原因", as_index=False).agg(笔数=("金额", "size"), 金额=("金额", "sum"))
        removed_stats = removed_stats.sort_values("笔数", ascending=False)
        for _, g in removed_stats.iterrows():
            ws.write(row, 0, g["剔除原因"], fmt["wrap"])
            ws.write_number(row, 1, int(g["笔数"]), fmt["int"])
            ws.write_number(row, 2, round(float(g["金额"]), 2), fmt["money"])
            ws.set_row(row, 30)
            row += 1

    # 说明（放在所有表格下方，避免与右侧按日统计重叠）
    notes = [
        "1. 平台账单与微信支付账单重复时，清除微信支付侧记录；金额存在差异的（优惠券/立减）在「疑似重复」页标注。",
        "2. 退款订单（含平台退款、微信退款）连同对应消费记录一并清除。",
        "3. 收入（收款/红包）与中性交易（信用卡还款/提现/充值/分付还款）不计入消费。",
        "4. 「大额消费(≥100元)」页为金额 ≥ 100.00 元的清单，其余明细见「消费清单」。",
    ]
    notes_row = max(row, drow) + 2
    ws.merge_range(notes_row, 0, notes_row, 7, "处理规则", fmt["label"])
    for i, note in enumerate(notes):
        ws.merge_range(notes_row + 1 + i, 0, notes_row + 1 + i, 7, note, fmt["note"])

    meta_row = notes_row + len(notes) + 2
    ws.merge_range(meta_row, 0, meta_row, 7, f"账单文件：{'、'.join(files) if files else '—'}", fmt["note"])
    if skipped:
        ws.merge_range(meta_row + 1, 0, meta_row + 1, 7, f"已跳过：{'；'.join(skipped)}", fmt["note"])
    if stats.get("周期外忽略"):
        ws.merge_range(
            meta_row + 2, 0, meta_row + 2, 7,
            f"周期外订单：{stats['周期外忽略']} 笔（不在统计周期内，已忽略）", fmt["note"],
        )


def _write_list(writer, workbook, fmt, sheet_name: str, df: pd.DataFrame):
    df = df.copy()
    if df.empty:
        df = pd.DataFrame(columns=["序号", "日期", "时间", "平台", "商户", "商品/说明", "金额(元)", "支付方式", "单号", "备注"])
    else:
        df = df.rename(columns={"商品": "商品/说明", "金额": "金额(元)"})
        df = df[["序号", "日期", "时间", "平台", "商户", "商品/说明", "金额(元)", "支付方式", "单号", "备注"]]
    df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1, header=False)

    ws = writer.sheets[sheet_name]
    ws.hide_gridlines(2)
    widths = [6, 12, 10, 14, 26, 46, 12, 20, 30, 30]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    for col, name in enumerate(df.columns):
        ws.write(0, col, name, fmt["header"])
    ws.set_row(0, 24)
    ws.freeze_panes(1, 0)
    if len(df):
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    for r in range(len(df)):
        values = df.iloc[r]
        ws.write_number(r + 1, 0, int(values["序号"]), fmt["int"])
        ws.write_datetime(r + 1, 1, pd.Timestamp(values["日期"]).to_pydatetime(), fmt["date"])
        ws.write_datetime(r + 1, 2, pd.Timestamp(values["时间"]).to_pydatetime(), fmt["time"])
        for col in (3, 4, 7, 8, 9):
            ws.write(r + 1, col, str(values[df.columns[col]]), fmt["wrap"] if col in (4, 9) else fmt["text"])
        ws.write(r + 1, 5, str(values["商品/说明"]), fmt["wrap"])
        ws.write_number(r + 1, 6, float(values["金额(元)"]), fmt["money"])
    ws.write(len(df) + 1, 0, "合计", fmt["money_b"])
    ws.write_number(len(df) + 1, 6, round(float(df["金额(元)"].sum()), 2) if len(df) else 0, fmt["money_b"])


def _write_suspected(writer, workbook, fmt, df: pd.DataFrame):
    name = "疑似重复"
    columns = ["日期", "平台订单时间", "平台订单商户", "平台订单金额", "微信支付时间",
               "微信支付商户", "微信支付金额", "时间差(分钟)", "金额差(元)", "判定说明"]
    if df.empty:
        df = pd.DataFrame(columns=columns)
    df.to_excel(writer, sheet_name=name, index=False, startrow=2, header=False)
    ws = writer.sheets[name]
    ws.hide_gridlines(2)
    if df.empty:
        ws.write(0, 0, "未发现疑似重复订单。", fmt["note"])
        return
    ws.write(0, 0, "疑似重复订单：平台账单与微信支付账单时间接近、金额接近，已按同一笔订单处理，仅保留平台记录，请核对。", fmt["label"])
    widths = [12, 20, 26, 14, 20, 26, 14, 14, 12, 50]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    for col, col_name in enumerate(columns):
        ws.write(2, col, col_name, fmt["header"])
    ws.set_row(2, 24)
    ws.freeze_panes(3, 0)
    ws.autofilter(2, 0, len(df) + 2, len(df.columns) - 1)
    for r in range(len(df)):
        v = df.iloc[r]
        ws.write_datetime(r + 3, 0, pd.Timestamp(v["日期"]).to_pydatetime(), fmt["date"])
        ws.write_datetime(r + 3, 1, pd.Timestamp(v["平台订单时间"]).to_pydatetime(), fmt["time"])
        ws.write(r + 3, 2, str(v["平台订单商户"]), fmt["text"])
        ws.write_number(r + 3, 3, float(v["平台订单金额"]), fmt["money"])
        ws.write_datetime(r + 3, 4, pd.Timestamp(v["微信支付时间"]).to_pydatetime(), fmt["time"])
        ws.write(r + 3, 5, str(v["微信支付商户"]), fmt["text"])
        ws.write_number(r + 3, 6, float(v["微信支付金额"]), fmt["money"])
        ws.write_number(r + 3, 7, float(v["时间差(分钟)"]), fmt["diff"])
        ws.write_number(r + 3, 8, float(v["金额差(元)"]), fmt["diff"])
        ws.write(r + 3, 9, str(v["判定说明"]), fmt["warn"])


def _write_removed(writer, workbook, fmt, removed: pd.DataFrame):
    name = "已剔除明细"
    cols = ["日期", "时间", "平台", "商户", "商品", "金额", "收支", "剔除原因"]
    if removed.empty:
        df = pd.DataFrame(columns=cols)
    else:
        df = removed[cols].sort_values("时间").reset_index(drop=True)
    df.to_excel(writer, sheet_name=name, index=False)
    ws = writer.sheets[name]
    ws.hide_gridlines(2)
    widths = [12, 20, 14, 26, 40, 12, 8, 46]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    ws.freeze_panes(1, 0)
    if len(df):
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    for r in range(len(df)):
        v = df.iloc[r]
        ws.write_datetime(r + 1, 0, pd.Timestamp(v["日期"]).to_pydatetime(), fmt["date"])
        ws.write_datetime(r + 1, 1, pd.Timestamp(v["时间"]).to_pydatetime(), fmt["time"])
        ws.write(r + 1, 2, str(v["平台"]), fmt["text"])
        ws.write(r + 1, 3, str(v["商户"]), fmt["text"])
        ws.write(r + 1, 4, str(v["商品"]), fmt["wrap"])
        ws.write_number(r + 1, 5, float(v["金额"]), fmt["money"])
        ws.write(r + 1, 6, str(v["收支"]), fmt["int"])
        ws.write(r + 1, 7, str(v["剔除原因"]), fmt["wrap"])


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def process(input_dir, output_dir, start: str | None = None, end: str | None = None) -> dict:
    """处理账单目录并生成工作簿，返回处理结果摘要。"""
    input_dir = Path(input_dir)
    output_dir = Path(output_dir)
    if not input_dir.is_dir():
        raise FileNotFoundError(f"输入目录不存在：{input_dir}")

    texts = []
    for p in input_dir.rglob("*"):
        if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".csv") and not p.name.startswith("~$"):
            try:
                texts.append(read_text(p))
            except Exception:  # noqa: BLE001
                continue

    wx, plat, used, skipped = load_bills(input_dir)
    if wx.empty and plat.empty:
        raise ValueError("未找到可识别的账单文件（微信支付 / 美团 / 京东 / 淘宝 / 1688）")

    if start and end:
        period = (parse_dt(start), parse_dt(end))
        if period[0] is None or period[1] is None:
            raise ValueError("日期格式不正确，应为 2026-12-01 这样的格式")
    else:
        period = infer_period_from_text(texts)
    if period is None:
        all_times = pd.concat([wx["时间"], plat["时间"]]) if not plat.empty else wx["时间"]
        period = (min(all_times), max(all_times))
    start, end = period
    if end.hour == 0 and end.minute == 0 and end.second == 0:
        end = end.replace(hour=23, minute=59, second=59)

    # 平台订单仅保留统计周期内记录
    if not plat.empty:
        in_period = (plat["时间"] >= start) & (plat["时间"] <= end)
        out_of_period = int((~in_period).sum())
        plat = plat[in_period].reset_index(drop=True)
    else:
        out_of_period = 0

    removed: list[dict] = []

    # 规则 2：平台退款订单（消费 + 退款一并清除）；已取消订单剔除
    if not plat.empty:
        plat = drop_platform_cancelled(plat, removed)
        plat = pair_platform_refunds(plat, removed)

    # 规则 2/4：微信退款（消费与退款一并清除），再剔除收入与中性交易
    if not wx.empty:
        wx = pair_wechat_refunds(wx, removed)
        wx = split_non_consumption(wx, removed)

    # 规则 1/3：平台账单与微信支付去重
    suspected_pairs = []
    if not plat.empty and not wx.empty:
        wx, suspected_pairs = match_duplicates(plat, wx)
        for p in suspected_pairs:
            removed.append(_removed_row(p["wechat"], f"与{p['platform']['平台']}订单重复，已清除微信支付记录"))

    consumption = build_records(plat, wx, {
        p["platform"].name: f"微信实付¥{p['wechat']['金额']:.2f}（优惠¥{p['amount_diff']:.2f}）"
        for p in suspected_pairs if p["amount_diff"] > 0.011
    })
    removed_df = pd.DataFrame(removed)
    if removed_df.empty:
        removed_df = pd.DataFrame(columns=["日期", "时间", "平台", "商户", "商品", "金额", "收支", "剔除原因"])

    suspected_df = pd.DataFrame([
        {
            "日期": p["platform"]["时间"].date(),
            "平台订单时间": p["platform"]["时间"],
            "平台订单商户": p["platform"]["商户"],
            "平台订单金额": round(float(p["platform"]["金额"]), 2),
            "微信支付时间": p["wechat"]["时间"],
            "微信支付商户": (
                product_merchant(p["wechat"]["商品"]) if p["platform"]["平台"] == "美团" else p["wechat"]["商户"]
            ),
            "微信支付金额": round(float(p["wechat"]["金额"]), 2),
            "时间差(分钟)": round(p["time_diff"], 1),
            "金额差(元)": round(p["amount_diff"], 2),
            "判定说明": (
                f"时间接近、金额接近，平台实付多 {p['amount_diff']:.2f} 元（疑似优惠券/立减），按同一订单处理"
                if p["amount_diff"] > 0.011
                else "时间接近、金额一致，商户名称不同，按同一订单处理，请核对"
            ),
        }
        for p in suspected_pairs if p["suspected"]
    ])
    if not suspected_df.empty:
        suspected_df = suspected_df.sort_values("日期").reset_index(drop=True)

    stats = {
        "重复笔数": len(suspected_pairs),
        "疑似重复笔数": len(suspected_df),
        "周期外忽略": out_of_period,
    }

    stamp = f"{start:%Y%m%d}-{end:%Y%m%d}"
    out_path = output_dir / f"消费账单整理_{stamp}.xlsx"
    write_workbook(out_path, (start, end), consumption, suspected_df, removed_df, stats, skipped, used)

    total = round(float(consumption["金额"].sum()), 2) if not consumption.empty else 0.0
    large = consumption[consumption["金额"] >= 100] if not consumption.empty else consumption
    return {
        "path": out_path,
        "filename": out_path.name,
        "period": (start, end),
        "files": used,
        "skipped": skipped,
        "count": len(consumption),
        "total": total,
        "large_count": len(large),
        "large_total": round(float(large["金额"].sum()), 2) if len(large) else 0.0,
        "duplicates": len(suspected_pairs),
        "suspected": len(suspected_df),
        "removed": len(removed_df),
        "out_of_period": out_of_period,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="消费账单整理工具")
    parser.add_argument("--input", default="/data/input", help="账单文件所在目录")
    parser.add_argument("--output", default="/data/output", help="工作簿输出目录")
    parser.add_argument("--start", help="统计开始日期，如 2026-12-01")
    parser.add_argument("--end", help="统计结束日期，如 2026-12-31")
    args = parser.parse_args()

    try:
        result = process(args.input, args.output, args.start, args.end)
    except FileNotFoundError as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 2
    except ValueError as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 3

    start, end = result["period"]
    print(f"统计周期：{start:%Y-%m-%d} ~ {end:%Y-%m-%d}")
    print(f"识别账单：{'、'.join(result['files']) if result['files'] else '无'}")
    if result["skipped"]:
        print(f"跳过文件：{'；'.join(result['skipped'])}")
    print(f"消费记录：{result['count']} 笔，合计 {result['total']:.2f} 元")
    print(f"大额(≥100)：{result['large_count']} 笔，合计 {result['large_total']:.2f} 元")
    print(f"平台/微信重复：{result['duplicates']} 笔（其中金额不一致疑似重复 {result['suspected']} 笔）")
    print(f"剔除记录：{result['removed']} 笔（收入/中性交易/退款/重复）")
    print(f"工作簿已生成：{result['path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
