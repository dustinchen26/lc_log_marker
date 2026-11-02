#!/usr/bin/env python3
"""
lc_log_marker.py — iDRAC Lifecycle Log 分類、標色、關聯分析工具

用法:
    python lc_log_marker.py                     ← 處理本程式所在資料夾內所有 *Lifecycle Log*.csv
    python lc_log_marker.py <檔案或 *.csv> [...] [-o 輸出.xlsx] [--show-level 1|2]
    第一次執行會自動安裝 pandas、openpyxl（需要網路）。

    • 輸入：iDRAC GUI / TSR 匯出的 Lifecycle Log.csv（欄位 Timestamp, Sequence, Severity, Event Code, Message），
      也接受同欄位的 .xlsx。
    • 輸出：<檔名>_marked.xlsx，含四個工作表
        Summary     — 系統資訊、事件計數（公式）、韌體更新歷程、BIOS Recovery 關聯分析
        LC Log      — 全部 log，新增 Show? 與 Event 欄位，依類別標色
        Key Events  — 只列 Show? = V 的事件，可直接貼 JIRA
        Legend      — 顏色與分類規則說明

演算法概要:
    1. 依 Sequence 由小到大處理（iDRAC 時鐘可能在重開機時跳動，Sequence 才是可靠順序）。
    2. 規則分類：每筆依「Event Code + Message 正規表示式」比對 RULES 表，第一個符合的規則
       決定 Event 標籤、顏色群組與重要度（1 = 關鍵、2 = 相關、3 = 雜訊）。
    3. 狀態追蹤：韌體更新 job 由 RED110 的套件檔名判斷元件與版本（BIOS 0.0.5 → 005、iDRAC _X14、
       FPGA 046），再用 JID 把 RED054 / JCP0xx 串回同一個更新；SUP0516/0518 由訊息判斷元件。
    4. 關聯分析：每個 UEFI0298（BIOS Recovery 開始）往前找最近的 SWC5022/5023 error code（trigger）
       與最近的 BIOS SUP0518（更新完成），往後找 UEFI0299 與之後的影響（EasyRestore、NIC 變化、
       BIOS 版本變化、Job 失敗）。trigger 那一筆強制標成 Show? = V。
    5. 輸出：重要度 <= show-level 的事件 Show? = V；依顏色群組上色；雜訊用灰字。

要新增或調整分類，只需修改下方 RULES 與 STYLES。
"""
import argparse
import importlib
import re
import subprocess
import sys
from collections import Counter, defaultdict
from pathlib import Path

# ----------------------------------------------------------------------------
# 自動檢查並安裝需要的套件（pandas、openpyxl）
# ----------------------------------------------------------------------------
REQUIRED = {"pandas": "pandas", "openpyxl": "openpyxl"}   # import 名稱 : pip 套件名稱


def _pip(*args):
    return subprocess.call([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", *args])


def ensure_packages():
    missing = []
    for mod, pkg in REQUIRED.items():
        try:
            importlib.import_module(mod)
        except ImportError:
            missing.append(pkg)
    if not missing:
        return
    print(f"[INFO] 缺少套件 {missing}，開始自動安裝 ...")
    # 確認 pip 存在
    if subprocess.call([sys.executable, "-m", "pip", "--version"],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL) != 0:
        print("[INFO] 找不到 pip，嘗試用 ensurepip 安裝 ...")
        subprocess.call([sys.executable, "-m", "ensurepip", "--upgrade"])
    rc = _pip(*missing)
    if rc != 0:
        print("[INFO] 一般安裝失敗，改用 --user 安裝 ...")
        rc = _pip("--user", *missing)
    if rc != 0:
        print("\n[ERR] 自動安裝失敗。請確認網路或公司 proxy，或手動執行：")
        print(f'      "{sys.executable}" -m pip install {" ".join(missing)}')
        print("      若需要 proxy：加上 --proxy http://帳號:密碼@proxy主機:port")
        sys.exit(1)
    importlib.invalidate_caches()
    import site
    try:                                   # --user 安裝後讓本次執行就找得到
        sp = site.getusersitepackages()
        if sp not in sys.path:
            sys.path.append(sp)
    except Exception:  # noqa: BLE001
        pass
    print("[INFO] 套件安裝完成。\n")


# Windows 主控台中文輸出
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

ensure_packages()

import pandas as pd  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

# ----------------------------------------------------------------------------
# 顏色群組（fill, font color, bold）。顏色沿用 JIT-412014 手工標記檔的慣例。
# ----------------------------------------------------------------------------
STYLES = {
    "recovery":    dict(fill="FFC000", font="000000", bold=True,  desc="BIOS Recovery 開始／完成／失敗"),
    "verify570":   dict(fill="FFC7CE", font="C00000", bold=True,  desc="BiosImgVerifyFail(570)：會觸發 Recovery"),
    "verify":      dict(fill=None,     font="000000", bold=False, desc="BiosImgVerifyFail(534/563/其他)：SPDM 驗證失敗，不擋開機"),
    "bios_update": dict(fill="E2EFDA", font="000000", bold=False, desc="BIOS 更新 job"),
    "bios_ver":    dict(fill="C6E0B4", font="000000", bold=True,  desc="BIOS 版本變化（PR36）"),
    "idrac":       dict(fill="DDEBF7", font="000000", bold=False, desc="iDRAC 更新／重開"),
    "fpga":        dict(fill="E4DFEC", font="000000", bold=False, desc="FPGA／CPLD 更新"),
    "fw_other":    dict(fill="EDEDED", font="000000", bold=False, desc="其他元件韌體更新（NIC、SSD…）"),
    "easyrestore": dict(fill="F8CBAD", font="000000", bold=False, desc="EasyRestore（New system board）"),
    "nvram":       dict(fill="FFFF00", font="000000", bold=False, desc="NVRAM_CLR jumper，BIOS 設定回預設"),
    "nic":         dict(fill="D9E1F2", font="000000", bold=False, desc="NIC 裝置出現／消失／版本變化"),
    "job_fail":    dict(fill="FCE4D6", font="C00000", bold=True,  desc="Job 失敗、更新失敗"),
    "uefi":        dict(fill="FFF2CC", font="000000", bold=False, desc="其他 UEFI 事件（記憶體、POST 錯誤…）"),
    "power":       dict(fill=None,     font="000000", bold=False, desc="開關機、CPU reset、電源指令"),
    "hw":          dict(fill=None,     font="000000", bold=False, desc="硬體健康（風扇、溫度、電壓、Heater）"),
    "noise":       dict(fill=None,     font="A6A6A6", bold=False, desc="登入、重複訊息、TSR 收集等雜訊"),
    "default":     dict(fill=None,     font="000000", bold=False, desc="未分類"),
}

# ----------------------------------------------------------------------------
# 分類規則：依序比對，第一個符合者生效。
#   codes : Event Code 清單或 regex（字串以 ^ 開頭視為 regex）
#   msg   : Message regex（可省略）
#   label : Event 標籤，可用 {code} {ver} 等由 fn 填入；或 callable(row, ctx) -> str
#   style : STYLES 的 key
#   level : 1 關鍵（預設 Show?=V）、2 相關、3 雜訊
# ----------------------------------------------------------------------------
def _err_code(msg):
    m = re.search(r"Code (\d+)", msg)
    return m.group(1) if m else "?"

RULES = [
    # --- BIOS Recovery ---
    dict(codes=["UEFI0298", "UEFI0299"], label="BIOS Recovery", style="recovery", level=1),
    dict(codes=["UEFI0301"], label="BIOS Recovery Fail", style="recovery", level=1),
    # --- BIOS image verify (SPDM / BIOSAuth) ---
    dict(codes=["SWC5022", "SWC5023"], msg=r"Code 570", label="BiosImgVerifyFail(570)", style="verify570", level=1),
    dict(codes=["SWC5022", "SWC5023"], label=lambda r, c: f"BiosImgVerifyFail({_err_code(r['Message'])})", style="verify", level=2),
    # --- EasyRestore / NVRAM ---
    dict(codes=r"^BAR\d+", label="EasyRestore", style="easyrestore", level=1),
    dict(codes=["UEFI0033"], label="NVRAM_CLR", style="nvram", level=2),
    # --- Version change / devices ---
    dict(codes=["PR36"], msg=r"BIOS firmware", label="BIOS Version Change", style="bios_ver", level=1),
    dict(codes=["PR36"], msg=r"Current version:NA|Previous version:NA", label="NIC Inventory Refresh", style="noise", level=3),
    dict(codes=["PR36"], msg=r"E8\d\d|Ethernet|NIC", label="NIC FW Change", style="nic", level=1),
    dict(codes=["PR7"], msg=r"Ethernet|NIC", label="NIC Detected", style="nic", level=1),
    dict(codes=["PR8"], msg=r"Ethernet|NIC", label="NIC Not Detected", style="nic", level=1),
    dict(codes=["PR7", "PR8", "PR36"], label="Device Change", style="nic", level=2),
    # --- Job / update failures ---
    dict(codes=["JCP042", "RED097", "SUP0519", "SUP0520", "SUP0530"], label="__JOBFAIL__", style="job_fail", level=1),
    # --- Firmware update flow（label 由狀態追蹤填入）---
    dict(codes=["RED052", "RED054", "RED110", "SUP0516", "SUP0518", "SUP0563", "JCP037", "JCP027",
                "SUP1901", "SUP1903", "SUP1904", "SUP1905", "SUP1906", "SUP1911", "SUP0200",
                "RED002", "RED029", "RED030", "RED055"], label="__FWUPDATE__", style="fw_other", level=2),
    dict(codes=["RAC0182"], label="iDRAC Reboot", style="idrac", level=2),
    dict(codes=["SWC9014", "SWC9042"], label="FPGA/CPLD Auth OK", style="power", level=3),
    # --- Power ---
    dict(codes=["SYS1000"], label="System ON", style="power", level=2),
    dict(codes=["SYS1001"], label="System OFF", style="power", level=2),
    dict(codes=["SYS1003"], label="CPU Reset", style="power", level=2),
    dict(codes=["SYS1005"], label="Host Power-down", style="power", level=3),
    dict(codes=r"^RAC07\d\d", label="Power Command", style="power", level=2),
    # --- Other UEFI / memory ---
    dict(codes=r"^UEFI\d+", label=lambda r, c: f"UEFI({r['Event Code']})", style="uefi", level=2),
    dict(codes=r"^MEM\d+", label="Memory", style="uefi", level=2),
    # --- HW health ---
    dict(codes=r"^(FAN|TMP|VLT|HTR|RDU|LCS|PSU|PWR|AMP|CPU)\d+", label=lambda r, c: f"HW Health({re.match(r'[A-Z]+', r['Event Code']).group()})", style="hw", level=3),
    # --- Noise ---
    dict(codes=r"^(USR|LOG|SRV|IPA|WRK|SYS3|SYS5|SEC|LIC|DIS|SWC19|SWC01|THRM|JCP0(01|29|36|45)|RAC1195)", label="", style="noise", level=3),
]

# 套件檔名 → 元件 / 版本
PKG_RULES = [
    (r"BIOS", "BIOS", lambda n: (re.search(r"_(\d+\.\d+\.\d+)\.EXE", n, re.I) or [None, "?"])[1].replace(".", "")),
    (r"iDRAC", "iDRAC", lambda n: (re.search(r"_(X\d+|A\d+)\.EXE", n, re.I) or [None, "?"])[1]),
    (r"FPGA|CPLD", "FPGA", lambda n: (re.search(r"_(\d{3})\.\d{3}\.\d{3}", n) or [None, "?"])[1]),
    (r"Network", "NIC", lambda n: (re.search(r"_(\d+\.\d+\.\d+(?:\.\d+)?)_", n) or [None, "?"])[1]),
    (r"SSD|NVMe|Express-Flash", "SSD", lambda n: (re.search(r"_(\d+\.\d+\.\d+)_", n) or [None, "?"])[1]),
]
COMP_STYLE = {"BIOS": "bios_update", "iDRAC": "idrac", "FPGA": "fpga"}


def comp_from_package(msg):
    m = re.search(r"Downloading the (\S+) update package", msg)
    if not m:
        return None
    name = m.group(1)
    for pat, comp, ver in PKG_RULES:
        if re.search(pat, name, re.I):
            return comp, ver(name)
    return "FW", name


def comp_from_sup(msg):
    if "PowerEdge BIOS" in msg:
        v = re.search(r"version (\d+\.\d+\.\d+)", msg)
        return "BIOS", v.group(1).replace(".", "") if v else "?"
    if "iDRAC" in msg:
        return "iDRAC", None
    if "FPGA" in msg or "CPLD" in msg:
        v = re.search(r"version (\d{3})\.", msg)
        return "FPGA", v.group(1) if v else "?"
    if "NIC" in msg:
        v = re.search(r"version (\S+?)\.?$", msg)
        return "NIC", v.group(1) if v else "?"
    if "SSD" in msg or "Disk" in msg:
        return "SSD", None
    return None


def match_rule(row):
    code, msg = row["Event Code"], row["Message"]
    for r in RULES:
        c = r["codes"]
        ok = re.match(c, code) if isinstance(c, str) else code in c
        if ok and (not r.get("msg") or re.search(r["msg"], msg)):
            return r
    return None


# ----------------------------------------------------------------------------
# 讀檔
# ----------------------------------------------------------------------------
def load(path):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        df = pd.read_excel(p, dtype=str)
    else:
        df = pd.read_csv(p, dtype=str, encoding="utf-8-sig")
    df.columns = [c.strip() for c in df.columns]
    need = ["Timestamp", "Sequence", "Severity", "Event Code", "Message"]
    miss = [c for c in need if c not in df.columns]
    if miss:
        raise ValueError(f"{p.name} 缺少欄位: {miss}")
    df = df[need].fillna("")
    df["Sequence"] = pd.to_numeric(df["Sequence"], errors="coerce").fillna(0).astype(int)
    df["_t"] = pd.to_datetime(df["Timestamp"], errors="coerce", utc=True)
    return df.sort_values("Sequence").reset_index(drop=True)


# ----------------------------------------------------------------------------
# 分類 + 狀態追蹤
# ----------------------------------------------------------------------------
def classify(df):
    labels, styles, levels = [], [], []
    pending = None             # 最近一次 RED110 的 (comp, ver)
    jid_map = {}               # JID -> (comp, ver)
    last_ver = {}              # comp -> ver（SUP 訊息沒寫版本時沿用）

    def fw_label(comp, ver):
        return f"{comp} Update({ver})" if ver else f"{comp} Update"

    for _, row in df.iterrows():
        code, msg = row["Event Code"], row["Message"]
        rule = match_rule(row)
        if rule is None:
            label, style, level = "", "default", 2
        else:
            lab = rule["label"]
            label = lab(row, None) if callable(lab) else lab
            style, level = rule["style"], rule["level"]

        jid = re.search(r"(JID_\d+|RID_\d+)", msg)
        if label == "__FWUPDATE__":
            comp = ver = None
            if code == "RED110":
                cv = comp_from_package(msg)
                if cv:
                    pending = cv
                    comp, ver = cv
            elif code in ("RED054", "JCP027", "JCP037") and jid:
                if code == "RED054" and pending:
                    jid_map[jid.group(1)] = pending
                comp, ver = jid_map.get(jid.group(1)) or ((pending if code == "RED054" else None) or (None, None))
            elif code in ("SUP0516", "SUP0518", "SUP0563", "SUP0200"):
                cv = comp_from_sup(msg)
                if cv:
                    comp, ver = cv
                    if comp == "iDRAC" and pending and pending[0] == "iDRAC":
                        ver = pending[1]
                    if ver is None:
                        ver = last_ver.get(comp)
            elif code.startswith("SUP19"):
                if pending and pending[0] == "iDRAC":
                    comp, ver = pending
            if comp:
                last_ver[comp] = ver
                label = fw_label(comp, ver)
                style = COMP_STYLE.get(comp, "fw_other")
                level = 1 if comp == "BIOS" and code in ("RED110", "SUP0516", "SUP0518") else 2
            else:
                label, style, level = "FW Update", "fw_other", 3
        elif label == "__JOBFAIL__":
            cv = jid_map.get(jid.group(1)) if jid else None
            label = f"Job Fail({cv[0]})" if cv else "Job Fail"
            level = 1 if cv else 2          # 與韌體更新 job 有關才列為關鍵
        elif label == "NIC FW Change":
            pv = re.search(r"Previous version:([^\s,]+)", msg)
            cv2 = re.search(r"Current version:([^\s,]+)", msg)
            if pv and cv2 and pv.group(1) == cv2.group(1):
                label, style, level = "NIC Inventory Refresh", "noise", 3   # 版本沒變，只是重新盤點
            elif not re.search(r"E825|Embedded", msg):
                level = 2                                                  # 外插網卡：相關但非關鍵

        labels.append(label)
        styles.append(style)
        levels.append(level)

    df["Event"], df["_style"], df["_level"] = labels, styles, levels

    # RED052 / RAC0182：往後 10 秒內有 RED110 / 往前有 iDRAC SUP0516 時沿用其標籤
    for i in df.index[df["Event Code"] == "RED052"]:
        for j in range(i + 1, min(i + 6, len(df))):
            if df.at[j, "Event Code"] == "RED110":
                df.loc[i, ["Event", "_style", "_level"]] = df.loc[j, ["Event", "_style", "_level"]].values
                break
    for i in df.index[df["Event Code"] == "RAC0182"]:
        for j in range(i - 1, max(i - 15, -1), -1):
            if df.at[j, "Event"].startswith("iDRAC Update"):
                df.at[i, "Event"] = df.at[j, "Event"]
                break
    return df


# ----------------------------------------------------------------------------
# 關聯分析：BIOS Recovery
# ----------------------------------------------------------------------------
def analyze_recovery(df, after_hours=6):
    out = []
    idx_start = df.index[df["Event Code"] == "UEFI0298"].tolist()
    for i in idx_start:
        t0 = df.at[i, "_t"]
        rec = dict(start_seq=df.at[i, "Sequence"], start=df.at[i, "Timestamp"])
        # trigger：往前最近 SWC5022/5023（最多 40 筆、10 分鐘內）
        rec["trigger_code"], rec["trigger_time"], trig_i = "", "", None
        for j in range(i - 1, max(i - 40, -1), -1):
            if df.at[j, "Event Code"] in ("SWC5022", "SWC5023"):
                if pd.notna(t0) and pd.notna(df.at[j, "_t"]) and (t0 - df.at[j, "_t"]).total_seconds() > 600:
                    break
                rec["trigger_code"] = _err_code(df.at[j, "Message"])
                rec["trigger_time"] = df.at[j, "Timestamp"]
                trig_i = j
                break
        # 最近 BIOS 更新完成
        rec["bios_update"], rec["sec_after_update"] = "", ""
        for j in range(i - 1, -1, -1):
            if df.at[j, "Event Code"] == "SUP0518" and "BIOS" in df.at[j, "Message"]:
                rec["bios_update"] = df.at[j, "Event"]
                if pd.notna(t0) and pd.notna(df.at[j, "_t"]):
                    rec["sec_after_update"] = int((t0 - df.at[j, "_t"]).total_seconds())
                break
        # 結束
        end_i = next((j for j in range(i + 1, len(df)) if df.at[j, "Event Code"] in ("UEFI0299", "UEFI0301")), None)
        rec["end"] = df.at[end_i, "Timestamp"] if end_i is not None else ""
        rec["result"] = ("完成" if df.at[end_i, "Event Code"] == "UEFI0299" else "失敗") if end_i is not None else "未結束"
        rec["duration"] = ""
        if end_i is not None and pd.notna(t0) and pd.notna(df.at[end_i, "_t"]):
            s = int((df.at[end_i, "_t"] - t0).total_seconds())
            rec["duration"] = f"{s // 60}m{s % 60:02d}s"
        # 之後影響
        eff = Counter()
        if end_i is not None:
            nxt = next((j for j in idx_start if j > i), len(df))
            for j in range(end_i + 1, nxt):
                if pd.notna(df.at[j, "_t"]) and pd.notna(t0) and (df.at[j, "_t"] - t0).total_seconds() > after_hours * 3600:
                    break
                ev = df.at[j, "Event"]
                if ev in ("EasyRestore", "NIC Detected", "NIC Not Detected", "NIC FW Change", "BIOS Version Change") or ev.startswith("Job Fail"):
                    eff[ev] += 1
        rec["effects"] = "、".join(f"{k}×{v}" for k, v in eff.items()) or "—"
        if trig_i is not None:
            df.at[trig_i, "_level"] = 1
            if rec["trigger_code"] != "570":
                df.at[trig_i, "_style"] = "verify570"
        out.append(rec)
    return out


def fw_history(df):
    rows = []
    for _, r in df[df["Event Code"] == "SUP0518"].iterrows():
        rows.append([r["Timestamp"], r["Sequence"], r["Event"], r["Message"]])
    return rows


# ----------------------------------------------------------------------------
# 輸出 Excel
# ----------------------------------------------------------------------------
FONT = "Arial"
THIN = Side(style="thin", color="D9D9D9")
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
COLS = ["Timestamp", "Sequence", "Severity", "Show?", "Event", "Event Code", "Message"]
WIDTHS = [26, 10, 13, 7, 24, 11, 110]


def style_cell(c, st, severity):
    s = STYLES.get(st, STYLES["default"])
    color = s["font"]
    if severity == "Critical" and st not in ("noise", "recovery", "hw"):   # 硬體健康的 Critical 太多，不上紅字
        color = "FF0000" if color == "000000" else color
    c.font = Font(name=FONT, size=10, color=color, bold=s["bold"])
    if s["fill"]:
        c.fill = PatternFill("solid", fgColor=s["fill"])
    c.border = Border(bottom=THIN)


def write_header(ws, row, cols, widths=None):
    for k, name in enumerate(cols, 1):
        c = ws.cell(row=row, column=k, value=name)
        c.fill, c.font = HDR_FILL, HDR_FONT
        c.alignment = Alignment(vertical="center")
        if widths:
            ws.column_dimensions[get_column_letter(k)].width = widths[k - 1]
    ws.row_dimensions[row].height = 20


def write_log_sheet(ws, view):
    write_header(ws, 1, COLS, WIDTHS)
    for r_i, (_, r) in enumerate(view.iterrows(), 2):
        vals = [r["Timestamp"], int(r["Sequence"]), r["Severity"], r["Show?"], r["Event"], r["Event Code"], r["Message"]]
        for k, v in enumerate(vals, 1):
            c = ws.cell(row=r_i, column=k, value=v)
            style_cell(c, r["_style"], r["Severity"])
        ws.cell(row=r_i, column=4).alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(len(view) + 1, 2)}"


def build(df, recs, src_name, out_path):
    wb = Workbook()
    ws_s = wb.active
    ws_s.title = "Summary"
    ws_log = wb.create_sheet("LC Log")
    ws_key = wb.create_sheet("Key Events")
    ws_leg = wb.create_sheet("Legend")

    view = df.sort_values("Sequence", ascending=False)  # 與 iDRAC 匯出相同：新到舊
    write_log_sheet(ws_log, view)
    write_log_sheet(ws_key, view[view["Show?"] == "V"])

    # ---- Summary ----
    tag = re.search(r"(KNX\d+|[A-Z0-9]{7})[\s_]*-[\s_]*Lifecycle", src_name)
    title = Font(name=FONT, size=14, bold=True, color="1F3864")
    h2 = Font(name=FONT, size=11, bold=True, color="1F3864")
    norm = Font(name=FONT, size=10)
    ws_s["A1"] = "Lifecycle Log 分類摘要"
    ws_s["A1"].font = title
    info = [
        ("來源檔案", src_name),
        ("Service Tag", tag.group(1) if tag else ""),
        ("時間範圍（依 Sequence）", f"{df['Timestamp'].iloc[0]}  →  {df['Timestamp'].iloc[-1]}"),
        ("Sequence 範圍", f"{df['Sequence'].min()} – {df['Sequence'].max()}"),
        ("總筆數", "=COUNTA('LC Log'!B:B)-1"),
        ("Show? = V 筆數", "=COUNTIF('LC Log'!D:D,\"V\")"),
    ]
    for k, (a, b) in enumerate(info, 3):
        ws_s.cell(row=k, column=1, value=a).font = Font(name=FONT, size=10, bold=True)
        ws_s.cell(row=k, column=2, value=b).font = norm

    r = 3 + len(info) + 1
    ws_s.cell(row=r, column=1, value="BIOS Recovery 關聯分析").font = h2
    r += 1
    rec_cols = ["#", "Recovery 開始", "Recovery 結束", "結果", "耗時", "Trigger Code", "Trigger 時間",
                "前一次 BIOS 更新", "更新完成→Recovery (秒)", "Recovery 後 6 小時內的影響"]
    write_header(ws_s, r, rec_cols)
    for n, rec in enumerate(recs, 1):
        vals = [n, rec["start"], rec["end"], rec["result"], rec["duration"], rec["trigger_code"],
                rec["trigger_time"], rec["bios_update"], rec["sec_after_update"], rec["effects"]]
        for k, v in enumerate(vals, 1):
            c = ws_s.cell(row=r + n, column=k, value=v)
            c.font = Font(name=FONT, size=10, bold=(k == 6), color="C00000" if (k == 6 and v == "570") else "000000")
            c.border = Border(bottom=THIN)
    if not recs:
        ws_s.cell(row=r + 1, column=1, value="此 log 沒有 BIOS Recovery（UEFI0298）").font = norm
    r += max(len(recs), 1) + 2

    ws_s.cell(row=r, column=1, value="事件計數（公式，隨 LC Log 工作表變動）").font = h2
    r += 1
    write_header(ws_s, r, ["Event", "筆數", "Show? = V"])
    order = (df[df["Event"] != ""].groupby("Event")["_level"].min().sort_values().index.tolist())
    for n, ev in enumerate(order, 1):
        ws_s.cell(row=r + n, column=1, value=ev).font = norm
        ws_s.cell(row=r + n, column=2, value=f"=COUNTIF('LC Log'!E:E,A{r + n})").font = norm
        ws_s.cell(row=r + n, column=3, value=f"=COUNTIFS('LC Log'!E:E,A{r + n},'LC Log'!D:D,\"V\")").font = norm
        st = df.loc[df["Event"] == ev, "_style"].iloc[0]
        if STYLES[st]["fill"]:
            ws_s.cell(row=r + n, column=1).fill = PatternFill("solid", fgColor=STYLES[st]["fill"])
    r += len(order) + 2

    ws_s.cell(row=r, column=1, value="韌體更新完成紀錄（SUP0518）").font = h2
    r += 1
    write_header(ws_s, r, ["Timestamp", "Sequence", "Event", "Message"])
    for n, row in enumerate(fw_history(df), 1):
        for k, v in enumerate(row, 1):
            ws_s.cell(row=r + n, column=k, value=v).font = norm

    for col, w in zip("ABCDEFGHIJ", [26, 26, 26, 10, 10, 13, 26, 18, 22, 60]):
        ws_s.column_dimensions[col].width = w

    # ---- Legend ----
    write_header(ws_leg, 1, ["顏色群組", "說明", "範例 Event"], [16, 52, 40])
    examples = defaultdict(set)
    for ev, st in zip(df["Event"], df["_style"]):
        if ev:
            examples[st].add(ev)
    for n, (k, s) in enumerate(STYLES.items(), 2):
        c = ws_leg.cell(row=n, column=1, value=k)
        style_cell(c, k, "")
        ws_leg.cell(row=n, column=2, value=s["desc"]).font = norm
        ws_leg.cell(row=n, column=3, value="、".join(sorted(examples.get(k, []))[:4])).font = norm
    n = len(STYLES) + 3
    notes = [
        "Show? = V：重要度 1 的事件（Recovery、570、BIOS 更新、EasyRestore、NIC 變化、Job 失敗），以及 Recovery 前的 trigger。",
        "Severity = Critical 的列為紅字（硬體健康類除外，避免干擾）。",
        "順序以 Sequence 為準；iDRAC 重開機前後 Timestamp 可能跳動。",
        "分類規則在 lc_log_marker.py 的 RULES / STYLES，可自行增修。",
    ]
    for k, t in enumerate(notes):
        ws_leg.cell(row=n + k, column=1, value=t).font = norm

    wb.save(out_path)


def process(path, out=None, show_level=1):
    df = load(path)
    df = classify(df)
    recs = analyze_recovery(df)
    df["Show?"] = ["V" if lv <= show_level else "" for lv in df["_level"]]
    out = Path(out) if out else Path(path).with_name(Path(path).stem + "_marked.xlsx")
    build(df, recs, Path(path).name, out)
    n570 = sum(1 for r in recs if r["trigger_code"] == "570")
    print(f"[OK] {Path(path).name}: {len(df)} 筆, Show?=V {int((df['Show?'] == 'V').sum())} 筆, "
          f"BIOS Recovery {len(recs)} 次（trigger 570: {n570}） → {out}")
    return out


def main():
    ap = argparse.ArgumentParser(description="iDRAC Lifecycle Log 分類標色工具")
    ap.add_argument("inputs", nargs="*",
                    help="Lifecycle Log .csv / .xlsx，可用萬用字元；不給則處理本程式所在資料夾內所有 *Lifecycle*Log*.csv")
    ap.add_argument("-o", "--output", help="輸出檔名（只有一個輸入時有效）")
    ap.add_argument("--show-level", type=int, default=1, choices=[1, 2],
                    help="1 = 只標關鍵事件（預設）；2 = 連同 534/563、開關機等相關事件也標 V")
    a = ap.parse_args()
    files = expand_inputs(a.inputs)
    if not files:
        where = a.inputs or [str(Path(__file__).resolve().parent)]
        print(f"[ERR] 找不到 Lifecycle Log 檔案：{where}")
        sys.exit(1)
    print(f"[INFO] 共 {len(files)} 個檔案")
    ok = 0
    for p in files:
        try:
            process(p, a.output if len(files) == 1 else None, a.show_level)
            ok += 1
        except PermissionError:
            print(f"[ERR] {p.name}: 輸出檔被占用，請先關閉 Excel 中開啟的 _marked.xlsx 再執行", file=sys.stderr)
        except Exception as e:  # noqa: BLE001
            print(f"[ERR] {p.name}: {e}", file=sys.stderr)
    print(f"[DONE] 成功 {ok} / {len(files)}")


def expand_inputs(inputs):
    """Windows cmd 不會展開 *.csv，這裡自己展開；路徑中的 [ ] 等字元不影響。"""
    out = []
    if not inputs:
        base = Path(__file__).resolve().parent
        cands = sorted(base.glob("*.csv")) + sorted(base.glob("*.xlsx"))
        out = [p for p in cands if re.search(r"lifecycle.?log", p.name, re.I)]
    else:
        for item in inputs:
            p = Path(item)
            if any(ch in p.name for ch in "*?"):
                out += sorted(p.parent.glob(p.name))      # 只對檔名部分做萬用字元比對
            elif p.exists():
                out.append(p)
            else:
                print(f"[WARN] 找不到檔案：{item}")
    seen, res = set(), []
    for p in out:
        if p.stem.endswith("_marked") or p.name.startswith("~$"):
            continue
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            res.append(p)
    return res


if __name__ == "__main__":
    main()
