# -*- coding: utf-8 -*-
"""
MOPS 合併財報下載器
從公開資訊觀測站抓取指定公司的四大合併財報，輸出 txt + xlsx
"""
import io
import os
import sys
import time

try:
    import requests
    import pandas as pd
    import lxml  # noqa: F401  pandas.read_html(flavor='lxml') 需要
    import openpyxl  # noqa: F401  df.to_excel 寫 xlsx 需要
except ImportError as e:
    print(f"缺少必要套件: {e.name}")
    print("請先執行: pip install -r requirements.txt")
    print("或手動安裝: pip install requests pandas openpyxl lxml")
    print()
    print("如果你用 VSCode，請確認終端機現在用的 Python 跟你裝套件的 Python 是同一個：")
    print('  python -c "import sys; print(sys.executable)"')
    sys.exit(1)

REPORTS = [
    ("ajax_t164sb03", "合併資產負債表"),
    ("ajax_t164sb04", "合併綜合損益表"),
    ("ajax_t164sb05", "合併權益變動表"),
    ("ajax_t164sb06", "合併現金流量表"),
]

BASE_URL = "https://mopsov.twse.com.tw/mops/web/{}"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}


def fetch_report(endpoint: str, co_id: str, roc_year: str, season: str) -> str:
    """向 MOPS 抓單一報表的 HTML 原文（已解碼）"""
    data = {
        "encodeURIComponent": "1",
        "step": "1",
        "firstin": "1",
        "off": "1",
        "queryName": "co_id",
        "inpuType": "co_id",
        "TYPEK": "all",
        "isnew": "false",
        "co_id": co_id,
        "year": roc_year,
        "season": season,
    }
    resp = requests.post(BASE_URL.format(endpoint), data=data, headers=HEADERS, timeout=30)
    resp.encoding = "utf-8"  # MOPS 回傳 Content-Type: text/html; charset=UTF-8
    return resp.text


def parse_main_table(html: str) -> pd.DataFrame | None:
    """從回傳 HTML 中找出主要的財報表格（取面積最大的那張）"""
    try:
        tables = pd.read_html(io.StringIO(html), flavor="lxml")
    except ValueError:
        return None
    if not tables:
        return None
    main = max(tables, key=lambda t: t.shape[0] * t.shape[1])
    # 太小的應該是錯誤頁面，不是真資料
    if main.shape[0] < 3 or main.shape[1] < 2:
        return None
    return main


def _flatten_columns(df: pd.DataFrame) -> pd.DataFrame:
    """MOPS 表格常有多層欄位，攤平成單層字串方便輸出"""
    if isinstance(df.columns, pd.MultiIndex):
        df = df.copy()
        df.columns = [
            " / ".join(str(x) for x in tup if str(x) != "nan").strip()
            for tup in df.columns.to_flat_index()
        ]
    return df


def save_outputs(df: pd.DataFrame, out_dir: str, base_name: str) -> tuple[str, str]:
    """同時輸出 txt（tab 分隔）和 xlsx"""
    df = _flatten_columns(df)
    txt_path = os.path.join(out_dir, base_name + ".txt")
    xlsx_path = os.path.join(out_dir, base_name + ".xlsx")
    df.to_csv(txt_path, sep="\t", index=False, encoding="utf-8-sig")
    df.to_excel(xlsx_path, index=False)
    return txt_path, xlsx_path


def find_desktop() -> str:
    """跨平台找使用者桌面：支援 Windows / Mac / Linux、中英文、有無 OneDrive"""
    home = os.path.expanduser("~")
    candidates = [
        os.path.join(home, "OneDrive", "桌面"),     # 中文 Windows + OneDrive
        os.path.join(home, "OneDrive", "Desktop"),  # 英文 Windows + OneDrive
        os.path.join(home, "OneDrive - Personal", "桌面"),
        os.path.join(home, "Desktop"),              # 一般情況 (Mac/Linux/Win)
        os.path.join(home, "桌面"),                  # 中文系統無 OneDrive
    ]
    for c in candidates:
        if os.path.isdir(c):
            return c
    print(f"找不到桌面資料夾，改用家目錄: {home}")
    return home


def ask_inputs():
    print("=" * 60)
    print("  MOPS 合併財報下載器")
    print("=" * 60)
    def _ask(prompt: str) -> str:
        # 去掉 BOM 和前後空白（被 pipe 餵入時開頭可能有 ﻿）
        return input(prompt).strip().lstrip("﻿").strip()

    co_id = _ask("請輸入公司股票代號 (例如 2330): ")
    if not co_id:
        sys.exit("未輸入股票代號，結束。")

    year_in = _ask("請輸入年度 (西元 2024 或民國 113 都可): ")
    if not year_in.isdigit():
        sys.exit("年度格式錯誤，結束。")
    y = int(year_in)
    roc_year = str(y - 1911) if y > 1911 else str(y)

    print("季別: 1=Q1, 2=Q2, 3=Q3, 4=Q4")
    season_in = _ask("請輸入要抓的季 (可多選，例如 1,2,3,4 或單一 4): ")
    seasons = [s.strip() for s in season_in.split(",") if s.strip() in {"1", "2", "3", "4"}]
    if not seasons:
        sys.exit("未選擇任何季別，結束。")

    return co_id, roc_year, seasons


def main():
    co_id, roc_year, seasons = ask_inputs()

    out_root = os.path.join(find_desktop(), "mops_reports", f"{co_id}_民國{roc_year}")
    os.makedirs(out_root, exist_ok=True)
    print(f"\n輸出資料夾: {os.path.abspath(out_root)}\n")

    ok_count, fail_count = 0, 0
    for season in seasons:
        for endpoint, report_name in REPORTS:
            tag = f"{co_id} {roc_year}Q{season} {report_name}"
            print(f"→ 抓取 {tag} ...", end=" ", flush=True)
            try:
                html = fetch_report(endpoint, co_id, roc_year, f"0{season}")
                df = parse_main_table(html)
                if df is None:
                    print("查無資料 (公司/季別可能尚未公告)")
                    fail_count += 1
                    continue
                base = f"{co_id}_民國{roc_year}Q{season}_{report_name}"
                txt_path, xlsx_path = save_outputs(df, out_root, base)
                print(f"OK  rows={df.shape[0]}  cols={df.shape[1]}")
                ok_count += 1
            except Exception as e:
                print(f"失敗: {e}")
                fail_count += 1
            time.sleep(1.2)  # 禮貌延遲，避免被擋

    print("\n" + "=" * 60)
    print(f"完成: 成功 {ok_count} 份 / 失敗或查無 {fail_count} 份")
    print(f"檔案位置: {os.path.abspath(out_root)}")
    print("=" * 60)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n使用者中斷")
    finally:
        # Windows 雙擊執行時避免視窗瞬間關閉
        if sys.stdin.isatty():
            input("\n按 Enter 鍵結束...")
