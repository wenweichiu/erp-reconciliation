import logging
import re
from datetime import datetime
from pathlib import Path
from typing import Tuple

import pandas as pd
from openpyxl.styles import Font, PatternFill

# 設定執行日誌格式（適合截圖展示自動化執行過程）
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("AutoReconcile")


def load_mock_datasets() -> Tuple[pd.DataFrame, pd.DataFrame]:
    """載入模擬之電商平台匯出檔與內部 ERP 銷貨明細（可替換為 pd.read_csv / pd.read_excel）"""
    ecommerce_raw = pd.DataFrame(
        [
            {"平台來源": "蝦皮購物", "平台訂單編號": "SHP-20261201001", "成立時間": "2026/12/01 10:15", "買家實付金額": 1580, "平台抽成與金流費": -95, "物流運費補貼扣除": 0, "撥款狀態": "已撥款"},
            {"平台來源": "蝦皮購物", "平台訂單編號": "SHP-20261201002", "成立時間": "2026/12/01 11:42", "買家實付金額": 2400, "平台抽成與金流費": -144, "物流運費補貼扣除": -60, "撥款狀態": "已撥款"},
            {"平台來源": "momo購物", "平台訂單編號": "MOMO_261201889", "成立時間": "2026-12-01", "買家實付金額": 3200, "平台抽成與金流費": -256, "物流運費補貼扣除": 0, "撥款狀態": "已撥款"},
            {"平台來源": "官網商城", "平台訂單編號": "#10492", "成立時間": "Dec 01, 2026", "買家實付金額": 1850, "平台抽成與金流費": -52, "物流運費補貼扣除": 0, "撥款狀態": "已入帳"},
            {"平台來源": "蝦皮購物", "平台訂單編號": "SHP-20261201005", "成立時間": "2026/12/01 16:20", "買家實付金額": 990, "平台抽成與金流費": -59, "物流運費補貼扣除": 0, "撥款狀態": "買家退貨中"},
            {"平台來源": "momo購物", "平台訂單編號": "MOMO_261201904", "成立時間": "2026-12-02", "買家實付金額": 4500, "平台抽成與金流費": -360, "物流運費補貼扣除": 0, "撥款狀態": "已撥款"},
        ]
    )

    erp_raw = pd.DataFrame(
        [
            {"銷貨單號": "SO-2612-0011", "外部參考單號": "20261201001", "單據日期": "20261201", "通路別": "蝦皮通路", "銷貨含稅總額": 1580, "ERP單據狀態": "已確認"},
            {"銷貨單號": "SO-2612-0012", "外部參考單號": "20261201002", "單據日期": "20261201", "通路別": "蝦皮通路", "銷貨含稅總額": 2400, "ERP單據狀態": "已確認"},
            {"銷貨單號": "SO-2612-0013", "外部參考單號": "261201889", "單據日期": "20261201", "通路別": "momo通路", "銷貨含稅總額": 3200, "ERP單據狀態": "已確認"},
            {"銷貨單號": "SO-2612-0014", "外部參考單號": "10492", "單據日期": "20261201", "通路別": "官網直營", "銷貨含稅總額": 1850, "ERP單據狀態": "已確認"},
            {"銷貨單號": "SO-2612-0015", "外部參考單號": "20261201005", "單據日期": "20261201", "通路別": "蝦皮通路", "銷貨含稅總額": 990, "ERP單據狀態": "已確認"},
        ]
    )
    return ecommerce_raw, erp_raw


def normalize_order_id(raw_id: str) -> str:
    """去除各電商平台前綴符號（SHP-、MOMO_、#），統一為純數字單號"""
    return re.sub(r"^(SHP-|MOMO_|#)", "", str(raw_id).strip())


def preprocess_data(ecom_df: pd.DataFrame, erp_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """資料清洗與欄位標準化"""
    ecom = ecom_df.copy()
    erp = erp_df.copy()

    # 1. 標準化訂單編號
    ecom["標準化單號"] = ecom["平台訂單編號"].apply(normalize_order_id)
    erp["標準化單號"] = erp["外部參考單號"].astype(str).str.strip()

    # 2. 統一日期格式為 YYYY-MM-DD
    ecom["標準日期"] = pd.to_datetime(ecom["成立時間"], format="mixed").dt.strftime("%Y-%m-%d")
    erp["標準日期"] = pd.to_datetime(erp["單據日期"], format="%Y%m%d").dt.strftime("%Y-%m-%d")

    # 3. 計算平台「試算應收淨額」（未計入異常運費扣除）與「實際撥款金額」
    ecom["平台試算應收淨額"] = ecom.apply(
        lambda r: 0 if "退貨" in r["撥款狀態"] else r["買家實付金額"] + r["平台抽成與金流費"],
        axis=1,
    )
    ecom["實際撥款金額"] = ecom.apply(
        lambda r: 0 if "退貨" in r["撥款狀態"] else r["買家實付金額"] + r["平台抽成與金流費"] + r["物流運費補貼扣除"],
        axis=1,
    )
    return ecom, erp


def evaluate_audit_rule(row: pd.Series) -> Tuple[str, str, int]:
    """多維度對帳規則引擎：回傳 (稽核判定, 異常原因與處理建議, 帳務差額)"""
    erp_amount = row["銷貨含稅總額"]
    expected_net = row["平台試算應收淨額"]
    actual_payout = row["實際撥款金額"]
    payout_status = str(row["撥款狀態"])
    erp_status = str(row["ERP單據狀態"])

    # 規則 1：電商有撥款，但 ERP 查無對應銷貨單
    if pd.isna(erp_amount):
        return (
            "🚨 ERP 漏建單",
            "平台已撥款入帳，但 ERP 查無對應銷貨單，請倉管與業務補登單據",
            int(actual_payout),
        )

    # 規則 2：買家已退貨，但 ERP 銷貨單仍為有效狀態（未開銷退單）
    if "退貨" in payout_status and erp_status == "已確認":
        return (
            "🚨 退貨未沖帳",
            "電商顯示退貨中，但 ERP 仍為已確認狀態，需補開銷退單沖帳",
            int(-erp_amount),
        )

    # 規則 3：實際撥款金額與試算應收淨額不符（例如多扣運費或手續費異常）
    diff = int(actual_payout - expected_net)
    if diff != 0:
        return (
            "⚠️ 費用異常",
            f"平台撥款差額 {diff} 元（疑多扣運費或手續費費率異常），建議向平台申訴",
            diff,
        )

    # 規則 4：全部條件吻合
    return ("✅ 核對相符", "正常入帳（金額與費率完全吻合）", 0)


def run_reconciliation(ecom_df: pd.DataFrame, erp_df: pd.DataFrame) -> pd.DataFrame:
    """執行跨系統 Outer Join 比對並產出稽核結果表"""
    ecom_clean, erp_clean = preprocess_data(ecom_df, erp_df)

    merged = pd.merge(
        ecom_clean,
        erp_clean,
        on="標準化單號",
        how="outer",
        suffixes=("_電商", "_ERP"),
    )

    # 套用規則引擎判定每筆紀錄
    audit_results = merged.apply(evaluate_audit_rule, axis=1, result_type="expand")
    merged[["自動稽核判定", "異常原因與處理建議", "帳務差額"]] = audit_results

    # 整理最終輸出欄位與顯示格式
    merged["銷貨日期"] = merged["標準日期_電商"].fillna(merged["標準日期_ERP"])
    merged["來源通路"] = merged["平台來源"].fillna(merged["通路別"])
    merged["ERP銷貨總額"] = merged["銷貨含稅總額"].fillna(0).astype(int)
    merged["平台試算應收淨額"] = merged["平台試算應收淨額"].fillna(0).astype(int)
    merged["實際撥款金額"] = merged["實際撥款金額"].fillna(0).astype(int)

    output_columns = [
        "標準化單號",
        "來源通路",
        "銷貨日期",
        "ERP銷貨總額",
        "平台試算應收淨額",
        "實際撥款金額",
        "帳務差額",
        "自動稽核判定",
        "異常原因與處理建議",
    ]
    return merged[output_columns]


def export_styled_excel(df: pd.DataFrame, output_path: Path) -> None:
    """匯出帶有紅黃綠狀態上色與自動欄寬的企業級 Excel 稽核報表"""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="自動對帳稽核明細", index=False)
        ws = writer.sheets["自動對帳稽核明細"]

        # 定義狀態儲存格配色
        fills = {
            "✅": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),  # 淺綠
            "⚠️": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),  # 淺黃
            "🚨": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),  # 淺紅
        }
        fonts = {
            "✅": Font(color="375623", bold=True),
            "⚠️": Font(color="806000", bold=True),
            "🚨": Font(color="C00000", bold=True),
        }

        # 套用狀態欄位樣式（第 8 欄為「自動稽核判定」）
        for row_idx in range(2, len(df) + 2):
            status_cell = ws.cell(row=row_idx, column=8)
            val = str(status_cell.value)
            for prefix, fill in fills.items():
                if val.startswith(prefix):
                    status_cell.fill = fill
                    status_cell.font = fonts[prefix]
                    break

        # 自動調整欄寬，避免文字截斷
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max(max_len * 1.6, 14)


if __name__ == "__main__":
    logger.info("啟動電商與 ERP 自動對帳引擎...")
    raw_ecom, raw_erp = load_mock_datasets()
    logger.info(f"讀取完成：電商平台 {len(raw_ecom)} 筆，ERP 銷貨單 {len(raw_erp)} 筆")

    audit_df = run_reconciliation(raw_ecom, raw_erp)
    anomaly_count = len(audit_df[audit_df["自動稽核判定"] != "✅ 核對相符"])

    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    report_file = Path(f"output/reconciliation_audit_{timestamp}.xlsx")
    export_styled_excel(audit_df, report_file)

    logger.info(f"對帳完成！共發現 {anomaly_count} 筆帳務異常，報表已匯出至：{report_file}")
    print("\n" + audit_df[["標準化單號", "來源通路", "帳務差額", "自動稽核判定"]].to_string(index=False))