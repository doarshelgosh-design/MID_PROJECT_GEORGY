# הצגת נתוני זכיות בהגרלת מחיר למשתכן יחד עם נתונים סוציואקונומים מלשכה מרכזית לסטטיסטיקה

import requests
import pandas as pd
from pathlib import Path
from typing import List, Tuple
from bidi.algorithm import get_display
from plotly.subplots import make_subplots
import plotly.graph_objects as go

# הפוך עברית
def h(text: str) -> str:
    return get_display(str(text))


# קינפיגורציה
BASE_PATH = Path("data")

DIRA_RAW_PATH = BASE_PATH / "DIRA.csv"
DIRA_CLEAN_PATH = BASE_PATH / "DIRA_CLEAN.csv"
MADAD_EXCEL_PATH = BASE_PATH / "madadHEVRATI_KALKALI.xlsx"
MADAD_CLEAN_PATH = BASE_PATH / "MADAD_CLEAN.csv"
FINAL_PATH = BASE_PATH / "DIRA_FINAL.csv"

API_URL = (
    "https://data.gov.il/api/3/action/datastore_search"
    "?resource_id=7c8255d0-49ef-49db-8904-4cf917586031&limit=5000"
)

REQUIRED_API_COLUMNS = [
    "_id",
    "Neighborhood",
    "LamasName",
    "ProviderName",
    "ConstructionPermitName",
    "PriceForMeter",
    "LotteryExecutionDate",
    "WinnersMeshapryDiur",
    "WinnersBneyMakom",
]


# Helpers
def safe_save_csv(df: pd.DataFrame, path: Path) -> Path:
    try:
        df.to_csv(path, index=False, encoding="utf-8-sig")
        return path
    except PermissionError:
        alt_path = path.with_name(f"{path.stem}_NEW{path.suffix}")
        df.to_csv(alt_path, index=False, encoding="utf-8-sig")
        print(h(f"⚠️ הקובץ {path.name} פתוח. נשמר במקום זאת כ־{alt_path.name}"))
        return alt_path


def validate_required_columns(df: pd.DataFrame, required_columns: List[str], source_name: str) -> None:
    missing = [col for col in required_columns if col not in df.columns]
    if missing:
        raise ValueError(
            h(f"שגיאה: חסרות עמודות ב-{source_name}: {missing}\n"
              f"העמודות שהתקבלו בפועל הן: {list(df.columns)}")
        )


def clean_excel_value(val):
    return None if pd.isna(val) else val


# Extract
def extract_dira_data(url: str, raw_output_path: Path) -> Tuple[pd.DataFrame, Path]:
    try:
        response = requests.get(url, timeout=30)
        response.raise_for_status()
    except requests.RequestException as e:
        raise RuntimeError(h(f"שגיאה בשליפת הנתונים מה-API: {e}"))

    try:
        data = response.json()
        records = data["result"]["records"]
    except Exception as e:
        raise RuntimeError(h(f"שגיאה בפענוח תשובת ה-API: {e}"))

    df = pd.DataFrame(records)

    if df.empty:
        raise ValueError(h("שגיאה: ה-API החזיר טבלה ריקה."))

    validate_required_columns(df, REQUIRED_API_COLUMNS, "API DIRA")

    saved_path = safe_save_csv(df, raw_output_path)
    return df, saved_path


# Transform DIRA
def transform_dira_data(df: pd.DataFrame, clean_output_path: Path) -> Tuple[pd.DataFrame, Path]:
    validate_required_columns(df, REQUIRED_API_COLUMNS, "DIRA DataFrame")

    df_new = df[REQUIRED_API_COLUMNS].copy()

    
    # FIX PriceForMeter
   
    before = len(df_new)

    df_new["PriceForMeter"] = (
        df_new["PriceForMeter"]
        .astype(str)
        .str.replace(",", "", regex=False)
        .str.strip()
    )

    df_new["PriceForMeter"] = pd.to_numeric(df_new["PriceForMeter"], errors="coerce")
    df_new = df_new[df_new["PriceForMeter"].notna() & (df_new["PriceForMeter"] > 0)]

    after = len(df_new)

    print(h(f"נוקו {before - after} רשומות עם מחיר למ״ר לא תקין"))
    print(h(f"נשארו {after} רשומות"))

    if after == 0:
        raise ValueError(h("כל הנתונים נפלו בסינון PriceForMeter - בדוק את הפורמט"))

    # מתן שמות ALIAS, יצירת דגלים, פירוק תאריך 
    df_new.rename(
        columns={
            "_id": "ID",
            "Neighborhood": "SHCUNA",
            "LamasName": "CITY",
            "ProviderName": "KABLAN",
            "ConstructionPermitName": "SHLAV_BNIYA",
        },
        inplace=True,
    )

    df_new["FLAG_MeshapryDiur"] = df_new["WinnersMeshapryDiur"].apply(
        lambda x: 0 if pd.isna(x) or x == "-" or str(x).strip() == "0" else 1
    )

    df_new["FLAG_BneyMakom"] = df_new["WinnersBneyMakom"].apply(
        lambda x: 0 if pd.isna(x) or x == "-" or str(x).strip() == "0" else 1
    )

    df_new["LotteryExecutionDate"] = pd.to_datetime(df_new["LotteryExecutionDate"], errors="coerce")

    df_new["YEAR"] = df_new["LotteryExecutionDate"].dt.year
    df_new["MONTH"] = df_new["LotteryExecutionDate"].dt.month
    df_new["MONTH_YEAR"] = df_new["LotteryExecutionDate"].dt.strftime("%m-%Y")

    df_new.drop(
        columns=["WinnersMeshapryDiur", "WinnersBneyMakom", "LotteryExecutionDate"],
        inplace=True,
        errors="ignore",
    )

    saved_path = safe_save_csv(df_new, clean_output_path)
    return df_new, saved_path



# Transform טבלת נתונים מלשכה המרכזית לסטטיסטיקה
def transform_madad_excel(excel_path: Path, clean_output_path: Path):
    if not excel_path.exists():
        raise FileNotFoundError(h(f"שגיאה: קובץ האקסל לא נמצא:\n{excel_path}"))

    df_excel = pd.read_excel(excel_path, header=None)
    rows = []

    for i in range(10, len(df_excel)):
        ishuv_name = df_excel.iloc[i, 2]

        if pd.isna(ishuv_name) or str(ishuv_name).strip() == "":
            continue

        ishuv_name_str = str(ishuv_name).strip()

        # אם הגענו ליישוב שמתחיל ב-ת
        if ishuv_name_str.startswith("ת"):
            next_valid = None

            for j in range(i + 1, len(df_excel)):
                val = df_excel.iloc[j, 2]

                if pd.isna(val) or str(val).strip() == "":
                    continue

                next_valid = str(val).strip()
                break

            # אם השורה הבאה לא מתחילה ב-ת אז לעצור
            if next_valid is not None and not next_valid.startswith("ת"):
                # מוסיפים את השורה האחרונה לפני שיוצאים
                rows.append(
                    [
                        ishuv_name_str,                           # C
                        clean_excel_value(df_excel.iloc[i, 3]),   # D
                        clean_excel_value(df_excel.iloc[i, 5]),   # F
                        clean_excel_value(df_excel.iloc[i, 18]),  # S
                        clean_excel_value(df_excel.iloc[i, 37]),  # AL
                        clean_excel_value(df_excel.iloc[i, 22]),  # W
                    ]
                )
                break

        rows.append(
            [
                ishuv_name_str,                           # C
                clean_excel_value(df_excel.iloc[i, 3]),   # D
                clean_excel_value(df_excel.iloc[i, 5]),   # F
                clean_excel_value(df_excel.iloc[i, 18]),  # S
                clean_excel_value(df_excel.iloc[i, 37]),  # AL
                clean_excel_value(df_excel.iloc[i, 22]),  # W
            ]
        )
    
    df_selected = pd.DataFrame(
        rows,
        columns=[
            "ISHUV_NAME",
            "GODEL_OCHLUSIA",
            "DIRUG_CHEVRATI_CALCALI",
            "DIRUG_CHINUCH",
            "ACHNASA_HODSHIT_MEMUTZAT_LENEFESH",
            "ACHUZ_TAASUKA",
        ],
    )
  # עיגול ערכים
    cols_to_round = [
        "GODEL_OCHLUSIA",
       # "ACHNASA_HODSHIT_MEMUTZAT_LENEFESH",
       # "ACHUZ_TAASUKA",
    ]

    for col in cols_to_round:
        df_selected[col] = pd.to_numeric(df_selected[col], errors="coerce").round(0).astype("Int64")

    saved_path = safe_save_csv(df_selected, clean_output_path)
    return df_selected, saved_path



# Load
def load_clean_files(dira_path: Path, madad_path: Path):
    df_dira = pd.read_csv(dira_path)
    df_madad = pd.read_csv(madad_path)

    df_dira["CITY"] = df_dira["CITY"].astype(str).str.strip()
    df_madad["ISHUV_NAME"] = df_madad["ISHUV_NAME"].astype(str).str.strip()

    return df_dira, df_madad


# Merge
def merge_dira_with_madad(df_dira, df_madad, final_output_path):
    df_final = pd.merge(df_dira, df_madad, how="left", left_on="CITY", right_on="ISHUV_NAME")

    df_final.drop(columns=["ISHUV_NAME"], inplace=True, errors="ignore")

    matched = set(df_madad["ISHUV_NAME"].dropna())
    dira = set(df_dira["CITY"].dropna())

    unmatched = sorted(city for city in dira if city not in matched) #ערים שלא הופיעו בקובץ אקסל

    saved_path = safe_save_csv(df_final, final_output_path)
    return df_final, saved_path, unmatched


# Dashboard
def build_dashboard(df_final: pd.DataFrame) -> None:
    df_dash = df_final.copy()

    COLOR_1 = "#003f5c"
    COLOR_2 = "#58508d"
    COLOR_3 = "#bc5090"
    COLOR_4 = "#ff6361"
    COLOR_5 = "#ffa600"

    numeric_cols = [
        "PriceForMeter",
        "DIRUG_CHEVRATI_CALCALI",
        "DIRUG_CHINUCH",
        "FLAG_MeshapryDiur",
        "FLAG_BneyMakom",
        "YEAR",
        "ACHUZ_TAASUKA",
        "ACHNASA_HODSHIT_MEMUTZAT_LENEFESH",
    ]

    for col in numeric_cols:
        if col in df_dash.columns:
            df_dash[col] = pd.to_numeric(df_dash[col], errors="coerce")

    total_rows = len(df_dash)

    total_wins = total_rows
    avg_price = df_dash["PriceForMeter"].mean() if "PriceForMeter" in df_dash.columns else 0

    meshapry_rate = (
        df_dash["FLAG_MeshapryDiur"].sum() / total_rows * 100
        if total_rows > 0 else 0
    )

    bney_makom_rate = (
        df_dash["FLAG_BneyMakom"].sum() / total_rows * 100
        if total_rows > 0 else 0
    )
# טופ ערים עם המחיר הגבוה ביותר
    city_top10 = (
        df_dash.dropna(subset=["CITY", "PriceForMeter"])
        .groupby("CITY", as_index=False)
        .agg(
            PriceForMeter=("PriceForMeter", "mean"),
            DIRUG_CHEVRATI_CALCALI=("DIRUG_CHEVRATI_CALCALI", "mean"),
            DIRUG_CHINUCH=("DIRUG_CHINUCH", "mean"),
            ACHUZ_TAASUKA=("ACHUZ_TAASUKA", "mean"),
            ACHNASA_HODSHIT_MEMUTZAT_LENEFESH=("ACHNASA_HODSHIT_MEMUTZAT_LENEFESH", "mean"),
        )
        .sort_values("PriceForMeter", ascending=False)
        .head(10)
    )

    top_kablan = (
        df_dash.dropna(subset=["KABLAN"])
        .groupby("KABLAN", as_index=False)
        .agg(project_count=("ID", "count"))
        .sort_values("project_count", ascending=False)
        .head(5)
    )

    yearly_price = (
        df_dash.dropna(subset=["YEAR", "PriceForMeter"])
        .groupby("YEAR", as_index=False)
        .agg(avg_price=("PriceForMeter", "mean"))
        .sort_values("YEAR")
    )

    city_project_count = (
    df_dash.dropna(subset=["CITY"])
    .groupby("CITY", as_index=False)
    .agg(
        project_count=("ID", "count"),
        GODEL_OCHLUSIA=("GODEL_OCHLUSIA", "mean"),
    )
    .sort_values("project_count", ascending=False)
    .head(10)
    )

    treemap_colors = [COLOR_1, COLOR_2, COLOR_3, COLOR_4, COLOR_5] * ((len(city_project_count) // 5) + 1)

    fig = make_subplots(
        rows=3,
        cols=4,
        specs=[
            [{"type": "indicator"}, {"type": "indicator"}, {"type": "indicator"}, {"type": "indicator"}],
            [{"type": "xy", "colspan": 3, "secondary_y": True}, None, None, {"type": "domain"}],
            [{"type": "xy", "colspan": 2}, None, {"type": "domain", "colspan": 2}, None],
        ],
        subplot_titles=(
            "",
            "",
            "",
            "",
            "טופ 10 ערים עם מחיר למר הגבוה ביותר",
            " טופ 5 קבלנים לפי כמות פרויקטים",
            "מחיר ממוצע למ״ר לפי שנה",
            "התפלגות ערים לפי כמות פרויקטים",
        ),
        horizontal_spacing=0.08,
        vertical_spacing=0.14,
    )

    fig.add_trace(
        go.Indicator(
            mode="number",
            value=total_wins,
            title={"text": "כמות זכיות כוללת"},
            number={"valueformat": ",d"},
        ),
        row=1, col=1
    )

    fig.add_trace(
        go.Indicator(
            mode="number",
            value=avg_price if pd.notna(avg_price) else 0,
            title={"text": "מחיר ממוצע כולל"},
            number={"valueformat": ",.0f"},
        ),
        row=1, col=2
    )

    fig.add_trace(
        go.Indicator(
            mode="number",
            value=meshapry_rate if pd.notna(meshapry_rate) else 0,
            title={"text": "אחוז משפרי דיור"},
            number={"suffix": "%", "valueformat": ".1f"},
        ),
        row=1, col=3
    )

    fig.add_trace(
        go.Indicator(
            mode="number",
            value=bney_makom_rate if pd.notna(bney_makom_rate) else 0,
            title={"text": "אחוז בני מקום הזוכים בהגרלה"},
            number={"suffix": "%", "valueformat": ".1f"},
        ),
        row=1, col=4
    )

    fig.add_trace(
        go.Bar(
            x=city_top10["CITY"],
            y=city_top10["PriceForMeter"],
            name="Price For Meter",
            marker_color=COLOR_5,
            hovertemplate="עיר: %{x}<br>מחיר למ״ר: %{y:,.0f}<extra></extra>",
        ),
        row=2, col=1, secondary_y=False
    )

    fig.add_trace(
    go.Scatter(
        x=city_top10["CITY"],
        y=city_top10["DIRUG_CHEVRATI_CALCALI"] + 3000,
        mode="lines+markers+text",
        name="Dirug Hevrati",
        line=dict(color=COLOR_1, width=4),
        marker=dict(color=COLOR_1, size=10),
        text=city_top10["DIRUG_CHEVRATI_CALCALI"].round(0),
        textposition="top center",
        hovertemplate="עיר: %{x}<br>דירוג חברתי: %{y:.0f}<extra></extra>",
    ),
    row=2, col=1, secondary_y=True
    )

    fig.add_trace(
        go.Scatter(
            x=city_top10["CITY"],
            y=city_top10["DIRUG_CHINUCH"] + 2000,
            mode="lines+markers",
            name="Dirug Hinuchi",
            line=dict(color=COLOR_3, width=3),
            marker=dict(color=COLOR_3, size=7),
            hovertemplate="עיר: %{x}<br>דירוג חינוכי: %{y:.1f}<extra></extra>",
        ),
        row=2, col=1, secondary_y=True
    )

    fig.add_trace(
        go.Scatter(
            x=city_top10["CITY"],
            y=city_top10["ACHUZ_TAASUKA"],
            mode="lines+markers",
            name="Achuz Taasuka",
            line=dict(color=COLOR_4, width=3),
            marker=dict(color=COLOR_4, size=7),
            hovertemplate="עיר: %{x}<br>אחוז תעסוקה: %{y:.1f}<extra></extra>",
        ),
        row=2, col=1, secondary_y=True
    )

    fig.add_trace(
        go.Scatter(
            x=city_top10["CITY"],
            y=city_top10["ACHNASA_HODSHIT_MEMUTZAT_LENEFESH"],
            mode="lines+markers",
            name="Achnasa Hodsit Lenefesh",
            line=dict(color=COLOR_2, width=3),
            marker=dict(color=COLOR_2, size=7),
            hovertemplate="עיר: %{x}<br>הכנסה חודשית לנפש: %{y:,.0f}<extra></extra>",
        ),
        row=2, col=1, secondary_y=True
    )

    fig.add_trace(
        go.Pie(
            labels=top_kablan["KABLAN"],
            values=top_kablan["project_count"],
            name="Top KABLAN",
            hole=0.35,
            textinfo="label",
            marker=dict(colors=[COLOR_1, COLOR_2, COLOR_3, COLOR_4, COLOR_5]),
            hovertemplate="קבלן: %{label}<br>כמות פרויקטים: %{value}<extra></extra>"
        ),
        row=2, col=4
    )

    fig.add_trace(
        go.Bar(
            x=yearly_price["YEAR"],
            y=yearly_price["avg_price"],
            name="מחיר ממוצע למ״ר לפי שנה",
            marker_color=COLOR_1,
            text=yearly_price["avg_price"].round(0),
            textposition="outside",
            hovertemplate="שנה: %{x}<br>מחיר ממוצע: %{y:,.0f}<extra></extra>",
            showlegend=False,
        ),
        row=3, col=1
    )

    fig.add_trace(
    go.Treemap(
        labels=city_project_count["CITY"],
        parents=[""] * len(city_project_count),
        values=city_project_count["project_count"],
        customdata=city_project_count[["GODEL_OCHLUSIA"]],
        marker=dict(colors=treemap_colors[:len(city_project_count)]),
        texttemplate="<b>%{label}</b><br>פרויקטים: %{value}<br>גודל אוכלוסיה: %{customdata[0]:,.0f}",
        hovertemplate="עיר: %{label}<br>כמות פרויקטים: %{value}<br>גודל אוכלוסיה: %{customdata[0]:,.0f}<extra></extra>",
    ),
    row=3, col=3
    )

    fig.update_traces(selector=dict(type="pie"), showlegend=False)

    fig.update_yaxes(title_text="Price For Meter", row=2, col=1, secondary_y=False)
    fig.update_yaxes(title_text="מדדים", row=2, col=1, secondary_y=True)

    fig.update_xaxes(tickangle=-35, row=2, col=1)

    fig.update_layout(
        height=980,
        width=1700,
        title={
            "text": " ניתוח זכיות בהגרלת מחיר למשתכן בשנים 2016-2025",
            "x": 0.5,
            "xanchor": "center"
        },
        template="plotly_white",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="left",
            x=0
        ),
        margin=dict(l=40, r=40, t=100, b=40),
    )

    fig.show()


# Main הפעלת כל השלבים 
def main():
    try:
        print(h("🚀 התחלת תהליך ETL..."))

        df_raw, _ = extract_dira_data(API_URL, DIRA_RAW_PATH)
        print(h("✅ נשמר קובץ DIRA raw"))

        df_dira_clean, dira_clean_saved = transform_dira_data(df_raw, DIRA_CLEAN_PATH)
        print(h("✅ נשמר קובץ DIRA clean"))

        df_madad_clean, madad_clean_saved = transform_madad_excel(MADAD_EXCEL_PATH, MADAD_CLEAN_PATH)
        print(h("✅ נשמר קובץ MADAD clean"))

        df_dira, df_madad = load_clean_files(dira_clean_saved, madad_clean_saved)

        df_final, final_saved, unmatched = merge_dira_with_madad(df_dira, df_madad, FINAL_PATH)

        print(h(f"✅ נשמר קובץ FINAL merged: {final_saved}"))
        print(h(f"📊 מספר שורות בטבלה הסופית: {len(df_final)}"))

        print(h("📈 מציג דאשבורד..."))
        build_dashboard(df_final)

        print(h("\n📌 ערים שלא נמצאו במדד החברתי-כלכלי:"))
        if unmatched:
            for city in unmatched:
                print(h(f"- {city}"))
            print(h(f"\nסה״כ ערים ללא התאמה: {len(unmatched)}"))
        else:
            print(h("כל הערים נמצאו."))

        print(h("\n✅ התהליך הסתיים בהצלחה"))

    except Exception as e:
        print(h(f"\n❌ שגיאה: {e}"))


if __name__ == "__main__":
    main()  