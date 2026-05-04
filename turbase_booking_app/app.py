import shutil
import base64
import calendar
from html import escape
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Турбаза - бронирования", page_icon="🏡", layout="wide")

ASSETS_DIR = Path(__file__).resolve().parent / "assets"
BACKGROUND_IMAGE = ASSETS_DIR / "background.png"
USER_BG = Path(
    r"C:\Users\User\.cursor\projects\C-Users-User-AppData-Local-Temp-267bd137-600c-47c8-a634-55fa8c4042a7\assets\c__Users_User_AppData_Roaming_Cursor_User_workspaceStorage_1776170418858_images_IMG_20260414_170224-670064ed-813b-44d7-b07b-92693c5fbffa.png"
)

DEFAULT_EXCEL = Path(
    r"c:\Users\User\Desktop\ТУРБАЗА\Календарь_аренды_2026 ВАРИАНТ  РАбочий  1.xlsx.xlsx"
)


def normalize_text(value: str) -> str:
    return str(value).strip().lower().replace("ё", "е")


def find_col(columns: list[str], *candidates: str) -> str:
    normalized = {normalize_text(col): col for col in columns}
    for candidate in candidates:
        key = normalize_text(candidate)
        if key in normalized:
            return normalized[key]
    for col in columns:
        col_n = normalize_text(col)
        if all(token in col_n for token in normalize_text(candidates[0]).split()):
            return col
    raise KeyError(f"Не найдена колонка: {candidates[0]}")


@st.cache_data(show_spinner=False)
def load_workbook_data(excel_path: str) -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(excel_path)
    return {sheet: pd.read_excel(excel_path, sheet_name=sheet) for sheet in xls.sheet_names}


def save_sheet(excel_path: str, sheet_name: str, df: pd.DataFrame) -> None:
    source = Path(excel_path)
    backup = source.with_name(f"{source.stem}_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}{source.suffix}")
    shutil.copy2(source, backup)
    with pd.ExcelWriter(source, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)


def save_sheets(excel_path: str, sheets_to_write: dict[str, pd.DataFrame]) -> None:
    source = Path(excel_path)
    backup = source.with_name(f"{source.stem}_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}{source.suffix}")
    shutil.copy2(source, backup)
    with pd.ExcelWriter(source, mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
        for sheet_name, df in sheets_to_write.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)


def to_numeric(df: pd.DataFrame, column: str) -> pd.Series:
    return pd.to_numeric(df[column], errors="coerce").fillna(0.0)


def apply_background(image_path: Path, blur_strength: float = 0.5) -> None:
    """
    blur_strength: 0..1 — чем больше, тем сильнее блюр и темнее фон.
    """
    if not image_path.exists():
        return
    blur_strength = max(0.0, min(1.0, float(blur_strength)))
    blur_px = int(blur_strength * 2)  # 0..2px, чтобы не терять детализацию
    b64 = base64.b64encode(image_path.read_bytes()).decode("utf-8")

    st.markdown(
        f"""
<style>
  .stApp {{
    background-color: #0f1318;
    color: #f2f6ff;
  }}
  .stApp::before {{
    content: "";
    position: fixed;
    inset: 0;
    z-index: -1;
    background-image: url("data:image/png;base64,{b64}");
    background-size: min(100vw, 1400px) auto;
    background-position: center top;
    background-repeat: no-repeat;
    filter: blur({blur_px}px);
    opacity: 0.95;
  }}
  [data-testid="stAppViewContainer"] .main .block-container,
  [data-testid="stSidebar"] > div:first-child,
  [data-testid="stMetric"],
  [data-testid="stMarkdownContainer"],
  [data-testid="stDataFrame"],
  [data-testid="stAlert"] {{
    background: rgba(14, 18, 24, 0.55);
    backdrop-filter: blur(2px);
    border-radius: 12px;
    padding: 0.35rem 0.55rem;
  }}
  [data-testid="stHeader"] {{
    background: transparent;
  }}
  [data-testid="stSidebarCollapsedControl"] {{
    position: relative;
  }}
  [data-testid="stSidebarCollapsedControl"]::after {{
    content: "МЕНЮ";
    position: absolute;
    left: 2.1rem;
    top: 0.12rem;
    font-size: 0.78rem;
    font-weight: 800;
    color: #f4f8ff;
    letter-spacing: 0.03em;
    pointer-events: none;
    opacity: 0.92;
  }}
  .stApp,
  .stApp p,
  .stApp label,
  .stApp li,
  .stApp span,
  .stApp div {{
    font-weight: 600;
    color: #eef4ff;
  }}
  .stApp h1,
  .stApp h2,
  .stApp h3 {{
    font-weight: 800;
  }}
</style>
""",
        unsafe_allow_html=True,
    )


def recalc_calendar(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    for col in [house1_sum_col, house1_prepay_col, house2_sum_col, house2_prepay_col]:
        result[col] = pd.to_numeric(result[col], errors="coerce").fillna(0.0)
    result[house1_rest_col] = (result[house1_sum_col] - result[house1_prepay_col]).clip(lower=0)
    result[house2_rest_col] = (result[house2_sum_col] - result[house2_prepay_col]).clip(lower=0)
    result[total_day_col] = result[house1_sum_col] + result[house2_sum_col]
    return result


def month_label(period: pd.Period) -> str:
    month_names = [
        "Январь",
        "Февраль",
        "Март",
        "Апрель",
        "Май",
        "Июнь",
        "Июль",
        "Август",
        "Сентябрь",
        "Октябрь",
        "Ноябрь",
        "Декабрь",
    ]
    return f"{month_names[period.month - 1]} {period.year}"


def render_house_month_calendar(
    df: pd.DataFrame,
    month_period: pd.Period,
    house_title: str,
    date_column: str,
    amount_column: str,
    note_column: str,
) -> None:
    month_start = month_period.to_timestamp()
    month_end = (month_period + 1).to_timestamp() - pd.Timedelta(days=1)
    month_df = df[(df[date_column] >= month_start) & (df[date_column] <= month_end)].copy()

    month_df["_d"] = month_df[date_column].dt.normalize()
    daily = (
        month_df.groupby("_d", as_index=True)
        .agg({amount_column: "max", note_column: "first"})
        .reindex(pd.date_range(month_start, month_end, freq="D"))
    )
    daily[amount_column] = pd.to_numeric(daily[amount_column], errors="coerce").fillna(0.0)
    daily[note_column] = daily[note_column].fillna("").astype(str)

    cal = calendar.Calendar(firstweekday=0)
    weeks = cal.monthdatescalendar(month_period.year, month_period.month)
    weekdays = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]

    html = [f'<div class="house-calendar"><div class="house-calendar-title">{escape(house_title)}</div>']
    html.append('<div class="house-calendar-grid">')
    for wd in weekdays:
        html.append(f'<div class="day-header">{wd}</div>')

    for week in weeks:
        for day in week:
            day_ts = pd.Timestamp(day)
            in_month = day.month == month_period.month
            css = "day-cell"
            if not in_month:
                css += " day-out"
                html.append(f'<div class="{css}"><div class="day-number">{day.day}</div></div>')
                continue

            row = daily.loc[day_ts] if day_ts in daily.index else None
            amount = float(row[amount_column]) if row is not None else 0.0
            note = str(row[note_column]).strip() if row is not None else ""
            booked = amount > 0
            if booked:
                css += " day-booked"
            note_short = escape(note[:42] + ("..." if len(note) > 42 else "")) if note else ""
            amount_text = f"{amount:,.0f} ₽".replace(",", " ") if booked else ""
            html.append(
                f'<div class="{css}">'
                f'<div class="day-number">{day.day}</div>'
                f'<div class="day-amount">{amount_text}</div>'
                f'<div class="day-note">{note_short}</div>'
                f"</div>"
            )

    html.append("</div></div>")
    st.markdown("".join(html), unsafe_allow_html=True)


def build_guests_from_calendar(df: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    for _, row in df.iterrows():
        note1 = str(row.get(house1_note_col, "")).strip()
        if note1:
            rows.append(
                {
                    "Дата": row[date_col],
                    "Дом": "Дом 1 (малый)",
                    "Примечание (ФИО, телефон, нюансы)": note1,
                }
            )
        note2 = str(row.get(house2_note_col, "")).strip()
        if note2:
            rows.append(
                {
                    "Дата": row[date_col],
                    "Дом": "Дом 2 (большой)",
                    "Примечание (ФИО, телефон, нюансы)": note2,
                }
            )
    guests = pd.DataFrame(rows)
    if guests.empty:
        return pd.DataFrame(columns=["Дата", "Дом", "Примечание (ФИО, телефон, нюансы)"])
    guests["Дата"] = pd.to_datetime(guests["Дата"], errors="coerce", dayfirst=True)
    guests = guests.dropna(subset=["Дата"]).copy()
    guests = guests.sort_values(["Дата", "Дом"]).drop_duplicates(
        subset=["Дата", "Дом", "Примечание (ФИО, телефон, нюансы)"]
    )
    return guests.reset_index(drop=True)


def merge_guest_sheet(existing_sheet: pd.DataFrame | None, derived: pd.DataFrame) -> pd.DataFrame:
    """
    Авто-синхронизация:
    - derived всегда формируется из календаря
    - existing (если есть) добавляется только теми строками, которых нет в derived,
      чтобы не потерять "ручные" записи.
    """
    if existing_sheet is None or existing_sheet.empty:
        return derived

    existing = existing_sheet.copy()
    existing.columns = [str(c).strip() for c in existing.columns]
    try:
        e_date = find_col(existing.columns.tolist(), "Дата")
        e_house = find_col(existing.columns.tolist(), "Дом")
        e_note = find_col(existing.columns.tolist(), "Примечание (ФИО, телефон, нюансы)")
    except KeyError:
        return derived

    existing = existing.rename(columns={e_date: "Дата", e_house: "Дом", e_note: "Примечание (ФИО, телефон, нюансы)"})
    existing["Дата"] = pd.to_datetime(existing["Дата"], errors="coerce", dayfirst=True)
    existing = existing.dropna(subset=["Дата"]).copy()
    existing["Дом"] = existing["Дом"].astype(str).str.strip()
    existing["Примечание (ФИО, телефон, нюансы)"] = existing["Примечание (ФИО, телефон, нюансы)"].astype(str).str.strip()
    existing = existing[existing["Примечание (ФИО, телефон, нюансы)"] != ""]

    d_key = set(
        zip(
            pd.to_datetime(derived["Дата"], errors="coerce", dayfirst=True).dt.normalize(),
            derived["Дом"].astype(str),
            derived["Примечание (ФИО, телефон, нюансы)"].astype(str),
        )
    )
    existing_norm = pd.to_datetime(existing["Дата"], errors="coerce", dayfirst=True).dt.normalize()
    keep_mask = []
    for i in range(len(existing)):
        keep_mask.append((existing_norm.iloc[i], existing["Дом"].iloc[i], existing["Примечание (ФИО, телефон, нюансы)"].iloc[i]) not in d_key)
    extra = existing.loc[keep_mask, ["Дата", "Дом", "Примечание (ФИО, телефон, нюансы)"]]

    merged = pd.concat([derived, extra], ignore_index=True)
    merged["Дата"] = pd.to_datetime(merged["Дата"], errors="coerce", dayfirst=True)
    merged = merged.dropna(subset=["Дата"]).copy()
    merged = merged.sort_values(["Дата", "Дом"]).drop_duplicates(
        subset=["Дата", "Дом", "Примечание (ФИО, телефон, нюансы)"]
    )
    return merged.reset_index(drop=True)


st.title("🏡 Турбаза: управление бронированием домов")
st.caption("Приложение работает напрямую с вашим Excel-файлом и сохраняет изменения в те же листы.")

apply_background(USER_BG if USER_BG.exists() else BACKGROUND_IMAGE, blur_strength=0.05)

excel_path = st.sidebar.text_input("Путь к Excel-файлу", value=str(DEFAULT_EXCEL))
if not Path(excel_path).exists():
    st.error("Файл не найден. Проверьте путь в левой панели.")
    st.stop()

try:
    sheets = load_workbook_data(excel_path)
except Exception as exc:
    st.error(f"Не удалось открыть книгу Excel: {exc}")
    st.stop()

if "Календарь" not in sheets:
    st.error("В книге не найден лист 'Календарь'.")
    st.stop()

df_calendar = sheets["Календарь"].copy()
df_calendar.columns = [str(c).strip() for c in df_calendar.columns]

date_col = find_col(df_calendar.columns.tolist(), "Дата")
house1_sum_col = find_col(df_calendar.columns.tolist(), "Дом 1 (малый) - сумма брони, ₽")
house1_prepay_col = find_col(df_calendar.columns.tolist(), "Дом 1 - предоплата, ₽")
house1_rest_col = find_col(df_calendar.columns.tolist(), "Дом 1 - остаток, ₽")
house1_note_col = find_col(df_calendar.columns.tolist(), "Дом 1 - примечание (ФИО, телефон, нюансы)")
house2_sum_col = find_col(df_calendar.columns.tolist(), "Дом 2 (большой) - сумма брони, ₽")
house2_prepay_col = find_col(df_calendar.columns.tolist(), "Дом 2 - предоплата, ₽")
house2_rest_col = find_col(df_calendar.columns.tolist(), "Дом 2 - остаток, ₽")
house2_note_col = find_col(df_calendar.columns.tolist(), "Дом 2 - примечание (ФИО, телефон, нюансы)")
total_day_col = find_col(df_calendar.columns.tolist(), "Итого за день, ₽")

df_calendar[date_col] = pd.to_datetime(df_calendar[date_col], errors="coerce", dayfirst=True)
df_calendar = df_calendar.dropna(subset=[date_col]).copy()

for col in [
    house1_sum_col,
    house1_prepay_col,
    house1_rest_col,
    house2_sum_col,
    house2_prepay_col,
    house2_rest_col,
    total_day_col,
]:
    df_calendar[col] = to_numeric(df_calendar, col)

menu = st.sidebar.radio(
    "Раздел",
    [
        "Дашборд",
        "Календарь и редактирование",
        "Гости",
        "Финансы",
        "Сводка (лист Excel)",
        "Анализ чувствительности",
        "Информация о гостях (лист)",
        "Экспорт",
    ],
)

if menu == "Дашборд":
    st.subheader("Сводка по бронированиям")
    min_date = df_calendar[date_col].min().date()
    max_date = df_calendar[date_col].max().date()
    period = st.date_input("Период", value=(min_date, max_date), min_value=min_date, max_value=max_date)

    if isinstance(period, tuple) and len(period) == 2:
        start_date, end_date = period
    else:
        start_date = min_date
        end_date = max_date

    mask = (df_calendar[date_col].dt.date >= start_date) & (df_calendar[date_col].dt.date <= end_date)
    df = df_calendar.loc[mask].copy()

    bookings_h1 = (df[house1_sum_col] > 0).sum()
    bookings_h2 = (df[house2_sum_col] > 0).sum()
    total_bookings = int(bookings_h1 + bookings_h2)
    total_slots = len(df) * 2
    occupancy = (total_bookings / total_slots * 100) if total_slots else 0

    revenue = float(df[total_day_col].sum())
    prepay = float(df[house1_prepay_col].sum() + df[house2_prepay_col].sum())
    rest = float(df[house1_rest_col].sum() + df[house2_rest_col].sum())

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Выручка", f"{revenue:,.0f} ₽")
    c2.metric("Предоплаты", f"{prepay:,.0f} ₽")
    c3.metric("Остаток к оплате", f"{rest:,.0f} ₽")
    c4.metric("Загрузка", f"{occupancy:.1f}%")

    st.markdown("### Занятость по домам")
    st.dataframe(
        pd.DataFrame(
            {
                "Дом": ["Дом 1 (малый)", "Дом 2 (большой)"],
                "Занятых дней": [int(bookings_h1), int(bookings_h2)],
                "Свободных дней": [int(len(df) - bookings_h1), int(len(df) - bookings_h2)],
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

elif menu == "Календарь и редактирование":
    st.subheader("Календарь брони")
    st.markdown(
        """
<style>
  .house-calendar {
    background: rgba(18, 24, 30, 0.56);
    border: 1px solid rgba(255, 255, 255, 0.10);
    border-radius: 14px;
    padding: 10px 10px 12px;
    margin-bottom: 10px;
  }
  .house-calendar-title {
    font-size: 1.05rem;
    font-weight: 800;
    margin: 0 0 8px 0;
  }
  .house-calendar-grid {
    display: grid;
    grid-template-columns: repeat(7, minmax(88px, 1fr));
    gap: 6px;
  }
  .day-header {
    font-size: 0.9rem;
    text-align: center;
    color: #d8e0e8;
    font-weight: 700;
    padding: 4px 0;
  }
  .day-cell {
    min-height: 78px;
    border-radius: 10px;
    padding: 6px;
    background: rgba(245, 248, 252, 0.14);
    border: 1px solid rgba(255, 255, 255, 0.15);
  }
  @media (max-width: 1024px) {
    [data-testid="stHorizontalBlock"] {
      display: flex !important;
      flex-direction: column !important;
      gap: 0.6rem !important;
    }
    [data-testid="stHorizontalBlock"] > div {
      width: 100% !important;
      flex: 1 1 100% !important;
      min-width: 0 !important;
    }
  }
  @media (max-width: 430px) {
    .stApp .block-container {
      max-width: 390px !important;
      padding-left: 0.4rem !important;
      padding-right: 0.4rem !important;
      overflow-x: hidden !important;
    }
    .house-calendar-grid {
      grid-template-columns: repeat(7, minmax(36px, 1fr)) !important;
      gap: 3px !important;
    }
    .day-cell {
      min-height: 60px !important;
      padding: 4px !important;
    }
    .day-header {
      font-size: 0.76rem !important;
      color: #f1f6ff !important;
    }
    .day-number {
      font-size: 0.8rem !important;
      color: #f5f9ff !important;
    }
    .day-amount {
      font-size: 0.66rem !important;
      color: #f0f7ff !important;
    }
    .day-note {
      font-size: 0.58rem !important;
      line-height: 1.1 !important;
      color: #e8f1ff !important;
    }
  }
  @media (min-width: 431px) and (max-width: 480px) {
    .stApp .block-container {
      max-width: 430px !important;
      padding-left: 0.55rem !important;
      padding-right: 0.55rem !important;
      overflow-x: hidden !important;
    }
    .house-calendar-grid {
      grid-template-columns: repeat(7, minmax(40px, 1fr)) !important;
      gap: 4px !important;
    }
    .day-cell {
      min-height: 66px !important;
      padding: 4px !important;
    }
    .day-header {
      font-size: 0.8rem !important;
      color: #f1f6ff !important;
    }
    .day-number {
      font-size: 0.84rem !important;
      color: #f5f9ff !important;
    }
    .day-amount {
      font-size: 0.7rem !important;
      color: #f0f7ff !important;
    }
    .day-note {
      font-size: 0.62rem !important;
      line-height: 1.1 !important;
      color: #e8f1ff !important;
    }
  }
  .day-out {
    opacity: 0.36;
    background: rgba(255, 255, 255, 0.05);
  }
  .day-booked {
    background: rgba(155, 215, 90, 0.33);
    border: 1px solid rgba(188, 245, 118, 0.68);
  }
  .day-number {
    font-size: 0.95rem;
    font-weight: 800;
    line-height: 1.1;
  }
  .day-amount {
    margin-top: 5px;
    font-size: 0.86rem;
    font-weight: 700;
  }
  .day-note {
    margin-top: 4px;
    font-size: 0.74rem;
    line-height: 1.15;
    opacity: 0.96;
  }
</style>
""",
        unsafe_allow_html=True,
    )

    months = sorted(df_calendar[date_col].dt.to_period("M").unique())
    month_pick = st.selectbox(
        "Месяц для просмотра сетки",
        options=months,
        index=len(months) - 1,
        format_func=month_label,
    )

    c_house1, c_house2 = st.columns(2, gap="medium")
    with c_house1:
        render_house_month_calendar(
            df=df_calendar,
            month_period=month_pick,
            house_title="Дом 1 (малый)",
            date_column=date_col,
            amount_column=house1_sum_col,
            note_column=house1_note_col,
        )
    with c_house2:
        render_house_month_calendar(
            df=df_calendar,
            month_period=month_pick,
            house_title="Дом 2 (большой)",
            date_column=date_col,
            amount_column=house2_sum_col,
            note_column=house2_note_col,
        )

    editable_full = df_calendar.copy().sort_values(date_col)
    editable_full[date_col] = editable_full[date_col].dt.strftime("%d.%m.%Y")
    st.markdown("### Полное редактирование календаря")
    st.caption("Сохраняется всегда полный лист, чтобы исключить потерю строк при фильтрах.")

    edited = st.data_editor(
        editable_full,
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        key="calendar_editor",
    )

    if st.button("Сохранить изменения в лист 'Календарь'", type="primary"):
        edited_copy = edited.copy()
        edited_copy[date_col] = pd.to_datetime(edited_copy[date_col], dayfirst=True, errors="coerce")
        edited_copy = edited_copy.dropna(subset=[date_col])
        edited_copy = recalc_calendar(edited_copy)
        bad_h1 = int((edited_copy[house1_prepay_col] > edited_copy[house1_sum_col]).sum())
        bad_h2 = int((edited_copy[house2_prepay_col] > edited_copy[house2_sum_col]).sum())
        if bad_h1 or bad_h2:
            st.warning(
                f"Обнаружены строки с предоплатой больше суммы брони: Дом 1 = {bad_h1}, Дом 2 = {bad_h2}. "
                "Остаток рассчитан автоматически как неотрицательный."
            )
        # Авто-синхронизация листа "Информация о гостях" из календаря
        derived_guests = build_guests_from_calendar(edited_copy)
        merged_guests = merge_guest_sheet(sheets.get("Информация о гостях"), derived_guests)

        sheets_to_write: dict[str, pd.DataFrame] = {"Календарь": edited_copy.sort_values(date_col)}
        sheets_to_write["Информация о гостях"] = merged_guests
        save_sheets(excel_path, sheets_to_write)
        load_workbook_data.clear()
        st.success("Календарь сохранен. Лист 'Информация о гостях' синхронизирован. Создан резервный backup-файл.")

elif menu == "Гости":
    st.subheader("База гостей")
    guests_rows = []
    for _, row in df_calendar.iterrows():
        if str(row.get(house1_note_col, "")).strip():
            guests_rows.append(
                {
                    "Дата": row[date_col].date(),
                    "Дом": "Дом 1 (малый)",
                    "Примечание": row[house1_note_col],
                }
            )
        if str(row.get(house2_note_col, "")).strip():
            guests_rows.append(
                {
                    "Дата": row[date_col].date(),
                    "Дом": "Дом 2 (большой)",
                    "Примечание": row[house2_note_col],
                }
            )

    guests_df = pd.DataFrame(guests_rows)
    if "Информация о гостях" in sheets:
        guests_sheet = sheets["Информация о гостях"].copy()
        guests_sheet.columns = [str(c).strip() for c in guests_sheet.columns]
        try:
            g_date_col = find_col(guests_sheet.columns.tolist(), "Дата")
            g_house_col = find_col(guests_sheet.columns.tolist(), "Дом")
            g_note_col = find_col(guests_sheet.columns.tolist(), "Примечание (ФИО, телефон, нюансы)")
            guests_sheet[g_date_col] = pd.to_datetime(guests_sheet[g_date_col], errors="coerce", dayfirst=True)
            guests_sheet = guests_sheet.dropna(subset=[g_date_col]).copy()
            guests_sheet = guests_sheet.rename(
                columns={g_date_col: "Дата", g_house_col: "Дом", g_note_col: "Примечание"}
            )
            guests_df = pd.concat([guests_df, guests_sheet[["Дата", "Дом", "Примечание"]]], ignore_index=True)
        except KeyError:
            st.warning("Лист 'Информация о гостях' найден, но его структура отличается от ожидаемой.")

    if not guests_df.empty:
        guests_df["Дата"] = pd.to_datetime(guests_df["Дата"], errors="coerce", dayfirst=True)
        guests_df = guests_df.dropna(subset=["Дата"])
        guests_df["Дата"] = guests_df["Дата"].dt.date
        guests_df = guests_df.drop_duplicates(subset=["Дата", "Дом", "Примечание"]).reset_index(drop=True)

    if guests_df.empty:
        st.info("Записей о гостях пока нет.")
    else:
        query = st.text_input("Поиск по ФИО/телефону/комментарию")
        if query:
            guests_df = guests_df[
                guests_df["Примечание"].astype(str).str.contains(query, case=False, na=False)
            ]
        st.dataframe(guests_df.sort_values("Дата"), use_container_width=True, hide_index=True)

elif menu == "Финансы":
    st.subheader("Финансовый анализ")
    if "Расходы" not in sheets:
        st.warning("Лист 'Расходы' не найден в книге.")
    else:
        df_exp = sheets["Расходы"].copy()
        df_exp.columns = [str(c).strip() for c in df_exp.columns]
        electricity_col = find_col(df_exp.columns.tolist(), "Электричество, ₽")
        cost_h1_col = find_col(df_exp.columns.tolist(), "Расходы дом 1 (малый), ₽")
        cost_h2_col = find_col(df_exp.columns.tolist(), "Расходы дом 2 (большой), ₽")
        total_month_col = find_col(df_exp.columns.tolist(), "Итого за месяц, ₽")

        for col in [electricity_col, cost_h1_col, cost_h2_col, total_month_col]:
            df_exp[col] = to_numeric(df_exp, col)
        df_exp[total_month_col] = df_exp[electricity_col] + df_exp[cost_h1_col] + df_exp[cost_h2_col]

        total_revenue = float(df_calendar[total_day_col].sum())
        total_expenses = float(df_exp[total_month_col].sum())
        net_profit = total_revenue - total_expenses

        c1, c2, c3 = st.columns(3)
        c1.metric("Выручка за сезон", f"{total_revenue:,.0f} ₽")
        c2.metric("Расходы за сезон", f"{total_expenses:,.0f} ₽")
        c3.metric("Чистый результат", f"{net_profit:,.0f} ₽")

        st.markdown("### Расходы по месяцам")
        edited_exp = st.data_editor(df_exp, use_container_width=True, hide_index=True, key="expenses_editor")
        if st.button("Сохранить изменения в лист 'Расходы'", type="primary"):
            for col in [electricity_col, cost_h1_col, cost_h2_col]:
                edited_exp[col] = pd.to_numeric(edited_exp[col], errors="coerce").fillna(0.0)
            edited_exp[total_month_col] = edited_exp[electricity_col] + edited_exp[cost_h1_col] + edited_exp[cost_h2_col]
            save_sheet(excel_path, "Расходы", edited_exp)
            load_workbook_data.clear()
            st.success("Расходы сохранены. Создан резервный backup-файл.")

elif menu == "Сводка (лист Excel)":
    st.subheader("Сводка из исходного Excel")
    if "Сводка" not in sheets:
        st.warning("Лист 'Сводка' не найден.")
    else:
        df_summary = sheets["Сводка"].copy()
        edited_summary = st.data_editor(df_summary, use_container_width=True, hide_index=True, key="summary_editor")
        if st.button("Сохранить изменения в лист 'Сводка'", type="primary"):
            save_sheet(excel_path, "Сводка", edited_summary)
            load_workbook_data.clear()
            st.success("Сводка сохранена.")

elif menu == "Анализ чувствительности":
    st.subheader("Анализ чувствительности из Excel")
    if "Анализ чувствительности" not in sheets:
        st.warning("Лист 'Анализ чувствительности' не найден.")
    else:
        df_sens = sheets["Анализ чувствительности"].copy()
        edited_sens = st.data_editor(df_sens, use_container_width=True, hide_index=True, key="sens_editor")
        if st.button("Сохранить изменения в лист 'Анализ чувствительности'", type="primary"):
            save_sheet(excel_path, "Анализ чувствительности", edited_sens)
            load_workbook_data.clear()
            st.success("Анализ чувствительности сохранен.")

elif menu == "Информация о гостях (лист)":
    st.subheader("Лист 'Информация о гостях'")
    if "Информация о гостях" not in sheets:
        st.warning("Лист 'Информация о гостях' не найден.")
    else:
        guest_sheet_df = sheets["Информация о гостях"].copy()
        edited_guest_sheet = st.data_editor(
            guest_sheet_df,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            key="guest_sheet_editor",
        )
        if st.button("Сохранить изменения в лист 'Информация о гостях'", type="primary"):
            save_sheet(excel_path, "Информация о гостях", edited_guest_sheet)
            load_workbook_data.clear()
            st.success("Лист гостей сохранен.")

elif menu == "Экспорт":
    st.subheader("Экспорт таблиц")
    export_choice = st.selectbox(
        "Что экспортировать",
        [
            "Календарь",
            "Гости (объединенные)",
            "Сводка",
            "Анализ чувствительности",
            "Расходы",
            "Информация о гостях",
        ],
    )
    if export_choice == "Календарь":
        payload = df_calendar.copy()
    elif export_choice == "Гости (объединенные)":
        guests_rows = []
        for _, row in df_calendar.iterrows():
            if str(row.get(house1_note_col, "")).strip():
                guests_rows.append({"Дата": row[date_col], "Дом": "Дом 1 (малый)", "Примечание": row[house1_note_col]})
            if str(row.get(house2_note_col, "")).strip():
                guests_rows.append({"Дата": row[date_col], "Дом": "Дом 2 (большой)", "Примечание": row[house2_note_col]})
        payload = pd.DataFrame(guests_rows)
        if "Информация о гостях" in sheets:
            payload = pd.concat([payload, sheets["Информация о гостях"]], ignore_index=True)
    elif export_choice in sheets:
        payload = sheets[export_choice].copy()
    else:
        payload = pd.DataFrame()

    csv_data = payload.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="Скачать CSV",
        data=csv_data,
        file_name=f"{export_choice.lower().replace(' ', '_')}_{date.today().isoformat()}.csv",
        mime="text/csv",
    )
