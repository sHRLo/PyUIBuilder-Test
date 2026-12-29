from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook


st.set_page_config(
    page_title="داشبورد مدیریتی پروژه MDF 3",
    page_icon=":material/dashboard:",
    layout="wide",
)

EXCEL_FILE = Path(__file__).with_name("MDF 3 DR-004-1405-10-05, 2026-12-26.xlsx")


@st.cache_data(ttl="1h")
def load_data():
    workbook = load_workbook(EXCEL_FILE, data_only=True, read_only=True)

    cover = workbook["Cover"]
    project_actual = float(cover["K10"].value or 0)
    project_plan = float(cover["N10"].value or 0)
    project_period = float(cover["L10"].value or 0)

    phases = []
    for row in range(11, 14):
        label = cover.cell(row, 10).value
        actual = cover.cell(row, 11).value
        period = cover.cell(row, 12).value
        plan = cover.cell(row, 13).value
        if label:
            phases.append(
                {
                    "فاز": str(label),
                    "عملکرد واقعی": float(actual or 0),
                    "این دوره": float(period or 0),
                    "برنامه تاکنون": float(plan or 0),
                }
            )

    areas = []
    for row in range(28, 47):
        area = cover.cell(row, 6).value
        if not area:
            continue
        areas.append(
            {
                "ناحیه": str(area),
                "پیشرفت تا قبل": float(cover.cell(row, 9).value or 0),
                "پیشرفت دوره": float(cover.cell(row, 10).value or 0),
                "پیشرفت تجمعی": float(cover.cell(row, 11).value or 0),
                "باقیمانده": float(cover.cell(row, 13).value or 0),
            }
        )

    s_curve = []
    s_sheet = workbook["S-curve"]
    for row in range(129, 163):
        date = s_sheet.cell(row, 3).value
        plan = s_sheet.cell(row, 4).value
        actual = s_sheet.cell(row, 6).value
        if date:
            s_curve.append(
                {"تاریخ": pd.Timestamp(date), "برنامه": float(plan or 0), "عملکرد واقعی": float(actual or 0)}
            )

    daily = []
    daily_sheet = workbook["daily work"]
    for row in range(4, daily_sheet.max_row + 1):
        name = daily_sheet.cell(row, 13).value
        period = daily_sheet.cell(row, 17).value
        cumulative = daily_sheet.cell(row, 18).value
        area = daily_sheet.cell(row, 12).value
        discipline = daily_sheet.cell(row, 10).value
        if name and float(period or 0) > 0:
            daily.append(
                {
                    "فعالیت": str(name),
                    "ناحیه": str(area or "نامشخص"),
                    "رشته": str(discipline or "نامشخص"),
                    "پیشرفت دوره": float(period),
                    "پیشرفت تجمعی": float(cumulative or 0),
                }
            )

    manpower = []
    manpower_sheet = workbook["Manpower"]
    for row in range(2, 74):
        nr = manpower_sheet.cell(row, 2).value
        name = manpower_sheet.cell(row, 3).value
        position = manpower_sheet.cell(row, 4).value
        discipline = manpower_sheet.cell(row, 6).value
        unit = manpower_sheet.cell(row, 7).value
        if name:
            manpower.append(
                {
                    "شماره": str(nr),
                    "نام": str(name),
                    "سمت": str(position or ""),
                    "رشته": str(discipline or ""),
                    "واحد کاری": str(unit or ""),
                }
            )

    weather = workbook["weather"]
    weather_rows = []
    for row in range(1, weather.max_row + 1):
        date = weather.cell(row, 1).value
        minimum = weather.cell(row, 3).value
        maximum = weather.cell(row, 4).value
        if date and (minimum is not None or maximum is not None):
            weather_rows.append(
                {"تاریخ": pd.Timestamp(date), "حداقل": minimum, "حداکثر": maximum}
            )

    workbook.close()
    return {
        "project_actual": project_actual,
        "project_plan": project_plan,
        "project_period": project_period,
        "phases": pd.DataFrame(phases),
        "areas": pd.DataFrame(areas),
        "s_curve": pd.DataFrame(s_curve),
        "daily": pd.DataFrame(daily),
        "manpower": pd.DataFrame(manpower),
        "weather": pd.DataFrame(weather_rows),
    }


data = load_data()
phases = data["phases"]
areas = data["areas"]
s_curve = data["s_curve"]
daily = data["daily"]
manpower = data["manpower"]

with st.sidebar:
    st.title("فیلترهای مدیریتی")
    st.caption("پروژه EPC کارخانه MDF 3")
    st.markdown(":material/calendar_today: **گزارش: ۲۶ دسامبر ۲۰۲۶**")

    selected_area = st.segmented_control(
        "نمایش نواحی",
        options=["همه نواحی", "پیشتازها", "نیازمند توجه"],
        selection_mode="single",
        default="همه نواحی",
        key="area_view_filter",
    )
    manpower_filter = st.selectbox(
        "رشته نیروی انسانی",
        options=["همه رشته‌ها"] + sorted(manpower["رشته"].dropna().unique().tolist()),
        key="discipline_filter",
    )
    st.caption("آخرین به‌روزرسانی: ۲۶ دسامبر ۲۰۲۶")

if selected_area == "پیشتازها":
    area_view = areas.sort_values("پیشرفت تجمعی", ascending=False).head(8)
elif selected_area == "نیازمند توجه":
    area_view = areas.sort_values("پیشرفت تجمعی", ascending=True).head(8)
else:
    area_view = areas.copy()

st.title("داشبورد مدیریتی پروژه MDF 3")
st.caption("نمای کلی CPO | وضعیت برنامه، خرید، مهندسی، ساخت و سرمایه انسانی")

kpi1, kpi2, kpi3, kpi4 = st.columns(4)
kpi1.metric(
    "پیشرفت واقعی پروژه",
    f"{data['project_actual']:.2%}",
    f"{data['project_period']:+.2%}",
    delta_description="پیشرفت دوره",
    border=True,
)
kpi2.metric(
    "پیشرفت برنامه",
    f"{data['project_plan']:.2%}",
    f"{data['project_actual'] - data['project_plan']:+.2%}",
    delta_description="اختلاف با برنامه",
    border=True,
)
kpi3.metric("نیروی انسانی", "73 نفر", "27 پروژه‌ای | 46 کارخانه", border=True)
kpi4.metric(
    "دوره پروژه",
    "239 روز",
    "شروع 11/12/2026",
    delta_description="پایان برنامه 06/08/2027",
    border=True,
)

tabs = st.tabs(
    ["نمای کلی", "پیشرفت نواحی", "S-curve", "کارهای دوره", "منابع انسانی"]
)

with tabs[0]:
    left, right = st.columns([1.35, 1])

    with left:
        with st.container(border=True):
            st.subheader("وضعیت فازهای اصلی")
            st.bar_chart(
                phases.set_index("فاز")[["عملکرد واقعی", "برنامه تاکنون"]],
                alt="مقایسه عملکرد واقعی و برنامه برای فازهای پروژه",
                horizontal=True,
                height=320,
            )

    with right:
        with st.container(border=True):
            st.subheader("بررسی انحراف فازها")
            phase_view = phases.copy()
            phase_view["انحراف"] = (
                phase_view["عملکرد واقعی"] - phase_view["برنامه تاکنون"]
            )
            st.dataframe(
                phase_view,
                hide_index=True,
                alt="جدول انحراف فازهای مهندسی، خرید و ساخت",
                column_config={
                    "عملکرد واقعی": st.column_config.ProgressColumn(
                        "عملکرد واقعی", format="percent", min_value=0, max_value=1
                    ),
                    "این دوره": st.column_config.NumberColumn(
                        "این دوره", format="percent"
                    ),
                    "برنامه تاکنون": st.column_config.ProgressColumn(
                        "برنامه تاکنون", format="percent", min_value=0, max_value=1
                    ),
                    "انحراف": st.column_config.NumberColumn(
                        "انحراف", format="percent"
                    ),
                },
            )

    st.subheader("سهم‌های عملکرد پروژه")
    phase_cols = st.columns(len(phases), border=True)
    for col, (_, row) in zip(phase_cols, phases.iterrows()):
        deviation = row["عملکرد واقعی"] - row["برنامه تاکنون"]
        col.metric(
            str(row["فاز"]),
            f"{row['عملکرد واقعی']:.2%}",
            f"{deviation:+.2%}",
            delta_description="اختلاف با برنامه",
            height="stretch",
        )

with tabs[1]:
    with st.container(border=True):
        st.subheader("پیشرفت تجمعی نواحی اجرایی")
        chart_df = area_view.set_index("ناحیه")[["پیشرفت تجمعی", "باقیمانده"]]
        st.bar_chart(
            chart_df,
            alt="پیشرفت تجمعی و باقیمانده برای نواحی اجرایی",
            horizontal=True,
            stack=True,
            height=520,
        )

    top_performing = areas.nlargest(5, "پیشرفت تجمعی")[["ناحیه", "پیشرفت تجمعی", "پیشرفت دوره"]]
    attention = areas.nsmallest(5, "پیشرفت تجمعی")[["ناحیه", "پیشرفت تجمعی", "باقیمانده"]]
    c1, c2 = st.columns(2)
    with c1:
        with st.container(border=True):
            st.subheader("۵ ناحیه پیشتاز")
            st.dataframe(
                top_performing,
                hide_index=True,
                alt="پنج ناحیه با بیشترین پیشرفت تجمعی",
                column_config={
                    "پیشرفت تجمعی": st.column_config.ProgressColumn(
                        "پیشرفت تجمعی", format="percent", min_value=0, max_value=1
                    ),
                    "پیشرفت دوره": st.column_config.NumberColumn(
                        "پیشرفت دوره", format="percent"
                    ),
                },
            )
    with c2:
        with st.container(border=True):
            st.subheader("۵ ناحیه نیازمند توجه")
            st.dataframe(
                attention,
                hide_index=True,
                alt="پنج ناحیه با کمترین پیشرفت تجمعی",
                column_config={
                    "پیشرفت تجمعی": st.column_config.ProgressColumn(
                        "پیشرفت تجمعی", format="percent", min_value=0, max_value=1
                    ),
                    "باقیمانده": st.column_config.NumberColumn(
                        "باقیمانده", format="percent"
                    ),
                },
            )

with tabs[2]:
    with st.container(border=True):
        st.subheader("منحنی تجمعی برنامه و عملکرد")
        if not s_curve.empty:
            curve = s_curve.set_index("تاریخ")[["برنامه", "عملکرد واقعی"]]
            st.line_chart(
                curve,
                alt="منحنی تجمعی برنامه و عملکرد واقعی پروژه MDF 3",
                height=430,
            )

    if not s_curve.empty:
        latest = s_curve.dropna().iloc[-1]
        if pd.isna(latest["عملکرد واقعی"]):
            latest_actual = 0.0
        else:
            latest_actual = float(latest["عملکرد واقعی"])
        latest_plan = float(latest["برنامه"])
        c1, c2, c3 = st.columns(3)
        c1.metric("آخرین برنامه تجمعی", f"{latest_plan:.2%}")
        c2.metric("آخرین عملکرد واقعی", f"{latest_actual:.2%}")
        c3.metric("انحراف پایانی", f"{latest_actual - latest_plan:+.2%}")

with tabs[3]:
    period_activities = daily.sort_values("پیشرفت دوره", ascending=False)
    with st.container(border=True):
        st.subheader("فعالیت‌های دارای پیشرفت در دوره")
        st.dataframe(
            period_activities,
            hide_index=True,
            height=520,
            alt="لیست فعالیت‌های پروژه که در دوره گزارش پیشرفت داشته‌اند",
            column_config={
                "پیشرفت دوره": st.column_config.ProgressColumn(
                    "پیشرفت دوره", format="percent", min_value=0, max_value=1
                ),
                "پیشرفت تجمعی": st.column_config.ProgressColumn(
                    "پیشرفت تجمعی", format="percent", min_value=0, max_value=1
                ),
            },
        )

with tabs[4]:
    if manpower_filter == "همه رشته‌ها":
        manpower_view = manpower
    else:
        manpower_view = manpower[manpower["رشته"] == manpower_filter]

    c1, c2, c3 = st.columns(3)
    c1.metric("کل نیروی گزارش‌شده", f"{len(manpower)} نفر")
    c2.metric("نیروی کارخانه", "46 نفر")
    c3.metric("نیروی پروژه", "27 نفر")

    discipline_counts = (
        manpower.groupby("رشته", dropna=False)
        .size()
        .reset_index(name="تعداد")
        .sort_values("تعداد", ascending=False)
    )
    left, right = st.columns([1, 2])
    with left:
        with st.container(border=True):
            st.subheader("توزیع نیروی انسانی")
            st.bar_chart(
                discipline_counts.set_index("رشته"),
                alt="تعداد نیروی انسانی بر اساس رشته کاری",
                horizontal=True,
                height=360,
            )
    with right:
        with st.container(border=True):
            st.subheader("لیست منابع")
            st.dataframe(
                manpower_view,
                hide_index=True,
                height=360,
                alt="فهرست منابع انسانی پروژه و رشته کاری",
            )
