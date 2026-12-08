# -*- coding: utf-8 -*-
"""
Дашборд телефонии (Streamlit).
Читает Parquet-звезду из датасета Hugging Face (папка data/).
Публичный датасет -> токен не нужен.
"""
import os

import pandas as pd
import streamlit as st
from huggingface_hub import hf_hub_download

DATASET = os.environ.get("HF_DATASET", "loky1109/SK_data")
DATA_DIR = os.environ.get("DATA_DIR", "")   # локальная отладка: папка с parquet

TABLES = ["fact_calls", "dim_date", "dim_project", "dim_session_flag",
          "dim_result", "dim_transfer", "dim_line", "dim_district", "dim_operator"]

st.set_page_config(page_title="Дашборд телефонии", page_icon="📞", layout="wide")


@st.cache_data(ttl=1800, show_spinner="Загружаю данные с Hugging Face…")
def load_tables() -> dict:
    frames = {}
    for t in TABLES:
        if DATA_DIR:
            path = os.path.join(DATA_DIR, f"{t}.parquet")
        else:
            path = hf_hub_download(DATASET, f"data/{t}.parquet", repo_type="dataset")
        frames[t] = pd.read_parquet(path)
    return frames


def fmt_dur(sec: float) -> str:
    """Секунды -> 'мм:сс'"""
    if pd.isna(sec):
        return "—"
    sec = int(round(sec))
    return f"{sec // 60}:{sec % 60:02d}"


tabs = load_tables()
fact = tabs["fact_calls"].copy()

# --- подписи из измерений ---
def attach(dim: str, id_col: str, name_col: str, out_col: str):
    global fact
    d = tabs[dim][["id", name_col]].rename(
        columns={"id": id_col, name_col: out_col})
    fact = fact.merge(d, on=id_col, how="left")

attach("dim_project", "project_id", "name", "Проект")
attach("dim_session_flag", "session_flag_id", "name", "Признак сессии")
attach("dim_result", "result_id", "name", "Результат")
attach("dim_transfer", "transfer_id", "name", "Передача")
attach("dim_line", "line_id", "name", "Направление")
d_dist = tabs["dim_district"][["id", "name", "okrug"]].rename(
    columns={"id": "district_id", "name": "Район", "okrug": "Округ"})
fact = fact.merge(d_dist, on="district_id", how="left")
d_ops = tabs["dim_operator"][["id", "full_name"]].rename(
    columns={"id": "operator_id", "full_name": "Оператор"})
fact = fact.merge(d_ops, on="operator_id", how="left")

fact["Дата"] = pd.to_datetime(fact["call_start"]).dt.date
fact["Услуга (№)"] = (fact["utp_code"] // 1000000).astype("Int64")
fact.loc[fact["utp_code"] == 0, "Услуга (№)"] = 0
fact["Принят"] = fact["operator_id"].notna()

for c in ["Проект", "Результат", "Направление", "Район", "Округ", "Оператор"]:
    fact[c] = fact[c].fillna("Не определено")

# ------------------------------- фильтры -------------------------------
st.sidebar.header("Фильтры")
dates = st.sidebar.date_input(
    "Период", [fact["Дата"].min(), fact["Дата"].max()],
    min_value=fact["Дата"].min(), max_value=fact["Дата"].max())
projs = st.sidebar.multiselect("Проект", sorted(fact["Проект"].unique()),
                               default=sorted(fact["Проект"].unique()))
lines = st.sidebar.multiselect("Направление", sorted(fact["Направление"].unique()),
                               default=sorted(fact["Направление"].unique()))

f = fact[fact["Проект"].isin(projs) & fact["Направление"].isin(lines)]
if len(dates) == 2:
    f = f[(f["Дата"] >= dates[0]) & (f["Дата"] <= dates[1])]

# ------------------------------- KPI -------------------------------
st.title("📞 Телефония: поступившие и принятые звонки")
k1, k2, k3, k4, k5 = st.columns(5)
acc = f[f["Принят"]]
k1.metric("Звонков всего", f"{len(f):,}".replace(",", " "))
k2.metric("Принято", f"{len(acc):,}".replace(",", " "))
k3.metric("Потеряно", f"{len(f) - len(acc):,}".replace(",", " "),
          f"{(1 - len(acc) / len(f)) * 100:.1f}%" if len(f) else "—")
k4.metric("Ср. разговор", fmt_dur(acc["talk_sec"].mean() if len(acc) else None))
k5.metric("Ср. ожидание в очереди", fmt_dur(f["queue_sec"].mean()))

tab1, tab2, tab3, tab4 = st.tabs(["Динамика", "Структура", "Операторы", "География"])

with tab1:
    daily = f.groupby("Дата").agg(Всего=("call_id", "count"),
                                  Принято=("Принят", "sum"))
    daily["Принято"] = daily["Принято"].astype(int)
    st.subheader("Звонки по дням")
    st.line_chart(daily)

    st.subheader("Результат звонка по дням")
    by_res = f.pivot_table(index="Дата", columns="Результат",
                           values="call_id", aggfunc="count").fillna(0)
    st.area_chart(by_res)

with tab2:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("По результатам")
        st.bar_chart(f["Результат"].value_counts())
        st.subheader("По направлениям (принятые)")
        st.bar_chart(acc["Направление"].value_counts())
    with c2:
        st.subheader("По проектам")
        st.bar_chart(f["Проект"].value_counts())
        st.subheader("Топ услуг УТП (по коду услуги, принятые)")
        utp = acc[acc["utp_code"] > 0]["Услуга (№)"].value_counts().head(15)
        st.bar_chart(utp)

with tab3:
    st.subheader("Операторы (по ФИО — учётки одного человека сложены)")
    op = acc.groupby("Оператор").agg(
        Принято=("call_id", "count"),
        Ср_разговор=("talk_sec", "mean"),
        Ср_постобработка=("acw_sec", "mean"),
    ).sort_values("Принято", ascending=False)
    op["Ср_разговор"] = op["Ср_разговор"].map(fmt_dur)
    op["Ср_постобработка"] = op["Ср_постобработка"].map(fmt_dur)
    st.dataframe(op, use_container_width=True)
    st.subheader("Топ-20 по принятым")
    st.bar_chart(op["Принято"].head(20))

with tab4:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("По округам (принятые)")
        st.bar_chart(acc["Округ"].value_counts())
    with c2:
        st.subheader("Топ-15 районов (принятые)")
        st.bar_chart(acc["Район"].value_counts().head(15))

st.caption(f"Датасет: {DATASET} · данные за {fact['Дата'].min()} — {fact['Дата'].max()} · "
         "обновление раз в 30 минут кэшем страницы")
