import streamlit as st

st.set_page_config(
    page_title="SA Asset Management | Living Annuity Planner",
    page_icon="📈",
    layout="wide",
)

st.title("SA Asset Management")
st.subheader("Living Annuity Planner")

st.divider()

col1, col2, col3 = st.columns(3)

with col1:
    investment = st.number_input(
        "Initial Investment (R)",
        min_value=0,
        value=10_000_000,
        step=100_000,
    )

with col2:
    drawdown = st.number_input(
        "Initial Drawdown (%)",
        min_value=0.0,
        max_value=20.0,
        value=5.0,
        step=0.25,
    )

with col3:
    escalation = st.number_input(
        "Income Escalation (%)",
        min_value=0.0,
        max_value=20.0,
        value=5.0,
        step=0.25,
    )

annual_income = investment * drawdown / 100

st.divider()

kpi1, kpi2, kpi3 = st.columns(3)

kpi1.metric("Initial Investment", f"R {investment:,.0f}")
kpi2.metric("Initial Annual Income", f"R {annual_income:,.0f}")
kpi3.metric("Initial Drawdown", f"{drawdown:.2f}%")

st.info(
    "This is the first prototype. Next we will connect the full Living Annuity calculation engine."
)