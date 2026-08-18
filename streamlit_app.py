import streamlit as st

st.set_page_config(
    page_title="SA Asset Management | Living Annuity Planner",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -------------------------------------------------
# SA ASSET MANAGEMENT BRANDING
# -------------------------------------------------

st.markdown(
    """
    <style>
        .stApp {
            background-color: #0d1117;
            color: #ffffff;
        }

        [data-testid="stSidebar"] {
            background-color: #11151c;
            border-right: 1px solid #2c3138;
        }

        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 3rem;
            max-width: 1450px;
        }

        .saam-header {
            background: linear-gradient(
                135deg,
                #12161d 0%,
                #0d1117 100%
            );
            border: 1px solid #2c3138;
            border-radius: 14px;
            padding: 24px 30px;
            margin-bottom: 25px;
        }

        .saam-title {
            font-size: 2.1rem;
            font-weight: 700;
            color: #ffffff;
            margin-bottom: 4px;
        }

        .saam-subtitle {
            color: #d6aa2b;
            font-size: 1.05rem;
            font-weight: 500;
        }

        .section-title {
            font-size: 1.15rem;
            font-weight: 700;
            color: #ffffff;
            margin-top: 12px;
            margin-bottom: 14px;
        }

        .gold-rule {
            height: 3px;
            background-color: #d6aa2b;
            border-radius: 5px;
            margin-top: 10px;
            margin-bottom: 20px;
        }

        div[data-testid="stMetric"] {
            background-color: #151a22;
            border: 1px solid #2c3138;
            padding: 18px;
            border-radius: 12px;
        }

        div[data-testid="stMetricLabel"] {
            color: #9ca3af;
        }

        div[data-testid="stMetricValue"] {
            color: #ffffff;
        }

        div[data-baseweb="input"] {
            background-color: #171c24;
        }

        .info-card {
            background-color: #151a22;
            border: 1px solid #2c3138;
            border-left: 4px solid #d6aa2b;
            border-radius: 10px;
            padding: 16px 18px;
            color: #c9ced6;
            margin-top: 15px;
        }

        .footer {
            text-align: center;
            color: #69707d;
            font-size: 0.78rem;
            padding-top: 35px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# -------------------------------------------------
# SIDEBAR
# -------------------------------------------------

with st.sidebar:

    st.image("Assets/saam_logo.png", width="stretch")

    st.markdown("---")

    st.markdown("### Living Annuity Planner")

    page = st.radio(
        "Navigation",
        [
            "Overview",
            "Portfolio",
            "Income Strategy",
            "Assumptions",
            "Projection",
            "Scenarios",
            "Report",
        ],
        label_visibility="collapsed",
    )

    st.markdown("---")

    st.caption("SA Asset Management")
    st.caption("Investment Planning Tools")

# -------------------------------------------------
# HEADER
# -------------------------------------------------

st.markdown(
    """
    <div class="saam-header">
        <div class="saam-title">Living Annuity Planner</div>
        <div class="saam-subtitle">
            SA Asset Management | Living Annuity Planning
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# -------------------------------------------------
# OVERVIEW PAGE
# -------------------------------------------------

if page == "Overview":

    st.markdown(
        '<div class="section-title">Client & Investment Overview</div>',
        unsafe_allow_html=True,
    )

    st.markdown('<div class="gold-rule"></div>', unsafe_allow_html=True)

    col1, col2, col3, col4 = st.columns(4)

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
            min_value=2.5,
            max_value=17.5,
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

    with col4:
        horizon = st.number_input(
            "Projection Period (Years)",
            min_value=5,
            max_value=40,
            value=20,
            step=1,
        )

    annual_income = investment * drawdown / 100

    st.write("")

    st.markdown(
        '<div class="section-title">Key Portfolio Metrics</div>',
        unsafe_allow_html=True,
    )

    kpi1, kpi2, kpi3, kpi4 = st.columns(4)

    kpi1.metric(
        "Initial Investment",
        f"R {investment:,.0f}",
    )

    kpi2.metric(
        "Initial Annual Income",
        f"R {annual_income:,.0f}",
    )

    kpi3.metric(
        "Initial Drawdown",
        f"{drawdown:.2f}%",
    )

    kpi4.metric(
        "Projection Period",
        f"{horizon} Years",
    )

    st.markdown(
        """
        <div class="info-card">
            <strong>Prototype status</strong><br>
            The user interface is now being built around the SA Asset
            Management Living Annuity model. The next development phase
            will connect the actual Excel calculation engine assumptions
            and reproduce the 20-year portfolio projection.
        </div>
        """,
        unsafe_allow_html=True,
    )

# -------------------------------------------------
# OTHER PAGES
# -------------------------------------------------

elif page == "Portfolio":

    st.markdown("## Portfolio Allocation")
    st.info(
        "Next we will rebuild your seven Living Annuity portfolio sleeves here."
    )

elif page == "Income Strategy":

    st.markdown("## Income Strategy")
    st.info(
        "This section will contain the 0-5 year and 5+ year withdrawal strategy."
    )

elif page == "Assumptions":

    st.markdown("## Investment Assumptions")
    st.info(
        "Growth, dividend yield and income yield assumptions will appear here."
    )

elif page == "Projection":

    st.markdown("## Portfolio Projection")
    st.info(
        "The interactive 20-year Living Annuity projection chart will appear here."
    )

elif page == "Scenarios":

    st.markdown("## Scenario Comparison")
    st.info(
        "Saved scenarios and side-by-side comparisons will appear here."
    )

elif page == "Report":

    st.markdown("## Client Report")
    st.info(
        "This section will generate the branded SA Asset Management PDF proposal."
    )

# -------------------------------------------------
# FOOTER
# -------------------------------------------------

st.markdown(
    """
    <div class="footer">
        SA Asset Management | Living Annuity Planning Tool
    </div>
    """,
    unsafe_allow_html=True,
)