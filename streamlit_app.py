import streamlit as st
import pandas as pd
import altair as alt
import copy
from io import BytesIO
from datetime import date
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

import matplotlib.pyplot as plt

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image as RLImage,
    PageBreak,
)

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Inches, Pt, RGBColor
def create_long_term_portfolio_chart(projection_df):
    """
    Create an interactive long-term portfolio projection chart.

    Income portfolios are shown as stacked bars.
    Capital portfolios are shown as interactive lines.
    Top-up years are highlighted with interactive diamond markers.
    """

    chart_df = projection_df.copy()

    # =================================================
    # INCOME FUND DATA
    # =================================================

    income_long = chart_df[
        [
            "Year",
            "Stable Income",
            "Alternative Income",
        ]
    ].melt(
        id_vars="Year",
        var_name="Portfolio",
        value_name="Value",
    )

    income_long["Portfolio"] = (
        income_long["Portfolio"]
        .replace(
            {
                "Stable Income":
                    "Stable Income Fund",
                "Alternative Income":
                    "Alternative Income Fund",
            }
        )
    )

    # =================================================
    # CAPITAL PORTFOLIO DATA
    # =================================================

    capital_long = chart_df[
        [
            "Year",
            "Global Growth",
            "Local Growth",
            "External Growth 3",
            "Global Dividend",
            "Local Dividend",
            "Hedge Funds",
        ]
    ].melt(
        id_vars="Year",
        var_name="Portfolio",
        value_name="Value",
    )

    capital_long["Portfolio"] = (
        capital_long["Portfolio"]
        .replace(
            {
                "Global Growth":
                    "Global Growth Portfolio",
                "Local Growth":
                    "Local Growth Portfolio",
                "Global Dividend":
                    "Global Dividend Portfolio",
                "Local Dividend":
                    "Local Dividend Portfolio",
                "Hedge Funds":
                    "Hedge Funds",
            }
        )
    )

    # =================================================
    # SAAM THEME
    # =================================================

    portfolio_domain = [
        "Stable Income Fund",
        "Alternative Income Fund",
        "Global Growth Portfolio",
        "Local Growth Portfolio",
        "Global Dividend Portfolio",
        "Local Dividend Portfolio",
        "Hedge Funds",
    ]

    portfolio_colours = [
        "#D6AA2B",
        "#A98220",
        "#4C9BE8",
        "#69B3E7",
        "#60B96C",
        "#8BC34A",
        "#B0B7C3",
    ]

    legend_selection = alt.selection_point(
        fields=["Portfolio"],
        bind="legend",
        toggle=True,
    )

    shared_x = alt.X(
        "Year:Q",
        title="Year",
        axis=alt.Axis(
            tickMinStep=1,
            labelColor="#C9CED6",
            titleColor="#C9CED6",
            grid=False,
        ),
    )

    shared_y = alt.Y(
        "Value:Q",
        title="Portfolio Value (R)",
        axis=alt.Axis(
            format="~s",
            labelColor="#C9CED6",
            titleColor="#C9CED6",
            gridColor="#2C3138",
            gridOpacity=0.55,
        ),
    )

    shared_colour = alt.Color(
        "Portfolio:N",
        scale=alt.Scale(
            domain=portfolio_domain,
            range=portfolio_colours,
        ),
        legend=alt.Legend(
            title=None,
            orient="bottom",
            labelColor="#C9CED6",
            symbolSize=120,
            columns=4,
        ),
    )

    # =================================================
    # INCOME FUND BARS
    # =================================================

    income_bars = (
        alt.Chart(income_long)
        .mark_bar(
            size=24,
        )
        .encode(
            x=shared_x,
            y=alt.Y(
                "Value:Q",
                title="Portfolio Value (R)",
                stack="zero",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                    gridOpacity=0.55,
                ),
            ),
            color=shared_colour,
            opacity=alt.condition(
                legend_selection,
                alt.value(0.95),
                alt.value(0.18),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:Q",
                    title="Year",
                    format=".0f",
                ),
                alt.Tooltip(
                    "Portfolio:N",
                    title="Portfolio",
                ),
                alt.Tooltip(
                    "Value:Q",
                    title="Portfolio Value",
                    format=",.0f",
                ),
            ],
        )
        .add_params(
            legend_selection
        )
    )

    # =================================================
    # CAPITAL PORTFOLIO LINES
    # =================================================

    capital_lines = (
        alt.Chart(capital_long)
        .mark_line(
            strokeWidth=3,
            point=alt.OverlayMarkDef(
                size=45,
                filled=True,
            ),
        )
        .encode(
            x=shared_x,
            y=shared_y,
            color=shared_colour,
            opacity=alt.condition(
                legend_selection,
                alt.value(1.0),
                alt.value(0.12),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:Q",
                    title="Year",
                    format=".0f",
                ),
                alt.Tooltip(
                    "Portfolio:N",
                    title="Portfolio",
                ),
                alt.Tooltip(
                    "Value:Q",
                    title="Portfolio Value",
                    format=",.0f",
                ),
            ],
        )
        .add_params(
            legend_selection
        )
    )

    # =================================================
    # TOP-UP MARKERS
    # =================================================

    layers = [
        income_bars,
        capital_lines,
    ]

    topup_df = chart_df[
        chart_df["Top-up"] > 0
    ].copy()

    if not topup_df.empty:

        topup_df["Income Fund Value"] = (
            topup_df["Stable Income"]
            + topup_df["Alternative Income"]
        )

        topup_points = (
            alt.Chart(topup_df)
            .mark_point(
                size=180,
                filled=True,
                shape="diamond",
                color="#FFFFFF",
                stroke="#D6AA2B",
                strokeWidth=2.5,
            )
            .encode(
                x=alt.X(
                    "Year:Q"
                ),
                y=alt.Y(
                    "Income Fund Value:Q"
                ),
                tooltip=[
                    alt.Tooltip(
                        "Year:Q",
                        title="Top-up Year",
                        format=".0f",
                    ),
                    alt.Tooltip(
                        "Top-up:Q",
                        title="Actual Top-up",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up Required:Q",
                        title="Required Top-up",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Unfunded Top-up:Q",
                        title="Unfunded Top-up",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up from Hedge Fund:Q",
                        title="From Hedge Fund",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up from Global Growth:Q",
                        title="From Global Growth",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up from Local Growth:Q",
                        title="From Local Growth",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up from Global Dividend:Q",
                        title="From Global Dividend",
                        format=",.0f",
                    ),
                    alt.Tooltip(
                        "Top-up from Local Dividend:Q",
                        title="From Local Dividend",
                        format=",.0f",
                    ),
                ],
            )
        )

        layers.append(
            topup_points
        )

    # =================================================
    # COMBINE CHART
    # =================================================

    combined_chart = (
        alt.layer(
            *layers
        )
        .properties(
            height=520,
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
        .configure_axis(
            domainColor="#69707D",
            tickColor="#69707D",
            labelFontSize=12,
            titleFontSize=13,
        )
        .configure_legend(
            labelFontSize=11,
            padding=12,
        )
        .interactive()
    )

    return combined_chart


# =================================================
# PAGE CONFIGURATION
# =================================================

st.set_page_config(
    page_title="SA Asset Management | Living Annuity Planner",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)


# =================================================
# APPLICATION STATE
# =================================================

DEFAULTS = {
    "initial_investment": 8_000_000,
    "projection_horizon": 20,

    # Portfolio allocation
    "global_growth_weight": 18.75,
    "local_growth_weight": 18.75,
    "global_dividend_weight": 18.75,
    "local_dividend_weight": 18.75,
    "hedge_fund_weight": 0.00,
    "alternative_income_weight": 0.00,
    "stable_income_weight": 25.00,

    # Income strategy
    "withdrawal_rate_0_5": 8.00,
    "withdrawal_rate_5_plus": 8.00,
    "income_escalation_0_5": 2.00,
    "income_escalation_5_plus": 5.00,

        # Return assumptions
    "global_growth_return": 12.00,
    "local_growth_return": 10.00,

    "global_dividend_growth": 5.00,
    "global_dividend_yield": 3.00,

    "local_dividend_growth": 3.00,
    "local_dividend_yield": 7.00,

    "hedge_fund_return": 8.00,

    "alternative_income_yield": 8.00,
    "stable_income_yield": 8.00,
    "growth_structure": "SAAM Growth Portfolios",
    "external_growth_1_name": "External Growth Fund 1",
    "external_growth_2_name": "External Growth Fund 2",
    "external_growth_3_name": "External Growth Fund 3",
    "external_growth_1_weight": 0.00,
    "external_growth_2_weight": 0.00,
    "external_growth_3_weight": 0.00,
    "external_growth_1_return": 0.00,
    "external_growth_2_return": 0.00,
    "external_growth_3_return": 0.00,
}


for key, value in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = value

# =================================================
# MODEL INPUTS SAVED WITH EACH SCENARIO
# =================================================

MODEL_KEYS = [
    "initial_investment",
    "projection_horizon",

    # Portfolio allocation
    "global_growth_weight",
    "local_growth_weight",
    "global_dividend_weight",
    "local_dividend_weight",
    "hedge_fund_weight",
    "alternative_income_weight",
    "stable_income_weight",

    # Income strategy
    "withdrawal_rate_0_5",
    "withdrawal_rate_5_plus",
    "income_escalation_0_5",
    "income_escalation_5_plus",

    # Return assumptions
    "global_growth_return",
    "local_growth_return",
    "global_dividend_growth",
    "global_dividend_yield",
    "local_dividend_growth",
    "local_dividend_yield",
    "hedge_fund_return",
    "alternative_income_yield",
    "stable_income_yield",
    "growth_structure",
    "external_growth_1_name",
    "external_growth_2_name",
    "external_growth_3_name",
    "external_growth_1_weight",
    "external_growth_2_weight",
    "external_growth_3_weight",
    "external_growth_1_return",
    "external_growth_2_return",
    "external_growth_3_return",
]


if "saved_scenarios" not in st.session_state:
    st.session_state["saved_scenarios"] = {}

# =================================================
# PERSISTENT INPUT HELPERS
# =================================================

def store_value(key):
    """
    Copy the temporary widget value into the
    permanent application state.
    """
    st.session_state[key] = st.session_state[f"_{key}"]


def load_value(key):
    """
    Load the permanent application value into
    the temporary widget value.
    """
    st.session_state[f"_{key}"] = st.session_state[key]


def persistent_number_input(
    label,
    key,
    min_value=None,
    max_value=None,
    step=None,
    format=None,
):
    """
    Number input that retains its value when
    navigating between Streamlit pages.
    """

    load_value(key)

    kwargs = {
        "label": label,
        "key": f"_{key}",
        "on_change": store_value,
        "args": (key,),
    }

    if min_value is not None:
        kwargs["min_value"] = min_value

    if max_value is not None:
        kwargs["max_value"] = max_value

    if step is not None:
        kwargs["step"] = step

    if format is not None:
        kwargs["format"] = format

    st.number_input(**kwargs)

    return st.session_state[key]


def persistent_text_input(
    label,
    key,
    placeholder=None,
):
    """
    Text input that retains its value when navigating between
    the Streamlit application pages.
    """

    temp_key = f"_{key}"

    if temp_key not in st.session_state:
        st.session_state[temp_key] = st.session_state.get(
            key,
            "",
        )

    kwargs = {
        "label": label,
        "key": temp_key,
        "on_change": store_value,
        "args": (key,),
    }

    if placeholder is not None:
        kwargs["placeholder"] = placeholder

    st.text_input(**kwargs)

    return st.session_state[key]

# =================================================
# TOP-UP FUNDING WATERFALL
# =================================================

TOPUP_EPSILON = 1e-8


def _clean_capital(value, epsilon=TOPUP_EPSILON):
    value = float(value)
    if abs(value) <= epsilon:
        return 0.0
    return max(0.0, value)


def _fund_from_equal_pair(required_amount, first_balance, second_balance, epsilon=TOPUP_EPSILON):
    required_amount = max(0.0, float(required_amount))
    first_balance = _clean_capital(first_balance, epsilon)
    second_balance = _clean_capital(second_balance, epsilon)

    if required_amount <= epsilon:
        return {
            "funded": 0.0,
            "first_withdrawal": 0.0,
            "second_withdrawal": 0.0,
            "first_balance": first_balance,
            "second_balance": second_balance,
            "unfunded": 0.0,
        }

    intended_share = required_amount / 2.0
    first_withdrawal = min(first_balance, intended_share)
    second_withdrawal = min(second_balance, intended_share)
    funded = first_withdrawal + second_withdrawal
    shortfall = max(0.0, required_amount - funded)

    if shortfall > epsilon:
        first_extra_capacity = max(0.0, first_balance - first_withdrawal)
        extra_from_first = min(first_extra_capacity, shortfall)
        first_withdrawal += extra_from_first
        funded += extra_from_first
        shortfall -= extra_from_first

    if shortfall > epsilon:
        second_extra_capacity = max(0.0, second_balance - second_withdrawal)
        extra_from_second = min(second_extra_capacity, shortfall)
        second_withdrawal += extra_from_second
        funded += extra_from_second
        shortfall -= extra_from_second

    first_balance_end = _clean_capital(first_balance - first_withdrawal, epsilon)
    second_balance_end = _clean_capital(second_balance - second_withdrawal, epsilon)
    funded = min(funded, required_amount)
    unfunded = max(0.0, required_amount - funded)
    if unfunded <= epsilon:
        unfunded = 0.0

    return {
        "funded": funded,
        "first_withdrawal": first_withdrawal,
        "second_withdrawal": second_withdrawal,
        "first_balance": first_balance_end,
        "second_balance": second_balance_end,
        "unfunded": unfunded,
    }


def _fund_from_equal_group(
    required_amount,
    balances,
    epsilon=TOPUP_EPSILON,
):
    """
    Fund a requirement equally across all active balances.

    If one fund cannot meet its equal share, it is exhausted and the
    remaining shortfall is redistributed equally across the remaining
    funds with available capital. This repeats until the requirement is
    met or all balances are exhausted.
    """

    required_amount = max(
        0.0,
        float(required_amount),
    )

    cleaned = {
        key: _clean_capital(
            value,
            epsilon,
        )
        for key, value in balances.items()
    }

    withdrawals = {
        key: 0.0
        for key in cleaned
    }

    remaining = required_amount

    active = [
        key
        for key, balance in cleaned.items()
        if balance > epsilon
    ]

    while (
        remaining > epsilon
        and active
    ):

        equal_share = (
            remaining
            / len(active)
        )

        round_funded = 0.0

        for key in list(active):

            capacity = (
                cleaned[key]
                - withdrawals[key]
            )

            amount = min(
                capacity,
                equal_share,
            )

            withdrawals[key] += amount
            round_funded += amount

        remaining = max(
            0.0,
            remaining
            - round_funded,
        )

        active = [
            key
            for key in active
            if (
                cleaned[key]
                - withdrawals[key]
            )
            > epsilon
        ]

        if round_funded <= epsilon:
            break

    ending_balances = {
        key: _clean_capital(
            cleaned[key]
            - withdrawals[key],
            epsilon,
        )
        for key in cleaned
    }

    funded = sum(
        withdrawals.values()
    )

    unfunded = max(
        0.0,
        required_amount
        - funded,
    )

    if unfunded <= epsilon:
        unfunded = 0.0

    return {
        "funded": funded,
        "withdrawals": withdrawals,
        "balances": ending_balances,
        "unfunded": unfunded,
    }


def fund_income_topup_waterfall(
    required_topup,
    hedge_fund,
    global_growth,
    local_growth,
    external_growth_3,
    global_dividend,
    local_dividend,
    epsilon=TOPUP_EPSILON,
):
    """
    Need-based Income Fund funding waterfall.

    1. Hedge Fund
    2. Active Growth sleeves, equally
       - SAAM mode: Global Growth + Local Growth
       - External mode: External Growth Funds 1, 2 and 3 with non-zero capital
    3. Global Dividend + Local Dividend, equally

    An inactive third Growth fund has a zero balance and therefore does not
    participate in the equal Growth-tier funding split.
    """

    required_topup = max(
        0.0,
        float(required_topup),
    )

    hedge_fund = _clean_capital(
        hedge_fund,
        epsilon,
    )

    global_growth = _clean_capital(
        global_growth,
        epsilon,
    )

    local_growth = _clean_capital(
        local_growth,
        epsilon,
    )

    external_growth_3 = _clean_capital(
        external_growth_3,
        epsilon,
    )

    global_dividend = _clean_capital(
        global_dividend,
        epsilon,
    )

    local_dividend = _clean_capital(
        local_dividend,
        epsilon,
    )

    remaining = required_topup

    withdrawals = {
        "Hedge Fund": 0.0,
        "Global Growth": 0.0,
        "Local Growth": 0.0,
        "External Growth 3": 0.0,
        "Global Dividend": 0.0,
        "Local Dividend": 0.0,
    }

    # Tier 1: Hedge Fund
    hedge_withdrawal = min(
        hedge_fund,
        remaining,
    )

    hedge_fund = _clean_capital(
        hedge_fund
        - hedge_withdrawal,
        epsilon,
    )

    withdrawals[
        "Hedge Fund"
    ] = hedge_withdrawal

    remaining = max(
        0.0,
        remaining
        - hedge_withdrawal,
    )

    # Tier 2: all active Growth sleeves equally
    if remaining > epsilon:

        growth_result = (
            _fund_from_equal_group(
                required_amount=remaining,
                balances={
                    "Global Growth":
                        global_growth,
                    "Local Growth":
                        local_growth,
                    "External Growth 3":
                        external_growth_3,
                },
                epsilon=epsilon,
            )
        )

        for key in [
            "Global Growth",
            "Local Growth",
            "External Growth 3",
        ]:
            withdrawals[
                key
            ] = growth_result[
                "withdrawals"
            ][
                key
            ]

        global_growth = growth_result[
            "balances"
        ][
            "Global Growth"
        ]

        local_growth = growth_result[
            "balances"
        ][
            "Local Growth"
        ]

        external_growth_3 = growth_result[
            "balances"
        ][
            "External Growth 3"
        ]

        remaining = growth_result[
            "unfunded"
        ]

    # Tier 3: Dividend capital equally
    if remaining > epsilon:

        dividend_result = (
            _fund_from_equal_group(
                required_amount=remaining,
                balances={
                    "Global Dividend":
                        global_dividend,
                    "Local Dividend":
                        local_dividend,
                },
                epsilon=epsilon,
            )
        )

        withdrawals[
            "Global Dividend"
        ] = dividend_result[
            "withdrawals"
        ][
            "Global Dividend"
        ]

        withdrawals[
            "Local Dividend"
        ] = dividend_result[
            "withdrawals"
        ][
            "Local Dividend"
        ]

        global_dividend = dividend_result[
            "balances"
        ][
            "Global Dividend"
        ]

        local_dividend = dividend_result[
            "balances"
        ][
            "Local Dividend"
        ]

        remaining = dividend_result[
            "unfunded"
        ]

    total_funded = min(
        sum(
            withdrawals.values()
        ),
        required_topup,
    )

    unfunded = max(
        0.0,
        required_topup
        - total_funded,
    )

    if unfunded <= epsilon:
        unfunded = 0.0

    return {
        "required_topup":
            required_topup,
        "funded_topup":
            total_funded,
        "unfunded_topup":
            unfunded,
        "hedge_fund":
            hedge_fund,
        "global_growth":
            global_growth,
        "local_growth":
            local_growth,
        "external_growth_3":
            external_growth_3,
        "global_dividend":
            global_dividend,
        "local_dividend":
            local_dividend,
        "withdrawals":
            withdrawals,
    }


# =================================================
# LIVING ANNUITY PROJECTION ENGINE
# =================================================

def build_living_annuity_projection():
    """
    Reproduces the core Living Annuity calculation engine.

    Model mechanics:
    - Growth portfolios compound capital growth.
    - Dividend portfolio capital compounds only by capital growth.
    - Dividend yields are paid into the income bucket as cash income.
    - Income fund yields are paid into the income bucket as cash income.
    - Withdrawals are paid from the income bucket.
    - The withdrawal schedule changes after Year 5.
    - The income bucket is topped up only when it cannot fund the scheduled withdrawal.
    - Top-ups follow Hedge Fund -> active Growth sleeves -> Dividend pair.
    """
    # -------------------------------------------------
    # CORE INPUTS
    # -------------------------------------------------

    initial_investment = float(
        st.session_state["initial_investment"]
    )

    horizon = int(
        st.session_state["projection_horizon"]
    )

    # -------------------------------------------------
    # PORTFOLIO WEIGHTS
    # -------------------------------------------------

    growth_config = get_growth_sleeve_config()

    w_global_growth = (
        growth_config["first_weight"]
        / 100
    )

    w_local_growth = (
        growth_config["second_weight"]
        / 100
    )

    w_external_growth_3 = (
        growth_config["third_weight"]
        / 100
    )

    w_global_dividend = (
        st.session_state["global_dividend_weight"]
        / 100
    )

    w_local_dividend = (
        st.session_state["local_dividend_weight"]
        / 100
    )

    w_hedge = (
        st.session_state["hedge_fund_weight"]
        / 100
    )

    w_alternative_income = (
        st.session_state["alternative_income_weight"]
        / 100
    )

    w_stable_income = (
        st.session_state["stable_income_weight"]
        / 100
    )

    # -------------------------------------------------
    # RETURN ASSUMPTIONS
    # -------------------------------------------------

    global_growth_return = (
        growth_config["first_return"]
        / 100
    )

    local_growth_return = (
        growth_config["second_return"]
        / 100
    )

    external_growth_3_return = (
        growth_config["third_return"]
        / 100
    )

    global_dividend_growth = (
        st.session_state["global_dividend_growth"]
        / 100
    )

    global_dividend_yield = (
        st.session_state["global_dividend_yield"]
        / 100
    )

    local_dividend_growth = (
        st.session_state["local_dividend_growth"]
        / 100
    )

    local_dividend_yield = (
        st.session_state["local_dividend_yield"]
        / 100
    )

    hedge_return = (
        st.session_state["hedge_fund_return"]
        / 100
    )

    alternative_income_yield = (
        st.session_state["alternative_income_yield"]
        / 100
    )

    stable_income_yield = (
        st.session_state["stable_income_yield"]
        / 100
    )

    # -------------------------------------------------
    # WITHDRAWAL ASSUMPTIONS
    # -------------------------------------------------

    withdrawal_rate_0_5 = (
        st.session_state["withdrawal_rate_0_5"]
        / 100
    )

    withdrawal_rate_5_plus = (
        st.session_state["withdrawal_rate_5_plus"]
        / 100
    )

    escalation_0_5 = (
        st.session_state["income_escalation_0_5"]
        / 100
    )

    escalation_5_plus = (
        st.session_state["income_escalation_5_plus"]
        / 100
    )

    # -------------------------------------------------
    # STARTING CAPITAL
    # -------------------------------------------------

    global_growth = (
        initial_investment
        * w_global_growth
    )

    local_growth = (
        initial_investment
        * w_local_growth
    )

    external_growth_3 = (
        initial_investment
        * w_external_growth_3
    )

    global_dividend = (
        initial_investment
        * w_global_dividend
    )

    local_dividend = (
        initial_investment
        * w_local_dividend
    )

    hedge_fund = (
        initial_investment
        * w_hedge
    )

    stable_income = (
        initial_investment
        * w_stable_income
    )

    alternative_income = (
        initial_investment
        * w_alternative_income
    )

    # -------------------------------------------------
    # INCOME FUND ALLOCATION
    # -------------------------------------------------

    total_income_weight = (
        w_stable_income
        + w_alternative_income
    )

    if total_income_weight > 0:

        stable_income_share = (
            w_stable_income
            / total_income_weight
        )

        alternative_income_share = (
            w_alternative_income
            / total_income_weight
        )

    else:

        stable_income_share = 0.0
        alternative_income_share = 0.0

    # -------------------------------------------------
    # YEAR 0
    # -------------------------------------------------

    projection_rows = []

    income_bucket = (
        stable_income
        + alternative_income
    )

    # The initial Income Fund value is the target level used when
    # a genuine top-up is required. A top-up is only triggered when
    # the Income Fund does not have enough cash to pay the scheduled
    # withdrawal.
    initial_income_bucket_target = (
        income_bucket
    )

    growth_dividend_bucket = (
        global_growth
        + local_growth
        + external_growth_3
        + global_dividend
        + local_dividend
    )

    total_portfolio = (
        income_bucket
        + growth_dividend_bucket
        + hedge_fund
    )

    projection_rows.append(
        {
            "Year": 0,
            "Total Portfolio": total_portfolio,
            "Income Bucket": income_bucket,
            "Growth & Dividend": growth_dividend_bucket,
            "Hedge Funds": hedge_fund,
            "Income Generated": 0.0,
            "Scheduled Withdrawal": 0.0,
            "Withdrawal": 0.0,
            "Withdrawal Shortfall": 0.0,
            "Top-up": 0.0,
            "Top-up Required": 0.0,
            "Unfunded Top-up": 0.0,
            "Top-up from Hedge Fund": 0.0,
            "Top-up from Global Growth": 0.0,
            "Top-up from Local Growth": 0.0,
            "Top-up from External Growth 3": 0.0,
            "Top-up from Global Dividend": 0.0,
            "Top-up from Local Dividend": 0.0,
            "Global Growth": global_growth,
            "Local Growth": local_growth,
            "External Growth 3": external_growth_3,
            "Global Dividend": global_dividend,
            "Local Dividend": local_dividend,
            "Stable Income": stable_income,
            "Alternative Income": alternative_income,
        }
    )

    # -------------------------------------------------
    # YEAR-BY-YEAR PROJECTION
    # -------------------------------------------------

    for year in range(1, horizon + 1):

        # =============================================
        # CAPITAL GROWTH
        # =============================================

        return_sequence_adjustments = (
            st.session_state.get(
                "_return_sequence_adjustments",
                {}
            )
        )

        annual_return_adjustment = float(
            return_sequence_adjustments.get(
                year,
                0.0,
            )
        )

        effective_global_growth_return = (
            global_growth_return
            + annual_return_adjustment
        )

        effective_local_growth_return = (
            local_growth_return
            + annual_return_adjustment
        )

        effective_external_growth_3_return = (
            external_growth_3_return
            + annual_return_adjustment
        )

        effective_global_dividend_growth = (
            global_dividend_growth
            + annual_return_adjustment
        )

        effective_local_dividend_growth = (
            local_dividend_growth
            + annual_return_adjustment
        )

        effective_hedge_return = (
            hedge_return
            + annual_return_adjustment
        )

        global_growth_end = (
            global_growth
            * (1 + effective_global_growth_return)
        )

        local_growth_end = (
            local_growth
            * (1 + effective_local_growth_return)
        )

        external_growth_3_end = (
            external_growth_3
            * (1 + effective_external_growth_3_return)
        )

        global_dividend_end = (
            global_dividend
            * (1 + effective_global_dividend_growth)
        )

        local_dividend_end = (
            local_dividend
            * (1 + effective_local_dividend_growth)
        )

        hedge_fund_end = (
            hedge_fund
            * (1 + effective_hedge_return)
        )

        # =============================================
        # CASH INCOME GENERATED
        # =============================================

        global_dividend_income = (
            global_dividend
            * global_dividend_yield
        )

        local_dividend_income = (
            local_dividend
            * local_dividend_yield
        )

        stable_income_generated = (
            stable_income
            * stable_income_yield
        )

        alternative_income_generated = (
            alternative_income
            * alternative_income_yield
        )

        income_generated = (
            global_dividend_income
            + local_dividend_income
            + stable_income_generated
            + alternative_income_generated
        )

        # =============================================
        # WITHDRAWAL SCHEDULE
        # =============================================

        if year <= 5:

            scheduled_withdrawal = (
                initial_investment
                * withdrawal_rate_0_5
                * (1 + escalation_0_5) ** year
            )

        else:

            scheduled_withdrawal = (
                initial_investment
                * withdrawal_rate_5_plus
                * (1 + escalation_5_plus) ** year
            )

        # =============================================
        # INCOME BUCKET
        # =============================================

        income_bucket_before_withdrawal = (
            stable_income
            + alternative_income
            + income_generated
        )

        # =============================================
        # NEED-BASED INCOME FUND TOP-UP
        # =============================================
        #
        # IMPORTANT:
        # The Income Fund is NOT topped up on a fixed four-year cycle.
        #
        # A top-up is only triggered when the cash available in the
        # Income Fund, after adding current-year dividend income and
        # Fund yield, is not enough to pay the scheduled withdrawal.
        #
        # When a top-up is needed, the model attempts to restore the
        # Income Fund to at least its original starting value before
        # paying the withdrawal. If the scheduled withdrawal itself is
        # greater than the original Income Fund target, the target is
        # increased to the scheduled withdrawal so that the model first
        # attempts to fund the full income payment.
        #
        # Funding waterfall:
        # 1. Hedge Fund
        # 2. Global Growth + Local Growth
        # 3. Global Dividend + Local Dividend
        #
        # No external capital is sold if the Income Fund already has
        # enough cash to fund the scheduled withdrawal.

        required_topup = 0.0

        income_fund_shortfall = max(
            0.0,
            scheduled_withdrawal
            - income_bucket_before_withdrawal
        )

        if (
            income_fund_shortfall
            > TOPUP_EPSILON
            and total_income_weight > 0
        ):

            # Current AUM immediately before the top-up transfer.
            # The top-up is an internal transfer and therefore does
            # not change total portfolio AUM.
            current_aum_before_topup = (
                income_bucket_before_withdrawal
                + hedge_fund_end
                + global_growth_end
                + local_growth_end
                + external_growth_3_end
                + global_dividend_end
                + local_dividend_end
            )

            # Keep using the ORIGINAL Income Fund allocation weight.
            # Example: if the client originally allocated 25% to the
            # Income Fund, the target at each genuine top-up is 25%
            # of current AUM at that time.
            original_income_weight = (
                total_income_weight
            )

            dynamic_income_target = (
                current_aum_before_topup
                * original_income_weight
            )

            # Safeguard: the target must at least be sufficient to
            # support the scheduled withdrawal that triggered the top-up.
            income_bucket_target = max(
                dynamic_income_target,
                scheduled_withdrawal,
            )

            required_topup = max(
                0.0,
                income_bucket_target
                - income_bucket_before_withdrawal,
            )

        # =============================================
        # FUND TOP-UP FROM CAPITAL WATERFALL
        # =============================================

        topup_result = fund_income_topup_waterfall(
            required_topup=required_topup,
            hedge_fund=hedge_fund_end,
            global_growth=global_growth_end,
            local_growth=local_growth_end,
            external_growth_3=external_growth_3_end,
            global_dividend=global_dividend_end,
            local_dividend=local_dividend_end,
        )

        funded_topup = (
            topup_result[
                "funded_topup"
            ]
        )

        unfunded_topup = (
            topup_result[
                "unfunded_topup"
            ]
        )

        hedge_fund = (
            topup_result[
                "hedge_fund"
            ]
        )

        global_growth = (
            topup_result[
                "global_growth"
            ]
        )

        local_growth = (
            topup_result[
                "local_growth"
            ]
        )

        external_growth_3 = (
            topup_result[
                "external_growth_3"
            ]
        )

        global_dividend = (
            topup_result[
                "global_dividend"
            ]
        )

        local_dividend = (
            topup_result[
                "local_dividend"
            ]
        )

        # Credit only capital that was actually withdrawn from
        # external capital sleeves.
        income_bucket_available = (
            income_bucket_before_withdrawal
            + funded_topup
        )

        # =============================================
        # ACTUAL CLIENT WITHDRAWAL
        # =============================================
        #
        # After the need-based top-up has been attempted, the model
        # pays as much of the scheduled withdrawal as the Income Fund
        # can support. This prevents negative balances and ensures that
        # any genuine funding shortfall is recorded explicitly.

        withdrawal = min(
            scheduled_withdrawal,
            max(
                0.0,
                income_bucket_available,
            ),
        )

        withdrawal_shortfall = max(
            0.0,
            scheduled_withdrawal
            - withdrawal,
        )

        next_income_bucket = _clean_capital(
            income_bucket_available
            - withdrawal
        )

        stable_income = (
            next_income_bucket
            * stable_income_share
        )

        alternative_income = (
            next_income_bucket
            * alternative_income_share
        )

        growth_dividend_bucket_after_topup = (
            global_growth
            + local_growth
            + external_growth_3
            + global_dividend
            + local_dividend
        )

        total_portfolio_after_topup = (
            next_income_bucket
            + growth_dividend_bucket_after_topup
            + hedge_fund
        )

        transfer_reconciliation = (
            funded_topup
            - sum(
                topup_result[
                    "withdrawals"
                ].values()
            )
        )

        if (
            abs(
                transfer_reconciliation
            )
            > TOPUP_EPSILON
        ):
            raise RuntimeError(
                "Top-up transfer reconciliation failed."
            )

        # =============================================
        # STORE CURRENT YEAR AFTER TOP-UP TRANSFER
        # =============================================

        projection_rows.append(
            {
                "Year": year,
                "Total Portfolio": total_portfolio_after_topup,
                "Income Bucket": next_income_bucket,
                "Growth & Dividend": growth_dividend_bucket_after_topup,
                "Hedge Funds": hedge_fund,
                "Income Generated": income_generated,
                "Scheduled Withdrawal": scheduled_withdrawal,
                "Withdrawal": withdrawal,
                "Withdrawal Shortfall": withdrawal_shortfall,
                "Top-up": funded_topup,
                "Top-up Required": required_topup,
                "Unfunded Top-up": unfunded_topup,
                "Top-up from Hedge Fund": topup_result["withdrawals"]["Hedge Fund"],
                "Top-up from Global Growth": topup_result["withdrawals"]["Global Growth"],
                "Top-up from Local Growth": topup_result["withdrawals"]["Local Growth"],
                "Top-up from External Growth 3": topup_result["withdrawals"]["External Growth 3"],
                "Top-up from Global Dividend": topup_result["withdrawals"]["Global Dividend"],
                "Top-up from Local Dividend": topup_result["withdrawals"]["Local Dividend"],
                "Global Growth": global_growth,
                "Local Growth": local_growth,
                "External Growth 3": external_growth_3,
                "Global Dividend": global_dividend,
                "Local Dividend": local_dividend,
                "Stable Income": stable_income,
                "Alternative Income": alternative_income,
            }
        )

    return pd.DataFrame(
        projection_rows
    )
# =================================================
# SCENARIO MANAGEMENT FUNCTIONS
# =================================================

def capture_model_inputs():
    """
    Capture all permanent model assumptions.
    """

    return {
        key: copy.deepcopy(st.session_state[key])
        for key in MODEL_KEYS
    }


def clear_temporary_widget_values():
    """
    Remove temporary underscore widget values.

    This ensures that when a saved scenario is loaded,
    the restored permanent values are displayed correctly
    when each page is next opened.
    """

    for key in MODEL_KEYS:

        temp_key = f"_{key}"

        if temp_key in st.session_state:
            del st.session_state[temp_key]


def save_current_scenario(scenario_name):
    """
    Save the current assumptions and calculated projection.
    """

    scenario_name = scenario_name.strip()

    if not scenario_name:
        return False, "Please enter a scenario name."

    # Make sure allocation is valid before saving.
    total_weight = get_total_portfolio_weight()

    if abs(total_weight - 100.0) > 0.001:

        return (
            False,
            "Portfolio allocation must equal 100% before saving a scenario."
        )

    projection_df = build_living_annuity_projection()

    scenario = {
        "inputs": capture_model_inputs(),

        # Store the calculated projection as plain records.
        "projection": projection_df.to_dict(
            orient="records"
        ),
    }

    st.session_state["saved_scenarios"][
        scenario_name
    ] = scenario

    return True, f"Scenario '{scenario_name}' saved successfully."


def load_saved_scenario(scenario_name):
    """
    Restore a scenario's assumptions into the live model.
    """

    if scenario_name not in st.session_state["saved_scenarios"]:
        return False, "Scenario could not be found."

    scenario = st.session_state["saved_scenarios"][
        scenario_name
    ]

    for key, value in scenario["inputs"].items():

        st.session_state[key] = copy.deepcopy(
            value
        )

    clear_temporary_widget_values()

    return True, f"Scenario '{scenario_name}' loaded successfully."


def delete_saved_scenario(scenario_name):
    """
    Delete one saved scenario.
    """

    if scenario_name not in st.session_state["saved_scenarios"]:
        return False, "Scenario could not be found."

    del st.session_state["saved_scenarios"][
        scenario_name
    ]

    return True, f"Scenario '{scenario_name}' deleted."


def scenario_projection_dataframe(scenario_name):
    """
    Convert a stored scenario projection back into a DataFrame.
    """

    scenario = st.session_state["saved_scenarios"][
        scenario_name
    ]

    return pd.DataFrame(
        scenario["projection"]
    )

# =================================================
# OPTIMISER FUNCTIONS
# =================================================

def run_projection_with_overrides(overrides):
    """
    Run the Living Annuity projection using temporary
    assumption overrides without permanently changing
    the live model.
    """

    original_values = {
        key: copy.deepcopy(st.session_state[key])
        for key in overrides
    }

    try:
        for key, value in overrides.items():
            st.session_state[key] = value

        projection_df = build_living_annuity_projection()

    finally:
        for key, value in original_values.items():
            st.session_state[key] = value

    return projection_df


def solve_sustainable_drawdown(
    target_final_capital,
    min_drawdown=2.5,
    max_drawdown=17.5,
    tolerance=100.0,
    max_iterations=100,
):
    """
    Solve for the maximum Year 6+ withdrawal rate
    that still leaves at least the target final capital.
    """

    low_projection = run_projection_with_overrides(
        {"withdrawal_rate_5_plus": min_drawdown}
    )

    low_final_capital = float(
        low_projection.iloc[-1]["Total Portfolio"]
    )

    if low_final_capital < target_final_capital:
        return {
            "status": "unachievable",
            "drawdown": min_drawdown,
            "projection": low_projection,
            "final_capital": low_final_capital,
        }

    high_projection = run_projection_with_overrides(
        {"withdrawal_rate_5_plus": max_drawdown}
    )

    high_final_capital = float(
        high_projection.iloc[-1]["Total Portfolio"]
    )

    if high_final_capital >= target_final_capital:
        return {
            "status": "maximum",
            "drawdown": max_drawdown,
            "projection": high_projection,
            "final_capital": high_final_capital,
        }

    low = min_drawdown
    high = max_drawdown

    best_drawdown = low
    best_projection = low_projection
    best_final_capital = low_final_capital

    for _ in range(max_iterations):
        midpoint = (low + high) / 2

        midpoint_projection = run_projection_with_overrides(
            {"withdrawal_rate_5_plus": midpoint}
        )

        midpoint_final_capital = float(
            midpoint_projection.iloc[-1]["Total Portfolio"]
        )

        if midpoint_final_capital >= target_final_capital:
            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital
            low = midpoint
        else:
            high = midpoint

        if abs(
            midpoint_final_capital - target_final_capital
        ) <= tolerance:
            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital
            break

    return {
        "status": "solved",
        "drawdown": best_drawdown,
        "projection": best_projection,
        "final_capital": best_final_capital,
    }


def solve_sustainable_initial_drawdown(
    target_final_capital,
    min_drawdown=2.5,
    max_drawdown=17.5,
    tolerance=100.0,
    max_iterations=100,
):
    """
    Solve for the maximum Years 0-5 withdrawal rate
    that still leaves at least the target final capital.

    The Year 6+ withdrawal rate and both escalation
    assumptions remain unchanged.
    """

    low_projection = run_projection_with_overrides(
        {"withdrawal_rate_0_5": min_drawdown}
    )

    low_final_capital = float(
        low_projection.iloc[-1]["Total Portfolio"]
    )

    if low_final_capital < target_final_capital:
        return {
            "status": "unachievable",
            "drawdown": min_drawdown,
            "projection": low_projection,
            "final_capital": low_final_capital,
        }

    high_projection = run_projection_with_overrides(
        {"withdrawal_rate_0_5": max_drawdown}
    )

    high_final_capital = float(
        high_projection.iloc[-1]["Total Portfolio"]
    )

    if high_final_capital >= target_final_capital:
        return {
            "status": "maximum",
            "drawdown": max_drawdown,
            "projection": high_projection,
            "final_capital": high_final_capital,
        }

    low = min_drawdown
    high = max_drawdown

    best_drawdown = low
    best_projection = low_projection
    best_final_capital = low_final_capital

    for _ in range(max_iterations):
        midpoint = (low + high) / 2

        midpoint_projection = run_projection_with_overrides(
            {"withdrawal_rate_0_5": midpoint}
        )

        midpoint_final_capital = float(
            midpoint_projection.iloc[-1]["Total Portfolio"]
        )

        if midpoint_final_capital >= target_final_capital:
            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital
            low = midpoint
        else:
            high = midpoint

        if abs(
            midpoint_final_capital - target_final_capital
        ) <= tolerance:
            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital
            break

    return {
        "status": "solved",
        "drawdown": best_drawdown,
        "projection": best_projection,
        "final_capital": best_final_capital,
    }
def solve_sustainable_combined_drawdown(
    target_final_capital,
    min_drawdown=2.5,
    max_drawdown=17.5,
    tolerance=100.0,
    max_iterations=100,
):
    """
    Solve for the maximum single drawdown rate that can be
    applied to both Years 0-5 and Year 6+ while still leaving
    at least the selected target final capital.

    Both escalation assumptions remain unchanged.
    """

    # -------------------------------------------------
    # TEST LOWEST COMBINED DRAWDOWN
    # -------------------------------------------------

    low_projection = run_projection_with_overrides(
        {
            "withdrawal_rate_0_5": min_drawdown,
            "withdrawal_rate_5_plus": min_drawdown,
        }
    )

    low_final_capital = float(
        low_projection.iloc[-1][
            "Total Portfolio"
        ]
    )

    if low_final_capital < target_final_capital:

        return {
            "status": "unachievable",
            "drawdown": min_drawdown,
            "projection": low_projection,
            "final_capital": low_final_capital,
        }

    # -------------------------------------------------
    # TEST HIGHEST COMBINED DRAWDOWN
    # -------------------------------------------------

    high_projection = run_projection_with_overrides(
        {
            "withdrawal_rate_0_5": max_drawdown,
            "withdrawal_rate_5_plus": max_drawdown,
        }
    )

    high_final_capital = float(
        high_projection.iloc[-1][
            "Total Portfolio"
        ]
    )

    if high_final_capital >= target_final_capital:

        return {
            "status": "maximum",
            "drawdown": max_drawdown,
            "projection": high_projection,
            "final_capital": high_final_capital,
        }

    # -------------------------------------------------
    # BINARY SEARCH
    # -------------------------------------------------

    low = min_drawdown
    high = max_drawdown

    best_drawdown = low
    best_projection = low_projection
    best_final_capital = low_final_capital

    for _ in range(max_iterations):

        midpoint = (
            low + high
        ) / 2

        midpoint_projection = (
            run_projection_with_overrides(
                {
                    "withdrawal_rate_0_5": midpoint,
                    "withdrawal_rate_5_plus": midpoint,
                }
            )
        )

        midpoint_final_capital = float(
            midpoint_projection.iloc[-1][
                "Total Portfolio"
            ]
        )

        if midpoint_final_capital >= target_final_capital:

            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital

            low = midpoint

        else:

            high = midpoint

        if (
            abs(
                midpoint_final_capital
                - target_final_capital
            )
            <= tolerance
        ):

            best_drawdown = midpoint
            best_projection = midpoint_projection
            best_final_capital = midpoint_final_capital

            break

    return {
        "status": "solved",
        "drawdown": best_drawdown,
        "projection": best_projection,
        "final_capital": best_final_capital,
    }

# =================================================
# REPORT GENERATION HELPERS
# =================================================

SAAM_GOLD = "#d6aa2b"
SAAM_CHARCOAL = "#11151c"
SAAM_LIGHT_GREY = "#e9ecef"
LOGO_PATH = Path("Assets/saam_logo.png")

MODEL_VERSION = "1.5"
MODEL_UPDATED = "3 September 2026"


def format_rand(value):
    return f"R {value:,.0f}"


def get_report_source(source_name):
    """
    Return report inputs and projection data without changing the live model.
    """

    if source_name == "Current Live Model":
        inputs = {
            key: copy.deepcopy(st.session_state[key])
            for key in MODEL_KEYS
        }
        projection_df = build_living_annuity_projection()
        scenario_name = "Current Live Model"

    else:
        scenario = st.session_state["saved_scenarios"][source_name]
        inputs = copy.deepcopy(scenario["inputs"])
        projection_df = pd.DataFrame(scenario["projection"])
        scenario_name = source_name

    return scenario_name, inputs, projection_df



# =================================================
# SUSTAINABILITY ANALYSIS HELPERS
# =================================================

def build_sustainability_metrics(projection_df):
    """
    Calculate decision-useful sustainability metrics from
    a Living Annuity projection.
    """

    df = projection_df.copy()

    first_shortfall_year = None
    depletion_year = None

    if (
        "Withdrawal Shortfall" in df.columns
        and (df["Withdrawal Shortfall"] > TOPUP_EPSILON).any()
    ):
        first_shortfall_year = int(
            df.loc[
                df["Withdrawal Shortfall"] > TOPUP_EPSILON,
                "Year",
            ].iloc[0]
        )

    if (
        "Total Portfolio" in df.columns
        and (df["Total Portfolio"] <= TOPUP_EPSILON).any()
    ):
        depletion_year = int(
            df.loc[
                df["Total Portfolio"] <= TOPUP_EPSILON,
                "Year",
            ].iloc[0]
        )

    total_shortfall = float(
        df["Withdrawal Shortfall"].sum()
        if "Withdrawal Shortfall" in df.columns
        else 0.0
    )

    total_unfunded_topup = float(
        df["Unfunded Top-up"].sum()
        if "Unfunded Top-up" in df.columns
        else 0.0
    )

    scheduled_withdrawals = float(
        df["Scheduled Withdrawal"].sum()
        if "Scheduled Withdrawal" in df.columns
        else df["Withdrawal"].sum()
    )

    actual_withdrawals = float(
        df["Withdrawal"].sum()
    )

    income_delivery_ratio = (
        actual_withdrawals
        / scheduled_withdrawals
        if scheduled_withdrawals > 0
        else 1.0
    )

    horizon = int(
        df["Year"].max()
    )

    if first_shortfall_year is None:
        status = "Sustainable"
        status_text = (
            f"Sustainable through Year {horizon}"
        )
    else:
        status = "Income Shortfall"
        status_text = (
            f"Income shortfall begins in Year "
            f"{first_shortfall_year}"
        )

    if depletion_year is not None:
        status = "Depleted"
        status_text = (
            f"Portfolio depleted in Year "
            f"{depletion_year}"
        )

    return {
        "status": status,
        "status_text": status_text,
        "first_shortfall_year": first_shortfall_year,
        "depletion_year": depletion_year,
        "total_shortfall": total_shortfall,
        "total_unfunded_topup": total_unfunded_topup,
        "scheduled_withdrawals": scheduled_withdrawals,
        "actual_withdrawals": actual_withdrawals,
        "income_delivery_ratio": income_delivery_ratio,
    }


def create_topup_funding_chart(projection_df):
    """
    Interactive stacked bar chart showing where each
    Income Fund top-up is funded from.
    """

    funding_columns = [
        "Top-up from Hedge Fund",
        "Top-up from Global Growth",
        "Top-up from Local Growth",
        "Top-up from Global Dividend",
        "Top-up from Local Dividend",
    ]

    topup_df = projection_df[
        projection_df["Top-up Required"] > 0
    ][
        ["Year", "Top-up Required", "Top-up", "Unfunded Top-up"]
        + funding_columns
    ].copy()

    if topup_df.empty:
        return None

    long_df = topup_df[
        ["Year"] + funding_columns
    ].melt(
        id_vars="Year",
        var_name="Funding Source",
        value_name="Amount",
    )

    source_domain = funding_columns

    source_colours = [
        "#B0B7C3",
        "#4C9BE8",
        "#69B3E7",
        "#60B96C",
        "#8BC34A",
    ]

    bars = (
        alt.Chart(long_df)
        .mark_bar()
        .encode(
            x=alt.X(
                "Year:O",
                title="Top-up Year",
                axis=alt.Axis(
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            y=alt.Y(
                "Amount:Q",
                title="Capital Funding (R)",
                stack="zero",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                ),
            ),
            color=alt.Color(
                "Funding Source:N",
                scale=alt.Scale(
                    domain=source_domain,
                    range=source_colours,
                ),
                legend=alt.Legend(
                    title=None,
                    orient="bottom",
                    labelColor="#C9CED6",
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:O",
                    title="Year",
                ),
                alt.Tooltip(
                    "Funding Source:N",
                    title="Funding Source",
                ),
                alt.Tooltip(
                    "Amount:Q",
                    title="Amount",
                    format=",.0f",
                ),
            ],
        )
    )

    required = (
        alt.Chart(topup_df)
        .mark_point(
            filled=True,
            size=130,
            color="#D6AA2B",
        )
        .encode(
            x="Year:O",
            y=alt.Y(
                "Top-up Required:Q",
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:O",
                    title="Year",
                ),
                alt.Tooltip(
                    "Top-up Required:Q",
                    title="Required Top-up",
                    format=",.0f",
                ),
                alt.Tooltip(
                    "Top-up:Q",
                    title="Funded Top-up",
                    format=",.0f",
                ),
                alt.Tooltip(
                    "Unfunded Top-up:Q",
                    title="Unfunded",
                    format=",.0f",
                ),
            ],
        )
    )

    return (
        alt.layer(
            bars,
            required,
        )
        .properties(
            height=380,
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
        .configure_axis(
            domainColor="#69707D",
            tickColor="#69707D",
            labelFontSize=12,
            titleFontSize=13,
        )
        .interactive()
    )


def create_income_sustainability_chart(projection_df):
    """
    Interactive chart comparing scheduled income with
    actual income paid and highlighting the first shortfall.
    """

    df = projection_df.copy()

    income_df = df[
        [
            "Year",
            "Scheduled Withdrawal",
            "Withdrawal",
        ]
    ].melt(
        id_vars="Year",
        var_name="Income Type",
        value_name="Amount",
    )

    income_df["Income Type"] = (
        income_df["Income Type"]
        .replace(
            {
                "Scheduled Withdrawal":
                    "Scheduled Income",
                "Withdrawal":
                    "Actual Income Paid",
            }
        )
    )

    base = (
        alt.Chart(income_df)
        .mark_line(
            strokeWidth=3,
            point=True,
        )
        .encode(
            x=alt.X(
                "Year:Q",
                title="Year",
                axis=alt.Axis(
                    tickMinStep=1,
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            y=alt.Y(
                "Amount:Q",
                title="Annual Income (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                ),
            ),
            color=alt.Color(
                "Income Type:N",
                scale=alt.Scale(
                    domain=[
                        "Scheduled Income",
                        "Actual Income Paid",
                    ],
                    range=[
                        "#8B949E",
                        "#D6AA2B",
                    ],
                ),
                legend=alt.Legend(
                    title=None,
                    orient="bottom",
                    labelColor="#C9CED6",
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:Q",
                    title="Year",
                    format=".0f",
                ),
                alt.Tooltip(
                    "Income Type:N",
                    title="Income",
                ),
                alt.Tooltip(
                    "Amount:Q",
                    title="Amount",
                    format=",.0f",
                ),
            ],
        )
    )

    layers = [base]

    shortfall_rows = df[
        df["Withdrawal Shortfall"] > TOPUP_EPSILON
    ]

    if not shortfall_rows.empty:
        first_shortfall_year = int(
            shortfall_rows.iloc[0]["Year"]
        )

        rule_df = pd.DataFrame(
            {
                "Year": [
                    first_shortfall_year
                ]
            }
        )

        rule = (
            alt.Chart(rule_df)
            .mark_rule(
                color="#E15759",
                strokeDash=[6, 4],
                strokeWidth=2,
            )
            .encode(
                x="Year:Q",
                tooltip=[
                    alt.Tooltip(
                        "Year:Q",
                        title="First Income Shortfall",
                        format=".0f",
                    )
                ],
            )
        )

        layers.append(rule)

    return (
        alt.layer(
            *layers
        )
        .properties(
            height=380,
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
        .configure_axis(
            domainColor="#69707D",
            tickColor="#69707D",
            labelFontSize=12,
            titleFontSize=13,
        )
        .interactive()
    )



def get_report_growth_config(inputs):
    """
    Resolve the active Growth structure from report/scenario inputs.
    """

    mode = inputs.get(
        "growth_structure",
        "SAAM Growth Portfolios",
    )

    if mode == "External Growth Funds":

        return {
            "first_name":
                str(
                    inputs.get(
                        "external_growth_1_name",
                        "External Growth Fund 1",
                    )
                ).strip()
                or "External Growth Fund 1",
            "second_name":
                str(
                    inputs.get(
                        "external_growth_2_name",
                        "External Growth Fund 2",
                    )
                ).strip()
                or "External Growth Fund 2",
            "third_name":
                str(
                    inputs.get(
                        "external_growth_3_name",
                        "External Growth Fund 3",
                    )
                ).strip()
                or "External Growth Fund 3",
            "first_weight":
                float(
                    inputs.get(
                        "external_growth_1_weight",
                        0.0,
                    )
                ),
            "second_weight":
                float(
                    inputs.get(
                        "external_growth_2_weight",
                        0.0,
                    )
                ),
            "third_weight":
                float(
                    inputs.get(
                        "external_growth_3_weight",
                        0.0,
                    )
                ),
            "first_return":
                float(
                    inputs.get(
                        "external_growth_1_return",
                        0.0,
                    )
                ),
            "second_return":
                float(
                    inputs.get(
                        "external_growth_2_return",
                        0.0,
                    )
                ),
            "third_return":
                float(
                    inputs.get(
                        "external_growth_3_return",
                        0.0,
                    )
                ),
            "first_geography":
                "Client selected",
            "second_geography":
                "Client selected",
            "third_geography":
                "Client selected",
            "first_benchmark":
                "Fund specific",
            "second_benchmark":
                "Fund specific",
            "third_benchmark":
                "Fund specific",
        }

    return {
        "first_name":
            "SA Asset Management Global Growth Portfolio",
        "second_name":
            "SA Asset Management Local Growth Portfolio",
        "third_name":
            "External Growth Fund 3",
        "first_weight":
            float(
                inputs.get(
                    "global_growth_weight",
                    0.0,
                )
            ),
        "second_weight":
            float(
                inputs.get(
                    "local_growth_weight",
                    0.0,
                )
            ),
        "third_weight":
            0.0,
        "first_return":
            float(
                inputs.get(
                    "global_growth_return",
                    0.0,
                )
            ),
        "second_return":
            float(
                inputs.get(
                    "local_growth_return",
                    0.0,
                )
            ),
        "third_return":
            0.0,
        "first_geography":
            "Worldwide",
        "second_geography":
            "South Africa",
        "third_geography":
            "Client selected",
        "first_benchmark":
            "MSCI World Index",
        "second_benchmark":
            "FTSE/JSE Capped SWIX All Share",
        "third_benchmark":
            "Fund specific",
    }



def build_report_summary(inputs, projection_df):
    """
    Build the tables and headline metrics used by both PDF and Word reports.
    """

    horizon = int(inputs["projection_horizon"])
    initial_investment = float(inputs["initial_investment"])
    initial_income = (
        initial_investment
        * float(inputs["withdrawal_rate_0_5"])
        / 100
    )

    final_value = float(
        projection_df.iloc[-1]["Total Portfolio"]
    )

    total_withdrawals = float(
        projection_df["Withdrawal"].sum()
    )

    total_income_generated = float(
        projection_df["Income Generated"].sum()
    )

    if initial_investment > 0 and final_value > 0 and horizon > 0:
        capital_cagr = (
            (final_value / initial_investment)
            ** (1 / horizon)
            - 1
        )
    else:
        capital_cagr = 0.0

    report_growth = get_report_growth_config(
        inputs
    )

    portfolio_rows = [
        (
            report_growth["first_name"],
            report_growth["first_weight"],
        ),
        (
            report_growth["second_name"],
            report_growth["second_weight"],
        ),
        (
            report_growth["third_name"],
            report_growth["third_weight"],
        ),
        (
            "SA Asset Management Global Dividend Portfolio",
            inputs["global_dividend_weight"],
        ),
        (
            "SA Asset Management Local Dividend Portfolio",
            inputs["local_dividend_weight"],
        ),
        (
            "Hedge Funds",
            inputs["hedge_fund_weight"],
        ),
        (
            "Alternative Income Funds",
            inputs["alternative_income_weight"],
        ),
        (
            "Stable Income Fund",
            inputs["stable_income_weight"],
        ),
    ]

    allocation_rows = []
    for name, weight in portfolio_rows:
        allocation_rows.append(
            {
                "Portfolio": name,
                "Allocation (%)": float(weight),
                "Initial Value": (
                    initial_investment
                    * float(weight)
                    / 100
                ),
            }
        )

    assumption_rows = [
        {
            "Portfolio": report_growth["first_name"],
            "Growth (%)": report_growth["first_return"],
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": report_growth["second_name"],
            "Growth (%)": report_growth["second_return"],
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": report_growth["third_name"],
            "Growth (%)": report_growth["third_return"],
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": "Global Dividend",
            "Growth (%)": inputs["global_dividend_growth"],
            "Dividend Yield (%)": inputs["global_dividend_yield"],
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": "Local Dividend",
            "Growth (%)": inputs["local_dividend_growth"],
            "Dividend Yield (%)": inputs["local_dividend_yield"],
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": "Hedge Funds",
            "Growth (%)": inputs["hedge_fund_return"],
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": 0.0,
        },
        {
            "Portfolio": "Alternative Income",
            "Growth (%)": 0.0,
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": inputs["alternative_income_yield"],
        },
        {
            "Portfolio": "Stable Income",
            "Growth (%)": 0.0,
            "Dividend Yield (%)": 0.0,
            "Income Yield (%)": inputs["stable_income_yield"],
        },
    ]

    sustainability = build_sustainability_metrics(
        projection_df
    )

    return {
        "horizon": horizon,
        "initial_investment": initial_investment,
        "initial_income": initial_income,
        "final_value": final_value,
        "total_withdrawals": total_withdrawals,
        "total_income_generated": total_income_generated,
        "capital_cagr": capital_cagr,
        "allocation_rows": allocation_rows,
        "assumption_rows": assumption_rows,
        "sustainability_status":
            sustainability["status"],
        "sustainability_status_text":
            sustainability["status_text"],
        "first_shortfall_year":
            sustainability["first_shortfall_year"],
        "depletion_year":
            sustainability["depletion_year"],
        "total_withdrawal_shortfall":
            sustainability["total_shortfall"],
        "total_unfunded_topup":
            sustainability["total_unfunded_topup"],
        "income_delivery_ratio":
            sustainability["income_delivery_ratio"],
    }


def create_projection_chart_image(projection_df):
    """
    Return a PNG image of the portfolio projection.
    """

    buffer = BytesIO()

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.plot(
        projection_df["Year"],
        projection_df["Total Portfolio"],
        linewidth=2.6,
        color=SAAM_GOLD,
    )
    ax.set_title(
        "Projected Living Annuity Portfolio Value",
        fontsize=14,
        fontweight="bold",
    )
    ax.set_xlabel("Year")
    ax.set_ylabel("Portfolio Value (R)")
    ax.grid(True, alpha=0.20)
    ax.ticklabel_format(
        style="plain",
        axis="y",
    )

    fig.tight_layout()
    fig.savefig(
        buffer,
        format="png",
        dpi=180,
        bbox_inches="tight",
    )
    plt.close(fig)

    buffer.seek(0)
    return buffer


def create_income_chart_image(projection_df):
    """
    Return a PNG image of annual withdrawals.
    """

    buffer = BytesIO()

    chart_df = projection_df[
        projection_df["Year"] > 0
    ]

    fig, ax = plt.subplots(figsize=(9.5, 4.5))
    ax.bar(
        chart_df["Year"],
        chart_df["Withdrawal"],
        color=SAAM_GOLD,
    )
    ax.set_title(
        "Projected Annual Living Annuity Income",
        fontsize=14,
        fontweight="bold",
    )
    ax.set_xlabel("Year")
    ax.set_ylabel("Annual Income (R)")
    ax.grid(
        True,
        axis="y",
        alpha=0.20,
    )
    ax.ticklabel_format(
        style="plain",
        axis="y",
    )

    fig.tight_layout()
    fig.savefig(
        buffer,
        format="png",
        dpi=180,
        bbox_inches="tight",
    )
    plt.close(fig)

    buffer.seek(0)
    return buffer


def add_pdf_footer(canvas, doc):
    """
    Branded footer and page number for PDF reports.
    """

    canvas.saveState()

    width, _ = A4

    canvas.setStrokeColor(
        colors.HexColor(SAAM_GOLD)
    )
    canvas.line(
        18 * mm,
        15 * mm,
        width - 18 * mm,
        15 * mm,
    )

    canvas.setFont(
        "Helvetica",
        7.5,
    )
    canvas.setFillColor(
        colors.HexColor("#666666")
    )

    canvas.drawString(
        18 * mm,
        9 * mm,
        "SA Asset Management | Living Annuity Planning Tool",
    )

    canvas.drawRightString(
        width - 18 * mm,
        9 * mm,
        f"Page {doc.page}",
    )

    canvas.restoreState()



# =================================================
# CLIENT PROPOSAL REPORT HELPERS
# =================================================

def get_saam_proposal_static_content():
    """
    Approved narrative content based on the supplied SA Asset Management
    Living Annuity Investment Proposal template. Client-specific numbers,
    allocations, income assumptions and projections are populated from the
    live model rather than hard-coded into the proposal.
    """

    return {
        "strategy_objective": (
            "The SA Asset Management Share Portfolios are portfolios consisting "
            "of listed shares and selected bond ETFs. The structure is designed "
            "to provide investors with access to portfolios aligned to their "
            "risk-adjusted needs. The objective is to build a private portfolio "
            "around the client's agreed goals, with a bias toward market-leading "
            "companies and diversified exposure across local and global markets."
        ),
        "investment_philosophy": [
            "Create wealth by remaining invested for the long term and applying a consistent investment philosophy.",
            "Identify and use opportunities within the agreed portfolio mandate.",
            "Invest in leading, well-managed, quality businesses.",
            "Reduce the influence of short-term market noise and focus on long-term growth potential.",
        ],
        "about": (
            "SA Asset Management was established in 1995 and began by managing "
            "investment portfolios on the Johannesburg Stock Exchange. The "
            "business subsequently expanded its international investment "
            "capabilities. Its primary purpose is to protect and grow client "
            "assets through disciplined portfolio management and long-term "
            "investment relationships."
        ),
        "why": [
            ("Investment Expertise", "A team with investment-industry qualifications and experience, supported by a high standard of client service."),
            ("Investment Experience", "Industry experience since 1995, with an established investment process and focus on quality decision-making."),
            ("Independence", "A privately owned investment manager with an independent and holistic approach to portfolio management."),
            ("Service Driven", "A personal service model focused on keeping clients informed and helping them understand the investment strategy."),
        ],
        "investment_process": [
            (
                "Investment Universe",
                "The investment universe focuses on large-cap listed companies locally and globally. The process favours businesses with sufficient scale, liquidity and established operating histories."
            ),
            (
                "Protection",
                "Quantitative and fundamental screening is used to assess valuation, dividend yield, return on equity, balance-sheet strength and other measures that may identify opportunities and risks."
            ),
            (
                "Analysis",
                "Research is used to create and maintain a watchlist. Companies are assessed using factors such as earnings growth, earnings revisions, consensus expectations, dividend growth, management record, business-cycle positioning and barriers to entry."
            ),
            (
                "Construction",
                "Portfolios are constructed with diversified exposure across major industries while retaining flexibility to avoid areas where the long-term investment outlook is unattractive."
            ),
            (
                "Monitoring",
                "Portfolio holdings are monitored continuously. Material changes in a company, industry or investment thesis can lead to a review and portfolio adjustment."
            ),
            (
                "Reporting",
                "Portfolio reporting is intended to help clients understand performance, portfolio positioning and relevant developments affecting the underlying investments."
            ),
        ],
        "portfolio_managers": [
            (
                "Andre Botha",
                "Portfolio manager and executive director of SA Asset Management. Andre holds a BSc in Business, is a registered stockbroker and has extensive investment-industry experience dating from 1997."
            ),
            (
                "Ben Oosthuizen",
                "Portfolio manager and executive director of SA Asset Management. Ben holds a BSc in Business Management and has experience across international stock markets, capital markets, fixed-interest markets and bond markets."
            ),
            (
                "Pierre de Villiers",
                "Portfolio manager and director of SA Asset Management. Pierre holds a BCom in Economics and Marketing and joined SA Asset Management in 2009."
            ),
            (
                "Steph le Roux, CFP, CFA",
                "Portfolio manager and director of SA Asset Management. Steph holds a BSc in Financial and Actuarial Mathematics, a postgraduate diploma in financial planning, and the CFP and CFA designations."
            ),
        ],
        "risk_profiles": {
            "Cautious": "Primarily focused on interest-bearing assets and capital preservation, accepting lower potential returns in exchange for lower expected volatility.",
            "Moderate": "Focused on a combination of income and capital growth, with moderate volatility accepted in pursuit of improved long-term returns.",
            "Growth": "Prepared to accept higher investment volatility in exchange for higher potential long-term investment performance and capital growth.",
            "Adventurous": "Prepared to accept very high investment volatility and equity exposure in pursuit of maximum long-term growth potential.",
        },
        "closing_quote": (
            "It's far better to buy a wonderful company at a fair price, "
            "than a fair company at a wonderful price."
        ),
    }


PORTFOLIO_HOLDINGS_LAST_UPDATED = {
    "SA Asset Management Global Growth Portfolio": "31 August 2026",
    "SA Asset Management Global Dividend Portfolio": "31 August 2026",
    "SA Asset Management Local Growth Portfolio": "31 August 2026",
    "SA Asset Management Local Dividend Portfolio": "31 August 2026",
}


def get_portfolio_holdings_update_date(portfolio_name):
    """Return the latest approved holdings update date shown in reports."""
    return PORTFOLIO_HOLDINGS_LAST_UPDATED.get(
        portfolio_name,
        MODEL_UPDATED,
    )


def get_saam_proposal_holdings():
    """
    Underlying holdings used in proposal reports.

    Holdings should be maintained from the latest approved SA Asset
    Management portfolio models. The report prints the applicable
    portfolio update date directly below each holdings table.
    """

    return {
        "SA Asset Management Global Growth Portfolio": [
            ("Itochu Corp.", "8001:XTKS", 4.90),
            ("Anglo American Plc", "AAL:XLON", 4.90),
            ("Arch Capital Group Ltd", "ACGL:XNAS", 2.40),
            ("iShares MSCI ACWI ETF", "ACWI:XNAS", 2.50),
            ("Allianz SE", "ALV:XETR", 4.90),
            ("Amazon.com Inc.", "AMZN:XNAS", 4.90),
            ("ASML Holding NV", "ASML:XAMS", 4.90),
            ("Berkshire Hathaway Inc. B", "BRKB:XNYS", 4.90),
            ("Alphabet Inc. Class A", "GOOGL:XNAS", 4.90),
            ("Home Depot Inc.", "HD:XNYS", 4.90),
            ("3i Group Plc", "III:XLON", 4.90),
            ("ITOCHU Corp - ADR", "ITOCY:XNAS", 4.90),
            ("LVMH Moet Hennessy Louis Vuitton", "MC:XPAR", 4.90),
            ("Moody's Corp.", "MCO:XNYS", 4.90),
            ("Microsoft Corp.", "MSFT:XNAS", 4.90),
            ("Novo Nordisk B A/S", "NOVOB:XCSE", 4.90),
            ("Ferrari NV", "RACE:XNYS", 2.40),
            ("Royal Bank of Canada", "RY:XNYS", 4.90),
            ("Shell PLC", "SHEL:XLON", 4.90),
            ("Ulta Beauty Rg Registered Shs", "ULTA:XNAS", 4.90),
            ("Visa Inc.", "V:XNYS", 4.90),
        ],
        "SA Asset Management Global Dividend Portfolio": [
            ("AbbVie Inc.", "ABBV:XNYS", 4.90),
            ("Allianz SE", "ALV:XETR", 4.90),
            ("British American Tobacco Plc", "BATS:XLON", 4.90),
            ("Canadian Natural Resources Ltd", "CNQ:XNYS", 4.90),
            ("GSK PLC", "GSK:XLON", 4.90),
            ("IBM Corp.", "IBM:XNYS", 4.90),
            ("Johnson & Johnson", "JNJ:XNYS", 4.90),
            ("Coca-Cola Co.", "KO:XNYS", 4.90),
            ("3M Co.", "MMM:XNYS", 4.90),
            ("Mondi Plc", "MNDI:XLON", 4.90),
            ("Nestle SA", "NESN:XVTX", 4.90),
            ("Novartis AG", "NOVN:XVTX", 4.90),
            ("Philip Morris International Inc.", "PM:XNYS", 4.90),
            ("Rio Tinto Plc", "RIO:XLON", 4.90),
            ("Roche Holding AG", "RO:XSWX", 4.90),
            ("Royal Bank of Canada", "RY:XNYS", 4.90),
            ("Sanofi SA", "SAN:XPAR", 4.90),
            ("Snap-On Inc.", "SNA:XNYS", 4.90),
            ("Unilever PLC", "ULVR:XLON", 4.90),
            ("Verizon Communications Inc.", "VZ:XNYS", 4.90),
        ],
        "SA Asset Management Local Growth Portfolio": [
            ("Absa Group Ltd", "ABG:XJSE", 3.50),
            ("Anglo American Plc", "AGL:XJSE", 4.00),
            ("AngloGold Ashanti Ltd. - ADR", "ANG:XJSE", 7.50),
            ("Anheuser-Busch InBev SA NV", "ANH:XJSE", 3.00),
            ("Bid Corporation Ltd", "BID:XJSE", 2.00),
            ("British American Tobacco Plc", "BTI:XJSE", 3.50),
            ("Compagnie Financiere Richemont SA", "CFR:XJSE", 3.00),
            ("Capitec Bank Holdings Ltd", "CPI:XJSE", 5.00),
            ("Firstrand Ltd", "FSR:XJSE", 7.00),
            ("Gold Fields Ltd", "GFI:XJSE", 3.50),
            ("Glencore Plc", "GLN:XJSE", 2.00),
            ("Impala Platinum Holdings Ltd", "IMP:XJSE", 3.00),
            ("Mr. Price Group Ltd", "MRP:XJSE", 2.00),
            ("MTN Group Ltd", "MTN:XJSE", 3.00),
            ("Nedbank Group Ltd", "NED:XJSE", 2.50),
            ("Northam Platinum Limited", "NPH:XJSE", 3.00),
            ("Naspers Ltd", "NPN:XJSE", 9.00),
            ("Pepkor Holdings Ltd", "PPH:XJSE", 4.00),
            ("Prosus NV", "PRX:XJSE", 6.00),
            ("Remgro Ltd", "REM:XJSE", 5.00),
            ("Reinet Investments SCA", "RNI:XJSE", 2.00),
            ("Standard Bank Group Ltd", "SBK:XJSE", 5.50),
            ("Shoprite Holdings Ltd", "SHP:XJSE", 2.50),
            ("Sanlam Ltd", "SLM:XJSE", 3.00),
            ("Satrix Capped All Share ETF", "STXCAP:XJSE", 3.50),
        ],
        "SA Asset Management Local Dividend Portfolio": [
            ("AVI Ltd", "AVI:XJSE", 4.00),
            ("BHP Group Ltd.", "BHG:XJSE", 4.00),
            ("British American Tobacco Plc", "BTI:XJSE", 6.00),
            ("Coronation Fund Managers Ltd", "CML:XJSE", 7.00),
            ("Discovery Holdings Ltd Preferred", "DSBP:XJSE", 9.00),
            ("Grindrod Ltd Preferred", "GNDP:XJSE", 10.00),
            ("Investec Ltd", "INL:XJSE", 3.00),
            ("JSE Ltd", "JSE:XJSE", 3.00),
            ("Nedbank Group Ltd", "NED:XJSE", 8.00),
            ("Netcare Ltd - Preferred", "NTCP:XJSE", 10.00),
            ("Ninety One Limited.", "NY1:XJSE", 3.00),
            ("Oceana Group Ltd", "OCE:XJSE", 8.00),
            ("Reunert Ltd", "RLO:XJSE", 4.00),
            ("Standard Bank Group Ltd - Preferred", "SBPP:XJSE", 9.00),
            ("Sanlam Ltd", "SLM:XJSE", 2.00),
            ("Truworths International Ltd", "TRU:XJSE", 5.00),
            ("Vodacom Group Ltd", "VOD:XJSE", 3.00),
        ],
    }


def build_stress_test_results_for_inputs(inputs):
    """
    Run the standard stress-test suite using a selected report scenario's
    assumptions without permanently changing the live application state.
    """

    original_values = {
        key: copy.deepcopy(
            st.session_state.get(key)
        )
        for key in MODEL_KEYS
    }

    try:
        for key in MODEL_KEYS:
            if key in inputs:
                st.session_state[key] = inputs[key]
        return build_stress_test_results()
    finally:
        for key, value in original_values.items():
            if value is None:
                st.session_state.pop(key, None)
            else:
                st.session_state[key] = value


def get_proposal_investment_parameters(inputs):
    """
    Client-specific proposal investment parameters.
    All active external Growth funds are included automatically.
    """

    initial = float(
        inputs["initial_investment"]
    )

    report_growth = get_report_growth_config(
        inputs
    )

    rows = [
        {
            "Portfolio":
                report_growth["first_name"],
            "Allocation":
                report_growth["first_weight"],
            "Amount":
                initial
                * report_growth["first_weight"]
                / 100,
            "Geography":
                report_growth["first_geography"],
            "Risk Profile":
                "Growth",
            "Term":
                "7+ years",
            "Benchmark":
                report_growth["first_benchmark"],
        },
        {
            "Portfolio":
                report_growth["second_name"],
            "Allocation":
                report_growth["second_weight"],
            "Amount":
                initial
                * report_growth["second_weight"]
                / 100,
            "Geography":
                report_growth["second_geography"],
            "Risk Profile":
                "Growth",
            "Term":
                "7+ years",
            "Benchmark":
                report_growth["second_benchmark"],
        },
        {
            "Portfolio":
                report_growth["third_name"],
            "Allocation":
                report_growth["third_weight"],
            "Amount":
                initial
                * report_growth["third_weight"]
                / 100,
            "Geography":
                report_growth["third_geography"],
            "Risk Profile":
                "Growth",
            "Term":
                "7+ years",
            "Benchmark":
                report_growth["third_benchmark"],
        },
        {
            "Portfolio":
                "SA Asset Management Global Dividend Portfolio",
            "Allocation":
                float(
                    inputs["global_dividend_weight"]
                ),
            "Amount":
                initial
                * float(
                    inputs["global_dividend_weight"]
                )
                / 100,
            "Geography":
                "Worldwide",
            "Risk Profile":
                "Dividend",
            "Term":
                "7+ years",
            "Benchmark":
                "S&P Global Dividend Aristocrats",
        },
        {
            "Portfolio":
                "SA Asset Management Local Dividend Portfolio",
            "Allocation":
                float(
                    inputs["local_dividend_weight"]
                ),
            "Amount":
                initial
                * float(
                    inputs["local_dividend_weight"]
                )
                / 100,
            "Geography":
                "South Africa",
            "Risk Profile":
                "Dividend",
            "Term":
                "7+ years",
            "Benchmark":
                "FTSE/JSE Dividend Plus",
        },
        {
            "Portfolio":
                "Hedge Funds",
            "Allocation":
                float(
                    inputs["hedge_fund_weight"]
                ),
            "Amount":
                initial
                * float(
                    inputs["hedge_fund_weight"]
                )
                / 100,
            "Geography":
                "Diversified",
            "Risk Profile":
                "Alternative",
            "Term":
                "5+ years",
            "Benchmark":
                "Strategy dependent",
        },
        {
            "Portfolio":
                "Stable Income Fund",
            "Allocation":
                float(
                    inputs["stable_income_weight"]
                ),
            "Amount":
                initial
                * float(
                    inputs["stable_income_weight"]
                )
                / 100,
            "Geography":
                "Worldwide",
            "Risk Profile":
                "Cautious",
            "Term":
                "4+ years",
            "Benchmark":
                "Income objective",
        },
        {
            "Portfolio":
                "Alternative Income Fund",
            "Allocation":
                float(
                    inputs["alternative_income_weight"]
                ),
            "Amount":
                initial
                * float(
                    inputs["alternative_income_weight"]
                )
                / 100,
            "Geography":
                "Diversified",
            "Risk Profile":
                "Cautious / Alternative",
            "Term":
                "4+ years",
            "Benchmark":
                "Income objective",
        },
    ]

    return [
        row
        for row in rows
        if row["Allocation"] > 0
    ]



def add_word_heading_style(document):
    """Apply the SAAM visual system to standard Word heading styles."""

    styles = document.styles

    for style_name, size in [
        ("Heading 1", 15),
        ("Heading 2", 12),
        ("Heading 3", 10.5),
    ]:
        style = styles[style_name]
        style.font.name = "Aptos"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(17, 21, 28)

    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(9.5)


def add_word_proposal_table(document, headers, rows, widths=None):
    """Add a consistent SAAM-styled Word table."""

    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = str(header)
        shade_word_cell(cell, "11151C")
        set_word_cell_text_color(cell, (255, 255, 255))
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(8.5)

    for row in rows:
        cells = table.add_row().cells
        for col, value in enumerate(row):
            cells[col].text = str(value)
            for paragraph in cells[col].paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(8.5)

    if widths:
        for row in table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = Inches(width)

    return table


def build_word_client_proposal(
    client_name,
    adviser_name,
    report_title,
    scenario_name,
    inputs,
    projection_df,
    risk_profile="Growth",
    notes="",
    include_holdings=True,
):
    """
    Build a comprehensive editable client proposal modelled on the supplied
    SA Asset Management proposal template, while using live model outputs for
    client-specific calculations and illustrations.
    """

    static = get_saam_proposal_static_content()
    holdings = get_saam_proposal_holdings()
    summary = build_report_summary(inputs, projection_df)
    parameters = get_proposal_investment_parameters(inputs)
    projection_chart = create_projection_chart_image(projection_df)
    income_chart = create_income_chart_image(projection_df)
    stress_results, _ = build_stress_test_results_for_inputs(inputs)
    suitability = build_client_suitability_summary(projection_df)
    exhaustion = get_capital_exhaustion_years(projection_df)

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.60)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.70)
    section.right_margin = Inches(0.70)
    add_word_heading_style(document)

    # Cover page
    if LOGO_PATH.exists():
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(LOGO_PATH), width=Inches(4.2))

    document.add_paragraph()
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run(report_title or "Living Annuity Investment Proposal")
    r.bold = True
    r.font.size = Pt(23)
    r.font.color.rgb = RGBColor(17, 21, 28)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sr = subtitle.add_run("SA Asset Management Share Portfolios & Income Funds")
    sr.bold = True
    sr.font.size = Pt(11)
    sr.font.color.rgb = RGBColor(214, 170, 43)

    document.add_paragraph()
    cover_meta = document.add_table(rows=4, cols=2)
    cover_meta.style = "Table Grid"
    cover_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (label, value) in enumerate([
        ("Client", client_name or "Not specified"),
        ("Adviser", adviser_name or "Not specified"),
        ("Scenario", scenario_name),
        ("Proposal Date", date.today().strftime("%d %B %Y")),
    ]):
        cover_meta.cell(idx, 0).text = label
        cover_meta.cell(idx, 1).text = str(value)
        shade_word_cell(cover_meta.cell(idx, 0), "11151C")
        set_word_cell_text_color(cover_meta.cell(idx, 0), (255, 255, 255))

    document.add_paragraph()
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Model Version {MODEL_VERSION} | Updated {MODEL_UPDATED}")
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(110, 110, 110)

    document.add_page_break()

    # Contents
    document.add_heading("TABLE OF CONTENTS", level=1)
    sections = [
        "Introduction and Assumptions",
        "Strategy and Objective",
        "Investment Philosophy",
        "About SA Asset Management",
        "Why SA Asset Management?",
        "Portfolio Managers",
        "Investment Parameters",
        "Risk Profile",
        "Investment Process",
        "Investment Recommendations",
        "Proposed Structure: The Living Annuity Strategy",
        "Living Annuity Projection and Income Illustration",
        "Sustainability and Stress Testing",
    ]
    if include_holdings:
        sections.append("Underlying Portfolio Holdings")
    sections.append("Important Information")
    for item in sections:
        p = document.add_paragraph(style="List Bullet")
        p.add_run(item)

    document.add_page_break()

    # Introduction and assumptions
    document.add_heading("INTRODUCTION AND ASSUMPTIONS", level=1)
    document.add_paragraph(
        "Based on our discussions, this proposal sets out the Living Annuity "
        "investment strategy and portfolio structure considered appropriate "
        "for the selected scenario. The calculations below are generated from "
        "the current model assumptions and are intended to illustrate the "
        "relationship between income withdrawals, portfolio growth, dividend "
        "income, Income Fund top-ups and long-term capital sustainability."
    )

    allocation_rows = [
        (
            row["Portfolio"],
            f"{row['Allocation (%)']:.2f}%",
            format_rand(row["Initial Value"]),
        )
        for row in summary["allocation_rows"]
        if row["Allocation (%)"] > 0
    ]
    add_word_proposal_table(
        document,
        ["Portfolio", "Allocation", "Initial Amount"],
        allocation_rows,
        [3.5, 1.1, 1.6],
    )

    document.add_paragraph(
        "The portfolio is intended to be managed with a long-term investment "
        "horizon and with the Living Annuity income requirement integrated "
        "into the portfolio construction and top-up process."
    )

    document.add_heading("STRATEGY AND OBJECTIVE", level=1)
    document.add_paragraph(static["strategy_objective"])

    document.add_heading("INVESTMENT PHILOSOPHY", level=1)
    for item in static["investment_philosophy"]:
        document.add_paragraph(item, style="List Bullet")

    document.add_heading("ABOUT SA ASSET MANAGEMENT", level=1)
    document.add_paragraph(static["about"])

    document.add_heading("WHY SA ASSET MANAGEMENT?", level=1)
    for heading, description in static["why"]:
        p = document.add_paragraph()
        r = p.add_run(heading.upper())
        r.bold = True
        r.font.color.rgb = RGBColor(214, 170, 43)
        p.add_run("\n" + description)

    document.add_page_break()
    document.add_heading("PORTFOLIO MANAGERS", level=1)
    for name, bio in static["portfolio_managers"]:
        p = document.add_paragraph()
        r = p.add_run(name)
        r.bold = True
        r.font.size = Pt(11)
        r.font.color.rgb = RGBColor(214, 170, 43)
        document.add_paragraph(bio)

    document.add_heading("INVESTMENT PARAMETERS", level=1)
    parameter_rows = [
        (
            row["Portfolio"],
            f"{row['Allocation']:.2f}%",
            format_rand(row["Amount"]),
            row["Geography"],
            row["Risk Profile"],
            row["Term"],
            row["Benchmark"],
        )
        for row in parameters
    ]
    add_word_proposal_table(
        document,
        ["Portfolio", "Allocation", "Amount", "Geography", "Risk", "Term", "Benchmark"],
        parameter_rows,
        [1.55, 0.7, 1.15, 1.0, 0.8, 0.7, 1.55],
    )

    document.add_heading("RISK PROFILE", level=1)
    for profile_name, description in static["risk_profiles"].items():
        p = document.add_paragraph()
        r = p.add_run(profile_name.upper())
        r.bold = True
        if profile_name == risk_profile:
            r.font.color.rgb = RGBColor(214, 170, 43)
            r.add_text(" - SELECTED")
        p.add_run("\n" + description)

    document.add_heading("INVESTMENT PROCESS", level=1)
    for heading, description in static["investment_process"]:
        document.add_heading(heading.upper(), level=2)
        document.add_paragraph(description)

    document.add_page_break()
    document.add_heading("INVESTMENT RECOMMENDATIONS", level=1)
    document.add_paragraph(
        "The following return and income assumptions are the active assumptions "
        "used in the selected Living Annuity scenario. They are modelling "
        "assumptions rather than guaranteed investment returns."
    )
    assumption_rows = [
        (
            row["Portfolio"],
            f"{row['Growth (%)']:.2f}%",
            f"{row['Dividend Yield (%)']:.2f}%",
            f"{row['Income Yield (%)']:.2f}%",
        )
        for row in summary["assumption_rows"]
    ]
    add_word_proposal_table(
        document,
        ["Portfolio", "Capital Growth", "Dividend Yield", "Fund Yield"],
        assumption_rows,
        [3.2, 1.2, 1.2, 1.2],
    )

    document.add_heading("PROPOSED STRUCTURE: THE LIVING ANNUITY STRATEGY", level=1)
    document.add_paragraph(
        "The proposed structure separates long-term capital-growth assets from "
        "the Income Fund used to support withdrawals. Dividend income and Income "
        "Fund yields are directed into the Income Fund. At scheduled four-year "
        "intervals, the Income Fund is replenished from capital using the model's "
        "funding waterfall: Hedge Funds first, then Global and Local Growth, and "
        "only thereafter Global and Local Dividend capital. This structure is "
        "designed to support income while preserving growth assets for as long "
        "as the portfolio permits."
    )

    income_rows = [
        (
            "Years 1-5",
            f"{inputs['withdrawal_rate_0_5']:.2f}%",
            f"{inputs['income_escalation_0_5']:.2f}%",
        ),
        (
            "Year 6 onwards",
            f"{inputs['withdrawal_rate_5_plus']:.2f}%",
            f"{inputs['income_escalation_5_plus']:.2f}%",
        ),
    ]
    add_word_proposal_table(
        document,
        ["Income Period", "Withdrawal Rate", "Annual Escalation"],
        income_rows,
        [2.4, 1.8, 1.8],
    )

    topup_years = projection_df[
        projection_df["Top-up"] > TOPUP_EPSILON
    ]["Year"].astype(int).tolist()
    document.add_paragraph(
        "Projected funded Income Fund top-ups occur in: "
        + (", ".join(f"Year {year}" for year in topup_years) if topup_years else "No scheduled top-up year requiring funded capital")
        + "."
    )

    document.add_heading("LIVING ANNUITY PROJECTION AND INCOME ILLUSTRATION", level=1)
    document.add_paragraph(
        f"The selected scenario starts with an investment of {format_rand(summary['initial_investment'])}. "
        f"The projected portfolio value at Year {summary['horizon']} is {format_rand(summary['final_value'])}. "
        f"Total projected client income paid over the illustration is {format_rand(summary['total_withdrawals'])}."
    )

    document.add_picture(projection_chart, width=Inches(6.5))
    cap = document.add_paragraph("Capital illustration: total portfolio value over the projection period.")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    document.add_picture(income_chart, width=Inches(6.5))
    cap = document.add_paragraph("Income illustration: scheduled and projected income through the selected horizon.")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    document.add_heading("SUSTAINABILITY AND STRESS TESTING", level=1)
    first_shortfall = summary["first_shortfall_year"]
    depletion = summary["depletion_year"]
    sustainability_rows = [
        ("Sustainability Status", summary["sustainability_status_text"]),
        ("First Income Shortfall", f"Year {first_shortfall}" if first_shortfall is not None else "None"),
        ("Portfolio Depletion", f"Year {depletion}" if depletion is not None else "Not depleted"),
        ("Total Income Shortfall", format_rand(summary["total_withdrawal_shortfall"])),
        ("Dividend Capital Used", "Yes" if suitability["dividend_capital_used"] else "No"),
    ]
    add_word_proposal_table(document, ["Measure", "Result"], sustainability_rows, [3.2, 3.2])

    exhaustion_rows = [
        (name, f"Year {year}" if year is not None else "Not exhausted")
        for name, year in exhaustion.items()
    ]
    document.add_heading("Capital Source Exhaustion", level=2)
    add_word_proposal_table(document, ["Capital Sleeve", "First Exhaustion Year"], exhaustion_rows, [3.2, 3.2])

    stress_rows = []
    for _, row in stress_results.iterrows():
        stress_rows.append((
            row["Scenario"],
            format_rand(row["Final Capital"]),
            format_rand(row["Total Income Paid"]),
            (f"Year {int(row['First Shortfall Year'])}" if pd.notna(row["First Shortfall Year"]) else "None"),
            (f"Year {int(row['Depletion Year'])}" if pd.notna(row["Depletion Year"]) else "None"),
        ))
    document.add_heading("Stress-Test Summary", level=2)
    add_word_proposal_table(
        document,
        ["Scenario", "Final Capital", "Income Paid", "First Shortfall", "Depletion"],
        stress_rows,
        [2.0, 1.25, 1.25, 1.0, 0.9],
    )

    if notes.strip():
        document.add_heading("ADVISER NOTES", level=1)
        document.add_paragraph(notes)

    if include_holdings:
        document.add_page_break()
        document.add_heading("UNDERLYING PORTFOLIO HOLDINGS", level=1)
        document.add_paragraph(
            "The holdings below reflect the SA Asset Management portfolio holdings maintained in the "
            "Living Annuity Planner. The latest portfolio update date is shown below each holdings table."
        )
        for portfolio_name, portfolio_holdings in holdings.items():
            document.add_heading(portfolio_name.upper(), level=2)
            holding_rows = [
                (name, symbol, f"{weight:.2f}%")
                for name, symbol, weight in portfolio_holdings
            ]
            add_word_proposal_table(
                document,
                ["Name", "Symbol", "% of Portfolio"],
                holding_rows,
                [3.5, 1.3, 1.2],
            )
            update_paragraph = document.add_paragraph()
            update_run = update_paragraph.add_run(
                "Portfolio holdings last updated: "
                + get_portfolio_holdings_update_date(portfolio_name)
            )
            update_run.italic = True
            update_run.font.size = Pt(8)
            update_run.font.color.rgb = RGBColor(100, 100, 100)
            document.add_paragraph()

    document.add_heading("IMPORTANT INFORMATION", level=1)
    document.add_paragraph(
        "This proposal is an illustrative financial-planning projection based on the assumptions selected "
        "at the proposal date. Projected investment returns, dividend income, fund yields, income payments "
        "and capital values are not guaranteed. Actual outcomes may differ materially. The proposal should "
        "be considered together with the client's personal circumstances, risk profile, tax position, "
        "applicable product rules and regulatory requirements."
    )

    q = document.add_paragraph()
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    qr = q.add_run('"' + static["closing_quote"] + '"')
    qr.italic = True
    qr.font.size = Pt(12)
    qr.font.color.rgb = RGBColor(214, 170, 43)
    document.add_paragraph("- Warren Buffet").alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run(
        f"SA Asset Management | Living Annuity Investment Proposal | Model {MODEL_VERSION}"
    )
    fr.font.size = Pt(8)
    fr.font.color.rgb = RGBColor(110, 110, 110)

    output = BytesIO()
    document.save(output)
    output.seek(0)
    return output.getvalue()


def build_pdf_client_proposal(
    client_name,
    adviser_name,
    report_title,
    scenario_name,
    inputs,
    projection_df,
    risk_profile="Growth",
    notes="",
    include_holdings=True,
):
    """Build a comprehensive branded PDF client proposal."""

    static = get_saam_proposal_static_content()
    holdings = get_saam_proposal_holdings()
    summary = build_report_summary(inputs, projection_df)
    parameters = get_proposal_investment_parameters(inputs)
    projection_chart = create_projection_chart_image(projection_df)
    income_chart = create_income_chart_image(projection_df)
    stress_results, _ = build_stress_test_results_for_inputs(inputs)
    suitability = build_client_suitability_summary(projection_df)
    exhaustion = get_capital_exhaustion_years(projection_df)

    output = BytesIO()
    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=16 * mm,
        leftMargin=16 * mm,
        topMargin=15 * mm,
        bottomMargin=20 * mm,
        title=report_title,
        author="SA Asset Management",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ProposalTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=23,
        leading=28,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        alignment=TA_CENTER,
        spaceAfter=5 * mm,
    )
    subtitle_style = ParagraphStyle(
        "ProposalSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        textColor=colors.HexColor(SAAM_GOLD),
        alignment=TA_CENTER,
        spaceAfter=6 * mm,
    )
    h1 = ParagraphStyle(
        "ProposalH1",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=17,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        spaceBefore=4 * mm,
        spaceAfter=2.5 * mm,
    )
    h2 = ParagraphStyle(
        "ProposalH2",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=10.5,
        leading=13,
        textColor=colors.HexColor(SAAM_GOLD),
        spaceBefore=3 * mm,
        spaceAfter=2 * mm,
    )
    body = ParagraphStyle(
        "ProposalBody",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=8.8,
        leading=12.4,
        textColor=colors.HexColor("#333333"),
        spaceAfter=2 * mm,
    )
    small = ParagraphStyle(
        "ProposalSmall",
        parent=body,
        fontSize=7.6,
        leading=10.0,
    )

    def ptxt(value, style=body):
        return Paragraph(xml_escape(str(value)).replace("\n", "<br/>") , style)

    def styled_table(headers, rows, widths, font_size=7.8):
        data = [[ptxt(h, small) for h in headers]]
        for row in rows:
            data.append([ptxt(v, small) for v in row])
        table = Table(data, colWidths=widths, repeatRows=1, hAlign="CENTER")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(SAAM_CHARCOAL)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), font_size),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#C9CED6")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F6F7F8")]),
        ]))
        return table

    story = []
    if LOGO_PATH.exists():
        logo = RLImage(str(LOGO_PATH), width=88 * mm, height=27 * mm)
        logo.hAlign = "CENTER"
        story.append(logo)
        story.append(Spacer(1, 8 * mm))

    story.append(Paragraph(xml_escape(report_title or "Living Annuity Investment Proposal"), title_style))
    story.append(Paragraph("SA Asset Management Share Portfolios & Income Funds", subtitle_style))
    story.append(Spacer(1, 8 * mm))
    meta_rows = [
        ("Client", client_name or "Not specified"),
        ("Adviser", adviser_name or "Not specified"),
        ("Scenario", scenario_name),
        ("Proposal Date", date.today().strftime("%d %B %Y")),
        ("Model Version", f"{MODEL_VERSION} - Updated {MODEL_UPDATED}"),
    ]
    story.append(styled_table(["Proposal Detail", "Information"], meta_rows, [45 * mm, 115 * mm], 8.5))
    story.append(PageBreak())

    story.append(Paragraph("TABLE OF CONTENTS", h1))
    contents = [
        "Introduction and Assumptions",
        "Strategy and Objective",
        "Investment Philosophy",
        "About SA Asset Management",
        "Why SA Asset Management?",
        "Portfolio Managers",
        "Investment Parameters",
        "Risk Profile",
        "Investment Process",
        "Investment Recommendations",
        "Proposed Structure: The Living Annuity Strategy",
        "Living Annuity Projection and Income Illustration",
        "Sustainability and Stress Testing",
    ]
    if include_holdings:
        contents.append("Underlying Portfolio Holdings")
    contents.append("Important Information")
    for item in contents:
        story.append(Paragraph("- " + xml_escape(item), body))
    story.append(PageBreak())

    story.append(Paragraph("INTRODUCTION AND ASSUMPTIONS", h1))
    story.append(ptxt(
        "Based on our discussions, this proposal sets out the Living Annuity investment strategy and portfolio structure considered appropriate for the selected scenario. The calculations are generated from the model assumptions selected at the proposal date and illustrate the relationship between income withdrawals, portfolio growth, dividend income, Income Fund top-ups and long-term capital sustainability."
    ))
    allocation_rows = [
        (row["Portfolio"], f"{row['Allocation (%)']:.2f}%", format_rand(row["Initial Value"]))
        for row in summary["allocation_rows"] if row["Allocation (%)"] > 0
    ]
    story.append(styled_table(["Portfolio", "Allocation", "Initial Amount"], allocation_rows, [95 * mm, 28 * mm, 37 * mm]))

    story.append(Paragraph("STRATEGY AND OBJECTIVE", h1))
    story.append(ptxt(static["strategy_objective"]))
    story.append(Paragraph("INVESTMENT PHILOSOPHY", h1))
    for item in static["investment_philosophy"]:
        story.append(ptxt("- " + item))
    story.append(Paragraph("ABOUT SA ASSET MANAGEMENT", h1))
    story.append(ptxt(static["about"]))
    story.append(Paragraph("WHY SA ASSET MANAGEMENT?", h1))
    for heading, description in static["why"]:
        story.append(Paragraph(xml_escape(heading.upper()), h2))
        story.append(ptxt(description))

    story.append(PageBreak())
    story.append(Paragraph("PORTFOLIO MANAGERS", h1))
    for name, bio in static["portfolio_managers"]:
        story.append(Paragraph(xml_escape(name), h2))
        story.append(ptxt(bio))

    story.append(Paragraph("INVESTMENT PARAMETERS", h1))
    parameter_rows = [
        (
            row["Portfolio"],
            f"{row['Allocation']:.2f}%",
            format_rand(row["Amount"]),
            row["Geography"],
            row["Risk Profile"],
            row["Term"],
            row["Benchmark"],
        )
        for row in parameters
    ]
    story.append(styled_table(
        ["Portfolio", "Allocation", "Amount", "Geography", "Risk", "Term", "Benchmark"],
        parameter_rows,
        [36 * mm, 16 * mm, 25 * mm, 22 * mm, 18 * mm, 14 * mm, 29 * mm],
        6.8,
    ))

    story.append(Paragraph("RISK PROFILE", h1))
    for profile_name, description in static["risk_profiles"].items():
        label = profile_name.upper() + (" - SELECTED" if profile_name == risk_profile else "")
        story.append(Paragraph(xml_escape(label), h2))
        story.append(ptxt(description))

    story.append(Paragraph("INVESTMENT PROCESS", h1))
    for heading, description in static["investment_process"]:
        story.append(Paragraph(xml_escape(heading.upper()), h2))
        story.append(ptxt(description))

    story.append(PageBreak())
    story.append(Paragraph("INVESTMENT RECOMMENDATIONS", h1))
    story.append(ptxt(
        "The following are the active modelling assumptions used in the selected Living Annuity scenario. They are not guaranteed returns."
    ))
    assumption_rows = [
        (row["Portfolio"], f"{row['Growth (%)']:.2f}%", f"{row['Dividend Yield (%)']:.2f}%", f"{row['Income Yield (%)']:.2f}%")
        for row in summary["assumption_rows"]
    ]
    story.append(styled_table(
        ["Portfolio", "Capital Growth", "Dividend Yield", "Fund Yield"],
        assumption_rows,
        [76 * mm, 28 * mm, 28 * mm, 28 * mm],
    ))

    story.append(Paragraph("PROPOSED STRUCTURE: THE LIVING ANNUITY STRATEGY", h1))
    story.append(ptxt(
        "The proposed structure separates long-term capital-growth assets from the Income Fund used to support withdrawals. Dividend income and Income Fund yields are directed into the Income Fund. At scheduled four-year intervals, the Income Fund is replenished from capital using the model's funding waterfall: Hedge Funds first, then Global and Local Growth, and only thereafter Global and Local Dividend capital."
    ))
    story.append(styled_table(
        ["Income Period", "Withdrawal Rate", "Annual Escalation"],
        [
            ("Years 1-5", f"{inputs['withdrawal_rate_0_5']:.2f}%", f"{inputs['income_escalation_0_5']:.2f}%"),
            ("Year 6 onwards", f"{inputs['withdrawal_rate_5_plus']:.2f}%", f"{inputs['income_escalation_5_plus']:.2f}%"),
        ],
        [60 * mm, 50 * mm, 50 * mm],
    ))
    topup_years = projection_df[projection_df["Top-up"] > TOPUP_EPSILON]["Year"].astype(int).tolist()
    story.append(ptxt(
        "Projected funded Income Fund top-ups occur in: "
        + (", ".join(f"Year {year}" for year in topup_years) if topup_years else "No scheduled top-up year requiring funded capital")
        + "."
    ))

    story.append(Paragraph("LIVING ANNUITY PROJECTION AND INCOME ILLUSTRATION", h1))
    story.append(ptxt(
        f"Initial investment: {format_rand(summary['initial_investment'])}. "
        f"Projected portfolio at Year {summary['horizon']}: {format_rand(summary['final_value'])}. "
        f"Total projected client income paid: {format_rand(summary['total_withdrawals'])}."
    ))
    story.append(RLImage(projection_chart, width=165 * mm, height=82 * mm))
    story.append(Spacer(1, 3 * mm))
    story.append(RLImage(income_chart, width=165 * mm, height=78 * mm))

    story.append(PageBreak())
    story.append(Paragraph("SUSTAINABILITY AND STRESS TESTING", h1))
    first_shortfall = summary["first_shortfall_year"]
    depletion = summary["depletion_year"]
    story.append(styled_table(
        ["Measure", "Result"],
        [
            ("Sustainability Status", summary["sustainability_status_text"]),
            ("First Income Shortfall", f"Year {first_shortfall}" if first_shortfall is not None else "None"),
            ("Portfolio Depletion", f"Year {depletion}" if depletion is not None else "Not depleted"),
            ("Total Income Shortfall", format_rand(summary["total_withdrawal_shortfall"])),
            ("Dividend Capital Used", "Yes" if suitability["dividend_capital_used"] else "No"),
        ],
        [80 * mm, 80 * mm],
    ))
    story.append(Paragraph("Capital Source Exhaustion", h2))
    story.append(styled_table(
        ["Capital Sleeve", "First Exhaustion Year"],
        [(name, f"Year {year}" if year is not None else "Not exhausted") for name, year in exhaustion.items()],
        [80 * mm, 80 * mm],
    ))
    story.append(Paragraph("Stress-Test Summary", h2))
    stress_rows = []
    for _, row in stress_results.iterrows():
        stress_rows.append((
            row["Scenario"],
            format_rand(row["Final Capital"]),
            format_rand(row["Total Income Paid"]),
            (f"Year {int(row['First Shortfall Year'])}" if pd.notna(row["First Shortfall Year"]) else "None"),
            (f"Year {int(row['Depletion Year'])}" if pd.notna(row["Depletion Year"]) else "None"),
        ))
    story.append(styled_table(
        ["Scenario", "Final Capital", "Income Paid", "First Shortfall", "Depletion"],
        stress_rows,
        [47 * mm, 31 * mm, 31 * mm, 27 * mm, 24 * mm],
        6.7,
    ))

    if notes.strip():
        story.append(Paragraph("ADVISER NOTES", h1))
        story.append(ptxt(notes))

    if include_holdings:
        story.append(PageBreak())
        story.append(Paragraph("UNDERLYING PORTFOLIO HOLDINGS", h1))
        story.append(ptxt(
            "The holdings below reflect the SA Asset Management portfolio holdings maintained in the Living Annuity Planner. The latest portfolio update date is shown below each holdings table."
        ))
        for portfolio_name, portfolio_holdings in holdings.items():
            story.append(Paragraph(xml_escape(portfolio_name.upper()), h2))
            story.append(styled_table(
                ["Name", "Symbol", "% of Portfolio"],
                [(name, symbol, f"{weight:.2f}%") for name, symbol, weight in portfolio_holdings],
                [92 * mm, 35 * mm, 33 * mm],
                7.0,
            ))
            holdings_date_style = ParagraphStyle(
                "HoldingsUpdateDate",
                parent=body,
                fontName="Helvetica-Oblique",
                fontSize=7.5,
                leading=10,
                textColor=colors.HexColor("#666666"),
                spaceBefore=2 * mm,
                spaceAfter=3 * mm,
            )
            story.append(Paragraph(
                "Portfolio holdings last updated: "
                + xml_escape(get_portfolio_holdings_update_date(portfolio_name)),
                holdings_date_style,
            ))
            story.append(Spacer(1, 1 * mm))

    story.append(Paragraph("IMPORTANT INFORMATION", h1))
    story.append(ptxt(
        "This proposal is an illustrative financial-planning projection based on the assumptions selected at the proposal date. Projected investment returns, dividend income, fund yields, income payments and capital values are not guaranteed. Actual outcomes may differ materially. The proposal should be considered together with the client's personal circumstances, risk profile, tax position, applicable product rules and regulatory requirements."
    ))
    quote_style = ParagraphStyle(
        "Quote",
        parent=body,
        fontName="Helvetica-Oblique",
        fontSize=11,
        leading=15,
        textColor=colors.HexColor(SAAM_GOLD),
        alignment=TA_CENTER,
        spaceBefore=8 * mm,
    )
    story.append(Paragraph('&quot;' + xml_escape(static["closing_quote"]) + '&quot;<br/>- Warren Buffet', quote_style))

    doc.build(story, onFirstPage=add_pdf_footer, onLaterPages=add_pdf_footer)
    output.seek(0)
    return output.getvalue()


def build_pdf_report(
    client_name,
    adviser_name,
    report_title,
    scenario_name,
    inputs,
    projection_df,
    notes="",
):
    """
    Create a branded PDF report in memory.
    """

    summary = build_report_summary(
        inputs,
        projection_df,
    )

    projection_chart = (
        create_projection_chart_image(
            projection_df
        )
    )

    income_chart = (
        create_income_chart_image(
            projection_df
        )
    )

    output = BytesIO()

    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=18 * mm,
        leftMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=22 * mm,
        title=report_title,
        author="SA Asset Management",
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "SAAMTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=22,
        leading=26,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        alignment=TA_CENTER,
        spaceAfter=5 * mm,
    )

    subtitle_style = ParagraphStyle(
        "SAAMSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=10,
        textColor=colors.HexColor(SAAM_GOLD),
        alignment=TA_CENTER,
        spaceAfter=6 * mm,
    )

    heading_style = ParagraphStyle(
        "SAAMHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=13,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        spaceBefore=4 * mm,
        spaceAfter=3 * mm,
    )

    normal_style = ParagraphStyle(
        "SAAMNormal",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=colors.HexColor("#333333"),
    )

    story = []

    if LOGO_PATH.exists():
        logo = RLImage(
            str(LOGO_PATH),
            width=90 * mm,
            height=28 * mm,
        )
        logo.hAlign = "CENTER"
        story.append(logo)
        story.append(
            Spacer(1, 3 * mm)
        )

    story.append(
        Paragraph(
            report_title,
            title_style,
        )
    )

    story.append(
        Paragraph(
            "Living Annuity Planning & Sustainability Analysis",
            subtitle_style,
        )
    )

    report_meta = [
        ["Client", client_name or "Not specified"],
        ["Adviser", adviser_name or "Not specified"],
        ["Scenario", scenario_name],
        ["Report Date", date.today().strftime("%d %B %Y")],
    ]

    meta_table = Table(
        report_meta,
        colWidths=[
            38 * mm,
            118 * mm,
        ],
    )

    meta_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (0, -1),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (0, -1),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (0, -1),
                    "Helvetica-Bold",
                ),
                (
                    "FONTNAME",
                    (1, 0),
                    (1, -1),
                    "Helvetica",
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    9,
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "VALIGN",
                    (0, 0),
                    (-1, -1),
                    "MIDDLE",
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(meta_table)
    story.append(
        Spacer(1, 5 * mm)
    )

    story.append(
        Paragraph(
            "Executive Summary",
            heading_style,
        )
    )

    first_shortfall_text = (
        f"Year {summary['first_shortfall_year']}"
        if summary["first_shortfall_year"] is not None
        else "None"
    )

    depletion_text = (
        f"Year {summary['depletion_year']}"
        if summary["depletion_year"] is not None
        else "Not depleted"
    )

    summary_data = [
        [
            "Initial Investment",
            format_rand(summary["initial_investment"]),
            "Initial Annual Income",
            format_rand(summary["initial_income"]),
        ],
        [
            f"Portfolio at Year {summary['horizon']}",
            format_rand(summary["final_value"]),
            "Total Projected Withdrawals",
            format_rand(summary["total_withdrawals"]),
        ],
        [
            "Capital CAGR",
            f"{summary['capital_cagr']:.2%}",
            "Projection Horizon",
            f"{summary['horizon']} Years",
        ],
        [
            "Sustainability Status",
            summary["sustainability_status_text"],
            "First Income Shortfall",
            first_shortfall_text,
        ],
        [
            "Portfolio Depletion",
            depletion_text,
            "Total Income Shortfall",
            format_rand(
                summary["total_withdrawal_shortfall"]
            ),
        ],
    ]

    summary_table = Table(
        summary_data,
        colWidths=[
            42 * mm,
            35 * mm,
            47 * mm,
            35 * mm,
        ],
    )

    summary_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, -1),
                    colors.HexColor("#f5f5f5"),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, -1),
                    colors.HexColor("#222222"),
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (0, -1),
                    "Helvetica-Bold",
                ),
                (
                    "FONTNAME",
                    (2, 0),
                    (2, -1),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),
            ]
        )
    )

    story.append(summary_table)
    story.append(
        Spacer(1, 4 * mm)
    )

    story.append(
        Paragraph(
            "Portfolio Allocation",
            heading_style,
        )
    )

    allocation_data = [
        [
            "Portfolio",
            "Allocation",
            "Initial Value",
        ]
    ]

    for row in summary["allocation_rows"]:
        allocation_data.append(
            [
                row["Portfolio"],
                f"{row['Allocation (%)']:.2f}%",
                format_rand(row["Initial Value"]),
            ]
        )

    allocation_table = Table(
        allocation_data,
        colWidths=[
            92 * mm,
            30 * mm,
            38 * mm,
        ],
        repeatRows=1,
    )

    allocation_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    8.5,
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "RIGHT",
                ),
                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [
                        colors.white,
                        colors.HexColor("#f7f7f7"),
                    ],
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(allocation_table)
    story.append(
        Spacer(1, 5 * mm)
    )

    story.append(
        Paragraph(
            "Income Strategy",
            heading_style,
        )
    )

    income_strategy = [
        ["Assumption", "Years 0-5", "Year 6 Onwards"],
        [
            "Withdrawal Rate",
            f"{inputs['withdrawal_rate_0_5']:.2f}%",
            f"{inputs['withdrawal_rate_5_plus']:.2f}%",
        ],
        [
            "Annual Escalation",
            f"{inputs['income_escalation_0_5']:.2f}%",
            f"{inputs['income_escalation_5_plus']:.2f}%",
        ],
    ]

    income_table = Table(
        income_strategy,
        colWidths=[
            65 * mm,
            47 * mm,
            47 * mm,
        ],
    )

    income_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "CENTER",
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),
            ]
        )
    )

    story.append(income_table)
    story.append(
        Spacer(1, 6 * mm)
    )

    story.append(
        RLImage(
            projection_chart,
            width=165 * mm,
            height=82 * mm,
        )
    )

    story.append(
        PageBreak()
    )

    story.append(
        Paragraph(
            "Projected Income",
            heading_style,
        )
    )

    story.append(
        RLImage(
            income_chart,
            width=165 * mm,
            height=78 * mm,
        )
    )

    story.append(
        Paragraph(
            "Investment Assumptions",
            heading_style,
        )
    )

    assumption_data = [
        [
            "Portfolio",
            "Growth",
            "Dividend Yield",
            "Income Yield",
        ]
    ]

    for row in summary["assumption_rows"]:
        assumption_data.append(
            [
                row["Portfolio"],
                f"{row['Growth (%)']:.2f}%",
                f"{row['Dividend Yield (%)']:.2f}%",
                f"{row['Income Yield (%)']:.2f}%",
            ]
        )

    assumption_table = Table(
        assumption_data,
        colWidths=[
            70 * mm,
            30 * mm,
            30 * mm,
            30 * mm,
        ],
        repeatRows=1,
    )

    assumption_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "CENTER",
                ),
                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [
                        colors.white,
                        colors.HexColor("#f7f7f7"),
                    ],
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    8.5,
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(assumption_table)

    if notes.strip():
        story.append(
            Spacer(1, 5 * mm)
        )
        story.append(
            Paragraph(
                "Adviser Notes",
                heading_style,
            )
        )
        story.append(
            Paragraph(
                notes.replace("\n", "<br/>"),
                normal_style,
            )
        )

    story.append(
        Spacer(1, 7 * mm)
    )

    story.append(
        Paragraph(
            "Important Information",
            heading_style,
        )
    )

    disclaimer = (
        "This report is an illustrative financial-planning projection based "
        "on the assumptions selected at the report date. Projected returns, "
        "income and capital values are not guaranteed and actual investment "
        "outcomes may differ materially. The report should be considered "
        "together with the client's personal circumstances, risk profile, "
        "tax position and applicable regulatory requirements."
    )

    story.append(
        Paragraph(
            disclaimer,
            normal_style,
        )
    )

    doc.build(
        story,
        onFirstPage=add_pdf_footer,
        onLaterPages=add_pdf_footer,
    )

    output.seek(0)
    return output.getvalue()


def shade_word_cell(cell, fill):
    """
    Apply a background fill to a Word table cell.
    """

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"
    )

    if shd is None:
        from docx.oxml import OxmlElement
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)

    shd.set(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill",
        fill,
    )


def set_word_cell_text_color(cell, rgb):
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.color.rgb = RGBColor(*rgb)


def build_word_report(
    client_name,
    adviser_name,
    report_title,
    scenario_name,
    inputs,
    projection_df,
    notes="",
):
    """
    Create a branded editable Word report in memory.
    """

    summary = build_report_summary(
        inputs,
        projection_df,
    )

    projection_chart = (
        create_projection_chart_image(
            projection_df
        )
    )

    income_chart = (
        create_income_chart_image(
            projection_df
        )
    )

    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    if LOGO_PATH.exists():
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(
            str(LOGO_PATH),
            width=Inches(3.8),
        )

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    title_run = title.add_run(
        report_title
    )
    title_run.bold = True
    title_run.font.size = Pt(20)
    title_run.font.color.rgb = RGBColor(
        17,
        21,
        28,
    )

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle_run = subtitle.add_run(
        "Living Annuity Planning & Sustainability Analysis"
    )
    subtitle_run.font.size = Pt(10)
    subtitle_run.font.color.rgb = RGBColor(
        214,
        170,
        43,
    )

    meta = document.add_table(
        rows=4,
        cols=2,
    )
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta.style = "Table Grid"

    meta_values = [
        ("Client", client_name or "Not specified"),
        ("Adviser", adviser_name or "Not specified"),
        ("Scenario", scenario_name),
        ("Report Date", date.today().strftime("%d %B %Y")),
    ]

    for idx, (label, value) in enumerate(meta_values):
        meta.cell(idx, 0).text = label
        meta.cell(idx, 1).text = str(value)
        shade_word_cell(
            meta.cell(idx, 0),
            "11151C",
        )
        set_word_cell_text_color(
            meta.cell(idx, 0),
            (255, 255, 255),
        )

    document.add_heading(
        "Executive Summary",
        level=1,
    )

    summary_table = document.add_table(
        rows=5,
        cols=4,
    )
    summary_table.style = "Table Grid"
    summary_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    first_shortfall_text = (
        f"Year {summary['first_shortfall_year']}"
        if summary["first_shortfall_year"] is not None
        else "None"
    )

    depletion_text = (
        f"Year {summary['depletion_year']}"
        if summary["depletion_year"] is not None
        else "Not depleted"
    )

    summary_values = [
        (
            "Initial Investment",
            format_rand(summary["initial_investment"]),
            "Initial Annual Income",
            format_rand(summary["initial_income"]),
        ),
        (
            f"Portfolio at Year {summary['horizon']}",
            format_rand(summary["final_value"]),
            "Total Projected Withdrawals",
            format_rand(summary["total_withdrawals"]),
        ),
        (
            "Capital CAGR",
            f"{summary['capital_cagr']:.2%}",
            "Projection Horizon",
            f"{summary['horizon']} Years",
        ),
        (
            "Sustainability Status",
            summary["sustainability_status_text"],
            "First Income Shortfall",
            first_shortfall_text,
        ),
        (
            "Portfolio Depletion",
            depletion_text,
            "Total Income Shortfall",
            format_rand(
                summary["total_withdrawal_shortfall"]
            ),
        ),
    ]

    for r, row in enumerate(summary_values):
        for c, value in enumerate(row):
            summary_table.cell(r, c).text = str(value)

            if c in (0, 2):
                shade_word_cell(
                    summary_table.cell(r, c),
                    "E9ECEF",
                )

    document.add_heading(
        "Portfolio Allocation",
        level=1,
    )

    allocation_table = document.add_table(
        rows=1,
        cols=3,
    )
    allocation_table.style = "Table Grid"
    allocation_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    headers = [
        "Portfolio",
        "Allocation",
        "Initial Value",
    ]

    for idx, header in enumerate(headers):
        allocation_table.cell(0, idx).text = header
        shade_word_cell(
            allocation_table.cell(0, idx),
            "11151C",
        )
        set_word_cell_text_color(
            allocation_table.cell(0, idx),
            (255, 255, 255),
        )

    for row in summary["allocation_rows"]:
        cells = allocation_table.add_row().cells
        cells[0].text = row["Portfolio"]
        cells[1].text = f"{row['Allocation (%)']:.2f}%"
        cells[2].text = format_rand(
            row["Initial Value"]
        )

    document.add_heading(
        "Income Strategy",
        level=1,
    )

    income_table = document.add_table(
        rows=3,
        cols=3,
    )
    income_table.style = "Table Grid"

    income_values = [
        [
            "Assumption",
            "Years 0-5",
            "Year 6 Onwards",
        ],
        [
            "Withdrawal Rate",
            f"{inputs['withdrawal_rate_0_5']:.2f}%",
            f"{inputs['withdrawal_rate_5_plus']:.2f}%",
        ],
        [
            "Annual Escalation",
            f"{inputs['income_escalation_0_5']:.2f}%",
            f"{inputs['income_escalation_5_plus']:.2f}%",
        ],
    ]

    for r, row in enumerate(income_values):
        for c, value in enumerate(row):
            income_table.cell(r, c).text = str(value)

            if r == 0:
                shade_word_cell(
                    income_table.cell(r, c),
                    "11151C",
                )
                set_word_cell_text_color(
                    income_table.cell(r, c),
                    (255, 255, 255),
                )

    document.add_paragraph().add_run().add_picture(
        projection_chart,
        width=Inches(6.8),
    )

    document.add_heading(
        "Projected Income",
        level=1,
    )

    document.add_paragraph().add_run().add_picture(
        income_chart,
        width=Inches(6.8),
    )

    document.add_heading(
        "Investment Assumptions",
        level=1,
    )

    assumption_table = document.add_table(
        rows=1,
        cols=4,
    )
    assumption_table.style = "Table Grid"

    assumption_headers = [
        "Portfolio",
        "Growth",
        "Dividend Yield",
        "Income Yield",
    ]

    for idx, header in enumerate(
        assumption_headers
    ):
        assumption_table.cell(0, idx).text = header
        shade_word_cell(
            assumption_table.cell(0, idx),
            "11151C",
        )
        set_word_cell_text_color(
            assumption_table.cell(0, idx),
            (255, 255, 255),
        )

    for row in summary["assumption_rows"]:
        cells = assumption_table.add_row().cells
        cells[0].text = row["Portfolio"]
        cells[1].text = f"{row['Growth (%)']:.2f}%"
        cells[2].text = f"{row['Dividend Yield (%)']:.2f}%"
        cells[3].text = f"{row['Income Yield (%)']:.2f}%"

    if notes.strip():
        document.add_heading(
            "Adviser Notes",
            level=1,
        )
        document.add_paragraph(
            notes
        )

    document.add_heading(
        "Important Information",
        level=1,
    )

    document.add_paragraph(
        "This report is an illustrative financial-planning projection "
        "based on the assumptions selected at the report date. "
        "Projected returns, income and capital values are not guaranteed "
        "and actual investment outcomes may differ materially. "
        "The report should be considered together with the client's "
        "personal circumstances, risk profile, tax position and "
        "applicable regulatory requirements."
    )

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer_run = footer.add_run(
        "SA Asset Management | Living Annuity Planning Tool"
    )
    footer_run.font.size = Pt(8)
    footer_run.font.color.rgb = RGBColor(
        100,
        100,
        100,
    )

    output = BytesIO()
    document.save(output)
    output.seek(0)

    return output.getvalue()




# =================================================
# SCENARIO COMPARISON REPORT HELPERS
# =================================================

def create_comparison_capital_chart(
    base_projection,
    optimised_projection,
    base_name,
    optimised_name,
):
    """
    Create a PNG chart comparing portfolio capital.
    """

    buffer = BytesIO()

    fig, ax = plt.subplots(figsize=(9.5, 4.8))

    ax.plot(
        base_projection["Year"],
        base_projection["Total Portfolio"],
        linewidth=2.4,
        label=base_name,
    )

    ax.plot(
        optimised_projection["Year"],
        optimised_projection["Total Portfolio"],
        linewidth=2.4,
        label=optimised_name,
    )

    ax.set_title(
        "Portfolio Value Comparison",
        fontsize=14,
        fontweight="bold",
    )

    ax.set_xlabel("Year")
    ax.set_ylabel("Portfolio Value (R)")
    ax.grid(True, alpha=0.20)
    ax.legend()
    ax.ticklabel_format(style="plain", axis="y")

    fig.tight_layout()

    fig.savefig(
        buffer,
        format="png",
        dpi=180,
        bbox_inches="tight",
    )

    plt.close(fig)

    buffer.seek(0)

    return buffer


def create_comparison_income_chart(
    base_projection,
    optimised_projection,
    base_name,
    optimised_name,
):
    """
    Create a PNG chart comparing annual withdrawals.
    """

    buffer = BytesIO()

    fig, ax = plt.subplots(figsize=(9.5, 4.8))

    ax.plot(
        base_projection["Year"],
        base_projection["Withdrawal"],
        linewidth=2.4,
        label=base_name,
    )

    ax.plot(
        optimised_projection["Year"],
        optimised_projection["Withdrawal"],
        linewidth=2.4,
        label=optimised_name,
    )

    ax.set_title(
        "Annual Income Comparison",
        fontsize=14,
        fontweight="bold",
    )

    ax.set_xlabel("Year")
    ax.set_ylabel("Annual Income (R)")
    ax.grid(True, alpha=0.20)
    ax.legend()
    ax.ticklabel_format(style="plain", axis="y")

    fig.tight_layout()

    fig.savefig(
        buffer,
        format="png",
        dpi=180,
        bbox_inches="tight",
    )

    plt.close(fig)

    buffer.seek(0)

    return buffer


def build_scenario_comparison_summary(
    base_inputs,
    base_projection,
    optimised_inputs,
    optimised_projection,
):
    """
    Calculate headline comparison metrics.
    """

    base_summary = build_report_summary(
        base_inputs,
        base_projection,
    )

    optimised_summary = build_report_summary(
        optimised_inputs,
        optimised_projection,
    )

    return {
        "base": base_summary,
        "optimised": optimised_summary,
        "capital_difference": (
            optimised_summary["final_value"]
            - base_summary["final_value"]
        ),
        "withdrawal_difference": (
            optimised_summary["total_withdrawals"]
            - base_summary["total_withdrawals"]
        ),
        "initial_income_difference": (
            optimised_summary["initial_income"]
            - base_summary["initial_income"]
        ),
    }


def build_pdf_comparison_report(
    client_name,
    adviser_name,
    report_title,
    base_name,
    optimised_name,
    base_inputs,
    base_projection,
    optimised_inputs,
    optimised_projection,
    notes="",
):
    """
    Create a branded PDF comparing Base Case
    and Optimised Scenario.
    """

    comparison = build_scenario_comparison_summary(
        base_inputs,
        base_projection,
        optimised_inputs,
        optimised_projection,
    )

    base_summary = comparison["base"]
    optimised_summary = comparison["optimised"]

    capital_chart = create_comparison_capital_chart(
        base_projection,
        optimised_projection,
        base_name,
        optimised_name,
    )

    income_chart = create_comparison_income_chart(
        base_projection,
        optimised_projection,
        base_name,
        optimised_name,
    )

    output = BytesIO()

    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=18 * mm,
        leftMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=22 * mm,
        title=report_title,
        author="SA Asset Management",
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "ComparisonTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=22,
        leading=26,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        alignment=TA_CENTER,
        spaceAfter=5 * mm,
    )

    subtitle_style = ParagraphStyle(
        "ComparisonSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=10,
        textColor=colors.HexColor(SAAM_GOLD),
        alignment=TA_CENTER,
        spaceAfter=6 * mm,
    )

    heading_style = ParagraphStyle(
        "ComparisonHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=13,
        textColor=colors.HexColor(SAAM_CHARCOAL),
        spaceBefore=4 * mm,
        spaceAfter=3 * mm,
    )

    normal_style = ParagraphStyle(
        "ComparisonNormal",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=colors.HexColor("#333333"),
    )

    story = []

    if LOGO_PATH.exists():
        logo = RLImage(
            str(LOGO_PATH),
            width=90 * mm,
            height=28 * mm,
        )
        logo.hAlign = "CENTER"
        story.append(logo)
        story.append(Spacer(1, 3 * mm))

    story.append(
        Paragraph(
            report_title,
            title_style,
        )
    )

    story.append(
        Paragraph(
            "Base Case vs Optimised Living Annuity Strategy",
            subtitle_style,
        )
    )

    report_meta = [
        ["Client", client_name or "Not specified"],
        ["Adviser", adviser_name or "Not specified"],
        ["Base Case", base_name],
        ["Optimised Scenario", optimised_name],
        ["Report Date", date.today().strftime("%d %B %Y")],
    ]

    meta_table = Table(
        report_meta,
        colWidths=[
            45 * mm,
            111 * mm,
        ],
    )

    meta_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (0, -1),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (0, -1),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (0, -1),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    9,
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(meta_table)
    story.append(Spacer(1, 5 * mm))

    story.append(
        Paragraph(
            "Executive Comparison",
            heading_style,
        )
    )

    comparison_data = [
        [
            "Metric",
            base_name,
            optimised_name,
            "Difference",
        ],
        [
            "Initial Investment",
            format_rand(base_summary["initial_investment"]),
            format_rand(optimised_summary["initial_investment"]),
            format_rand(
                optimised_summary["initial_investment"]
                - base_summary["initial_investment"]
            ),
        ],
        [
            "Initial Annual Income",
            format_rand(base_summary["initial_income"]),
            format_rand(optimised_summary["initial_income"]),
            format_rand(comparison["initial_income_difference"]),
        ],
        [
            f"Capital at Year {base_summary['horizon']}",
            format_rand(base_summary["final_value"]),
            format_rand(optimised_summary["final_value"]),
            format_rand(comparison["capital_difference"]),
        ],
        [
            "Total Withdrawals",
            format_rand(base_summary["total_withdrawals"]),
            format_rand(optimised_summary["total_withdrawals"]),
            format_rand(comparison["withdrawal_difference"]),
        ],
        [
            "Capital CAGR",
            f"{base_summary['capital_cagr']:.2%}",
            f"{optimised_summary['capital_cagr']:.2%}",
            "",
        ],
    ]

    comparison_table = Table(
        comparison_data,
        colWidths=[
            50 * mm,
            38 * mm,
            38 * mm,
            35 * mm,
        ],
        repeatRows=1,
    )

    comparison_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [
                        colors.white,
                        colors.HexColor("#f5f5f5"),
                    ],
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    8.5,
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "RIGHT",
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(comparison_table)
    story.append(Spacer(1, 5 * mm))

    story.append(
        Paragraph(
            "Withdrawal Strategy Comparison",
            heading_style,
        )
    )

    strategy_data = [
        [
            "Assumption",
            base_name,
            optimised_name,
        ],
        [
            "Years 0-5 Drawdown",
            f"{base_inputs['withdrawal_rate_0_5']:.2f}%",
            f"{optimised_inputs['withdrawal_rate_0_5']:.2f}%",
        ],
        [
            "Year 6+ Drawdown",
            f"{base_inputs['withdrawal_rate_5_plus']:.2f}%",
            f"{optimised_inputs['withdrawal_rate_5_plus']:.2f}%",
        ],
        [
            "Years 0-5 Escalation",
            f"{base_inputs['income_escalation_0_5']:.2f}%",
            f"{optimised_inputs['income_escalation_0_5']:.2f}%",
        ],
        [
            "Year 6+ Escalation",
            f"{base_inputs['income_escalation_5_plus']:.2f}%",
            f"{optimised_inputs['income_escalation_5_plus']:.2f}%",
        ],
    ]

    strategy_table = Table(
        strategy_data,
        colWidths=[
            60 * mm,
            50 * mm,
            50 * mm,
        ],
        repeatRows=1,
    )

    strategy_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "CENTER",
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(strategy_table)
    story.append(Spacer(1, 6 * mm))

    story.append(
        Paragraph(
            "Capital Projection Comparison",
            heading_style,
        )
    )

    story.append(
        RLImage(
            capital_chart,
            width=165 * mm,
            height=83 * mm,
        )
    )

    story.append(PageBreak())

    story.append(
        Paragraph(
            "Income Comparison",
            heading_style,
        )
    )

    story.append(
        RLImage(
            income_chart,
            width=165 * mm,
            height=83 * mm,
        )
    )

    story.append(
        Paragraph(
            "Portfolio Allocation Comparison",
            heading_style,
        )
    )

    base_allocations = {
        row["Portfolio"]: row["Allocation (%)"]
        for row in base_summary["allocation_rows"]
    }

    optimised_allocations = {
        row["Portfolio"]: row["Allocation (%)"]
        for row in optimised_summary["allocation_rows"]
    }

    allocation_data = [
        [
            "Portfolio",
            base_name,
            optimised_name,
        ]
    ]

    for portfolio_name in base_allocations:
        allocation_data.append(
            [
                portfolio_name,
                f"{base_allocations[portfolio_name]:.2f}%",
                f"{optimised_allocations.get(portfolio_name, 0):.2f}%",
            ]
        )

    allocation_table = Table(
        allocation_data,
        colWidths=[
            90 * mm,
            35 * mm,
            35 * mm,
        ],
        repeatRows=1,
    )

    allocation_table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(SAAM_CHARCOAL),
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.white,
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.25,
                    colors.HexColor("#cccccc"),
                ),
                (
                    "ALIGN",
                    (1, 1),
                    (-1, -1),
                    "CENTER",
                ),
                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    8.5,
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    5,
                ),
            ]
        )
    )

    story.append(allocation_table)

    if notes.strip():
        story.append(Spacer(1, 5 * mm))
        story.append(
            Paragraph(
                "Adviser Notes",
                heading_style,
            )
        )
        story.append(
            Paragraph(
                notes.replace("\n", "<br/>"),
                normal_style,
            )
        )

    story.append(Spacer(1, 6 * mm))

    story.append(
        Paragraph(
            "Important Information",
            heading_style,
        )
    )

    story.append(
        Paragraph(
            "This comparison report is an illustrative financial-planning "
            "projection based on the assumptions selected at the report date. "
            "Projected returns, income and capital values are not guaranteed. "
            "Actual investment outcomes may differ materially. The scenarios "
            "should be considered together with the client's personal "
            "circumstances, risk profile, tax position and applicable "
            "regulatory requirements.",
            normal_style,
        )
    )

    doc.build(
        story,
        onFirstPage=add_pdf_footer,
        onLaterPages=add_pdf_footer,
    )

    output.seek(0)

    return output.getvalue()


def build_word_comparison_report(
    client_name,
    adviser_name,
    report_title,
    base_name,
    optimised_name,
    base_inputs,
    base_projection,
    optimised_inputs,
    optimised_projection,
    notes="",
):
    """
    Create an editable Word comparison report.
    """

    comparison = build_scenario_comparison_summary(
        base_inputs,
        base_projection,
        optimised_inputs,
        optimised_projection,
    )

    base_summary = comparison["base"]
    optimised_summary = comparison["optimised"]

    capital_chart = create_comparison_capital_chart(
        base_projection,
        optimised_projection,
        base_name,
        optimised_name,
    )

    income_chart = create_comparison_income_chart(
        base_projection,
        optimised_projection,
        base_name,
        optimised_name,
    )

    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    if LOGO_PATH.exists():
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(
            str(LOGO_PATH),
            width=Inches(3.8),
        )

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    title_run = title.add_run(report_title)
    title_run.bold = True
    title_run.font.size = Pt(20)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle_run = subtitle.add_run(
        "Base Case vs Optimised Living Annuity Strategy"
    )
    subtitle_run.font.size = Pt(10)
    subtitle_run.font.color.rgb = RGBColor(
        214,
        170,
        43,
    )

    meta = document.add_table(
        rows=5,
        cols=2,
    )
    meta.style = "Table Grid"
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER

    meta_values = [
        ("Client", client_name or "Not specified"),
        ("Adviser", adviser_name or "Not specified"),
        ("Base Case", base_name),
        ("Optimised Scenario", optimised_name),
        ("Report Date", date.today().strftime("%d %B %Y")),
    ]

    for idx, (label, value) in enumerate(meta_values):
        meta.cell(idx, 0).text = label
        meta.cell(idx, 1).text = str(value)

        shade_word_cell(
            meta.cell(idx, 0),
            "11151C",
        )

        set_word_cell_text_color(
            meta.cell(idx, 0),
            (255, 255, 255),
        )

    document.add_heading(
        "Executive Comparison",
        level=1,
    )

    comparison_table = document.add_table(
        rows=1,
        cols=4,
    )
    comparison_table.style = "Table Grid"

    headers = [
        "Metric",
        base_name,
        optimised_name,
        "Difference",
    ]

    for idx, header in enumerate(headers):
        comparison_table.cell(0, idx).text = header
        shade_word_cell(
            comparison_table.cell(0, idx),
            "11151C",
        )
        set_word_cell_text_color(
            comparison_table.cell(0, idx),
            (255, 255, 255),
        )

    comparison_rows = [
        (
            "Initial Investment",
            base_summary["initial_investment"],
            optimised_summary["initial_investment"],
        ),
        (
            "Initial Annual Income",
            base_summary["initial_income"],
            optimised_summary["initial_income"],
        ),
        (
            f"Capital at Year {base_summary['horizon']}",
            base_summary["final_value"],
            optimised_summary["final_value"],
        ),
        (
            "Total Withdrawals",
            base_summary["total_withdrawals"],
            optimised_summary["total_withdrawals"],
        ),
    ]

    for label, base_value, optimised_value in comparison_rows:
        cells = comparison_table.add_row().cells
        cells[0].text = label
        cells[1].text = format_rand(base_value)
        cells[2].text = format_rand(optimised_value)
        cells[3].text = format_rand(
            optimised_value - base_value
        )

    document.add_heading(
        "Withdrawal Strategy Comparison",
        level=1,
    )

    strategy_table = document.add_table(
        rows=1,
        cols=3,
    )
    strategy_table.style = "Table Grid"

    strategy_headers = [
        "Assumption",
        base_name,
        optimised_name,
    ]

    for idx, header in enumerate(strategy_headers):
        strategy_table.cell(0, idx).text = header
        shade_word_cell(
            strategy_table.cell(0, idx),
            "11151C",
        )
        set_word_cell_text_color(
            strategy_table.cell(0, idx),
            (255, 255, 255),
        )

    strategy_rows = [
        (
            "Years 0-5 Drawdown",
            base_inputs["withdrawal_rate_0_5"],
            optimised_inputs["withdrawal_rate_0_5"],
        ),
        (
            "Year 6+ Drawdown",
            base_inputs["withdrawal_rate_5_plus"],
            optimised_inputs["withdrawal_rate_5_plus"],
        ),
        (
            "Years 0-5 Escalation",
            base_inputs["income_escalation_0_5"],
            optimised_inputs["income_escalation_0_5"],
        ),
        (
            "Year 6+ Escalation",
            base_inputs["income_escalation_5_plus"],
            optimised_inputs["income_escalation_5_plus"],
        ),
    ]

    for label, base_value, optimised_value in strategy_rows:
        cells = strategy_table.add_row().cells
        cells[0].text = label
        cells[1].text = f"{base_value:.2f}%"
        cells[2].text = f"{optimised_value:.2f}%"

    document.add_heading(
        "Capital Projection Comparison",
        level=1,
    )

    document.add_paragraph().add_run().add_picture(
        capital_chart,
        width=Inches(6.8),
    )

    document.add_heading(
        "Annual Income Comparison",
        level=1,
    )

    document.add_paragraph().add_run().add_picture(
        income_chart,
        width=Inches(6.8),
    )

    if notes.strip():
        document.add_heading(
            "Adviser Notes",
            level=1,
        )
        document.add_paragraph(notes)

    document.add_heading(
        "Important Information",
        level=1,
    )

    document.add_paragraph(
        "This comparison report is an illustrative financial-planning "
        "projection based on the assumptions selected at the report date. "
        "Projected returns, income and capital values are not guaranteed "
        "and actual investment outcomes may differ materially."
    )

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer_run = footer.add_run(
        "SA Asset Management | Living Annuity Planning Tool"
    )
    footer_run.font.size = Pt(8)
    footer_run.font.color.rgb = RGBColor(
        100,
        100,
        100,
    )

    output = BytesIO()
    document.save(output)
    output.seek(0)

    return output.getvalue()




# =================================================
# CALCULATION GUIDE HELPERS
# =================================================

def format_formula_value(value):
    """
    Format a model value as Rand for the Calculation Guide.
    """
    return f"R {float(value):,.0f}"


def build_year_calculation_breakdown(
    projection_df,
    selected_year,
):
    """
    Reconstruct the model mechanics for one selected projection year
    using the same assumptions and sequencing as the projection engine.
    """

    selected_year = int(selected_year)

    if selected_year <= 0:
        raise ValueError(
            "The worked calculation breakdown starts from Year 1."
        )

    current_row = projection_df.loc[
        projection_df["Year"] == selected_year
    ].iloc[0]

    previous_row = projection_df.loc[
        projection_df["Year"] == selected_year - 1
    ].iloc[0]

    initial_investment = float(
        st.session_state["initial_investment"]
    )

    global_growth_return = (
        st.session_state["global_growth_return"]
        / 100
    )

    local_growth_return = (
        st.session_state["local_growth_return"]
        / 100
    )

    global_dividend_growth = (
        st.session_state["global_dividend_growth"]
        / 100
    )

    local_dividend_growth = (
        st.session_state["local_dividend_growth"]
        / 100
    )

    global_dividend_yield = (
        st.session_state["global_dividend_yield"]
        / 100
    )

    local_dividend_yield = (
        st.session_state["local_dividend_yield"]
        / 100
    )

    hedge_return = (
        st.session_state["hedge_fund_return"]
        / 100
    )

    stable_income_yield = (
        st.session_state["stable_income_yield"]
        / 100
    )

    alternative_income_yield = (
        st.session_state["alternative_income_yield"]
        / 100
    )

    withdrawal_rate_0_5 = (
        st.session_state["withdrawal_rate_0_5"]
        / 100
    )

    withdrawal_rate_5_plus = (
        st.session_state["withdrawal_rate_5_plus"]
        / 100
    )

    escalation_0_5 = (
        st.session_state["income_escalation_0_5"]
        / 100
    )

    escalation_5_plus = (
        st.session_state["income_escalation_5_plus"]
        / 100
    )

    opening = {
        "Global Growth":
            float(previous_row["Global Growth"]),
        "Local Growth":
            float(previous_row["Local Growth"]),
        "Global Dividend":
            float(previous_row["Global Dividend"]),
        "Local Dividend":
            float(previous_row["Local Dividend"]),
        "Hedge Funds":
            float(previous_row["Hedge Funds"]),
        "Stable Income":
            float(previous_row["Stable Income"]),
        "Alternative Income":
            float(previous_row["Alternative Income"]),
    }

    growth = {
        "Global Growth":
            opening["Global Growth"]
            * global_growth_return,
        "Local Growth":
            opening["Local Growth"]
            * local_growth_return,
        "Global Dividend":
            opening["Global Dividend"]
            * global_dividend_growth,
        "Local Dividend":
            opening["Local Dividend"]
            * local_dividend_growth,
        "Hedge Funds":
            opening["Hedge Funds"]
            * hedge_return,
    }

    capital_before_topup = {
        "Global Growth":
            opening["Global Growth"]
            + growth["Global Growth"],
        "Local Growth":
            opening["Local Growth"]
            + growth["Local Growth"],
        "Global Dividend":
            opening["Global Dividend"]
            + growth["Global Dividend"],
        "Local Dividend":
            opening["Local Dividend"]
            + growth["Local Dividend"],
        "Hedge Funds":
            opening["Hedge Funds"]
            + growth["Hedge Funds"],
    }

    income_generated = {
        "Global Dividend Income":
            opening["Global Dividend"]
            * global_dividend_yield,
        "Local Dividend Income":
            opening["Local Dividend"]
            * local_dividend_yield,
        "Stable Income Yield":
            opening["Stable Income"]
            * stable_income_yield,
        "Alternative Income Yield":
            opening["Alternative Income"]
            * alternative_income_yield,
    }

    total_income_generated = sum(
        income_generated.values()
    )

    if selected_year <= 5:
        scheduled_withdrawal = (
            initial_investment
            * withdrawal_rate_0_5
            * (1 + escalation_0_5) ** selected_year
        )
        withdrawal_formula = (
            "Initial Investment × Years 0-5 Drawdown "
            "× (1 + Years 0-5 Escalation)^Year"
        )
    else:
        scheduled_withdrawal = (
            initial_investment
            * withdrawal_rate_5_plus
            * (1 + escalation_5_plus) ** selected_year
        )
        withdrawal_formula = (
            "Initial Investment × Year 6+ Drawdown "
            "× (1 + Year 6+ Escalation)^Year"
        )

    income_bucket_before_withdrawal = (
        opening["Stable Income"]
        + opening["Alternative Income"]
        + total_income_generated
    )

    actual_withdrawal = float(
        current_row["Withdrawal"]
    )

    withdrawal_shortfall = float(
        current_row["Withdrawal Shortfall"]
    )

    income_bucket_after_withdrawal = max(
        0.0,
        income_bucket_before_withdrawal
        - actual_withdrawal,
    )

    topup_required = float(
        current_row["Top-up Required"]
    )

    topup_funded = float(
        current_row["Top-up"]
    )

    topup_unfunded = float(
        current_row["Unfunded Top-up"]
    )

    topup_sources = {
        "Hedge Fund":
            float(
                current_row[
                    "Top-up from Hedge Fund"
                ]
            ),
        "Global Growth":
            float(
                current_row[
                    "Top-up from Global Growth"
                ]
            ),
        "Local Growth":
            float(
                current_row[
                    "Top-up from Local Growth"
                ]
            ),
        "Global Dividend":
            float(
                current_row[
                    "Top-up from Global Dividend"
                ]
            ),
        "Local Dividend":
            float(
                current_row[
                    "Top-up from Local Dividend"
                ]
            ),
    }

    closing = {
        "Global Growth":
            float(current_row["Global Growth"]),
        "Local Growth":
            float(current_row["Local Growth"]),
        "Global Dividend":
            float(current_row["Global Dividend"]),
        "Local Dividend":
            float(current_row["Local Dividend"]),
        "Hedge Funds":
            float(current_row["Hedge Funds"]),
        "Stable Income":
            float(current_row["Stable Income"]),
        "Alternative Income":
            float(current_row["Alternative Income"]),
    }

    return {
        "year": selected_year,
        "opening": opening,
        "growth": growth,
        "capital_before_topup": capital_before_topup,
        "income_generated": income_generated,
        "total_income_generated": total_income_generated,
        "withdrawal_formula": withdrawal_formula,
        "scheduled_withdrawal": scheduled_withdrawal,
        "actual_withdrawal": actual_withdrawal,
        "withdrawal_shortfall": withdrawal_shortfall,
        "income_bucket_before_withdrawal":
            income_bucket_before_withdrawal,
        "income_bucket_after_withdrawal":
            income_bucket_after_withdrawal,
        "topup_required": topup_required,
        "topup_funded": topup_funded,
        "topup_unfunded": topup_unfunded,
        "topup_sources": topup_sources,
        "closing": closing,
        "total_portfolio":
            float(current_row["Total Portfolio"]),
    }


def build_model_audit_table(projection_df):
    """
    Build high-level model reconciliation checks for the Calculation Guide.
    """

    rows = []

    for _, row in projection_df.iterrows():

        year = int(row["Year"])

        sleeve_total = (
            float(row["Stable Income"])
            + float(row["Alternative Income"])
            + float(row["Global Growth"])
            + float(row["Local Growth"])
            + float(row.get("External Growth 3", 0.0))
            + float(row["Global Dividend"])
            + float(row["Local Dividend"])
            + float(row["Hedge Funds"])
        )

        total_portfolio = float(
            row["Total Portfolio"]
        )

        portfolio_difference = (
            sleeve_total
            - total_portfolio
        )

        topup_sources = (
            float(row["Top-up from Hedge Fund"])
            + float(row["Top-up from Global Growth"])
            + float(row["Top-up from Local Growth"])
            + float(row.get("Top-up from External Growth 3", 0.0))
            + float(row["Top-up from Global Dividend"])
            + float(row["Top-up from Local Dividend"])
        )

        topup_difference = (
            topup_sources
            - float(row["Top-up"])
        )

        withdrawal_difference = (
            float(row["Scheduled Withdrawal"])
            - float(row["Withdrawal"])
            - float(row["Withdrawal Shortfall"])
        )

        rows.append(
            {
                "Year": year,
                "Portfolio Reconciliation": portfolio_difference,
                "Top-Up Reconciliation": topup_difference,
                "Withdrawal Reconciliation": withdrawal_difference,
            }
        )

    return pd.DataFrame(rows)




# =================================================
# DETAILED BUCKET CALCULATION HELPERS
# =================================================

BUCKET_DEFINITIONS = {
    "Global Growth": {
        "type": "growth",
        "balance_column": "Global Growth",
        "growth_key": "global_growth_return",
        "topup_column": "Top-up from Global Growth",
        "display_name": "Global Growth Portfolio",
    },
    "Local Growth": {
        "type": "growth",
        "balance_column": "Local Growth",
        "growth_key": "local_growth_return",
        "topup_column": "Top-up from Local Growth",
        "display_name": "Local Growth Portfolio",
    },
    "External Growth 3": {
        "type": "growth",
        "balance_column": "External Growth 3",
        "growth_key": "external_growth_3_return",
        "topup_column": "Top-up from External Growth 3",
        "display_name": "External Growth Fund 3",
    },
    "Global Dividend": {
        "type": "dividend",
        "balance_column": "Global Dividend",
        "growth_key": "global_dividend_growth",
        "yield_key": "global_dividend_yield",
        "topup_column": "Top-up from Global Dividend",
        "display_name": "Global Dividend Portfolio",
    },
    "Local Dividend": {
        "type": "dividend",
        "balance_column": "Local Dividend",
        "growth_key": "local_dividend_growth",
        "yield_key": "local_dividend_yield",
        "topup_column": "Top-up from Local Dividend",
        "display_name": "Local Dividend Portfolio",
    },
    "Hedge Funds": {
        "type": "growth",
        "balance_column": "Hedge Funds",
        "growth_key": "hedge_fund_return",
        "topup_column": "Top-up from Hedge Fund",
        "display_name": "Hedge Funds",
    },
    "Stable Income": {
        "type": "income",
        "balance_column": "Stable Income",
        "yield_key": "stable_income_yield",
        "weight_key": "stable_income_weight",
        "display_name": "Stable Income Fund",
    },
    "Alternative Income": {
        "type": "income",
        "balance_column": "Alternative Income",
        "yield_key": "alternative_income_yield",
        "weight_key": "alternative_income_weight",
        "display_name": "Alternative Income Fund",
    },
}


def build_bucket_calculation_table(
    projection_df,
    bucket_name,
):
    """
    Build a complete Year 1 to horizon calculation table for one
    portfolio sleeve using the same calculation sequence as the
    projection engine.

    For Income Fund sleeves, client withdrawals and Income Fund top-ups
    are analytically allocated according to the fixed Stable/Alternative
    Income allocation shares used by the projection engine.
    """

    definition = BUCKET_DEFINITIONS[
        bucket_name
    ]

    balance_column = definition[
        "balance_column"
    ]

    bucket_type = definition[
        "type"
    ]

    rows = []

    stable_weight = (
        st.session_state[
            "stable_income_weight"
        ]
        / 100
    )

    alternative_weight = (
        st.session_state[
            "alternative_income_weight"
        ]
        / 100
    )

    total_income_weight = (
        stable_weight
        + alternative_weight
    )

    if total_income_weight > 0:
        stable_share = (
            stable_weight
            / total_income_weight
        )
        alternative_share = (
            alternative_weight
            / total_income_weight
        )
    else:
        stable_share = 0.0
        alternative_share = 0.0

    if bucket_name == "Stable Income":
        income_share = stable_share
    elif bucket_name == "Alternative Income":
        income_share = alternative_share
    else:
        income_share = 0.0

    for year in range(
        1,
        int(
            projection_df[
                "Year"
            ].max()
        )
        + 1,
    ):

        previous_row = projection_df.loc[
            projection_df[
                "Year"
            ] == year - 1
        ].iloc[0]

        current_row = projection_df.loc[
            projection_df[
                "Year"
            ] == year
        ].iloc[0]

        opening_balance = float(
            previous_row[
                balance_column
            ]
        )

        closing_balance = float(
            current_row[
                balance_column
            ]
        )

        capital_growth_rate = 0.0
        capital_growth = 0.0
        cash_yield_rate = 0.0
        cash_yield_generated = 0.0
        capital_before_topup = opening_balance
        topup_capital_withdrawal = 0.0
        allocated_income_credit = 0.0
        allocated_client_withdrawal = 0.0
        allocated_topup_credit = 0.0
        external_dividend_credit = 0.0

        if bucket_type in (
            "growth",
            "dividend",
        ):

            capital_growth_rate = (
                st.session_state[
                    definition[
                        "growth_key"
                    ]
                ]
                / 100
            )

            capital_growth = (
                opening_balance
                * capital_growth_rate
            )

            capital_before_topup = (
                opening_balance
                + capital_growth
            )

            topup_capital_withdrawal = float(
                current_row[
                    definition[
                        "topup_column"
                    ]
                ]
            )

            if bucket_type == "dividend":

                cash_yield_rate = (
                    st.session_state[
                        definition[
                            "yield_key"
                        ]
                    ]
                    / 100
                )

                cash_yield_generated = (
                    opening_balance
                    * cash_yield_rate
                )

        elif bucket_type == "income":

            cash_yield_rate = (
                st.session_state[
                    definition[
                        "yield_key"
                    ]
                ]
                / 100
            )

            cash_yield_generated = (
                opening_balance
                * cash_yield_rate
            )

            total_income_generated = float(
                current_row[
                    "Income Generated"
                ]
            )

            allocated_income_credit = (
                total_income_generated
                * income_share
            )

            allocated_client_withdrawal = (
                float(
                    current_row[
                        "Withdrawal"
                    ]
                )
                * income_share
            )

            allocated_topup_credit = (
                float(
                    current_row[
                        "Top-up"
                    ]
                )
                * income_share
            )

            # This is the portion of dividend and other income that is
            # pooled into the Income Fund and then allocated to this sleeve.
            external_dividend_credit = (
                allocated_income_credit
                - cash_yield_generated
            )

        if bucket_type in (
            "growth",
            "dividend",
        ):
            calculated_closing = (
                capital_before_topup
                - topup_capital_withdrawal
            )
        else:
            calculated_closing = (
                opening_balance
                + allocated_income_credit
                - allocated_client_withdrawal
                + allocated_topup_credit
            )

        reconciliation = (
            calculated_closing
            - closing_balance
        )

        rows.append(
            {
                "Year": year,
                "Opening Balance": opening_balance,
                "Capital Growth Rate": capital_growth_rate,
                "Capital Growth": capital_growth,
                "Cash Yield Rate": cash_yield_rate,
                "Cash Yield Generated": cash_yield_generated,
                "Capital Before Top-Up": capital_before_topup,
                "Top-Up Capital Withdrawal": topup_capital_withdrawal,
                "Allocated Income Credit": allocated_income_credit,
                "External Income Credit": external_dividend_credit,
                "Allocated Client Withdrawal": allocated_client_withdrawal,
                "Allocated Top-Up Credit": allocated_topup_credit,
                "Calculated Closing Balance": calculated_closing,
                "Actual Closing Balance": closing_balance,
                "Reconciliation": reconciliation,
            }
        )

    return pd.DataFrame(
        rows
    )


def create_bucket_calculation_chart(
    bucket_df,
    display_name,
    bucket_type=None,
):
    """
    Create an interactive two-part calculation chart for one portfolio sleeve.

    Upper chart:
    - Closing portfolio balance only

    Lower chart:
    - Annual calculation flows that apply to the sleeve

    Opening balances remain available in the detailed calculation tables
    for audit purposes, but are intentionally omitted from charts to
    avoid visual duplication and confusion.
    """

    if bucket_type is None:
        bucket_type = "growth"

    # =================================================
    # CLOSING BALANCE CHART
    # =================================================

    balance_chart = (
        alt.Chart(
            bucket_df
        )
        .mark_line(
            strokeWidth=3,
            point=True,
            color="#D6AA2B",
        )
        .encode(
            x=alt.X(
                "Year:Q",
                title="Year",
                axis=alt.Axis(
                    tickMinStep=1,
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            y=alt.Y(
                "Actual Closing Balance:Q",
                title="Closing Portfolio Balance (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:Q",
                    title="Year",
                    format=".0f",
                ),
                alt.Tooltip(
                    "Actual Closing Balance:Q",
                    title="Closing Balance",
                    format=",.0f",
                ),
            ],
        )
        .properties(
            title=display_name,
            height=300,
        )
    )

    # =================================================
    # RELEVANT CALCULATION FLOWS
    # =================================================

    if bucket_type == "growth":

        flow_specs = [
            (
                "Capital Growth",
                "Capital Growth",
                1.0,
            ),
            (
                "Top-Up Capital Withdrawal",
                "Top-Up Capital Withdrawal",
                -1.0,
            ),
        ]

    elif bucket_type == "dividend":

        flow_specs = [
            (
                "Capital Growth",
                "Capital Growth",
                1.0,
            ),
            (
                "Cash Yield Generated",
                "Dividend Income Generated",
                1.0,
            ),
            (
                "Top-Up Capital Withdrawal",
                "Top-Up Capital Withdrawal",
                -1.0,
            ),
        ]

    else:

        flow_specs = [
            (
                "Cash Yield Generated",
                "Fund Yield Generated",
                1.0,
            ),
            (
                "External Income Credit",
                "External Income Credit",
                1.0,
            ),
            (
                "Allocated Top-Up Credit",
                "Allocated Top-Up Credit",
                1.0,
            ),
            (
                "Allocated Client Withdrawal",
                "Allocated Client Withdrawal",
                -1.0,
            ),
        ]

    flow_rows = []

    for _, row in bucket_df.iterrows():

        year = int(
            row["Year"]
        )

        for (
            source_column,
            flow_label,
            direction,
        ) in flow_specs:

            amount = float(
                row[
                    source_column
                ]
            )

            flow_rows.append(
                {
                    "Year": year,
                    "Flow Type": flow_label,
                    "Amount": amount,
                    "Signed Amount":
                        amount * direction,
                }
            )

    flow_long = pd.DataFrame(
        flow_rows
    )

    zero_rule = (
        alt.Chart(
            pd.DataFrame(
                {
                    "Zero": [
                        0.0
                    ]
                }
            )
        )
        .mark_rule(
            color="#69707D",
            strokeWidth=1,
        )
        .encode(
            y="Zero:Q"
        )
    )

    flow_chart = (
        alt.Chart(
            flow_long
        )
        .mark_bar(
            opacity=0.9,
        )
        .encode(
            x=alt.X(
                "Year:O",
                title="Year",
                axis=alt.Axis(
                    labelAngle=0,
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            xOffset=alt.XOffset(
                "Flow Type:N"
            ),
            y=alt.Y(
                "Signed Amount:Q",
                title="Annual Calculation Flow (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                ),
            ),
            color=alt.Color(
                "Flow Type:N",
                legend=alt.Legend(
                    title=None,
                    orient="bottom",
                    labelColor="#C9CED6",
                    columns=3,
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:O",
                    title="Year",
                ),
                alt.Tooltip(
                    "Flow Type:N",
                    title="Calculation",
                ),
                alt.Tooltip(
                    "Amount:Q",
                    title="Amount",
                    format=",.0f",
                ),
            ],
        )
        .properties(
            height=280,
            title="Annual Calculation Flow",
        )
    )

    combined_flow_chart = (
        zero_rule
        + flow_chart
    )

    return (
        alt.vconcat(
            balance_chart,
            combined_flow_chart,
            spacing=24,
        )
        .resolve_scale(
            y="independent",
            color="independent",
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
        .configure_axis(
            domainColor="#69707D",
            tickColor="#69707D",
        )
        .configure_title(
            color="#FFFFFF",
            fontSize=16,
            fontWeight="bold",
        )
    )


def build_bucket_summary_table(
    projection_df,
):
    """
    Create a compact summary across all seven model sleeves.
    """

    summary_rows = []

    for bucket_name, definition in BUCKET_DEFINITIONS.items():

        bucket_df = (
            build_bucket_calculation_table(
                projection_df,
                bucket_name,
            )
        )

        summary_rows.append(
            {
                "Portfolio":
                    definition[
                        "display_name"
                    ],
                "Starting Balance":
                    float(
                        bucket_df.iloc[0][
                            "Opening Balance"
                        ]
                    ),
                "Total Capital Growth":
                    float(
                        bucket_df[
                            "Capital Growth"
                        ].sum()
                    ),
                "Total Yield / Dividend Income Generated":
                    float(
                        bucket_df[
                            "Cash Yield Generated"
                        ].sum()
                    ),
                "Total Top-Up Capital Withdrawn":
                    float(
                        bucket_df[
                            "Top-Up Capital Withdrawal"
                        ].sum()
                    ),
                "Total Allocated Client Withdrawal":
                    float(
                        bucket_df[
                            "Allocated Client Withdrawal"
                        ].sum()
                    ),
                "Total Allocated Top-Up Credit":
                    float(
                        bucket_df[
                            "Allocated Top-Up Credit"
                        ].sum()
                    ),
                "Closing Balance":
                    float(
                        bucket_df.iloc[-1][
                            "Actual Closing Balance"
                        ]
                    ),
                "Maximum Reconciliation Difference":
                    float(
                        bucket_df[
                            "Reconciliation"
                        ].abs().max()
                    ),
            }
        )

    return pd.DataFrame(
        summary_rows
    )




# =================================================
# ADVANCED ANALYTICS HELPERS
# =================================================

def get_capital_exhaustion_years(projection_df):
    """
    Return the first year each external capital sleeve reaches zero.
    """

    exhaustion = {}

    for column, label in [
        ("Hedge Funds", "Hedge Funds"),
        ("Global Growth", "Global Growth"),
        ("Local Growth", "Local Growth"),
        ("External Growth 3", get_growth_sleeve_config()["third_name"]),
        ("Global Dividend", "Global Dividend"),
        ("Local Dividend", "Local Dividend"),
    ]:

        zero_rows = projection_df[
            (
                projection_df["Year"] > 0
            )
            & (
                projection_df[column]
                <= TOPUP_EPSILON
            )
        ]

        exhaustion[label] = (
            int(
                zero_rows.iloc[0]["Year"]
            )
            if not zero_rows.empty
            else None
        )

    return exhaustion


def build_risk_warnings(projection_df):
    """
    Build early-warning indicators for adviser review.
    """

    warnings = []

    initial_income_bucket = float(
        projection_df.iloc[0][
            "Income Bucket"
        ]
    )

    if initial_income_bucket > 0:

        low_income_rows = projection_df[
            (
                projection_df["Year"] > 0
            )
            & (
                projection_df["Income Bucket"]
                < initial_income_bucket * 0.25
            )
        ]

        if not low_income_rows.empty:

            warnings.append(
                (
                    "Income Fund Buffer",
                    int(
                        low_income_rows.iloc[0]["Year"]
                    ),
                    "Income Fund falls below 25% of its initial value.",
                )
            )

    growth_used = projection_df[
        (
            projection_df[
                "Top-up from Global Growth"
            ] > TOPUP_EPSILON
        )
        | (
            projection_df[
                "Top-up from Local Growth"
            ] > TOPUP_EPSILON
        )
        | (
            projection_df.get(
                "Top-up from External Growth 3",
                pd.Series(
                    0.0,
                    index=projection_df.index,
                ),
            )
            > TOPUP_EPSILON
        )
    ]

    if not growth_used.empty:

        warnings.append(
            (
                "Growth Capital Used",
                int(
                    growth_used.iloc[0]["Year"]
                ),
                "Income Fund top-ups begin drawing from Growth capital.",
            )
        )

    dividend_used = projection_df[
        (
            projection_df[
                "Top-up from Global Dividend"
            ] > TOPUP_EPSILON
        )
        | (
            projection_df[
                "Top-up from Local Dividend"
            ] > TOPUP_EPSILON
        )
    ]

    if not dividend_used.empty:

        warnings.append(
            (
                "Dividend Capital Used",
                int(
                    dividend_used.iloc[0]["Year"]
                ),
                "Income Fund top-ups begin drawing from Dividend capital.",
            )
        )

    unfunded = projection_df[
        projection_df[
            "Unfunded Top-up"
        ] > TOPUP_EPSILON
    ]

    if not unfunded.empty:

        warnings.append(
            (
                "Unfunded Top-Up",
                int(
                    unfunded.iloc[0]["Year"]
                ),
                "Required Income Fund top-up cannot be fully funded.",
            )
        )

    shortfall = projection_df[
        projection_df[
            "Withdrawal Shortfall"
        ] > TOPUP_EPSILON
    ]

    if not shortfall.empty:

        warnings.append(
            (
                "Income Shortfall",
                int(
                    shortfall.iloc[0]["Year"]
                ),
                "Scheduled client income can no longer be fully paid.",
            )
        )

    return warnings


def build_contribution_analysis(projection_df):
    """
    Calculate annual portfolio value contributions.
    Top-ups are internal transfers and are shown separately.
    """

    rows = []

    for year in range(
        1,
        int(
            projection_df[
                "Year"
            ].max()
        )
        + 1,
    ):

        previous_row = projection_df.loc[
            projection_df["Year"]
            == year - 1
        ].iloc[0]

        current_row = projection_df.loc[
            projection_df["Year"]
            == year
        ].iloc[0]

        capital_growth = (
            float(
                previous_row[
                    "Global Growth"
                ]
            )
            * (
                get_growth_sleeve_config()[
                    "first_return"
                ]
                / 100
            )
            + float(
                previous_row[
                    "Local Growth"
                ]
            )
            * (
                get_growth_sleeve_config()[
                    "second_return"
                ]
                / 100
            )
            + float(
                previous_row.get(
                    "External Growth 3",
                    0.0,
                )
            )
            * (
                get_growth_sleeve_config()[
                    "third_return"
                ]
                / 100
            )
            + float(
                previous_row[
                    "Global Dividend"
                ]
            )
            * (
                st.session_state[
                    "global_dividend_growth"
                ]
                / 100
            )
            + float(
                previous_row[
                    "Local Dividend"
                ]
            )
            * (
                st.session_state[
                    "local_dividend_growth"
                ]
                / 100
            )
            + float(
                previous_row[
                    "Hedge Funds"
                ]
            )
            * (
                st.session_state[
                    "hedge_fund_return"
                ]
                / 100
            )
        )

        rows.append(
            {
                "Year": year,
                "Capital Growth":
                    capital_growth,
                "Cash Income Generated":
                    float(
                        current_row[
                            "Income Generated"
                        ]
                    ),
                "Client Withdrawal":
                    -float(
                        current_row[
                            "Withdrawal"
                        ]
                    ),
                "Top-Up Transfer":
                    float(
                        current_row[
                            "Top-up"
                        ]
                    ),
                "Net Portfolio Change":
                    float(
                        current_row[
                            "Total Portfolio"
                        ]
                    )
                    - float(
                        previous_row[
                            "Total Portfolio"
                        ]
                    ),
            }
        )

    return pd.DataFrame(
        rows
    )


def create_contribution_chart(projection_df):
    """
    Interactive annual contribution chart.
    """

    df = build_contribution_analysis(
        projection_df
    )

    long_df = df[
        [
            "Year",
            "Capital Growth",
            "Cash Income Generated",
            "Client Withdrawal",
        ]
    ].melt(
        id_vars="Year",
        var_name="Contribution",
        value_name="Amount",
    )

    return (
        alt.Chart(
            long_df
        )
        .mark_bar()
        .encode(
            x=alt.X(
                "Year:O",
                title="Year",
                axis=alt.Axis(
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            y=alt.Y(
                "Amount:Q",
                title="Annual Contribution (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                    gridColor="#2C3138",
                ),
            ),
            color=alt.Color(
                "Contribution:N",
                legend=alt.Legend(
                    title=None,
                    orient="bottom",
                    labelColor="#C9CED6",
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Year:O",
                    title="Year",
                ),
                alt.Tooltip(
                    "Contribution:N",
                    title="Contribution",
                ),
                alt.Tooltip(
                    "Amount:Q",
                    title="Amount",
                    format=",.0f",
                ),
            ],
        )
        .properties(
            height=360,
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
    )


def run_projection_with_sequence_adjustments(
    overrides=None,
    sequence_adjustments=None,
):
    """
    Run a projection with temporary assumption overrides and
    optional year-specific return shocks.
    """

    overrides = (
        overrides
        or {}
    )

    original_values = {
        key:
            copy.deepcopy(
                st.session_state.get(
                    key
                )
            )
        for key in overrides
    }

    had_sequence = (
        "_return_sequence_adjustments"
        in st.session_state
    )

    original_sequence = copy.deepcopy(
        st.session_state.get(
            "_return_sequence_adjustments",
            {}
        )
    )

    try:

        for key, value in overrides.items():
            st.session_state[key] = value

        st.session_state[
            "_return_sequence_adjustments"
        ] = (
            sequence_adjustments
            or {}
        )

        return (
            build_living_annuity_projection()
        )

    finally:

        for key, value in original_values.items():

            if value is None:
                st.session_state.pop(
                    key,
                    None,
                )
            else:
                st.session_state[
                    key
                ] = value

        if had_sequence:
            st.session_state[
                "_return_sequence_adjustments"
            ] = original_sequence
        else:
            st.session_state.pop(
                "_return_sequence_adjustments",
                None,
            )



def get_stress_test_explanations():
    """
    Return plain-language explanations of each standard stress-test scenario.
    """

    return {
        "Base Case": (
            "Uses the current live assumptions exactly as entered in the model. "
            "This is the reference scenario against which all stress cases are compared."
        ),

        "Returns -2%": (
            "Reduces the annual capital-growth assumption of Global Growth, Local Growth, "
            "Global Dividend, Local Dividend and Hedge Funds by 2 percentage points for "
            "every projection year. Dividend yields and Income Fund yields remain unchanged. "
            "This tests the effect of a moderate, persistent reduction in capital returns."
        ),

        "Returns -4%": (
            "Reduces the annual capital-growth assumption of Global Growth, Local Growth, "
            "Global Dividend, Local Dividend and Hedge Funds by 4 percentage points for "
            "every projection year. Dividend yields and Income Fund yields remain unchanged. "
            "This is a more severe long-term capital-return stress than the Returns -2% scenario."
        ),

        "Dividend Yield Shock": (
            "Reduces the Global Dividend yield by 1.5 percentage points and the Local Dividend "
            "yield by 3 percentage points, subject to a minimum yield of 0%. Capital-growth "
            "assumptions remain unchanged. This tests how lower dividend cash flows affect "
            "the Income Fund, top-up requirements and long-term income sustainability."
        ),

        "Higher Income Escalation": (
            "Increases both the Years 0-5 and Year 6+ annual income-escalation assumptions "
            "by 2 percentage points. Investment-return assumptions remain unchanged. "
            "This tests the effect of faster-growing client income requirements on the "
            "Income Fund, capital top-ups and portfolio sustainability."
        ),

        "Early Sequence Shock": (
            "Applies additional return shocks of -15 percentage points in Year 1, "
            "-10 percentage points in Year 2 and -5 percentage points in Year 3 to the "
            "capital-growth rates of the Growth, Dividend and Hedge portfolios. Normal "
            "return assumptions resume thereafter. This tests sequence-of-returns risk, "
            "where poor returns occur early while withdrawals are already being paid."
        ),

        "Combined Downside": (
            "Combines several adverse assumptions at the same time. Capital-growth assumptions "
            "for Global Growth, Local Growth, Global Dividend, Local Dividend and Hedge Funds "
            "are reduced by 3 percentage points. Global Dividend yield is reduced by 1 percentage "
            "point, Local Dividend yield by 2 percentage points, and both income-escalation "
            "assumptions are increased by 1 percentage point. In addition, Year 1 receives an "
            "extra -10 percentage point return shock and Year 2 an extra -7 percentage point "
            "return shock. This is the broadest downside stress and tests the model under "
            "simultaneously weaker returns, lower dividend income, higher spending growth and "
            "poor early sequencing."
        ),
    }


def build_stress_test_results():
    """
    Run the standard downside stress-test suite.
    """

    scenarios = [
        (
            "Base Case",
            {},
            {},
        ),
        (
            "Returns -2%",
            {
                "global_growth_return":
                    st.session_state["global_growth_return"] - 2.0,
                "local_growth_return":
                    st.session_state["local_growth_return"] - 2.0,
                "external_growth_1_return":
                    st.session_state["external_growth_1_return"] - 2.0,
                "external_growth_2_return":
                    st.session_state["external_growth_2_return"] - 2.0,
                "external_growth_3_return":
                    st.session_state["external_growth_3_return"] - 2.0,
                "global_dividend_growth":
                    st.session_state["global_dividend_growth"] - 2.0,
                "local_dividend_growth":
                    st.session_state["local_dividend_growth"] - 2.0,
                "hedge_fund_return":
                    st.session_state["hedge_fund_return"] - 2.0,
            },
            {},
        ),
        (
            "Returns -4%",
            {
                "global_growth_return":
                    st.session_state["global_growth_return"] - 4.0,
                "local_growth_return":
                    st.session_state["local_growth_return"] - 4.0,
                "external_growth_1_return":
                    st.session_state["external_growth_1_return"] - 4.0,
                "external_growth_2_return":
                    st.session_state["external_growth_2_return"] - 4.0,
                "external_growth_3_return":
                    st.session_state["external_growth_3_return"] - 4.0,
                "global_dividend_growth":
                    st.session_state["global_dividend_growth"] - 4.0,
                "local_dividend_growth":
                    st.session_state["local_dividend_growth"] - 4.0,
                "hedge_fund_return":
                    st.session_state["hedge_fund_return"] - 4.0,
            },
            {},
        ),
        (
            "Dividend Yield Shock",
            {
                "global_dividend_yield":
                    max(
                        0.0,
                        st.session_state["global_dividend_yield"] - 1.5,
                    ),
                "local_dividend_yield":
                    max(
                        0.0,
                        st.session_state["local_dividend_yield"] - 3.0,
                    ),
            },
            {},
        ),
        (
            "Higher Income Escalation",
            {
                "income_escalation_0_5":
                    st.session_state["income_escalation_0_5"] + 2.0,
                "income_escalation_5_plus":
                    st.session_state["income_escalation_5_plus"] + 2.0,
            },
            {},
        ),
        (
            "Early Sequence Shock",
            {},
            {
                1: -0.15,
                2: -0.10,
                3: -0.05,
            },
        ),
        (
            "Combined Downside",
            {
                "global_growth_return":
                    st.session_state["global_growth_return"] - 3.0,
                "local_growth_return":
                    st.session_state["local_growth_return"] - 3.0,
                "external_growth_1_return":
                    st.session_state["external_growth_1_return"] - 3.0,
                "external_growth_2_return":
                    st.session_state["external_growth_2_return"] - 3.0,
                "external_growth_3_return":
                    st.session_state["external_growth_3_return"] - 3.0,
                "global_dividend_growth":
                    st.session_state["global_dividend_growth"] - 3.0,
                "local_dividend_growth":
                    st.session_state["local_dividend_growth"] - 3.0,
                "hedge_fund_return":
                    st.session_state["hedge_fund_return"] - 3.0,
                "global_dividend_yield":
                    max(
                        0.0,
                        st.session_state["global_dividend_yield"] - 1.0,
                    ),
                "local_dividend_yield":
                    max(
                        0.0,
                        st.session_state["local_dividend_yield"] - 2.0,
                    ),
                "income_escalation_0_5":
                    st.session_state["income_escalation_0_5"] + 1.0,
                "income_escalation_5_plus":
                    st.session_state["income_escalation_5_plus"] + 1.0,
            },
            {
                1: -0.10,
                2: -0.07,
            },
        ),
    ]

    results = []
    projections = {}

    for (
        name,
        overrides,
        sequence,
    ) in scenarios:

        projection = (
            run_projection_with_sequence_adjustments(
                overrides=overrides,
                sequence_adjustments=sequence,
            )
        )

        projections[
            name
        ] = projection

        sustainability = (
            build_sustainability_metrics(
                projection
            )
        )

        results.append(
            {
                "Scenario": name,
                "Final Capital":
                    float(
                        projection.iloc[-1][
                            "Total Portfolio"
                        ]
                    ),
                "Total Income Paid":
                    float(
                        projection[
                            "Withdrawal"
                        ].sum()
                    ),
                "First Shortfall Year":
                    sustainability[
                        "first_shortfall_year"
                    ],
                "Depletion Year":
                    sustainability[
                        "depletion_year"
                    ],
                "Total Income Shortfall":
                    sustainability[
                        "total_shortfall"
                    ],
            }
        )

    return (
        pd.DataFrame(
            results
        ),
        projections,
    )


def solve_no_shortfall_drawdown(
    min_drawdown=2.5,
    max_drawdown=17.5,
    iterations=70,
):
    """
    Maximum common drawdown rate with no withdrawal shortfall.
    """

    low = min_drawdown
    high = max_drawdown

    best_rate = low
    best_projection = (
        run_projection_with_overrides(
            {
                "withdrawal_rate_0_5":
                    low,
                "withdrawal_rate_5_plus":
                    low,
            }
        )
    )

    for _ in range(
        iterations
    ):

        mid = (
            low + high
        ) / 2

        projection = (
            run_projection_with_overrides(
                {
                    "withdrawal_rate_0_5":
                        mid,
                    "withdrawal_rate_5_plus":
                        mid,
                }
            )
        )

        has_shortfall = (
            projection[
                "Withdrawal Shortfall"
            ].sum()
            > TOPUP_EPSILON
        )

        if has_shortfall:
            high = mid
        else:
            best_rate = mid
            best_projection = projection
            low = mid

    return {
        "drawdown": best_rate,
        "projection": best_projection,
        "final_capital":
            float(
                best_projection.iloc[-1][
                    "Total Portfolio"
                ]
            ),
    }


def solve_min_income_buffer_drawdown(
    minimum_income_bucket,
    min_drawdown=2.5,
    max_drawdown=17.5,
    iterations=70,
):
    """
    Maximum common drawdown rate that keeps the Income Bucket
    above a selected minimum value throughout the projection.
    """

    low = min_drawdown
    high = max_drawdown
    best_rate = low

    best_projection = (
        run_projection_with_overrides(
            {
                "withdrawal_rate_0_5":
                    low,
                "withdrawal_rate_5_plus":
                    low,
            }
        )
    )

    for _ in range(
        iterations
    ):

        mid = (
            low + high
        ) / 2

        projection = (
            run_projection_with_overrides(
                {
                    "withdrawal_rate_0_5":
                        mid,
                    "withdrawal_rate_5_plus":
                        mid,
                }
            )
        )

        min_bucket = float(
            projection[
                "Income Bucket"
            ].min()
        )

        no_shortfall = (
            projection[
                "Withdrawal Shortfall"
            ].sum()
            <= TOPUP_EPSILON
        )

        if (
            min_bucket
            >= minimum_income_bucket
            and no_shortfall
        ):
            best_rate = mid
            best_projection = projection
            low = mid
        else:
            high = mid

    return {
        "drawdown": best_rate,
        "projection": best_projection,
        "final_capital":
            float(
                best_projection.iloc[-1][
                    "Total Portfolio"
                ]
            ),
        "minimum_income_bucket":
            float(
                best_projection[
                    "Income Bucket"
                ].min()
            ),
    }


def build_income_capital_frontier():
    """
    Build a compact income versus final-capital trade-off table.
    """

    rates = [
        2.5,
        3.5,
        4.5,
        5.5,
        6.5,
        7.5,
        8.5,
        9.5,
        10.5,
        11.5,
        12.5,
        13.5,
        14.5,
        15.5,
        16.5,
        17.5,
    ]

    rows = []

    for rate in rates:

        projection = (
            run_projection_with_overrides(
                {
                    "withdrawal_rate_0_5":
                        rate,
                    "withdrawal_rate_5_plus":
                        rate,
                }
            )
        )

        sustainability = (
            build_sustainability_metrics(
                projection
            )
        )

        rows.append(
            {
                "Drawdown (%)": rate,
                "Initial Annual Income":
                    float(
                        st.session_state[
                            "initial_investment"
                        ]
                    )
                    * rate
                    / 100,
                "Final Capital":
                    float(
                        projection.iloc[-1][
                            "Total Portfolio"
                        ]
                    ),
                "Total Income Paid":
                    float(
                        projection[
                            "Withdrawal"
                        ].sum()
                    ),
                "First Shortfall Year":
                    sustainability[
                        "first_shortfall_year"
                    ],
            }
        )

    return pd.DataFrame(
        rows
    )


def optimise_drawdown_and_escalation(
    target_final_capital,
):
    """
    Grid-search a common drawdown and common escalation rate.
    Preference is highest initial annual income, then highest escalation,
    while meeting final capital and avoiding income shortfall.
    """

    drawdowns = [
        2.5 + 0.5 * i
        for i in range(
            31
        )
    ]

    escalations = [
        0.0 + 0.5 * i
        for i in range(
            17
        )
    ]

    best = None

    for drawdown in drawdowns:

        for escalation in escalations:

            projection = (
                run_projection_with_overrides(
                    {
                        "withdrawal_rate_0_5":
                            drawdown,
                        "withdrawal_rate_5_plus":
                            drawdown,
                        "income_escalation_0_5":
                            escalation,
                        "income_escalation_5_plus":
                            escalation,
                    }
                )
            )

            final_capital = float(
                projection.iloc[-1][
                    "Total Portfolio"
                ]
            )

            no_shortfall = (
                projection[
                    "Withdrawal Shortfall"
                ].sum()
                <= TOPUP_EPSILON
            )

            if (
                final_capital
                >= target_final_capital
                and no_shortfall
            ):

                score = (
                    drawdown,
                    escalation,
                )

                if (
                    best is None
                    or score
                    > best[
                        "score"
                    ]
                ):
                    best = {
                        "score": score,
                        "drawdown":
                            drawdown,
                        "escalation":
                            escalation,
                        "projection":
                            projection,
                        "final_capital":
                            final_capital,
                    }

    return best


def build_calculation_excel_export(
    projection_df,
):
    """
    Export all model calculation schedules to a formatted Excel workbook.
    """

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl",
    ) as writer:

        projection_df.to_excel(
            writer,
            sheet_name="Full Projection",
            index=False,
        )

        build_model_audit_table(
            projection_df
        ).to_excel(
            writer,
            sheet_name="Audit",
            index=False,
        )

        topup_df = projection_df[
            projection_df[
                "Top-up Required"
            ] > 0
        ]

        topup_df.to_excel(
            writer,
            sheet_name="Top-Up Waterfall",
            index=False,
        )

        build_contribution_analysis(
            projection_df
        ).to_excel(
            writer,
            sheet_name="Contributions",
            index=False,
        )

        for bucket_name, definition in (
            BUCKET_DEFINITIONS.items()
        ):

            if (
                bucket_name == "External Growth 3"
                and (
                    not use_external_growth_funds()
                    or get_growth_sleeve_config()["third_weight"] <= 0
                )
            ):
                continue

            bucket_df = (
                build_bucket_calculation_table(
                    projection_df,
                    bucket_name,
                )
            )

            safe_sheet = (
                get_bucket_display_name(selected_bucket)[:31]
            )

            bucket_df.to_excel(
                writer,
                sheet_name=safe_sheet,
                index=False,
            )

        workbook = writer.book

        for sheet in workbook.worksheets:

            sheet.sheet_view.showGridLines = False
            sheet.freeze_panes = "A2"

            for cell in sheet[1]:

                cell.font = cell.font.copy(
                    bold=True,
                    color="FFFFFF",
                )

                cell.fill = cell.fill.copy(
                    fill_type="solid",
                    fgColor="11151C",
                )

            for column_cells in sheet.columns:

                width = min(
                    max(
                        len(
                            str(
                                cell.value
                                if cell.value
                                is not None
                                else ""
                            )
                        )
                        for cell
                        in column_cells
                    )
                    + 2,
                    35,
                )

                sheet.column_dimensions[
                    column_cells[
                        0
                    ].column_letter
                ].width = width

    output.seek(
        0
    )

    return output.getvalue()


def build_client_suitability_summary(
    projection_df,
):
    """
    Compact decision summary for adviser/client use.
    """

    sustainability = (
        build_sustainability_metrics(
            projection_df
        )
    )

    exhaustion = (
        get_capital_exhaustion_years(
            projection_df
        )
    )

    dividend_used = (
        (
            projection_df[
                "Top-up from Global Dividend"
            ].sum()
            + projection_df[
                "Top-up from Local Dividend"
            ].sum()
        )
        > TOPUP_EPSILON
    )

    first_capital_stress_candidates = [
        year
        for year in exhaustion.values()
        if year is not None
    ]

    first_capital_stress = (
        min(
            first_capital_stress_candidates
        )
        if first_capital_stress_candidates
        else None
    )

    return {
        "status":
            sustainability[
                "status_text"
            ],
        "first_capital_stress":
            first_capital_stress,
        "dividend_capital_used":
            dividend_used,
        "final_capital":
            float(
                projection_df.iloc[-1][
                    "Total Portfolio"
                ]
            ),
        "total_income_paid":
            float(
                projection_df[
                    "Withdrawal"
                ].sum()
            ),
    }




# =================================================
# GROWTH STRUCTURE HELPERS
# =================================================

def use_external_growth_funds():
    return (
        st.session_state.get(
            "growth_structure",
            "SAAM Growth Portfolios",
        )
        == "External Growth Funds"
    )


def get_growth_sleeve_config():
    """
    Return the active Growth structure.

    SAAM mode:
    - Global Growth
    - Local Growth

    External mode:
    - External Growth Fund 1
    - External Growth Fund 2
    - External Growth Fund 3

    All three external funds are optional. A fund with 0% allocation
    remains inactive and does not participate in Growth-tier top-ups.
    """

    if use_external_growth_funds():

        return {
            "first_name":
                st.session_state.get(
                    "external_growth_1_name",
                    "External Growth Fund 1",
                ).strip()
                or "External Growth Fund 1",
            "second_name":
                st.session_state.get(
                    "external_growth_2_name",
                    "External Growth Fund 2",
                ).strip()
                or "External Growth Fund 2",
            "third_name":
                st.session_state.get(
                    "external_growth_3_name",
                    "External Growth Fund 3",
                ).strip()
                or "External Growth Fund 3",
            "first_weight":
                float(
                    st.session_state.get(
                        "external_growth_1_weight",
                        0.0,
                    )
                ),
            "second_weight":
                float(
                    st.session_state.get(
                        "external_growth_2_weight",
                        0.0,
                    )
                ),
            "third_weight":
                float(
                    st.session_state.get(
                        "external_growth_3_weight",
                        0.0,
                    )
                ),
            "first_return":
                float(
                    st.session_state.get(
                        "external_growth_1_return",
                        0.0,
                    )
                ),
            "second_return":
                float(
                    st.session_state.get(
                        "external_growth_2_return",
                        0.0,
                    )
                ),
            "third_return":
                float(
                    st.session_state.get(
                        "external_growth_3_return",
                        0.0,
                    )
                ),
            "mode":
                "External Growth Funds",
        }

    return {
        "first_name":
            "SAAM Global Growth Portfolio",
        "second_name":
            "SAAM Local Growth Portfolio",
        "third_name":
            "External Growth Fund 3",
        "first_weight":
            float(
                st.session_state.get(
                    "global_growth_weight",
                    0.0,
                )
            ),
        "second_weight":
            float(
                st.session_state.get(
                    "local_growth_weight",
                    0.0,
                )
            ),
        "third_weight":
            0.0,
        "first_return":
            float(
                st.session_state.get(
                    "global_growth_return",
                    0.0,
                )
            ),
        "second_return":
            float(
                st.session_state.get(
                    "local_growth_return",
                    0.0,
                )
            ),
        "third_return":
            0.0,
        "mode":
            "SAAM Growth Portfolios",
    }


def sync_growth_structure_weights():
    if use_external_growth_funds():
        st.session_state["global_growth_weight"] = 0.0
        st.session_state["local_growth_weight"] = 0.0
    else:
        st.session_state["external_growth_1_weight"] = 0.0
        st.session_state["external_growth_2_weight"] = 0.0
        st.session_state["external_growth_3_weight"] = 0.0


def get_total_portfolio_weight():
    """
    Total allocation using whichever Growth structure is currently active.
    """

    growth_config = get_growth_sleeve_config()

    return (
        growth_config["first_weight"]
        + growth_config["second_weight"]
        + growth_config["third_weight"]
        + float(st.session_state["global_dividend_weight"])
        + float(st.session_state["local_dividend_weight"])
        + float(st.session_state["hedge_fund_weight"])
        + float(st.session_state["alternative_income_weight"])
        + float(st.session_state["stable_income_weight"])
    )



def get_bucket_display_name(bucket_name):
    if bucket_name == "Global Growth":
        return get_growth_sleeve_config()["first_name"]
    if bucket_name == "Local Growth":
        return get_growth_sleeve_config()["second_name"]
    if bucket_name == "External Growth 3":
        return get_growth_sleeve_config()["third_name"]
    return BUCKET_DEFINITIONS[bucket_name]["display_name"]



# =================================================
# SA ASSET MANAGEMENT BRANDING
# =================================================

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
            font-size: 1.25rem;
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


# =================================================
# SIDEBAR
# =================================================

with st.sidebar:

    st.image(
        "Assets/saam_logo.png",
        width="stretch",
    )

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
            "Calculations",
            "Stress Tests",
            "Scenarios",
            "Optimiser",
            "Report",
        ],
        label_visibility="collapsed",
    )

    st.markdown("---")

    st.caption("SA Asset Management")
    st.caption("Investment Planning Tools")


# =================================================
# MAIN LOGO
# =================================================

logo_col1, logo_col2, logo_col3 = st.columns([1, 2, 1])

with logo_col2:
    st.image(
        "Assets/saam_logo.png",
        width="stretch",
    )


# =================================================
# MAIN HEADER
# =================================================

st.markdown(
    '<div class="saam-header">'
    '<div class="saam-title">Living Annuity Planner</div>'
    '<div class="saam-subtitle">'
    'Living Annuity Planning & Sustainability Analysis'
    '</div>'
    '</div>',
    unsafe_allow_html=True,
)


# =================================================
# OVERVIEW PAGE
# =================================================

if page == "Overview":

    st.caption(
        f"Model Version: {MODEL_VERSION} | "
        f"Calculation Engine Updated: {MODEL_UPDATED}"
    )


    st.markdown(
        '<div class="section-title">'
        'Client & Investment Overview'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        investment = persistent_number_input(
            label="Initial Investment (R)",
            key="initial_investment",
            min_value=0,
            step=100_000,
        )

    with col2:
        drawdown = persistent_number_input(
            label="Initial Drawdown (%)",
            key="withdrawal_rate_0_5",
            min_value=2.5,
            max_value=17.5,
            step=0.25,
            format="%.2f",
        )

    with col3:
        escalation = persistent_number_input(
            label="Income Escalation (%)",
            key="income_escalation_0_5",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

    with col4:
        horizon = persistent_number_input(
            label="Projection Period (Years)",
            key="projection_horizon",
            min_value=5,
            max_value=40,
            step=1,
        )

    annual_income = investment * drawdown / 100
    monthly_income = annual_income / 12

    st.write("")

    st.markdown(
        '<div class="section-title">'
        'Key Portfolio Metrics'
        '</div>',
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

    # =================================================
    # LIVE MODEL HEALTH / STATUS
    # =================================================

    overview_total_weight = get_total_portfolio_weight()

    allocation_valid = (
        abs(
            overview_total_weight
            - 100.0
        )
        <= 0.001
    )

    if allocation_valid:

        overview_projection = (
            build_living_annuity_projection()
        )

        overview_sustainability = (
            build_sustainability_metrics(
                overview_projection
            )
        )

        overview_audit = (
            build_model_audit_table(
                overview_projection
            )
        )

        audit_tolerance = 0.01

        portfolio_reconciled = (
            overview_audit[
                "Portfolio Reconciliation"
            ].abs().max()
            <= audit_tolerance
        )

        topup_reconciled = (
            overview_audit[
                "Top-Up Reconciliation"
            ].abs().max()
            <= audit_tolerance
        )

        withdrawal_reconciled = (
            overview_audit[
                "Withdrawal Reconciliation"
            ].abs().max()
            <= audit_tolerance
        )

        if (
            portfolio_reconciled
            and topup_reconciled
            and withdrawal_reconciled
        ):
            audit_status = "Passed"
            audit_icon = "✅"
        else:
            audit_status = "Check Required"
            audit_icon = "⚠️"

        sustainability_text = (
            overview_sustainability[
                "status_text"
            ]
        )

        if (
            overview_sustainability[
                "status"
            ]
            == "Sustainable"
        ):
            sustainability_icon = "✅"

        elif (
            overview_sustainability[
                "status"
            ]
            == "Income Shortfall"
        ):
            sustainability_icon = "⚠️"

        else:
            sustainability_icon = "❌"

        first_shortfall_text = (
            f"Year "
            f"{overview_sustainability['first_shortfall_year']}"
            if overview_sustainability[
                "first_shortfall_year"
            ]
            is not None
            else "None"
        )

        status_col1, status_col2, status_col3, status_col4 = (
            st.columns(4)
        )

        status_col1.metric(
            "Portfolio Allocation",
            "Valid",
            delta="100.00%",
        )

        status_col2.metric(
            "Projection Engine",
            "Active",
        )

        status_col3.metric(
            "Model Reconciliation",
            audit_status,
        )

        status_col4.metric(
            "Income Sustainability",
            overview_sustainability[
                "status"
            ],
        )

        st.markdown(
            f"""
            <div class="info-card">
                <strong>Live Model Health</strong><br><br>
                ✅ <strong>Portfolio Allocation:</strong>
                Valid at {overview_total_weight:.2f}%<br>
                ✅ <strong>Projection Engine:</strong>
                Active through Year {int(st.session_state["projection_horizon"])}<br>
                {audit_icon} <strong>Portfolio Reconciliation:</strong>
                {"Passed" if portfolio_reconciled else "Check Required"}<br>
                {audit_icon} <strong>Top-Up Reconciliation:</strong>
                {"Passed" if topup_reconciled else "Check Required"}<br>
                {audit_icon} <strong>Withdrawal Reconciliation:</strong>
                {"Passed" if withdrawal_reconciled else "Check Required"}<br>
                {sustainability_icon} <strong>Sustainability:</strong>
                {sustainability_text}<br>
                <strong>First Income Shortfall:</strong>
                {first_shortfall_text}
            </div>
            """,
            unsafe_allow_html=True,
        )

    else:

        st.markdown(
            f"""
            <div class="info-card">
                <strong>Live Model Health</strong><br><br>
                ⚠️ <strong>Portfolio Allocation:</strong>
                Invalid at {overview_total_weight:.2f}%<br>
                ⏸️ <strong>Projection Engine:</strong>
                Waiting for a valid 100% allocation<br>
                ⏸️ <strong>Model Reconciliation:</strong>
                Not tested<br>
                ⏸️ <strong>Sustainability:</strong>
                Not calculated
            </div>
            """,
            unsafe_allow_html=True,
        )


# =================================================
# PORTFOLIO PAGE
# =================================================

elif page == "Portfolio":

    st.markdown("### Growth Portfolio Structure")

    selected_growth_structure = st.radio(
        "Select the Growth Portfolio structure",
        ["SAAM Growth Portfolios", "External Growth Funds"],
        index=(
            1
            if st.session_state.get(
                "growth_structure",
                "SAAM Growth Portfolios",
            )
            == "External Growth Funds"
            else 0
        ),
        horizontal=True,
        key="_growth_structure_selector",
    )

    if (
        st.session_state.get(
            "growth_structure",
            "SAAM Growth Portfolios",
        )
        != selected_growth_structure
    ):
        st.session_state["growth_structure"] = selected_growth_structure
        sync_growth_structure_weights()

    if use_external_growth_funds():
        st.info(
            "The SA Asset Management Global Growth and Local Growth portfolios "
            "are replaced by two adviser-selected Growth funds. Return assumptions "
            "for these funds are adviser-selected modelling assumptions."
        )

        ext1, ext2, ext3 = st.columns(3)

        with ext1:
            persistent_text_input(
                label="External Growth Fund 1 Name",
                key="external_growth_1_name",
                placeholder="Enter fund name",
            )

            persistent_number_input(
                label="External Growth Fund 1 Allocation (%)",
                key="external_growth_1_weight",
                min_value=0.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        with ext2:
            persistent_text_input(
                label="External Growth Fund 2 Name",
                key="external_growth_2_name",
                placeholder="Enter fund name",
            )

            persistent_number_input(
                label="External Growth Fund 2 Allocation (%)",
                key="external_growth_2_weight",
                min_value=0.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        with ext3:
            persistent_text_input(
                label="External Growth Fund 3 Name",
                key="external_growth_3_name",
                placeholder="Enter fund name",
            )

            persistent_number_input(
                label="External Growth Fund 3 Allocation (%)",
                key="external_growth_3_weight",
                min_value=0.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        st.caption(
            "All three External Growth Funds are optional. Funds with a 0% "
            "allocation remain inactive. Global Growth and Local Growth are "
            "automatically set to 0% while External Growth Funds are selected."
        )
    else:
        st.caption(
            "The standard SA Asset Management Global Growth and Local Growth "
            "portfolios are active."
        )


    st.markdown(
        '<div class="section-title">'
        'Portfolio Allocation'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Allocate the initial Living Annuity investment "
        "across the seven SA Asset Management portfolio sleeves."
    )

    initial_investment = st.session_state["initial_investment"]

    left, right = st.columns(
        2,
        gap="large",
    )

    with left:

        st.markdown("#### Growth Portfolios")

        if use_external_growth_funds():

            growth_config = get_growth_sleeve_config()

            st.metric(
                growth_config["first_name"],
                f"{growth_config['first_weight']:.2f}%",
            )

            st.metric(
                growth_config["second_name"],
                f"{growth_config['second_weight']:.2f}%",
            )

            if (
                growth_config["third_weight"] > 0
                or use_external_growth_funds()
            ):
                st.metric(
                    growth_config["third_name"],
                    f"{growth_config['third_weight']:.2f}%",
                )

        else:

            persistent_number_input(
                label="Global Growth Portfolio (%)",
                key="global_growth_weight",
                min_value=0.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

            persistent_number_input(
                label="Local Growth Portfolio (%)",
                key="local_growth_weight",
                min_value=0.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        st.markdown("#### Dividend Portfolios")

        persistent_number_input(
            label="Global Dividend Portfolio (%)",
            key="global_dividend_weight",
            min_value=0.0,
            max_value=100.0,
            step=0.25,
            format="%.2f",
        )

        persistent_number_input(
            label="Local Dividend Portfolio (%)",
            key="local_dividend_weight",
            min_value=0.0,
            max_value=100.0,
            step=0.25,
            format="%.2f",
        )

    with right:

        st.markdown(
            "#### Diversifying & Income Portfolios"
        )

        persistent_number_input(
            label="Hedge Funds (%)",
            key="hedge_fund_weight",
            min_value=0.0,
            max_value=100.0,
            step=0.25,
            format="%.2f",
        )

        persistent_number_input(
            label="Alternative Income Funds (%)",
            key="alternative_income_weight",
            min_value=0.0,
            max_value=100.0,
            step=0.25,
            format="%.2f",
        )

        persistent_number_input(
            label="Stable Income Fund (%)",
            key="stable_income_weight",
            min_value=0.0,
            max_value=100.0,
            step=0.25,
            format="%.2f",
        )

    total_weight = get_total_portfolio_weight()

    st.write("")

    total_col, status_col = st.columns([1, 2])

    with total_col:
        st.metric(
            "Total Portfolio Allocation",
            f"{total_weight:.2f}%",
        )

    with status_col:

        if abs(total_weight - 100.0) < 0.001:

            st.success(
                "Portfolio allocation is valid and totals 100.00%."
            )

        elif total_weight > 100:

            st.error(
                f"Portfolio is over-allocated by "
                f"{total_weight - 100:.2f}%."
            )

        else:

            st.warning(
                f"{100 - total_weight:.2f}% remains unallocated."
            )

    st.write("")
    st.markdown("### Investment Allocation")

    growth_config = get_growth_sleeve_config()

    portfolio_data = [
        (
            growth_config["first_name"],
            growth_config["first_weight"],
        ),
        (
            growth_config["second_name"],
            growth_config["second_weight"],
        ),
        (
            growth_config["third_name"],
            growth_config["third_weight"],
        ),
        (
            "Global Dividend Portfolio",
            st.session_state["global_dividend_weight"],
        ),
        (
            "Local Dividend Portfolio",
            st.session_state["local_dividend_weight"],
        ),
        (
            "Hedge Funds",
            st.session_state["hedge_fund_weight"],
        ),
        (
            "Alternative Income Funds",
            st.session_state["alternative_income_weight"],
        ),
        (
            "Stable Income Fund",
            st.session_state["stable_income_weight"],
        ),
    ]

    allocation_rows = []

    for portfolio_name, weight in portfolio_data:

        portfolio_value = (
            initial_investment
            * weight
            / 100
        )

        allocation_rows.append(
            {
                "Portfolio": portfolio_name,
                "Allocation (%)": weight,
                "Value (R)": portfolio_value,
            }
        )

    allocation_df = pd.DataFrame(allocation_rows)

    st.dataframe(
        allocation_df.style.format(
            {
                "Allocation (%)": "{:.2f}%",
                "Value (R)": "R {:,.0f}",
            }
        ),
        width="stretch",
        hide_index=True,
    )

    st.divider()

    portfolio_total_value = (
        initial_investment
        * total_weight
        / 100
    )

    total1, total2 = st.columns(2)

    total1.metric(
        "Initial Investment",
        f"R {initial_investment:,.0f}",
    )

    total2.metric(
        "Allocated Portfolio Value",
        f"R {portfolio_total_value:,.0f}",
    )


# =================================================
# INCOME STRATEGY PAGE
# =================================================

elif page == "Income Strategy":

    st.markdown(
        '<div class="section-title">'
        'Income Strategy'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Define the Living Annuity withdrawal strategy and "
        "annual income escalation assumptions. The income schedule "
        "shown below uses the same methodology as the Projection engine."
    )

    # -------------------------------------------------
    # CORE VALUES
    # -------------------------------------------------

    initial_investment = float(
        st.session_state["initial_investment"]
    )

    projection_horizon = int(
        st.session_state["projection_horizon"]
    )


    # =================================================
    # YEARS 0 TO 5
    # =================================================

    st.markdown("### Years 0 to 5")

    col1, col2, col3 = st.columns(3)

    with col1:

        withdrawal_rate_0_5 = persistent_number_input(
            label="Withdrawal Rate (%)",
            key="withdrawal_rate_0_5",
            min_value=2.5,
            max_value=17.5,
            step=0.25,
            format="%.2f",
        )

    with col2:

        escalation_rate_0_5 = persistent_number_input(
            label="Income Escalation (%)",
            key="income_escalation_0_5",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

    # Initial annual income at Year 0
    initial_income = (
        initial_investment
        * withdrawal_rate_0_5
        / 100
    )

    initial_monthly_income = (
        initial_income
        / 12
    )

    with col3:

        st.metric(
            "Initial Annual Income",
            f"R {initial_income:,.0f}",
        )

        st.caption(
            f"Equivalent monthly income: "
            f"R {initial_monthly_income:,.0f}"
        )


    # =================================================
    # YEARS 0 TO 5 EXACT WITHDRAWAL SCHEDULE
    # =================================================

    early_escalation = (
        escalation_rate_0_5
        / 100
    )

    early_withdrawal_rate = (
        withdrawal_rate_0_5
        / 100
    )

    early_years = list(
        range(0, min(5, projection_horizon) + 1)
    )

    early_income_values = []

    for year in early_years:

        if year == 0:

            annual_income = (
                initial_investment
                * early_withdrawal_rate
            )

        else:

            annual_income = (
                initial_investment
                * early_withdrawal_rate
                * (1 + early_escalation) ** year
            )

        early_income_values.append(
            annual_income
        )


    # =================================================
    # YEARS 0 TO 5 METRIC CARDS
    # =================================================

    st.write("")
    st.markdown("#### Income Progression")

    early_columns = st.columns(
        len(early_years)
    )

    for column, year, annual_income in zip(
        early_columns,
        early_years,
        early_income_values,
    ):

        column.metric(
            f"Year {year}",
            f"R {annual_income:,.0f}",
        )


    # =================================================
    # YEARS 0 TO 5 BAR CHART
    # =================================================

    early_income_df = pd.DataFrame(
        {
            "Year": [
                f"Year {year}"
                for year in early_years
            ],
            "Annual Income": early_income_values,
        }
    )

    st.write("")

    st.bar_chart(
        early_income_df,
        x="Year",
        y="Annual Income",
        height=320,
        width="stretch",
    )

    st.caption(
        "Years 1 to 5 use the initial withdrawal rate "
        "and the Years 0-5 escalation assumption."
    )

    st.divider()


    # =================================================
    # YEAR 5 ONWARDS
    # =================================================

    st.markdown("### Year 5 Onwards")

    col4, col5, col6 = st.columns(3)

    with col4:

        withdrawal_rate_5_plus = persistent_number_input(
            label="Withdrawal Rate from Year 5 (%)",
            key="withdrawal_rate_5_plus",
            min_value=2.5,
            max_value=17.5,
            step=0.25,
            format="%.2f",
        )

    with col5:

        escalation_rate_5_plus = persistent_number_input(
            label="Income Escalation from Year 5 (%)",
            key="income_escalation_5_plus",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )


    # -------------------------------------------------
    # YEAR 5 INCOME
    # -------------------------------------------------

    year_5_income = (
        initial_investment
        * early_withdrawal_rate
        * (1 + early_escalation) ** 5
    )

    with col6:

        st.metric(
            "Annual Income at Year 5",
            f"R {year_5_income:,.0f}",
        )

        st.caption(
            "Year 5 is still calculated using "
            "the initial withdrawal strategy."
        )


    # =================================================
    # YEAR 6+ EXACT WITHDRAWAL SCHEDULE
    # =================================================

    later_withdrawal_rate_decimal = (
        withdrawal_rate_5_plus
        / 100
    )

    later_escalation = (
        escalation_rate_5_plus
        / 100
    )

    if projection_horizon >= 6:

        later_years = list(
            range(
                6,
                projection_horizon + 1,
            )
        )

        later_income_values = []

        for year in later_years:

            annual_income = (
                initial_investment
                * later_withdrawal_rate_decimal
                * (1 + later_escalation) ** year
            )

            later_income_values.append(
                annual_income
            )


        # =================================================
        # LATER-PERIOD METRIC CARDS
        # =================================================

        st.write("")
        st.markdown(
            "#### Income Progression from Year 6"
        )

        milestone_years = [
            6,
            10,
            15,
            projection_horizon,
        ]

        milestone_years = sorted(
            set(
                year
                for year in milestone_years
                if 6 <= year <= projection_horizon
            )
        )

        milestone_columns = st.columns(
            len(milestone_years)
        )

        for column, year in zip(
            milestone_columns,
            milestone_years,
        ):

            year_index = (
                year - 6
            )

            year_income = (
                later_income_values[
                    year_index
                ]
            )

            column.metric(
                f"Year {year}",
                f"R {year_income:,.0f}",
            )


        # =================================================
        # YEAR 6+ BAR CHART
        # =================================================

        later_income_df = pd.DataFrame(
            {
                "Year": later_years,
                "Annual Income": later_income_values,
            }
        )

        later_income_chart = (
            alt.Chart(
                later_income_df
            )
            .mark_bar()
            .encode(
                x=alt.X(
                    "Year:O",
                    title="Year",
                    sort=later_years,
                    axis=alt.Axis(
                        labelAngle=0,
                        labelExpr="'Year ' + datum.label",
                        labelColor="#C9CED6",
                        titleColor="#C9CED6",
                    ),
                ),
                y=alt.Y(
                    "Annual Income:Q",
                    title="Annual Income",
                    axis=alt.Axis(
                        format=",",
                        labelColor="#C9CED6",
                        titleColor="#C9CED6",
                        gridColor="#2C3138",
                    ),
                ),
                tooltip=[
                    alt.Tooltip(
                        "Year:O",
                        title="Year",
                    ),
                    alt.Tooltip(
                        "Annual Income:Q",
                        title="Annual Income",
                        format=",.0f",
                    ),
                ],
            )
            .properties(
                height=350,
            )
            .configure_view(
                stroke=None,
                fill="#0D1117",
            )
        )

        st.write("")

        st.altair_chart(
            later_income_chart,
            width="stretch",
        )

        st.caption(
            "From Year 6 onward, income is calculated using "
            "the second withdrawal rate and second escalation assumption, "
            "matching the Projection engine."
        )

    else:

        later_income_values = []

        st.info(
            "The selected projection period ends before Year 6, "
            "so no second-phase income schedule is required."
        )

    st.divider()


    # =================================================
    # FULL INCOME SCHEDULE
    # =================================================

    st.markdown("### Full Income Schedule")

    full_years = []
    full_income_values = []

    for year in range(
        0,
        projection_horizon + 1,
    ):

        if year == 0:

            annual_income = (
                initial_investment
                * early_withdrawal_rate
            )

        elif year <= 5:

            annual_income = (
                initial_investment
                * early_withdrawal_rate
                * (1 + early_escalation) ** year
            )

        else:

            annual_income = (
                initial_investment
                * later_withdrawal_rate_decimal
                * (1 + later_escalation) ** year
            )

        full_years.append(
            year
        )

        full_income_values.append(
            annual_income
        )


    full_income_df = pd.DataFrame(
        {
            "Year": full_years,
            "Annual Income": full_income_values,
        }
    )


    # =================================================
    # FULL INCOME CHART
    # =================================================

    st.line_chart(
        full_income_df,
        x="Year",
        y="Annual Income",
        color="#d6aa2b",
        height=400,
        width="stretch",
    )

    st.caption(
        "This chart uses the exact same annual withdrawal "
        "schedule as the Living Annuity Projection engine."
    )


    # =================================================
    # INCOME SUMMARY
    # =================================================

    st.divider()

    st.markdown("### Income Summary")

    total_projected_income = (
        sum(
            full_income_values[1:]
        )
    )

    final_income = (
        full_income_values[-1]
    )

    final_monthly_income = (
        final_income
        / 12
    )

    kpi1, kpi2, kpi3, kpi4 = st.columns(4)

    kpi1.metric(
        "Initial Investment",
        f"R {initial_investment:,.0f}",
    )

    kpi2.metric(
        "Initial Annual Income",
        f"R {initial_income:,.0f}",
    )

    kpi3.metric(
        f"Annual Income at Year {projection_horizon}",
        f"R {final_income:,.0f}",
    )

    kpi4.metric(
        "Total Projected Withdrawals",
        f"R {total_projected_income:,.0f}",
    )

    st.write("")


    # =================================================
    # WITHDRAWAL RATE VALIDATION
    # =================================================

    if (
        2.5 <= withdrawal_rate_0_5 <= 17.5
        and
        2.5 <= withdrawal_rate_5_plus <= 17.5
    ):

        st.success(
            "Both selected withdrawal rates are within "
            "the 2.5% to 17.5% Living Annuity range."
        )

    else:

        st.error(
            "One or more withdrawal rates fall outside "
            "the permitted Living Annuity range."
        )


    # =================================================
    # METHODOLOGY NOTE
    # =================================================

    st.markdown(
        '<div class="info-card">'
        '<strong>Income methodology</strong><br>'
        'Years 1 to 5 use the initial withdrawal rate and '
        'the Years 0-5 escalation assumption. From Year 6 onward, '
        'the calculation switches to the second withdrawal rate and '
        'the Year 5+ escalation assumption. This is identical to the '
        'withdrawal schedule used by the Projection engine.'
        '</div>',
        unsafe_allow_html=True,
    )

# =================================================
# ASSUMPTIONS PAGE
# =================================================

elif page == "Assumptions":

    if use_external_growth_funds():
        st.markdown("### External Growth Fund Assumptions")
        st.caption(
            "These assumptions replace the SAAM Global Growth and Local Growth "
            "return assumptions while External Growth Funds are selected."
        )

        a1, a2, a3 = st.columns(3)

        with a1:
            persistent_number_input(
                label=(
                    f"{st.session_state.get('external_growth_1_name', 'External Growth Fund 1')} "
                    "Expected Capital Growth (%)"
                ),
                key="external_growth_1_return",
                min_value=-100.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        with a2:
            persistent_number_input(
                label=(
                    f"{st.session_state.get('external_growth_2_name', 'External Growth Fund 2')} "
                    "Expected Capital Growth (%)"
                ),
                key="external_growth_2_return",
                min_value=-100.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        with a3:
            persistent_number_input(
                label=(
                    f"{st.session_state.get('external_growth_3_name', 'External Growth Fund 3')} "
                    "Expected Capital Growth (%)"
                ),
                key="external_growth_3_return",
                min_value=-100.0,
                max_value=100.0,
                step=0.25,
                format="%.2f",
            )

        st.caption(
            "A 0% return assumption means no capital growth is assumed. "
            "Only funds with a non-zero allocation participate in the projection."
        )

        st.divider()


    st.markdown(
        '<div class="section-title">'
        'Investment Assumptions'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Set the long-term growth, dividend yield and income yield "
        "assumptions used by the Living Annuity projection."
    )

    # =================================================
    # GROWTH PORTFOLIOS
    # =================================================

    st.markdown("### Growth Portfolios")

    col1, col2 = st.columns(2, gap="large")

    with col1:

        persistent_number_input(
            label="SA Asset Management Global Growth Portfolio | Growth (%)",
            key="global_growth_return",
            min_value=-20.0,
            max_value=30.0,
            step=0.25,
            format="%.2f",
        )

        st.metric(
            "Total Expected Return",
            f"{st.session_state['global_growth_return']:.2f}%",
        )

    with col2:

        persistent_number_input(
            label="SA Asset Management Local Growth Portfolio | Growth (%)",
            key="local_growth_return",
            min_value=-20.0,
            max_value=30.0,
            step=0.25,
            format="%.2f",
        )

        st.metric(
            "Total Expected Return",
            f"{st.session_state['local_growth_return']:.2f}%",
        )

    st.divider()


    # =================================================
    # DIVIDEND PORTFOLIOS
    # =================================================

    st.markdown("### Dividend Portfolios")

    left, right = st.columns(2, gap="large")

    with left:

        st.markdown(
            "#### SA Asset Management Global Dividend Portfolio"
        )

        persistent_number_input(
            label="Growth (%)",
            key="global_dividend_growth",
            min_value=-20.0,
            max_value=30.0,
            step=0.25,
            format="%.2f",
        )

        persistent_number_input(
            label="Dividend Yield (%)",
            key="global_dividend_yield",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

        global_dividend_total = (
            st.session_state["global_dividend_growth"]
            + st.session_state["global_dividend_yield"]
        )

        st.metric(
            "Total Expected Return",
            f"{global_dividend_total:.2f}%",
        )

    with right:

        st.markdown(
            "#### SA Asset Management Local Dividend Portfolio"
        )

        persistent_number_input(
            label="Growth (%) ",
            key="local_dividend_growth",
            min_value=-20.0,
            max_value=30.0,
            step=0.25,
            format="%.2f",
        )

        persistent_number_input(
            label="Dividend Yield (%) ",
            key="local_dividend_yield",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

        local_dividend_total = (
            st.session_state["local_dividend_growth"]
            + st.session_state["local_dividend_yield"]
        )

        st.metric(
            "Total Expected Return",
            f"{local_dividend_total:.2f}%",
        )

    st.divider()


    # =================================================
    # DIVERSIFYING PORTFOLIO
    # =================================================

    st.markdown("### Diversifying Portfolio")

    persistent_number_input(
        label="Hedge Funds | Growth (%)",
        key="hedge_fund_return",
        min_value=-20.0,
        max_value=30.0,
        step=0.25,
        format="%.2f",
    )

    st.metric(
        "Total Expected Return",
        f"{st.session_state['hedge_fund_return']:.2f}%",
    )

    st.divider()


    # =================================================
    # INCOME PORTFOLIOS
    # =================================================

    st.markdown("### Income Portfolios")

    col3, col4 = st.columns(2, gap="large")

    with col3:

        st.markdown(
            "#### Alternative Income Funds"
        )

        st.caption(
            "PMX Dynamic / Amplify Strategic"
        )

        persistent_number_input(
            label="Yield (%)",
            key="alternative_income_yield",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

        st.metric(
            "Total Expected Return",
            f"{st.session_state['alternative_income_yield']:.2f}%",
        )

    with col4:

        st.markdown(
            "#### Stable Income Fund"
        )

        st.caption(
            "SAAM BCI Income Fund"
        )

        persistent_number_input(
            label="Yield (%) ",
            key="stable_income_yield",
            min_value=0.0,
            max_value=20.0,
            step=0.25,
            format="%.2f",
        )

        st.metric(
            "Total Expected Return",
            f"{st.session_state['stable_income_yield']:.2f}%",
        )

    st.divider()


    # =================================================
    # ASSUMPTION SUMMARY
    # =================================================

    st.markdown("### Assumption Summary")

    growth_config = get_growth_sleeve_config()

    assumption_rows = [
        {
            "Portfolio": growth_config["first_name"],
            "Growth (%)": growth_config["first_return"],
            "Dividend Yield (%)": 0.00,
            "Yield (%)": 0.00,
            "Total Return (%)": growth_config["first_return"],
        },
        {
            "Portfolio": growth_config["second_name"],
            "Growth (%)": growth_config["second_return"],
            "Dividend Yield (%)": 0.00,
            "Yield (%)": 0.00,
            "Total Return (%)": growth_config["second_return"],
        },
        {
            "Portfolio": growth_config["third_name"],
            "Growth (%)": growth_config["third_return"],
            "Dividend Yield (%)": 0.00,
            "Yield (%)": 0.00,
            "Total Return (%)": growth_config["third_return"],
        },
        {
            "Portfolio": "SA Asset Management Global Dividend Portfolio",
            "Growth (%)": st.session_state["global_dividend_growth"],
            "Dividend Yield (%)": st.session_state["global_dividend_yield"],
            "Yield (%)": 0.00,
            "Total Return (%)": global_dividend_total,
        },
        {
            "Portfolio": "SA Asset Management Local Dividend Portfolio",
            "Growth (%)": st.session_state["local_dividend_growth"],
            "Dividend Yield (%)": st.session_state["local_dividend_yield"],
            "Yield (%)": 0.00,
            "Total Return (%)": local_dividend_total,
        },
        {
            "Portfolio": "Hedge Funds",
            "Growth (%)": st.session_state["hedge_fund_return"],
            "Dividend Yield (%)": 0.00,
            "Yield (%)": 0.00,
            "Total Return (%)": st.session_state["hedge_fund_return"],
        },
        {
            "Portfolio": "Alternative Income Funds",
            "Growth (%)": 0.00,
            "Dividend Yield (%)": 0.00,
            "Yield (%)": st.session_state["alternative_income_yield"],
            "Total Return (%)": st.session_state["alternative_income_yield"],
        },
        {
            "Portfolio": "Stable Income Fund",
            "Growth (%)": 0.00,
            "Dividend Yield (%)": 0.00,
            "Yield (%)": st.session_state["stable_income_yield"],
            "Total Return (%)": st.session_state["stable_income_yield"],
        },
    ]

    assumptions_df = pd.DataFrame(
        assumption_rows
    )

    st.dataframe(
        assumptions_df.style.format(
            {
                "Growth (%)": "{:.2f}%",
                "Dividend Yield (%)": "{:.2f}%",
                "Yield (%)": "{:.2f}%",
                "Total Return (%)": "{:.2f}%",
            }
        ),
        width="stretch",
        hide_index=True,
    )


    st.divider()

    st.markdown(
        "### Active Model Assumptions Dashboard"
    )

    assumption_dashboard_df = pd.DataFrame(
        [
            {
                "Category": "Portfolio Allocation",
                "Assumption": growth_config["first_name"],
                "Value": growth_config["first_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": growth_config["second_name"],
                "Value": growth_config["second_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": growth_config["third_name"],
                "Value": growth_config["third_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": "Global Dividend",
                "Value": st.session_state["global_dividend_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": "Local Dividend",
                "Value": st.session_state["local_dividend_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": "Hedge Funds",
                "Value": st.session_state["hedge_fund_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": "Stable Income",
                "Value": st.session_state["stable_income_weight"],
                "Unit": "%",
            },
            {
                "Category": "Portfolio Allocation",
                "Assumption": "Alternative Income",
                "Value": st.session_state["alternative_income_weight"],
                "Unit": "%",
            },
            {
                "Category": "Return",
                "Assumption": f"{growth_config['first_name']} Return",
                "Value": growth_config["first_return"],
                "Unit": "%",
            },
            {
                "Category": "Return",
                "Assumption": f"{growth_config['second_name']} Return",
                "Value": growth_config["second_return"],
                "Unit": "%",
            },
            {
                "Category": "Return",
                "Assumption": f"{growth_config['third_name']} Return",
                "Value": growth_config["third_return"],
                "Unit": "%",
            },
            {
                "Category": "Return",
                "Assumption": "Local Growth Return",
                "Value": st.session_state["local_growth_return"],
                "Unit": "%",
            },
            {
                "Category": "Dividend",
                "Assumption": "Global Dividend Yield",
                "Value": st.session_state["global_dividend_yield"],
                "Unit": "%",
            },
            {
                "Category": "Dividend",
                "Assumption": "Local Dividend Yield",
                "Value": st.session_state["local_dividend_yield"],
                "Unit": "%",
            },
            {
                "Category": "Income",
                "Assumption": "Stable Income Fund Yield",
                "Value": st.session_state["stable_income_yield"],
                "Unit": "%",
            },
            {
                "Category": "Income",
                "Assumption": "Alternative Income Fund Yield",
                "Value": st.session_state["alternative_income_yield"],
                "Unit": "%",
            },
            {
                "Category": "Withdrawal",
                "Assumption": "Years 0-5 Drawdown",
                "Value": st.session_state["withdrawal_rate_0_5"],
                "Unit": "%",
            },
            {
                "Category": "Withdrawal",
                "Assumption": "Year 6+ Drawdown",
                "Value": st.session_state["withdrawal_rate_5_plus"],
                "Unit": "%",
            },
            {
                "Category": "Withdrawal",
                "Assumption": "Years 0-5 Escalation",
                "Value": st.session_state["income_escalation_0_5"],
                "Unit": "%",
            },
            {
                "Category": "Withdrawal",
                "Assumption": "Year 6+ Escalation",
                "Value": st.session_state["income_escalation_5_plus"],
                "Unit": "%",
            },
            {
                "Category": "Projection",
                "Assumption": "Projection Horizon",
                "Value": st.session_state["projection_horizon"],
                "Unit": "Years",
            },
        ]
    )

    st.dataframe(
        assumption_dashboard_df,
        width="stretch",
        hide_index=True,
    )


# =================================================
# PROJECTION PAGE
# =================================================

elif page == "Projection":

    st.markdown(
        '<div class="section-title">'
        'Living Annuity Projection'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Long-term capital and income sustainability projection "
        "based on the selected portfolio allocation, return "
        "assumptions and income strategy."
    )

    total_weight = get_total_portfolio_weight()

    if abs(total_weight - 100.0) > 0.001:

        st.error(
            "The portfolio allocation must equal 100% "
            "before a projection can be calculated."
        )

    else:

        projection_df = (
            build_living_annuity_projection()
        )

        sustainability = (
            build_sustainability_metrics(
                projection_df
            )
        )

        horizon = int(
            st.session_state[
                "projection_horizon"
            ]
        )

        initial_value = float(
            projection_df.iloc[0][
                "Total Portfolio"
            ]
        )

        final_value = float(
            projection_df.iloc[-1][
                "Total Portfolio"
            ]
        )

        total_withdrawals = float(
            projection_df[
                "Withdrawal"
            ].sum()
        )

        if (
            initial_value > 0
            and final_value > 0
            and horizon > 0
        ):

            portfolio_cagr = (
                (final_value / initial_value)
                ** (1 / horizon)
                - 1
            )

        else:

            portfolio_cagr = 0.0

        # =============================================
        # SUSTAINABILITY STATUS
        # =============================================

        st.markdown(
            "### Sustainability Status"
        )

        if sustainability["status"] == "Sustainable":

            st.success(
                sustainability[
                    "status_text"
                ]
            )

        elif sustainability["status"] == "Income Shortfall":

            st.warning(
                sustainability[
                    "status_text"
                ]
            )

        else:

            st.error(
                sustainability[
                    "status_text"
                ]
            )

        status1, status2, status3, status4 = (
            st.columns(4)
        )

        status1.metric(
            "First Income Shortfall",
            (
                f"Year "
                f"{sustainability['first_shortfall_year']}"
                if sustainability["first_shortfall_year"]
                is not None
                else "None"
            ),
        )

        status2.metric(
            "Portfolio Depletion",
            (
                f"Year "
                f"{sustainability['depletion_year']}"
                if sustainability["depletion_year"]
                is not None
                else "Not Depleted"
            ),
        )

        status3.metric(
            "Total Income Shortfall",
            f"R {sustainability['total_shortfall']:,.0f}",
        )

        status4.metric(
            "Income Delivered",
            f"{sustainability['income_delivery_ratio']:.1%}",
        )

        # =============================================
        # EARLY-WARNING INDICATORS
        # =============================================

        st.markdown(
            "### Early-Warning Indicators"
        )

        exhaustion_years = (
            get_capital_exhaustion_years(
                projection_df
            )
        )

        exhaustion_cols = st.columns(5)

        for column, (
            sleeve_name,
            exhaustion_year,
        ) in zip(
            exhaustion_cols,
            exhaustion_years.items(),
        ):

            column.metric(
                sleeve_name,
                (
                    f"Year {exhaustion_year}"
                    if exhaustion_year
                    is not None
                    else "Not Exhausted"
                ),
            )

        risk_warnings = (
            build_risk_warnings(
                projection_df
            )
        )

        if risk_warnings:

            warning_df = pd.DataFrame(
                [
                    {
                        "Warning": name,
                        "First Year": year,
                        "Interpretation": description,
                    }
                    for (
                        name,
                        year,
                        description,
                    ) in risk_warnings
                ]
            )

            st.dataframe(
                warning_df,
                width="stretch",
                hide_index=True,
            )

        else:

            st.success(
                "No early-warning thresholds are triggered "
                "during the selected projection period."
            )

        st.divider()

        # =============================================
        # CLIENT SUITABILITY SUMMARY
        # =============================================

        st.markdown(
            "### Client Suitability Summary"
        )

        suitability = (
            build_client_suitability_summary(
                projection_df
            )
        )

        suit1, suit2, suit3, suit4 = (
            st.columns(4)
        )

        suit1.metric(
            "Income Sustainability",
            suitability["status"],
        )

        suit2.metric(
            "First Capital Stress",
            (
                f"Year {suitability['first_capital_stress']}"
                if suitability[
                    "first_capital_stress"
                ]
                is not None
                else "None"
            ),
        )

        suit3.metric(
            "Dividend Capital Used",
            (
                "Yes"
                if suitability[
                    "dividend_capital_used"
                ]
                else "No"
            ),
        )

        suit4.metric(
            "Total Income Paid",
            f"R {suitability['total_income_paid']:,.0f}",
        )

        st.divider()

        # =============================================
        # KEY METRICS
        # =============================================

        st.markdown(
            "### Projection Summary"
        )

        kpi1, kpi2, kpi3, kpi4 = (
            st.columns(4)
        )

        kpi1.metric(
            "Initial Portfolio",
            f"R {initial_value:,.0f}",
        )

        kpi2.metric(
            f"Portfolio at Year {horizon}",
            f"R {final_value:,.0f}",
        )

        kpi3.metric(
            "Actual Withdrawals Paid",
            f"R {total_withdrawals:,.0f}",
        )

        kpi4.metric(
            "Capital CAGR",
            f"{portfolio_cagr:.2%}",
        )

        st.divider()

        # =============================================
        # INTERACTIVE ANALYSIS
        # =============================================

        st.markdown(
            "### Interactive Projection Analysis"
        )

        analysis_view = st.radio(
            "Chart View",
            [
                "Portfolio Values",
                "Top-Up Funding",
                "Income Sustainability",
            ],
            horizontal=True,
            key="projection_analysis_view",
        )

        if analysis_view == "Portfolio Values":

            st.caption(
                "Hover over bars, lines and top-up markers. "
                "Use the legend to highlight individual portfolios."
            )

            long_term_chart = (
                create_long_term_portfolio_chart(
                    projection_df
                )
            )

            st.altair_chart(
                long_term_chart,
                width="stretch",
            )

        elif analysis_view == "Top-Up Funding":

            st.caption(
                "Shows the source of capital used for each "
                "Income Fund top-up."
            )

            funding_chart = (
                create_topup_funding_chart(
                    projection_df
                )
            )

            if funding_chart is None:

                st.info(
                    "No Income Fund top-ups occur during "
                    "the selected projection period."
                )

            else:

                st.altair_chart(
                    funding_chart,
                    width="stretch",
                )

        else:

            st.caption(
                "Compares scheduled income with the income "
                "actually paid. A red dashed marker identifies "
                "the first shortfall year."
            )

            income_sustainability_chart = (
                create_income_sustainability_chart(
                    projection_df
                )
            )

            st.altair_chart(
                income_sustainability_chart,
                width="stretch",
            )

        st.divider()

        # =============================================
        # TOTAL PORTFOLIO
        # =============================================

        st.markdown(
            "### Total Portfolio Value"
        )

        st.line_chart(
            projection_df,
            x="Year",
            y="Total Portfolio",
            color="#d6aa2b",
            height=380,
            width="stretch",
        )

        st.divider()

        # =============================================
        # PORTFOLIO STRUCTURE
        # =============================================

        st.markdown(
            "### Portfolio Structure Over Time"
        )

        bucket_chart_df = (
            projection_df[
                [
                    "Year",
                    "Income Bucket",
                    "Growth & Dividend",
                    "Hedge Funds",
                ]
            ]
        )

        st.area_chart(
            bucket_chart_df,
            x="Year",
            y=[
                "Income Bucket",
                "Growth & Dividend",
                "Hedge Funds",
            ],
            color=[
                "#d6aa2b",
                "#7f8c8d",
                "#5c677d",
            ],
            height=400,
            width="stretch",
        )

        st.divider()

        # =============================================
        # TOP-UP FUNDING AUDIT
        # =============================================

        st.markdown(
            "### Top-Up Funding Audit"
        )

        topup_audit_df = (
            projection_df[
                projection_df[
                    "Top-up Required"
                ] > 0
            ][
                [
                    "Year",
                    "Top-up Required",
                    "Top-up",
                    "Unfunded Top-up",
                    "Top-up from Hedge Fund",
                    "Top-up from Global Growth",
                    "Top-up from Local Growth",
                    "Top-up from External Growth 3",
                    "Top-up from Global Dividend",
                    "Top-up from Local Dividend",
                ]
            ].copy()
        )

        if topup_audit_df.empty:

            st.info(
                "No top-up events occur during this projection."
            )

        else:

            st.dataframe(
                topup_audit_df.style.format(
                    {
                        "Top-up Required":
                            "R {:,.0f}",
                        "Top-up":
                            "R {:,.0f}",
                        "Unfunded Top-up":
                            "R {:,.0f}",
                        "Top-up from Hedge Fund":
                            "R {:,.0f}",
                        "Top-up from Global Growth":
                            "R {:,.0f}",
                        "Top-up from Local Growth":
                            "R {:,.0f}",
                        "Top-up from Global Dividend":
                            "R {:,.0f}",
                        "Top-up from Local Dividend":
                            "R {:,.0f}",
                    }
                ),
                width="stretch",
                hide_index=True,
            )

        st.divider()

        # =============================================
        # CONTRIBUTION ANALYSIS
        # =============================================

        st.markdown(
            "### Annual Portfolio Contribution Analysis"
        )

        st.caption(
            "Shows the components that change total portfolio value. "
            "Income Fund top-ups are internal transfers and therefore "
            "do not change total portfolio value."
        )

        contribution_chart = (
            create_contribution_chart(
                projection_df
            )
        )

        st.altair_chart(
            contribution_chart,
            width="stretch",
        )

        contribution_df = (
            build_contribution_analysis(
                projection_df
            )
        )

        st.dataframe(
            contribution_df.style.format(
                {
                    column:
                        "R {:,.0f}"
                    for column
                    in contribution_df.columns
                    if column != "Year"
                }
            ),
            width="stretch",
            hide_index=True,
        )

        st.divider()

        # =============================================
        # DETAILED PROJECTION
        # =============================================

        st.markdown(
            "### Detailed Projection"
        )

        display_df = (
            projection_df[
                [
                    "Year",
                    "Total Portfolio",
                    "Income Bucket",
                    "Growth & Dividend",
                    "Hedge Funds",
                    "Income Generated",
                    "Scheduled Withdrawal",
                    "Withdrawal",
                    "Withdrawal Shortfall",
                    "Top-up Required",
                    "Top-up",
                    "Unfunded Top-up",
                    "Top-up from Hedge Fund",
                    "Top-up from Global Growth",
                    "Top-up from Local Growth",
                    "Top-up from Global Dividend",
                    "Top-up from Local Dividend",
                ]
            ].copy()
        )

        st.dataframe(
            display_df.style.format(
                {
                    column:
                        "R {:,.0f}"
                    for column in display_df.columns
                    if column != "Year"
                }
            ),
            width="stretch",
            hide_index=True,
        )

        st.write("")

        st.markdown(
            """
            <div class="info-card">
                <strong>Projection methodology</strong><br>
                Growth assumptions are applied to capital.
                Dividend and income yields are treated as cash income.
                Income Fund top-ups follow the Hedge Fund, Growth,
                then Dividend capital waterfall. Actual withdrawals
                are capped once all available capital sources are
                exhausted. Any difference between scheduled and actual
                income is shown as a withdrawal shortfall.
            </div>
            """,
            unsafe_allow_html=True,
        )


# =================================================
# CALCULATIONS PAGE
# =================================================

elif page == "Calculations":

    st.markdown(
        '<div class="section-title">'
        'Complete Model Calculations'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "A full calculation audit of every portfolio sleeve from "
        "Year 1 to the end of the selected projection period. "
        "Each of the seven portfolios has its own year-by-year "
        "calculation table and interactive chart."
    )

    total_weight = get_total_portfolio_weight()

    if abs(total_weight - 100.0) > 0.001:

        st.error(
            "The portfolio allocation must equal 100% before "
            "the calculation schedules can be generated."
        )

    else:

        calculation_projection = (
            build_living_annuity_projection()
        )

        horizon = int(
            st.session_state[
                "projection_horizon"
            ]
        )

        # =============================================
        # CALCULATION FLOW
        # =============================================

        st.markdown(
            "### Model Calculation Sequence"
        )

        st.markdown(
            """
            <div class="info-card">
                <strong>Calculation order for every projection year</strong><br><br>
                1. Bring forward each portfolio's opening balance.<br>
                2. Apply capital growth to Global Growth, Local Growth,
                Global Dividend, Local Dividend and Hedge Funds.<br>
                3. Calculate cash yields from the two Dividend portfolios
                and the two Income portfolios.<br>
                4. Pool all cash income into the Income Fund.<br>
                5. Calculate the scheduled client withdrawal.<br>
                6. Pay the actual withdrawal from the Income Fund.<br>
                7. Check whether the Income Fund can fund the scheduled withdrawal.<br>
                8. Only if cash is insufficient, fund the top-up from Hedge, then Growth, then Dividend capital.<br>
                9. Allocate the post-withdrawal Income Fund between Stable
                Income and Alternative Income using their original income shares.<br>
                10. Carry all closing balances forward to the next year.
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.divider()

        # =============================================
        # ALL-BUCKET SUMMARY
        # =============================================

        st.markdown(
            "### Seven-Portfolio Calculation Summary"
        )

        bucket_summary_df = (
            build_bucket_summary_table(
                calculation_projection
            )
        )

        st.dataframe(
            bucket_summary_df.style.format(
                {
                    "Starting Balance":
                        "R {:,.0f}",
                    "Total Capital Growth":
                        "R {:,.0f}",
                    "Total Yield / Dividend Income Generated":
                        "R {:,.0f}",
                    "Total Top-Up Capital Withdrawn":
                        "R {:,.0f}",
                    "Total Allocated Client Withdrawal":
                        "R {:,.0f}",
                    "Total Allocated Top-Up Credit":
                        "R {:,.0f}",
                    "Closing Balance":
                        "R {:,.0f}",
                    "Maximum Reconciliation Difference":
                        "R {:,.2f}",
                }
            ),
            width="stretch",
            hide_index=True,
        )

        st.info(
            "For Stable Income and Alternative Income, the client withdrawal "
            "and Income Fund top-up are allocated between the two sleeves "
            "using the same fixed income allocation shares used by the model. "
            "This provides a fully reconciling analytical breakdown of the "
            "combined Income Fund."
        )

        st.divider()

        # =============================================
        # BUCKET NAVIGATION
        # =============================================

        st.markdown(
            "### Detailed Portfolio Calculations"
        )

        bucket_options = [
            "Global Growth",
            "Local Growth",
            "Global Dividend",
            "Local Dividend",
            "Hedge Funds",
            "Stable Income",
            "Alternative Income",
        ]

        if (
            not use_external_growth_funds()
            or get_growth_sleeve_config()["third_weight"] <= 0
        ):
            bucket_options = [
                bucket
                for bucket in bucket_options
                if bucket != "External Growth 3"
            ]

        selected_bucket = st.selectbox(
            "Select Portfolio Sleeve",
            bucket_options,
            format_func=lambda value:
                get_bucket_display_name(value),
            key="calculation_bucket_selector",
        )

        definition = (
            BUCKET_DEFINITIONS[
                selected_bucket
            ]
        )

        bucket_df = (
            build_bucket_calculation_table(
                calculation_projection,
                selected_bucket,
            )
        )

        st.markdown(
            f"## {get_bucket_display_name(selected_bucket)}"
        )

        # =============================================
        # PORTFOLIO-SPECIFIC EXPLANATION
        # =============================================

        if definition["type"] == "growth":

            st.markdown(
                """
                This portfolio compounds capital using its selected growth
                assumption. It does not generate a separate cash yield.
                Capital may be withdrawn during scheduled Income Fund top-ups.

                **Closing Capital**

                = Opening Capital + Capital Growth - Top-Up Capital Withdrawal
                """
            )

        elif definition["type"] == "dividend":

            st.markdown(
                """
                This portfolio has two separate return components:

                - capital growth, which remains invested in the portfolio
                - dividend yield, which is paid as cash into the Income Fund

                The dividend cash does not form part of closing Dividend
                portfolio capital. Capital may also be withdrawn for scheduled
                Income Fund top-ups.

                **Closing Capital**

                = Opening Capital + Capital Growth - Top-Up Capital Withdrawal
                """
            )

        else:

            st.markdown(
                """
                Stable Income and Alternative Income form one combined
                Income Fund. The model pools all dividend income and Income
                Fund yield, pays the client withdrawal, adds any funded
                top-up, and then splits the remaining Income Fund between
                these two sleeves using their original relative allocations.

                The table therefore allocates total Income Fund cash income,
                client withdrawals and top-up credits to this sleeve using
                that same fixed share.

                **Closing Balance**

                = Opening Balance  
                + Allocated Total Income Credit  
                - Allocated Client Withdrawal  
                + Allocated Top-Up Credit
                """
            )

        # =============================================
        # INTERACTIVE BUCKET CHART
        # =============================================

        st.markdown(
            "### Year-by-Year Chart"
        )

        st.caption(
            "The upper chart shows opening and closing balances. "
            "The lower chart shows annual calculation flows. "
            "Negative bars represent capital or income leaving the sleeve."
        )

        bucket_chart = (
            create_bucket_calculation_chart(
                bucket_df,
                get_bucket_display_name(selected_bucket),
                definition[
                    "type"
                ],
            )
        )

        st.altair_chart(
            bucket_chart,
            width="stretch",
        )

        # =============================================
        # PORTFOLIO TABLE
        # =============================================

        st.markdown(
            "### Full Calculation Table"
        )

        if definition["type"] == "growth":

            display_columns = [
                "Year",
                "Opening Balance",
                "Capital Growth Rate",
                "Capital Growth",
                "Capital Before Top-Up",
                "Top-Up Capital Withdrawal",
                "Calculated Closing Balance",
                "Actual Closing Balance",
                "Reconciliation",
            ]

        elif definition["type"] == "dividend":

            display_columns = [
                "Year",
                "Opening Balance",
                "Capital Growth Rate",
                "Capital Growth",
                "Cash Yield Rate",
                "Cash Yield Generated",
                "Capital Before Top-Up",
                "Top-Up Capital Withdrawal",
                "Calculated Closing Balance",
                "Actual Closing Balance",
                "Reconciliation",
            ]

        else:

            display_columns = [
                "Year",
                "Opening Balance",
                "Cash Yield Rate",
                "Cash Yield Generated",
                "External Income Credit",
                "Allocated Income Credit",
                "Allocated Client Withdrawal",
                "Allocated Top-Up Credit",
                "Calculated Closing Balance",
                "Actual Closing Balance",
                "Reconciliation",
            ]

        displayed_bucket_df = (
            bucket_df[
                display_columns
            ].copy()
        )

        if definition["type"] == "dividend":

            displayed_bucket_df = (
                displayed_bucket_df.rename(
                    columns={
                        "Cash Yield Rate":
                            "Dividend Yield Rate",
                        "Cash Yield Generated":
                            "Dividend Income Generated",
                    }
                )
            )

        elif definition["type"] == "income":

            displayed_bucket_df = (
                displayed_bucket_df.rename(
                    columns={
                        "Cash Yield Rate":
                            "Fund Yield Rate",
                        "Cash Yield Generated":
                            "Fund Yield Generated",
                    }
                )
            )

        format_map = {}

        for column in displayed_bucket_df.columns:

            if column == "Year":
                continue

            if (
                "Rate"
                in column
            ):
                format_map[
                    column
                ] = "{:.2%}"

            else:
                format_map[
                    column
                ] = "R {:,.2f}"

        st.dataframe(
            displayed_bucket_df.style.format(
                format_map
            ),
            width="stretch",
            hide_index=True,
        )

        st.divider()

        # =============================================
        # ALL SEVEN TABLES
        # =============================================

        st.markdown(
            "### All Seven Portfolio Calculation Schedules"
        )

        st.caption(
            "Expand any section below to inspect the complete "
            f"Year 1 to Year {horizon} schedule for that portfolio."
        )

        for bucket_name in bucket_options:

            bucket_definition = (
                BUCKET_DEFINITIONS[
                    bucket_name
                ]
            )

            full_bucket_df = (
                build_bucket_calculation_table(
                    calculation_projection,
                    bucket_name,
                )
            )

            with st.expander(
                get_bucket_display_name(selected_bucket),
                expanded=(
                    bucket_name
                    == selected_bucket
                ),
            ):

                if bucket_definition[
                    "type"
                ] == "growth":

                    expander_columns = [
                        "Year",
                        "Opening Balance",
                        "Capital Growth Rate",
                        "Capital Growth",
                        "Capital Before Top-Up",
                        "Top-Up Capital Withdrawal",
                        "Actual Closing Balance",
                        "Reconciliation",
                    ]

                elif bucket_definition[
                    "type"
                ] == "dividend":

                    expander_columns = [
                        "Year",
                        "Opening Balance",
                        "Capital Growth Rate",
                        "Capital Growth",
                        "Cash Yield Rate",
                        "Cash Yield Generated",
                        "Capital Before Top-Up",
                        "Top-Up Capital Withdrawal",
                        "Actual Closing Balance",
                        "Reconciliation",
                    ]

                else:

                    expander_columns = [
                        "Year",
                        "Opening Balance",
                        "Cash Yield Rate",
                        "Cash Yield Generated",
                        "External Income Credit",
                        "Allocated Income Credit",
                        "Allocated Client Withdrawal",
                        "Allocated Top-Up Credit",
                        "Actual Closing Balance",
                        "Reconciliation",
                    ]

                expander_display_df = (
                    full_bucket_df[
                        expander_columns
                    ].copy()
                )

                if bucket_definition["type"] == "dividend":

                    expander_display_df = (
                        expander_display_df.rename(
                            columns={
                                "Cash Yield Rate":
                                    "Dividend Yield Rate",
                                "Cash Yield Generated":
                                    "Dividend Income Generated",
                            }
                        )
                    )

                elif bucket_definition["type"] == "income":

                    expander_display_df = (
                        expander_display_df.rename(
                            columns={
                                "Cash Yield Rate":
                                    "Fund Yield Rate",
                                "Cash Yield Generated":
                                    "Fund Yield Generated",
                            }
                        )
                    )

                expander_format_map = {}

                for column in expander_display_df.columns:

                    if column == "Year":
                        continue

                    if (
                        "Rate"
                        in column
                    ):
                        expander_format_map[
                            column
                        ] = "{:.2%}"
                    else:
                        expander_format_map[
                            column
                        ] = "R {:,.2f}"

                st.dataframe(
                    expander_display_df.style.format(
                        expander_format_map
                    ),
                    width="stretch",
                    hide_index=True,
                )

                small_chart = (
                    create_bucket_calculation_chart(
                        full_bucket_df,
                        bucket_definition[
                            "display_name"
                        ],
                        bucket_definition[
                            "type"
                        ],
                    )
                )

                st.altair_chart(
                    small_chart,
                    width="stretch",
                )

        st.divider()

        # =============================================
        # ANNUAL WHOLE-MODEL CASH FLOW
        # =============================================

        st.markdown(
            "### Whole-Model Annual Cash Flow"
        )

        st.caption(
            "This table brings together the Income Fund calculations "
            "that sit across multiple sleeves."
        )

        whole_model_df = (
            calculation_projection[
                calculation_projection[
                    "Year"
                ] > 0
            ][
                [
                    "Year",
                    "Income Generated",
                    "Scheduled Withdrawal",
                    "Withdrawal",
                    "Withdrawal Shortfall",
                    "Top-up Required",
                    "Top-up",
                    "Unfunded Top-up",
                    "Income Bucket",
                    "Growth & Dividend",
                    "Hedge Funds",
                    "Total Portfolio",
                ]
            ].copy()
        )

        st.dataframe(
            whole_model_df.style.format(
                {
                    column:
                        "R {:,.2f}"
                    for column in whole_model_df.columns
                    if column != "Year"
                }
            ),
            width="stretch",
            hide_index=True,
        )

        st.divider()

        # =============================================
        # TOP-UP WATERFALL DETAIL
        # =============================================

        st.markdown(
            "### Top-Up Waterfall by Year"
        )

        topup_detail_df = (
            calculation_projection[
                calculation_projection[
                    "Top-up Required"
                ] > 0
            ][
                [
                    "Year",
                    "Top-up Required",
                    "Top-up",
                    "Unfunded Top-up",
                    "Top-up from Hedge Fund",
                    "Top-up from Global Growth",
                    "Top-up from Local Growth",
                    "Top-up from Global Dividend",
                    "Top-up from Local Dividend",
                ]
            ].copy()
        )

        if topup_detail_df.empty:

            st.info(
                "No top-up calculations occur during "
                "the selected projection period."
            )

        else:

            st.dataframe(
                topup_detail_df.style.format(
                    {
                        column:
                            "R {:,.2f}"
                        for column in topup_detail_df.columns
                        if column != "Year"
                    }
                ),
                width="stretch",
                hide_index=True,
            )

        st.divider()

        # =============================================
        # MODEL AUDIT
        # =============================================

        st.markdown(
            "### Export Calculation Workbook"
        )

        st.caption(
            "Download the full projection, all seven portfolio "
            "calculation schedules, top-up waterfall, contribution "
            "analysis and audit checks in one Excel workbook."
        )

        calculation_excel_bytes = (
            build_calculation_excel_export(
                calculation_projection
            )
        )

        st.download_button(
            "Download Complete Calculation Workbook",
            data=calculation_excel_bytes,
            file_name=(
                "Living_Annuity_"
                "Calculation_Audit.xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-"
                "officedocument.spreadsheetml.sheet"
            ),
            width="stretch",
            type="primary",
        )

        st.divider()

        st.markdown(
            "### Model Reconciliation Audit"
        )

        audit_df = (
            build_model_audit_table(
                calculation_projection
            )
        )

        audit_tolerance = 0.01

        audit_df[
            "Portfolio Status"
        ] = audit_df[
            "Portfolio Reconciliation"
        ].apply(
            lambda value:
                "PASS"
                if abs(value)
                <= audit_tolerance
                else "CHECK"
        )

        audit_df[
            "Top-Up Status"
        ] = audit_df[
            "Top-Up Reconciliation"
        ].apply(
            lambda value:
                "PASS"
                if abs(value)
                <= audit_tolerance
                else "CHECK"
        )

        audit_df[
            "Withdrawal Status"
        ] = audit_df[
            "Withdrawal Reconciliation"
        ].apply(
            lambda value:
                "PASS"
                if abs(value)
                <= audit_tolerance
                else "CHECK"
        )

        st.dataframe(
            audit_df.style.format(
                {
                    "Portfolio Reconciliation":
                        "R {:,.2f}",
                    "Top-Up Reconciliation":
                        "R {:,.2f}",
                    "Withdrawal Reconciliation":
                        "R {:,.2f}",
                }
            ),
            width="stretch",
            hide_index=True,
        )

        failed_audits = audit_df[
            (
                audit_df[
                    "Portfolio Status"
                ]
                != "PASS"
            )
            | (
                audit_df[
                    "Top-Up Status"
                ]
                != "PASS"
            )
            | (
                audit_df[
                    "Withdrawal Status"
                ]
                != "PASS"
            )
        ]

        if failed_audits.empty:

            st.success(
                "All displayed reconciliation checks pass "
                "within the selected rounding tolerance."
            )

        else:

            st.error(
                "One or more reconciliation checks require review."
            )

        st.markdown(
            """
            <div class="info-card">
                <strong>Audit formulas</strong><br><br>
                <strong>Portfolio Reconciliation</strong><br>
                Sum of all closing portfolio sleeves - Total Portfolio = 0<br><br>
                <strong>Top-Up Reconciliation</strong><br>
                Sum of capital withdrawn from funding portfolios - Top-Up credited = 0<br><br>
                <strong>Withdrawal Reconciliation</strong><br>
                Scheduled Withdrawal - Actual Withdrawal - Withdrawal Shortfall = 0
            </div>
            """,
            unsafe_allow_html=True,
        )


# =================================================
# STRESS TESTS PAGE
# =================================================

elif page == "Stress Tests":

    st.markdown(
        '<div class="section-title">'
        'Living Annuity Stress Testing'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Test the Living Annuity against lower investment returns, "
        "dividend-yield shocks, higher income escalation, an early "
        "sequence-of-returns shock and a combined downside scenario."
    )

    stress_explanations = (
        get_stress_test_explanations()
    )

    st.markdown(
        "### Stress-Test Scenario Definitions"
    )

    st.caption(
        "Each stress scenario changes only the assumptions described below. "
        "All other live-model assumptions remain unchanged."
    )

    stress_explanation_rows = []

    for scenario_name in [
        "Base Case",
        "Returns -2%",
        "Returns -4%",
        "Dividend Yield Shock",
        "Higher Income Escalation",
        "Early Sequence Shock",
        "Combined Downside",
    ]:

        stress_explanation_rows.append(
            {
                "Scenario":
                    scenario_name,
                "What Changes":
                    stress_explanations[
                        scenario_name
                    ],
            }
        )

    stress_explanation_df = pd.DataFrame(
        stress_explanation_rows
    )

    st.dataframe(
        stress_explanation_df,
        width="stretch",
        hide_index=True,
        column_config={
            "Scenario":
                st.column_config.TextColumn(
                    "Scenario",
                    width="medium",
                ),
            "What Changes":
                st.column_config.TextColumn(
                    "Scenario Explanation",
                    width="large",
                ),
        },
    )

    with st.expander(
        "Detailed Stress-Test Methodology",
        expanded=False,
    ):

        for scenario_name in [
            "Base Case",
            "Returns -2%",
            "Returns -4%",
            "Dividend Yield Shock",
            "Higher Income Escalation",
            "Early Sequence Shock",
            "Combined Downside",
        ]:

            st.markdown(
                f"#### {scenario_name}"
            )

            st.write(
                stress_explanations[
                    scenario_name
                ]
            )

    st.divider()

    stress_results, stress_projections = (
        build_stress_test_results()
    )

    st.markdown(
        "### Stress-Test Summary"
    )

    st.dataframe(
        stress_results.style.format(
            {
                "Final Capital":
                    "R {:,.0f}",
                "Total Income Paid":
                    "R {:,.0f}",
                "Total Income Shortfall":
                    "R {:,.0f}",
            }
        ),
        width="stretch",
        hide_index=True,
    )

    st.caption(
        "Final Capital shows the portfolio value at the end of the projection. "
        "Total Income Paid is the actual client income delivered. First Shortfall Year "
        "identifies when scheduled income can no longer be fully paid. Depletion Year "
        "shows when total portfolio capital reaches zero. Total Income Shortfall is the "
        "cumulative difference between scheduled and actual withdrawals."
    )

    st.divider()

    st.markdown(
        "### Final Capital Comparison"
    )

    stress_capital_chart_df = (
        stress_results[
            [
                "Scenario",
                "Final Capital",
            ]
        ]
    )

    st.bar_chart(
        stress_capital_chart_df,
        x="Scenario",
        y="Final Capital",
        height=380,
        width="stretch",
    )

    st.divider()

    st.markdown(
        "### Scenario Projection Comparison"
    )

    selected_stress = st.selectbox(
        "Select Stress Scenario",
        [
            name
            for name
            in stress_projections
            if name != "Base Case"
        ],
        key="stress_scenario_selector",
    )

    base_projection = (
        stress_projections[
            "Base Case"
        ]
    )

    selected_projection = (
        stress_projections[
            selected_stress
        ]
    )

    stress_compare_df = pd.DataFrame(
        {
            "Year":
                base_projection[
                    "Year"
                ],
            "Base Case":
                base_projection[
                    "Total Portfolio"
                ],
            selected_stress:
                selected_projection[
                    "Total Portfolio"
                ],
        }
    )

    st.line_chart(
        stress_compare_df,
        x="Year",
        y=[
            "Base Case",
            selected_stress,
        ],
        height=420,
        width="stretch",
    )

    base_sustainability = (
        build_sustainability_metrics(
            base_projection
        )
    )

    stress_sustainability = (
        build_sustainability_metrics(
            selected_projection
        )
    )

    m1, m2, m3, m4 = (
        st.columns(4)
    )

    m1.metric(
        "Base Final Capital",
        f"R {base_projection.iloc[-1]['Total Portfolio']:,.0f}",
    )

    m2.metric(
        f"{selected_stress} Final Capital",
        f"R {selected_projection.iloc[-1]['Total Portfolio']:,.0f}",
    )

    m3.metric(
        "Base First Shortfall",
        (
            f"Year {base_sustainability['first_shortfall_year']}"
            if base_sustainability[
                "first_shortfall_year"
            ]
            is not None
            else "None"
        ),
    )

    m4.metric(
        "Stress First Shortfall",
        (
            f"Year {stress_sustainability['first_shortfall_year']}"
            if stress_sustainability[
                "first_shortfall_year"
            ]
            is not None
            else "None"
        ),
    )



# =================================================
# SCENARIOS PAGE
# =================================================

elif page == "Scenarios":

    st.markdown(
        '<div class="section-title">'
        'Scenario Management & Comparison'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Save different Living Annuity strategies and compare "
        "their projected capital and income outcomes."
    )


    # =================================================
    # CURRENT LIVE MODEL
    # =================================================

    st.markdown("### Current Live Model")

    current_projection = (
        build_living_annuity_projection()
    )

    current_initial_value = (
        current_projection.iloc[0][
            "Total Portfolio"
        ]
    )

    current_final_value = (
        current_projection.iloc[-1][
            "Total Portfolio"
        ]
    )

    current_total_withdrawals = (
        current_projection[
            "Withdrawal"
        ].sum()
    )

    current_horizon = int(
        st.session_state[
            "projection_horizon"
        ]
    )

    current1, current2, current3, current4 = (
        st.columns(4)
    )

    current1.metric(
        "Initial Investment",
        f"R {current_initial_value:,.0f}",
    )

    current2.metric(
        "Initial Drawdown",
        (
            f"{st.session_state['withdrawal_rate_0_5']:.2f}%"
        ),
    )

    current3.metric(
        f"Portfolio at Year {current_horizon}",
        f"R {current_final_value:,.0f}",
    )

    current4.metric(
        "Total Withdrawals",
        f"R {current_total_withdrawals:,.0f}",
    )

    st.divider()


    # =================================================
    # SAVE CURRENT SCENARIO
    # =================================================

    st.markdown("### Save Current Scenario")

    save_col1, save_col2 = st.columns(
        [3, 1]
    )

    with save_col1:

        scenario_name = st.text_input(
            "Scenario Name",
            placeholder=(
                "e.g. Base Case, Higher Income, Conservative Returns"
            ),
            key="scenario_name_input",
        )

    with save_col2:

        st.write("")
        st.write("")

        save_clicked = st.button(
            "Save Scenario",
            width="stretch",
            type="primary",
        )

    if save_clicked:

        success, message = (
            save_current_scenario(
                scenario_name
            )
        )

        if success:
            st.success(message)

        else:
            st.error(message)

    st.divider()


    # =================================================
    # SAVED SCENARIO LIBRARY
    # =================================================

    st.markdown("### Saved Scenario Library")

    scenario_names = list(
        st.session_state[
            "saved_scenarios"
        ].keys()
    )

    if not scenario_names:

        st.info(
            "No scenarios have been saved yet. "
            "Enter a scenario name above and select Save Scenario."
        )

    else:

        library_rows = []

        for name in scenario_names:

            scenario = (
                st.session_state[
                    "saved_scenarios"
                ][name]
            )

            scenario_inputs = (
                scenario["inputs"]
            )

            scenario_projection = pd.DataFrame(
                scenario["projection"]
            )

            scenario_horizon = int(
                scenario_inputs[
                    "projection_horizon"
                ]
            )

            final_value = (
                scenario_projection.iloc[-1][
                    "Total Portfolio"
                ]
            )

            total_withdrawals = (
                scenario_projection[
                    "Withdrawal"
                ].sum()
            )

            scenario_sustainability = (
                build_sustainability_metrics(
                    scenario_projection
                )
            )

            library_rows.append(
                {
                    "Scenario": name,

                    "Initial Investment":
                        scenario_inputs[
                            "initial_investment"
                        ],

                    "Initial Drawdown (%)":
                        scenario_inputs[
                            "withdrawal_rate_0_5"
                        ],

                    "Escalation 0-5 (%)":
                        scenario_inputs[
                            "income_escalation_0_5"
                        ],

                    "Drawdown 5+ (%)":
                        scenario_inputs[
                            "withdrawal_rate_5_plus"
                        ],

                    "Escalation 5+ (%)":
                        scenario_inputs[
                            "income_escalation_5_plus"
                        ],

                    f"Portfolio at Year {scenario_horizon}":
                        final_value,

                    "Total Withdrawals":
                        total_withdrawals,

                    "Sustainability":
                        scenario_sustainability[
                            "status_text"
                        ],

                    "First Shortfall Year":
                        scenario_sustainability[
                            "first_shortfall_year"
                        ],

                    "Total Income Shortfall":
                        scenario_sustainability[
                            "total_shortfall"
                        ],
                }
            )

        library_df = pd.DataFrame(
            library_rows
        )

        st.dataframe(
            library_df.style.format(
                {
                    "Initial Investment":
                        "R {:,.0f}",

                    "Initial Drawdown (%)":
                        "{:.2f}%",

                    "Escalation 0-5 (%)":
                        "{:.2f}%",

                    "Drawdown 5+ (%)":
                        "{:.2f}%",

                    "Escalation 5+ (%)":
                        "{:.2f}%",

                    "Total Withdrawals":
                        "R {:,.0f}",

                    "Total Income Shortfall":
                        "R {:,.0f}",
                }
            ),
            width="stretch",
            hide_index=True,
        )

        st.write("")


        # =================================================
        # LOAD / DELETE SCENARIO
        # =================================================

        st.markdown("#### Manage Saved Scenario")

        manage_col1, manage_col2, manage_col3 = (
            st.columns([2, 1, 1])
        )

        with manage_col1:

            selected_manage_scenario = (
                st.selectbox(
                    "Select Scenario",
                    scenario_names,
                    key="manage_scenario_selector",
                )
            )

        with manage_col2:

            st.write("")
            st.write("")

            load_clicked = st.button(
                "Load Scenario",
                width="stretch",
            )

        with manage_col3:

            st.write("")
            st.write("")

            delete_clicked = st.button(
                "Delete Scenario",
                width="stretch",
            )


        if load_clicked:

            success, message = (
                load_saved_scenario(
                    selected_manage_scenario
                )
            )

            if success:

                st.success(message)

                st.rerun()

            else:

                st.error(message)


        if delete_clicked:

            success, message = (
                delete_saved_scenario(
                    selected_manage_scenario
                )
            )

            if success:

                st.success(message)

                st.rerun()

            else:

                st.error(message)

        st.divider()


        # =================================================
        # SCENARIO COMPARISON
        # =================================================

        st.markdown("### Compare Scenarios")

        compare_col1, compare_col2 = (
            st.columns(2)
        )

        with compare_col1:

            scenario_a_name = st.selectbox(
                "Scenario A",
                scenario_names,
                index=0,
                key="scenario_a_selector",
            )

        with compare_col2:

            scenario_b_index = (
                1
                if len(scenario_names) > 1
                else 0
            )

            scenario_b_name = st.selectbox(
                "Scenario B",
                scenario_names,
                index=scenario_b_index,
                key="scenario_b_selector",
            )


        scenario_a = (
            st.session_state[
                "saved_scenarios"
            ][scenario_a_name]
        )

        scenario_b = (
            st.session_state[
                "saved_scenarios"
            ][scenario_b_name]
        )

        projection_a = pd.DataFrame(
            scenario_a["projection"]
        )

        projection_b = pd.DataFrame(
            scenario_b["projection"]
        )

        inputs_a = scenario_a["inputs"]
        inputs_b = scenario_b["inputs"]


        # =================================================
        # COMPARISON METRICS
        # =================================================

        final_a = (
            projection_a.iloc[-1][
                "Total Portfolio"
            ]
        )

        final_b = (
            projection_b.iloc[-1][
                "Total Portfolio"
            ]
        )

        withdrawals_a = (
            projection_a[
                "Withdrawal"
            ].sum()
        )

        withdrawals_b = (
            projection_b[
                "Withdrawal"
            ].sum()
        )

        capital_difference = (
            final_b
            - final_a
        )

        withdrawal_difference = (
            withdrawals_b
            - withdrawals_a
        )

        sustainability_a = (
            build_sustainability_metrics(
                projection_a
            )
        )

        sustainability_b = (
            build_sustainability_metrics(
                projection_b
            )
        )

        st.write("")

        comparison1, comparison2, comparison3, comparison4 = (
            st.columns(4)
        )

        comparison1.metric(
            f"{scenario_a_name} Final Capital",
            f"R {final_a:,.0f}",
        )

        comparison2.metric(
            f"{scenario_b_name} Final Capital",
            f"R {final_b:,.0f}",
        )

        comparison3.metric(
            "Capital Difference",
            f"R {capital_difference:,.0f}",
        )

        comparison4.metric(
            "Withdrawal Difference",
            f"R {withdrawal_difference:,.0f}",
        )

        st.write("")

        sustain1, sustain2, sustain3, sustain4 = (
            st.columns(4)
        )

        sustain1.metric(
            f"{scenario_a_name} Shortfall",
            (
                f"Year {sustainability_a['first_shortfall_year']}"
                if sustainability_a["first_shortfall_year"]
                is not None
                else "None"
            ),
        )

        sustain2.metric(
            f"{scenario_b_name} Shortfall",
            (
                f"Year {sustainability_b['first_shortfall_year']}"
                if sustainability_b["first_shortfall_year"]
                is not None
                else "None"
            ),
        )

        sustain3.metric(
            f"{scenario_a_name} Total Shortfall",
            f"R {sustainability_a['total_shortfall']:,.0f}",
        )

        sustain4.metric(
            f"{scenario_b_name} Total Shortfall",
            f"R {sustainability_b['total_shortfall']:,.0f}",
        )

        scenario_a_exhaustion = (
            get_capital_exhaustion_years(
                projection_a
            )
        )

        scenario_b_exhaustion = (
            get_capital_exhaustion_years(
                projection_b
            )
        )

        scenario_a_dividend_funding = float(
            projection_a[
                "Top-up from Global Dividend"
            ].sum()
            + projection_a[
                "Top-up from Local Dividend"
            ].sum()
        )

        scenario_b_dividend_funding = float(
            projection_b[
                "Top-up from Global Dividend"
            ].sum()
            + projection_b[
                "Top-up from Local Dividend"
            ].sum()
        )

        st.write("")

        compare_detail_df = pd.DataFrame(
            [
                {
                    "Metric":
                        "Depletion Year",
                    scenario_a_name:
                        sustainability_a[
                            "depletion_year"
                        ],
                    scenario_b_name:
                        sustainability_b[
                            "depletion_year"
                        ],
                },
                {
                    "Metric":
                        "Total Top-Ups",
                    scenario_a_name:
                        float(
                            projection_a[
                                "Top-up"
                            ].sum()
                        ),
                    scenario_b_name:
                        float(
                            projection_b[
                                "Top-up"
                            ].sum()
                        ),
                },
                {
                    "Metric":
                        "Dividend Capital Used for Top-Ups",
                    scenario_a_name:
                        scenario_a_dividend_funding,
                    scenario_b_name:
                        scenario_b_dividend_funding,
                },
                {
                    "Metric":
                        "Final Income Bucket",
                    scenario_a_name:
                        float(
                            projection_a.iloc[-1][
                                "Income Bucket"
                            ]
                        ),
                    scenario_b_name:
                        float(
                            projection_b.iloc[-1][
                                "Income Bucket"
                            ]
                        ),
                },
            ]
        )

        st.dataframe(
            compare_detail_df,
            width="stretch",
            hide_index=True,
        )

        st.write("")


        # =================================================
        # PORTFOLIO VALUE COMPARISON CHART
        # =================================================

        st.markdown(
            "#### Portfolio Value Comparison"
        )

        comparison_df = pd.DataFrame(
            {
                "Year":
                    projection_a["Year"],

                scenario_a_name:
                    projection_a[
                        "Total Portfolio"
                    ],

                scenario_b_name:
                    projection_b[
                        "Total Portfolio"
                    ],
            }
        )

        st.line_chart(
            comparison_df,
            x="Year",
            y=[
                scenario_a_name,
                scenario_b_name,
            ],
            height=420,
            width="stretch",
        )

        st.divider()


        # =================================================
        # WITHDRAWAL COMPARISON
        # =================================================

        st.markdown(
            "#### Annual Income Comparison"
        )

        income_comparison_df = pd.DataFrame(
            {
                "Year":
                    projection_a["Year"],

                scenario_a_name:
                    projection_a[
                        "Withdrawal"
                    ],

                scenario_b_name:
                    projection_b[
                        "Withdrawal"
                    ],
            }
        )

        st.line_chart(
            income_comparison_df,
            x="Year",
            y=[
                scenario_a_name,
                scenario_b_name,
            ],
            height=380,
            width="stretch",
        )

        st.divider()


        # =================================================
        # ASSUMPTION COMPARISON
        # =================================================

        st.markdown(
            "#### Key Assumption Comparison"
        )

        assumption_comparison = pd.DataFrame(
            [
                {
                    "Assumption":
                        "Initial Investment",

                    scenario_a_name:
                        inputs_a[
                            "initial_investment"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "initial_investment"
                        ],
                },
                {
                    "Assumption":
                        "Withdrawal Rate 0-5 (%)",

                    scenario_a_name:
                        inputs_a[
                            "withdrawal_rate_0_5"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "withdrawal_rate_0_5"
                        ],
                },
                {
                    "Assumption":
                        "Income Escalation 0-5 (%)",

                    scenario_a_name:
                        inputs_a[
                            "income_escalation_0_5"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "income_escalation_0_5"
                        ],
                },
                {
                    "Assumption":
                        "Withdrawal Rate 5+ (%)",

                    scenario_a_name:
                        inputs_a[
                            "withdrawal_rate_5_plus"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "withdrawal_rate_5_plus"
                        ],
                },
                {
                    "Assumption":
                        "Income Escalation 5+ (%)",

                    scenario_a_name:
                        inputs_a[
                            "income_escalation_5_plus"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "income_escalation_5_plus"
                        ],
                },
                {
                    "Assumption":
                        "Global Growth Return (%)",

                    scenario_a_name:
                        inputs_a[
                            "global_growth_return"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "global_growth_return"
                        ],
                },
                {
                    "Assumption":
                        "Local Growth Return (%)",

                    scenario_a_name:
                        inputs_a[
                            "local_growth_return"
                        ],

                    scenario_b_name:
                        inputs_b[
                            "local_growth_return"
                        ],
                },
            ]
        )

        st.dataframe(
            assumption_comparison,
            width="stretch",
            hide_index=True,
        )


        # =================================================
        # INTERPRETATION
        # =================================================

        st.write("")

        if final_b > final_a:

            st.success(
                f"{scenario_b_name} produces "
                f"R {final_b - final_a:,.0f} more capital "
                f"at the end of the projection than "
                f"{scenario_a_name}."
            )

        elif final_b < final_a:

            st.warning(
                f"{scenario_b_name} produces "
                f"R {final_a - final_b:,.0f} less capital "
                f"at the end of the projection than "
                f"{scenario_a_name}."
            )

        else:

            st.info(
                "Both scenarios produce the same final portfolio value."
            )
# =================================================
# OPTIMISER PAGE
# =================================================

elif page == "Optimiser":

    st.markdown(
        '<div class="section-title">'
        'Sustainable Drawdown Optimiser'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Calculate the maximum sustainable Year 6+ drawdown "
        "rate while preserving a selected target capital value "
        "at the end of the projection."
    )


    # =================================================
    # CURRENT MODEL
    # =================================================

    current_projection = (
        build_living_annuity_projection()
    )

    current_horizon = int(
        st.session_state[
            "projection_horizon"
        ]
    )

    current_final_capital = float(
        current_projection.iloc[-1][
            "Total Portfolio"
        ]
    )

    current_drawdown = float(
        st.session_state[
            "withdrawal_rate_5_plus"
        ]
    )

    current_total_withdrawals = float(
        current_projection[
            "Withdrawal"
        ].sum()
    )

    initial_investment = float(
        st.session_state[
            "initial_investment"
        ]
    )


    # =================================================
    # CURRENT STRATEGY SUMMARY
    # =================================================

    st.markdown(
        "### Current Strategy"
    )

    current1, current2, current3, current4 = (
        st.columns(4)
    )

    current1.metric(
        "Initial Investment",
        f"R {initial_investment:,.0f}",
    )

    current2.metric(
        "Current Year 6+ Drawdown",
        f"{current_drawdown:.2f}%",
    )

    current3.metric(
        f"Capital at Year {current_horizon}",
        f"R {current_final_capital:,.0f}",
    )

    current4.metric(
        "Total Withdrawals",
        f"R {current_total_withdrawals:,.0f}",
    )

    st.divider()


    # =================================================
    # OPTIMISER INPUT
    # =================================================

    st.markdown(
        "### Target Capital"
    )

    target_col1, target_col2 = (
        st.columns([2, 1])
    )

    with target_col1:

        target_final_capital = (
            st.number_input(
                label=(
                    f"Required Capital at Year "
                    f"{current_horizon} (R)"
                ),
                min_value=0.0,
                value=float(
                    initial_investment
                    * 0.625
                ),
                step=100_000.0,
                format="%.0f",
                key="optimiser_target_capital",
            )
        )

    with target_col2:

        target_percentage = (
            target_final_capital
            / initial_investment
            * 100
            if initial_investment > 0
            else 0
        )

        st.metric(
            "Target as % of Initial Capital",
            f"{target_percentage:.1f}%",
        )


    st.write("")

    optimise_clicked = st.button(
        "Calculate Sustainable Drawdown",
        type="primary",
        width="stretch",
    )


    # =================================================
    # RUN OPTIMISER
    # =================================================

    if optimise_clicked:

        optimiser_result = (
            solve_sustainable_drawdown(
                target_final_capital
            )
        )

        st.session_state[
            "optimiser_result"
        ] = optimiser_result

        st.session_state[
            "optimiser_target"
        ] = target_final_capital


    # =================================================
    # DISPLAY RESULT
    # =================================================

    if (
        "optimiser_result"
        in st.session_state
    ):

        result = st.session_state[
            "optimiser_result"
        ]

        result_target = (
            st.session_state[
                "optimiser_target"
            ]
        )

        optimised_drawdown = float(
            result["drawdown"]
        )

        optimised_projection = (
            result["projection"]
        )

        optimised_final_capital = float(
            result["final_capital"]
        )

        optimised_total_withdrawals = float(
            optimised_projection[
                "Withdrawal"
            ].sum()
        )

        # -------------------------------------------------
        # STARTING YEAR 6 INCOME
        # -------------------------------------------------

        year_6_income = (
            initial_investment
            * (
                optimised_drawdown
                / 100
            )
            * (
                1
                + (
                    st.session_state[
                        "income_escalation_5_plus"
                    ]
                    / 100
                )
            ) ** 6
        )

        year_6_monthly_income = (
            year_6_income
            / 12
        )

        st.divider()

        st.markdown(
            "### Optimised Strategy"
        )


        # =================================================
        # STATUS MESSAGE
        # =================================================

        if (
            result["status"]
            == "unachievable"
        ):

            st.error(
                "The selected target capital cannot be achieved "
                "even at the minimum permitted Year 6+ drawdown "
                "rate of 2.50%."
            )

        elif (
            result["status"]
            == "maximum"
        ):

            st.success(
                "The portfolio can support the maximum permitted "
                "Year 6+ drawdown rate of 17.50% while still "
                "meeting the selected target capital."
            )

        else:

            st.success(
                "A sustainable Year 6+ drawdown rate "
                "has been calculated."
            )


        # =================================================
        # RESULT METRICS
        # =================================================

        result1, result2, result3, result4 = (
            st.columns(4)
        )

        result1.metric(
            "Sustainable Year 6+ Drawdown",
            f"{optimised_drawdown:.2f}%",
            delta=(
                f"{optimised_drawdown - current_drawdown:+.2f}%"
            ),
        )

        result2.metric(
            "Year 6 Annual Income",
            f"R {year_6_income:,.0f}",
        )

        result3.metric(
            "Year 6 Monthly Income",
            f"R {year_6_monthly_income:,.0f}",
        )

        result4.metric(
            f"Capital at Year {current_horizon}",
            f"R {optimised_final_capital:,.0f}",
        )

        st.write("")

        secondary1, secondary2, secondary3 = (
            st.columns(3)
        )

        secondary1.metric(
            "Target Capital",
            f"R {result_target:,.0f}",
        )

        secondary2.metric(
            "Optimised Total Withdrawals",
            f"R {optimised_total_withdrawals:,.0f}",
        )

        withdrawal_difference = (
            optimised_total_withdrawals
            - current_total_withdrawals
        )

        secondary3.metric(
            "Withdrawal Difference",
            f"R {withdrawal_difference:,.0f}",
        )

        st.divider()


        # =================================================
        # CURRENT VS OPTIMISED PROJECTION
        # =================================================

        st.markdown(
            "### Current vs Optimised Capital"
        )

        comparison_df = pd.DataFrame(
            {
                "Year":
                    current_projection[
                        "Year"
                    ],

                "Current Strategy":
                    current_projection[
                        "Total Portfolio"
                    ],

                "Optimised Strategy":
                    optimised_projection[
                        "Total Portfolio"
                    ],
            }
        )

        st.line_chart(
            comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Optimised Strategy",
            ],
            height=420,
            width="stretch",
        )

        st.divider()


        # =================================================
        # INCOME COMPARISON
        # =================================================

        st.markdown(
            "### Current vs Optimised Income"
        )

        income_comparison_df = pd.DataFrame(
            {
                "Year":
                    current_projection[
                        "Year"
                    ],

                "Current Strategy":
                    current_projection[
                        "Withdrawal"
                    ],

                "Optimised Strategy":
                    optimised_projection[
                        "Withdrawal"
                    ],
            }
        )

        st.line_chart(
            income_comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Optimised Strategy",
            ],
            height=380,
            width="stretch",
        )

        st.divider()


        # =================================================
        # APPLY OPTIMISED DRAWDOWN
        # =================================================

        st.markdown(
            "### Apply Optimised Strategy"
        )

        st.caption(
            "This will replace the current Year 6+ drawdown "
            "rate with the optimised rate. All other portfolio, "
            "return and escalation assumptions remain unchanged."
        )

        apply_clicked = st.button(
            "Apply Optimised Drawdown to Live Model",
            width="stretch",
        )

        if apply_clicked:

            st.session_state[
                "withdrawal_rate_5_plus"
            ] = optimised_drawdown

            temp_key = (
                "_withdrawal_rate_5_plus"
            )

            if temp_key in st.session_state:
                del st.session_state[
                    temp_key
                ]

            st.success(
                "The optimised Year 6+ drawdown rate "
                "has been applied to the live model."
            )

            st.rerun()


        # =================================================
        # SAVE AS SCENARIO
        # =================================================

        st.write("")

        st.markdown(
            "### Save Optimised Scenario"
        )

        save_opt_col1, save_opt_col2 = (
            st.columns([3, 1])
        )

        with save_opt_col1:

            optimised_scenario_name = (
                st.text_input(
                    "Optimised Scenario Name",
                    value="Optimised Strategy",
                    key=(
                        "optimised_scenario_name"
                    ),
                )
            )

        with save_opt_col2:

            st.write("")
            st.write("")

            save_optimised_clicked = (
                st.button(
                    "Save Optimised Scenario",
                    width="stretch",
                )
            )

        if save_optimised_clicked:

            original_drawdown = (
                st.session_state[
                    "withdrawal_rate_5_plus"
                ]
            )

            try:

                st.session_state[
                    "withdrawal_rate_5_plus"
                ] = optimised_drawdown

                success, message = (
                    save_current_scenario(
                        optimised_scenario_name
                    )
                )

            finally:

                st.session_state[
                    "withdrawal_rate_5_plus"
                ] = original_drawdown

            if success:

                st.success(
                    message
                )

            else:

                st.error(
                    message
                )


        # =================================================
        # METHODOLOGY
        # =================================================

        st.write("")

        st.markdown(
            '<div class="info-card">'
            '<strong>Optimiser methodology</strong><br>'
            'The optimiser changes only the Year 6+ withdrawal rate. '
            'The initial investment, Years 0-5 withdrawal rate, '
            'income escalation assumptions, portfolio allocation '
            'and investment return assumptions remain unchanged. '
            'The solver searches the permitted 2.50% to 17.50% '
            'drawdown range for the highest rate that still meets '
            'the selected final-capital target.'
            '</div>',
            unsafe_allow_html=True,
        )


    st.divider()

    # =================================================
    # OPTION 2 - OPTIMISE INITIAL DRAWDOWN
    # =================================================

    st.markdown("## Optimise Initial Drawdown")

    st.caption(
        "Calculate the maximum sustainable Years 0-5 withdrawal rate "
        "while preserving the same target capital. The Year 6+ "
        "withdrawal rate and both escalation assumptions remain unchanged."
    )

    current_initial_drawdown = float(
        st.session_state["withdrawal_rate_0_5"]
    )

    current_initial_annual_income = (
        initial_investment
        * current_initial_drawdown
        / 100
    )

    current_initial_monthly_income = (
        current_initial_annual_income
        / 12
    )

    initial1, initial2, initial3 = st.columns(3)

    initial1.metric(
        "Current Initial Drawdown",
        f"{current_initial_drawdown:.2f}%",
    )

    initial2.metric(
        "Current Initial Annual Income",
        f"R {current_initial_annual_income:,.0f}",
    )

    initial3.metric(
        "Current Initial Monthly Income",
        f"R {current_initial_monthly_income:,.0f}",
    )

    st.write("")

    optimise_initial_clicked = st.button(
        "Calculate Sustainable Initial Drawdown",
        type="primary",
        width="stretch",
        key="optimise_initial_drawdown_button",
    )

    if optimise_initial_clicked:
        initial_optimiser_result = (
            solve_sustainable_initial_drawdown(
                target_final_capital
            )
        )

        st.session_state[
            "initial_optimiser_result"
        ] = initial_optimiser_result

        st.session_state[
            "initial_optimiser_target"
        ] = target_final_capital

    if "initial_optimiser_result" in st.session_state:

        initial_result = st.session_state[
            "initial_optimiser_result"
        ]

        initial_result_target = st.session_state[
            "initial_optimiser_target"
        ]

        optimised_initial_drawdown = float(
            initial_result["drawdown"]
        )

        optimised_initial_projection = (
            initial_result["projection"]
        )

        optimised_initial_final_capital = float(
            initial_result["final_capital"]
        )

        optimised_initial_total_withdrawals = float(
            optimised_initial_projection[
                "Withdrawal"
            ].sum()
        )

        optimised_initial_annual_income = (
            initial_investment
            * optimised_initial_drawdown
            / 100
        )

        optimised_initial_monthly_income = (
            optimised_initial_annual_income
            / 12
        )

        initial_escalation = (
            st.session_state[
                "income_escalation_0_5"
            ]
            / 100
        )

        optimised_year_5_income = (
            initial_investment
            * (
                optimised_initial_drawdown
                / 100
            )
            * (
                1 + initial_escalation
            ) ** 5
        )

        st.write("")
        st.markdown(
            "### Optimised Initial Strategy"
        )

        if (
            initial_result["status"]
            == "unachievable"
        ):
            st.error(
                "The selected target capital cannot be achieved "
                "even at the minimum permitted initial drawdown "
                "rate of 2.50%."
            )

        elif (
            initial_result["status"]
            == "maximum"
        ):
            st.success(
                "The portfolio can support the maximum permitted "
                "initial drawdown rate of 17.50% while still "
                "meeting the selected final-capital target."
            )

        else:
            st.success(
                "A sustainable initial drawdown rate "
                "has been calculated."
            )

        init_result1, init_result2, init_result3, init_result4 = (
            st.columns(4)
        )

        init_result1.metric(
            "Sustainable Initial Drawdown",
            f"{optimised_initial_drawdown:.2f}%",
            delta=(
                f"{optimised_initial_drawdown - current_initial_drawdown:+.2f}%"
            ),
        )

        init_result2.metric(
            "Initial Annual Income",
            f"R {optimised_initial_annual_income:,.0f}",
        )

        init_result3.metric(
            "Initial Monthly Income",
            f"R {optimised_initial_monthly_income:,.0f}",
        )

        init_result4.metric(
            f"Capital at Year {current_horizon}",
            f"R {optimised_initial_final_capital:,.0f}",
        )

        st.write("")

        init_secondary1, init_secondary2, init_secondary3 = (
            st.columns(3)
        )

        init_secondary1.metric(
            "Year 5 Annual Income",
            f"R {optimised_year_5_income:,.0f}",
        )

        init_secondary2.metric(
            "Total Projected Withdrawals",
            f"R {optimised_initial_total_withdrawals:,.0f}",
        )

        init_secondary3.metric(
            "Target Capital",
            f"R {initial_result_target:,.0f}",
        )

        st.divider()

        st.markdown(
            "### Current vs Optimised Initial Capital"
        )

        initial_capital_comparison_df = pd.DataFrame(
            {
                "Year":
                    current_projection[
                        "Year"
                    ],

                "Current Strategy":
                    current_projection[
                        "Total Portfolio"
                    ],

                "Optimised Initial Drawdown":
                    optimised_initial_projection[
                        "Total Portfolio"
                    ],
            }
        )

        st.line_chart(
            initial_capital_comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Optimised Initial Drawdown",
            ],
            height=420,
            width="stretch",
        )

        st.divider()

        st.markdown(
            "### Current vs Optimised Initial Income"
        )

        initial_income_comparison_df = pd.DataFrame(
            {
                "Year":
                    current_projection[
                        "Year"
                    ],

                "Current Strategy":
                    current_projection[
                        "Withdrawal"
                    ],

                "Optimised Initial Drawdown":
                    optimised_initial_projection[
                        "Withdrawal"
                    ],
            }
        )

        st.line_chart(
            initial_income_comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Optimised Initial Drawdown",
            ],
            height=380,
            width="stretch",
        )

        st.divider()

        st.markdown(
            "### Apply Optimised Initial Strategy"
        )

        st.caption(
            "This changes only the Years 0-5 withdrawal rate. "
            "The Year 6+ withdrawal rate, escalation assumptions, "
            "portfolio allocation and return assumptions remain unchanged."
        )

        apply_initial_clicked = st.button(
            "Apply Optimised Initial Drawdown to Live Model",
            width="stretch",
            key="apply_optimised_initial_drawdown",
        )

        if apply_initial_clicked:

            st.session_state[
                "withdrawal_rate_0_5"
            ] = optimised_initial_drawdown

            temp_key = (
                "_withdrawal_rate_0_5"
            )

            if temp_key in st.session_state:
                del st.session_state[
                    temp_key
                ]

            st.success(
                "The optimised initial drawdown rate "
                "has been applied to the live model."
            )

            st.rerun()

        st.write("")

        st.markdown(
            "### Save Optimised Initial Scenario"
        )

        save_initial_col1, save_initial_col2 = (
            st.columns([3, 1])
        )

        with save_initial_col1:

            optimised_initial_scenario_name = (
                st.text_input(
                    "Initial Optimised Scenario Name",
                    value="Optimised Initial Drawdown",
                    key=(
                        "optimised_initial_scenario_name"
                    ),
                )
            )

        with save_initial_col2:

            st.write("")
            st.write("")

            save_initial_clicked = (
                st.button(
                    "Save Initial Scenario",
                    width="stretch",
                    key=(
                        "save_optimised_initial_scenario"
                    ),
                )
            )

        if save_initial_clicked:

            original_initial_drawdown = (
                st.session_state[
                    "withdrawal_rate_0_5"
                ]
            )

            try:

                st.session_state[
                    "withdrawal_rate_0_5"
                ] = optimised_initial_drawdown

                success, message = (
                    save_current_scenario(
                        optimised_initial_scenario_name
                    )
                )

            finally:

                st.session_state[
                    "withdrawal_rate_0_5"
                ] = original_initial_drawdown

            if success:
                st.success(message)
            else:
                st.error(message)

        st.write("")

        st.markdown(
            '<div class="info-card">'
            '<strong>Initial drawdown optimiser methodology</strong><br>'
            'This optimiser changes only the Years 0-5 withdrawal rate. '
            'The Year 6+ withdrawal rate and both escalation assumptions '
            'remain unchanged. The solver searches the permitted '
            '2.50% to 17.50% range for the highest initial drawdown '
            'that still meets the selected final-capital target.'
            '</div>',
            unsafe_allow_html=True,
        )
    st.divider()

    # =================================================
    # OPTION 3 - OPTIMISE BOTH WITHDRAWAL RATES
    # =================================================

    st.markdown(
        "## Optimise Both Withdrawal Rates"
    )

    st.caption(
        "Calculate a single sustainable drawdown rate that "
        "is applied to both Years 0-5 and Year 6+. "
        "The two income escalation assumptions remain unchanged."
    )


    # =================================================
    # CURRENT WITHDRAWAL STRATEGY
    # =================================================

    current_initial_drawdown = float(
        st.session_state[
            "withdrawal_rate_0_5"
        ]
    )

    current_later_drawdown = float(
        st.session_state[
            "withdrawal_rate_5_plus"
        ]
    )

    combined1, combined2, combined3 = (
        st.columns(3)
    )

    combined1.metric(
        "Current Years 0-5 Drawdown",
        f"{current_initial_drawdown:.2f}%",
    )

    combined2.metric(
        "Current Year 6+ Drawdown",
        f"{current_later_drawdown:.2f}%",
    )

    combined3.metric(
        "Target Final Capital",
        f"R {target_final_capital:,.0f}",
    )

    st.write("")


    # =================================================
    # RUN COMBINED OPTIMISER
    # =================================================

    optimise_combined_clicked = st.button(
        "Calculate Sustainable Combined Drawdown",
        type="primary",
        width="stretch",
        key="optimise_combined_drawdown_button",
    )

    if optimise_combined_clicked:

        combined_optimiser_result = (
            solve_sustainable_combined_drawdown(
                target_final_capital
            )
        )

        st.session_state[
            "combined_optimiser_result"
        ] = combined_optimiser_result

        st.session_state[
            "combined_optimiser_target"
        ] = target_final_capital


    # =================================================
    # DISPLAY COMBINED RESULT
    # =================================================

    if (
        "combined_optimiser_result"
        in st.session_state
    ):

        combined_result = (
            st.session_state[
                "combined_optimiser_result"
            ]
        )

        combined_result_target = (
            st.session_state[
                "combined_optimiser_target"
            ]
        )

        optimised_combined_drawdown = float(
            combined_result[
                "drawdown"
            ]
        )

        optimised_combined_projection = (
            combined_result[
                "projection"
            ]
        )

        optimised_combined_final_capital = float(
            combined_result[
                "final_capital"
            ]
        )

        optimised_combined_total_withdrawals = float(
            optimised_combined_projection[
                "Withdrawal"
            ].sum()
        )


        # =================================================
        # CALCULATE INCOME VALUES
        # =================================================

        optimised_combined_initial_income = (
            initial_investment
            * optimised_combined_drawdown
            / 100
        )

        optimised_combined_monthly_income = (
            optimised_combined_initial_income
            / 12
        )

        first_escalation = (
            st.session_state[
                "income_escalation_0_5"
            ]
            / 100
        )

        second_escalation = (
            st.session_state[
                "income_escalation_5_plus"
            ]
            / 100
        )

        optimised_combined_year_5_income = (
            initial_investment
            * (
                optimised_combined_drawdown
                / 100
            )
            * (
                1 + first_escalation
            ) ** 5
        )

        optimised_combined_year_6_income = (
            initial_investment
            * (
                optimised_combined_drawdown
                / 100
            )
            * (
                1 + second_escalation
            ) ** 6
        )


        # =================================================
        # RESULT HEADING
        # =================================================

        st.write("")

        st.markdown(
            "### Optimised Combined Strategy"
        )


        # =================================================
        # STATUS MESSAGE
        # =================================================

        if (
            combined_result["status"]
            == "unachievable"
        ):

            st.error(
                "The selected target capital cannot be achieved "
                "even when both withdrawal rates are reduced "
                "to the minimum permitted rate of 2.50%."
            )

        elif (
            combined_result["status"]
            == "maximum"
        ):

            st.success(
                "The portfolio can support the maximum permitted "
                "drawdown rate of 17.50% across both withdrawal "
                "periods while still meeting the selected target."
            )

        else:

            st.success(
                "A sustainable combined drawdown rate "
                "has been calculated."
            )


        # =================================================
        # RESULT METRICS
        # =================================================

        combined_result1, combined_result2, combined_result3, combined_result4 = (
            st.columns(4)
        )

        combined_result1.metric(
            "Sustainable Drawdown",
            f"{optimised_combined_drawdown:.2f}%",
        )

        combined_result2.metric(
            "Initial Annual Income",
            f"R {optimised_combined_initial_income:,.0f}",
        )

        combined_result3.metric(
            "Initial Monthly Income",
            f"R {optimised_combined_monthly_income:,.0f}",
        )

        combined_result4.metric(
            f"Capital at Year {current_horizon}",
            f"R {optimised_combined_final_capital:,.0f}",
        )

        st.write("")

        combined_secondary1, combined_secondary2, combined_secondary3 = (
            st.columns(3)
        )

        combined_secondary1.metric(
            "Year 5 Annual Income",
            f"R {optimised_combined_year_5_income:,.0f}",
        )

        combined_secondary2.metric(
            "Year 6 Annual Income",
            f"R {optimised_combined_year_6_income:,.0f}",
        )

        combined_secondary3.metric(
            "Total Projected Withdrawals",
            f"R {optimised_combined_total_withdrawals:,.0f}",
        )

        st.write("")

        st.metric(
            "Target Final Capital",
            f"R {combined_result_target:,.0f}",
        )

        st.divider()


        # =================================================
        # CAPITAL COMPARISON
        # =================================================

        st.markdown(
            "### Current vs Combined Optimised Capital"
        )

        combined_capital_comparison_df = (
            pd.DataFrame(
                {
                    "Year":
                        current_projection[
                            "Year"
                        ],

                    "Current Strategy":
                        current_projection[
                            "Total Portfolio"
                        ],

                    "Combined Optimised Strategy":
                        optimised_combined_projection[
                            "Total Portfolio"
                        ],
                }
            )
        )

        st.line_chart(
            combined_capital_comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Combined Optimised Strategy",
            ],
            height=420,
            width="stretch",
        )

        st.divider()


        # =================================================
        # INCOME COMPARISON
        # =================================================

        st.markdown(
            "### Current vs Combined Optimised Income"
        )

        combined_income_comparison_df = (
            pd.DataFrame(
                {
                    "Year":
                        current_projection[
                            "Year"
                        ],

                    "Current Strategy":
                        current_projection[
                            "Withdrawal"
                        ],

                    "Combined Optimised Strategy":
                        optimised_combined_projection[
                            "Withdrawal"
                        ],
                }
            )
        )

        st.line_chart(
            combined_income_comparison_df,
            x="Year",
            y=[
                "Current Strategy",
                "Combined Optimised Strategy",
            ],
            height=380,
            width="stretch",
        )

        st.divider()


        # =================================================
        # APPLY COMBINED STRATEGY
        # =================================================

        st.markdown(
            "### Apply Combined Optimised Strategy"
        )

        st.caption(
            "This replaces both withdrawal rates with the "
            "same optimised drawdown rate. The escalation, "
            "portfolio and investment assumptions remain unchanged."
        )

        apply_combined_clicked = st.button(
            "Apply Combined Drawdown to Live Model",
            width="stretch",
            key="apply_combined_drawdown",
        )

        if apply_combined_clicked:

            st.session_state[
                "withdrawal_rate_0_5"
            ] = optimised_combined_drawdown

            st.session_state[
                "withdrawal_rate_5_plus"
            ] = optimised_combined_drawdown

            for temp_key in [
                "_withdrawal_rate_0_5",
                "_withdrawal_rate_5_plus",
            ]:

                if temp_key in st.session_state:
                    del st.session_state[
                        temp_key
                    ]

            st.success(
                "The combined optimised drawdown rate "
                "has been applied to both withdrawal periods."
            )

            st.rerun()


        # =================================================
        # SAVE COMBINED SCENARIO
        # =================================================

        st.write("")

        st.markdown(
            "### Save Combined Optimised Scenario"
        )

        save_combined_col1, save_combined_col2 = (
            st.columns([3, 1])
        )

        with save_combined_col1:

            combined_scenario_name = (
                st.text_input(
                    "Combined Scenario Name",
                    value="Optimised Combined Drawdown",
                    key="combined_optimised_scenario_name",
                )
            )

        with save_combined_col2:

            st.write("")
            st.write("")

            save_combined_clicked = (
                st.button(
                    "Save Combined Scenario",
                    width="stretch",
                    key="save_combined_optimised_scenario",
                )
            )

        if save_combined_clicked:

            original_initial_drawdown = (
                st.session_state[
                    "withdrawal_rate_0_5"
                ]
            )

            original_later_drawdown = (
                st.session_state[
                    "withdrawal_rate_5_plus"
                ]
            )

            try:

                st.session_state[
                    "withdrawal_rate_0_5"
                ] = optimised_combined_drawdown

                st.session_state[
                    "withdrawal_rate_5_plus"
                ] = optimised_combined_drawdown

                success, message = (
                    save_current_scenario(
                        combined_scenario_name
                    )
                )

            finally:

                st.session_state[
                    "withdrawal_rate_0_5"
                ] = original_initial_drawdown

                st.session_state[
                    "withdrawal_rate_5_plus"
                ] = original_later_drawdown

            if success:

                st.success(
                    message
                )

            else:

                st.error(
                    message
                )


        # =================================================
        # METHODOLOGY
        # =================================================

        st.write("")

        st.markdown(
            '<div class="info-card">'
            '<strong>Combined drawdown optimiser methodology</strong><br>'
            'This optimiser applies one common withdrawal rate to '
            'both Years 0-5 and Year 6 onward. The two escalation '
            'assumptions remain unchanged. The solver searches the '
            'permitted 2.50% to 17.50% range for the highest common '
            'drawdown rate that still meets the selected final-capital target.'
            '</div>',
            unsafe_allow_html=True,
        )


    st.divider()

    # =================================================
    # ADVANCED OPTIMISER TOOLS
    # =================================================

    st.markdown(
        "## Advanced Sustainability Optimisation"
    )

    st.markdown(
        "### Maximum Drawdown with No Income Shortfall"
    )

    if st.button(
        "Calculate No-Shortfall Drawdown",
        width="stretch",
        key="no_shortfall_optimiser_button",
    ):

        st.session_state[
            "no_shortfall_result"
        ] = (
            solve_no_shortfall_drawdown()
        )

    if (
        "no_shortfall_result"
        in st.session_state
    ):

        no_shortfall_result = (
            st.session_state[
                "no_shortfall_result"
            ]
        )

        ns1, ns2 = st.columns(2)

        ns1.metric(
            "Maximum Common Drawdown",
            f"{no_shortfall_result['drawdown']:.2f}%",
        )

        ns2.metric(
            f"Final Capital at Year {current_horizon}",
            f"R {no_shortfall_result['final_capital']:,.0f}",
        )

    st.divider()

    st.markdown(
        "### Minimum Income Fund Buffer"
    )

    minimum_income_buffer = st.number_input(
        "Minimum Income Fund Balance (R)",
        min_value=0.0,
        value=float(
            initial_investment
            * 0.05
        ),
        step=100_000.0,
        format="%.0f",
        key="minimum_income_buffer_target",
    )

    if st.button(
        "Optimise Drawdown for Income Buffer",
        width="stretch",
        key="income_buffer_optimiser_button",
    ):

        st.session_state[
            "income_buffer_result"
        ] = (
            solve_min_income_buffer_drawdown(
                minimum_income_buffer
            )
        )

    if (
        "income_buffer_result"
        in st.session_state
    ):

        buffer_result = (
            st.session_state[
                "income_buffer_result"
            ]
        )

        bf1, bf2, bf3 = st.columns(3)

        bf1.metric(
            "Maximum Common Drawdown",
            f"{buffer_result['drawdown']:.2f}%",
        )

        bf2.metric(
            "Minimum Projected Income Fund",
            f"R {buffer_result['minimum_income_bucket']:,.0f}",
        )

        bf3.metric(
            "Final Capital",
            f"R {buffer_result['final_capital']:,.0f}",
        )

    st.divider()

    st.markdown(
        "### Drawdown and Escalation Optimiser"
    )

    advanced_target = st.number_input(
        f"Advanced Target Capital at Year {current_horizon} (R)",
        min_value=0.0,
        value=float(
            initial_investment
            * 0.50
        ),
        step=100_000.0,
        format="%.0f",
        key="advanced_optimiser_target",
    )

    if st.button(
        "Optimise Drawdown and Escalation",
        width="stretch",
        key="drawdown_escalation_optimiser_button",
    ):

        st.session_state[
            "drawdown_escalation_result"
        ] = (
            optimise_drawdown_and_escalation(
                advanced_target
            )
        )

    if (
        "drawdown_escalation_result"
        in st.session_state
    ):

        de_result = (
            st.session_state[
                "drawdown_escalation_result"
            ]
        )

        if de_result is None:

            st.warning(
                "No tested drawdown and escalation combination "
                "meets the selected final-capital target without "
                "an income shortfall."
            )

        else:

            de1, de2, de3 = st.columns(3)

            de1.metric(
                "Optimised Common Drawdown",
                f"{de_result['drawdown']:.2f}%",
            )

            de2.metric(
                "Optimised Common Escalation",
                f"{de_result['escalation']:.2f}%",
            )

            de3.metric(
                "Final Capital",
                f"R {de_result['final_capital']:,.0f}",
            )

    st.divider()

    st.markdown(
        "### Income vs Final-Capital Trade-Off"
    )

    frontier_df = (
        build_income_capital_frontier()
    )

    frontier_chart = (
        alt.Chart(
            frontier_df
        )
        .mark_circle(
            size=120,
        )
        .encode(
            x=alt.X(
                "Initial Annual Income:Q",
                title="Initial Annual Income (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            y=alt.Y(
                "Final Capital:Q",
                title="Final Capital (R)",
                axis=alt.Axis(
                    format="~s",
                    labelColor="#C9CED6",
                    titleColor="#C9CED6",
                ),
            ),
            color=alt.Color(
                "Drawdown (%):Q",
                legend=alt.Legend(
                    title="Drawdown %",
                    labelColor="#C9CED6",
                ),
            ),
            tooltip=[
                alt.Tooltip(
                    "Drawdown (%):Q",
                    format=".2f",
                ),
                alt.Tooltip(
                    "Initial Annual Income:Q",
                    format=",.0f",
                ),
                alt.Tooltip(
                    "Final Capital:Q",
                    format=",.0f",
                ),
                alt.Tooltip(
                    "Total Income Paid:Q",
                    format=",.0f",
                ),
                alt.Tooltip(
                    "First Shortfall Year:Q",
                ),
            ],
        )
        .properties(
            height=420,
        )
        .configure_view(
            stroke=None,
            fill="#0D1117",
        )
    )

    st.altair_chart(
        frontier_chart,
        width="stretch",
    )



# =================================================
# REPORT PAGE
# =================================================

elif page == "Report":

    if use_external_growth_funds():
        growth_config = get_growth_sleeve_config()
        st.info(
            "The report will use the selected External Growth Funds: "
            f"{growth_config['first_name']} and "
            f"{growth_config['second_name']} and "
            f"{growth_config['third_name']}, including their current "
            "allocations and return assumptions. Funds with a 0% allocation "
            "are omitted from the report."
        )


    st.markdown(
        '<div class="section-title">'
        'Client Report'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="gold-rule"></div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Generate a full SA Asset Management client proposal, a concise summary report, "
        "or a side-by-side scenario comparison report."
    )


    # =================================================
    # REPORT MODE
    # =================================================

    st.markdown(
        "### Report Type"
    )

    report_mode = st.radio(
        "Choose Report Type",
        [
            "Client Proposal",
            "Summary Report",
            "Scenario Comparison Report",
        ],
        horizontal=True,
        key="report_mode",
    )

    st.divider()


    # =================================================
    # REPORT DETAILS
    # =================================================

    st.markdown(
        "### Report Details"
    )

    detail_col1, detail_col2 = (
        st.columns(2)
    )

    with detail_col1:

        client_name = st.text_input(
            "Client Name",
            placeholder="e.g. John Smith",
            key="report_client_name",
        )

        report_title = st.text_input(
            "Report Title",
            value="Living Annuity Proposal",
            key="report_title",
        )

    with detail_col2:

        adviser_name = st.text_input(
            "Adviser Name",
            placeholder="e.g. Adviser Name",
            key="report_adviser_name",
        )

        st.date_input(
            "Report Date",
            value=date.today(),
            disabled=True,
            key="report_display_date",
        )

    adviser_notes = st.text_area(
        "Adviser Notes",
        placeholder=(
            "Optional comments or recommendations "
            "to include in the report."
        ),
        height=110,
        key="report_adviser_notes",
    )

    proposal_risk_profile = "Growth"
    proposal_include_holdings = True

    if report_mode == "Client Proposal":

        st.markdown(
            "### Proposal Settings"
        )

        proposal_col1, proposal_col2 = (
            st.columns(2)
        )

        with proposal_col1:

            proposal_risk_profile = st.selectbox(
                "Client Risk Profile",
                [
                    "Cautious",
                    "Moderate",
                    "Growth",
                    "Adventurous",
                ],
                index=2,
                key="proposal_risk_profile",
            )

        with proposal_col2:

            proposal_include_holdings = st.checkbox(
                "Include Underlying Portfolio Holdings",
                value=True,
                key="proposal_include_holdings",
                help=(
                    "Holdings are populated from the supplied proposal template. "
                    "Review them against the latest approved holdings before issue."
                ),
            )

        st.info(
            "The Client Proposal uses the SA Asset Management proposal structure "
            "and combines approved static company content with the selected "
            "scenario's live allocation, income, projection, sustainability and "
            "stress-test calculations."
        )

    st.divider()


    # =================================================
    # SINGLE SCENARIO REPORT
    # =================================================

    if report_mode in (
        "Client Proposal",
        "Summary Report",
    ):

        st.markdown(
            "### Select Scenario"
        )

        report_sources = [
            "Current Live Model"
        ] + list(
            st.session_state[
                "saved_scenarios"
            ].keys()
        )

        selected_report_source = (
            st.selectbox(
                "Report Scenario",
                report_sources,
                key=(
                    "single_report_source_selector"
                ),
            )
        )

        (
            scenario_name,
            report_inputs,
            report_projection,
        ) = get_report_source(
            selected_report_source
        )

        report_summary = (
            build_report_summary(
                report_inputs,
                report_projection,
            )
        )

        st.write("")

        st.markdown(
            "### Report Preview"
        )

        preview1, preview2, preview3, preview4 = (
            st.columns(4)
        )

        preview1.metric(
            "Initial Investment",
            format_rand(
                report_summary[
                    "initial_investment"
                ]
            ),
        )

        preview2.metric(
            "Initial Annual Income",
            format_rand(
                report_summary[
                    "initial_income"
                ]
            ),
        )

        preview3.metric(
            (
                f"Portfolio at Year "
                f"{report_summary['horizon']}"
            ),
            format_rand(
                report_summary[
                    "final_value"
                ]
            ),
        )

        preview4.metric(
            "Total Withdrawals",
            format_rand(
                report_summary[
                    "total_withdrawals"
                ]
            ),
        )

        st.write("")

        st.line_chart(
            report_projection,
            x="Year",
            y="Total Portfolio",
            color="#d6aa2b",
            height=360,
            width="stretch",
        )

        # ---------------------------------------------
        # FILE NAME
        # ---------------------------------------------

        safe_client_name = (
            client_name.strip()
            if client_name.strip()
            else "Client"
        )

        safe_file_name = "".join(
            character
            if (
                character.isalnum()
                or character in (
                    " ",
                    "-",
                    "_",
                )
            )
            else ""
            for character in safe_client_name
        ).strip().replace(
            " ",
            "_",
        )

        if not safe_file_name:

            safe_file_name = (
                "Client"
            )

        # ---------------------------------------------
        # GENERATE FILES
        # ---------------------------------------------

        if report_mode == "Client Proposal":

            pdf_bytes = build_pdf_client_proposal(
                client_name=client_name,
                adviser_name=adviser_name,
                report_title=report_title,
                scenario_name=scenario_name,
                inputs=report_inputs,
                projection_df=report_projection,
                risk_profile=proposal_risk_profile,
                notes=adviser_notes,
                include_holdings=proposal_include_holdings,
            )

            word_bytes = build_word_client_proposal(
                client_name=client_name,
                adviser_name=adviser_name,
                report_title=report_title,
                scenario_name=scenario_name,
                inputs=report_inputs,
                projection_df=report_projection,
                risk_profile=proposal_risk_profile,
                notes=adviser_notes,
                include_holdings=proposal_include_holdings,
            )

        else:

            pdf_bytes = build_pdf_report(
                client_name=client_name,
                adviser_name=adviser_name,
                report_title=report_title,
                scenario_name=scenario_name,
                inputs=report_inputs,
                projection_df=report_projection,
                notes=adviser_notes,
            )

            word_bytes = build_word_report(
                client_name=client_name,
                adviser_name=adviser_name,
                report_title=report_title,
                scenario_name=scenario_name,
                inputs=report_inputs,
                projection_df=report_projection,
                notes=adviser_notes,
            )

        st.divider()

        st.markdown(
            "### Download Report"
        )

        download_col1, download_col2 = (
            st.columns(2)
        )

        with download_col1:

            st.download_button(
                "Download PDF Report",
                data=pdf_bytes,
                file_name=(
                    f"{safe_file_name}"
                    + (
                        "_Living_Annuity_Investment_Proposal.pdf"
                        if report_mode == "Client Proposal"
                        else "_Living_Annuity_Summary_Report.pdf"
                    )
                ),
                mime="application/pdf",
                width="stretch",
                type="primary",
            )

        with download_col2:

            st.download_button(
                "Download Word Report",
                data=word_bytes,
                file_name=(
                    f"{safe_file_name}"
                    + (
                        "_Living_Annuity_Investment_Proposal.docx"
                        if report_mode == "Client Proposal"
                        else "_Living_Annuity_Summary_Report.docx"
                    )
                ),
                mime=(
                    "application/vnd."
                    "openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                width="stretch",
            )


    # =================================================
    # SCENARIO COMPARISON REPORT
    # =================================================

    else:

        scenario_names = list(
            st.session_state[
                "saved_scenarios"
            ].keys()
        )

        if len(
            scenario_names
        ) < 2:

            st.warning(
                "Save at least two scenarios before "
                "creating a comparison report. "
                "For example, save a Base Case and "
                "an Optimised Scenario."
            )

        else:

            st.markdown(
                "### Select Comparison Scenarios"
            )

            comparison_col1, comparison_col2 = (
                st.columns(2)
            )

            with comparison_col1:

                base_case_name = (
                    st.selectbox(
                        "Base Case",
                        scenario_names,
                        index=0,
                        key=(
                            "report_base_case_selector"
                        ),
                    )
                )

            with comparison_col2:

                optimised_index = (
                    1
                    if len(
                        scenario_names
                    ) > 1
                    else 0
                )

                optimised_case_name = (
                    st.selectbox(
                        "Optimised Scenario",
                        scenario_names,
                        index=optimised_index,
                        key=(
                            "report_optimised_selector"
                        ),
                    )
                )

            if (
                base_case_name
                == optimised_case_name
            ):

                st.warning(
                    "Select two different scenarios "
                    "for the comparison report."
                )

            else:

                base_case = (
                    st.session_state[
                        "saved_scenarios"
                    ][base_case_name]
                )

                optimised_case = (
                    st.session_state[
                        "saved_scenarios"
                    ][optimised_case_name]
                )

                base_inputs = (
                    base_case[
                        "inputs"
                    ]
                )

                optimised_inputs = (
                    optimised_case[
                        "inputs"
                    ]
                )

                base_projection = (
                    pd.DataFrame(
                        base_case[
                            "projection"
                        ]
                    )
                )

                optimised_projection = (
                    pd.DataFrame(
                        optimised_case[
                            "projection"
                        ]
                    )
                )

                comparison_summary = (
                    build_scenario_comparison_summary(
                        base_inputs,
                        base_projection,
                        optimised_inputs,
                        optimised_projection,
                    )
                )

                base_summary = (
                    comparison_summary[
                        "base"
                    ]
                )

                optimised_summary = (
                    comparison_summary[
                        "optimised"
                    ]
                )

                st.write("")

                st.markdown(
                    "### Comparison Preview"
                )

                comp1, comp2, comp3, comp4 = (
                    st.columns(4)
                )

                comp1.metric(
                    (
                        f"{base_case_name} "
                        "Final Capital"
                    ),
                    format_rand(
                        base_summary[
                            "final_value"
                        ]
                    ),
                )

                comp2.metric(
                    (
                        f"{optimised_case_name} "
                        "Final Capital"
                    ),
                    format_rand(
                        optimised_summary[
                            "final_value"
                        ]
                    ),
                )

                comp3.metric(
                    "Capital Difference",
                    format_rand(
                        comparison_summary[
                            "capital_difference"
                        ]
                    ),
                )

                comp4.metric(
                    "Withdrawal Difference",
                    format_rand(
                        comparison_summary[
                            "withdrawal_difference"
                        ]
                    ),
                )

                st.write("")

                # -----------------------------------------
                # CAPITAL CHART
                # -----------------------------------------

                st.markdown(
                    "#### Capital Comparison"
                )

                capital_comparison_df = (
                    pd.DataFrame(
                        {
                            "Year":
                                base_projection[
                                    "Year"
                                ],

                            base_case_name:
                                base_projection[
                                    "Total Portfolio"
                                ],

                            optimised_case_name:
                                optimised_projection[
                                    "Total Portfolio"
                                ],
                        }
                    )
                )

                st.line_chart(
                    capital_comparison_df,
                    x="Year",
                    y=[
                        base_case_name,
                        optimised_case_name,
                    ],
                    height=400,
                    width="stretch",
                )

                st.write("")

                # -----------------------------------------
                # INCOME CHART
                # -----------------------------------------

                st.markdown(
                    "#### Income Comparison"
                )

                income_comparison_df = (
                    pd.DataFrame(
                        {
                            "Year":
                                base_projection[
                                    "Year"
                                ],

                            base_case_name:
                                base_projection[
                                    "Withdrawal"
                                ],

                            optimised_case_name:
                                optimised_projection[
                                    "Withdrawal"
                                ],
                        }
                    )
                )

                st.line_chart(
                    income_comparison_df,
                    x="Year",
                    y=[
                        base_case_name,
                        optimised_case_name,
                    ],
                    height=360,
                    width="stretch",
                )

                # -----------------------------------------
                # WITHDRAWAL ASSUMPTION TABLE
                # -----------------------------------------

                st.write("")

                st.markdown(
                    "#### Withdrawal Strategy"
                )

                withdrawal_comparison = (
                    pd.DataFrame(
                        [
                            {
                                "Assumption":
                                    "Years 0-5 Drawdown",

                                base_case_name:
                                    base_inputs[
                                        "withdrawal_rate_0_5"
                                    ],

                                optimised_case_name:
                                    optimised_inputs[
                                        "withdrawal_rate_0_5"
                                    ],
                            },
                            {
                                "Assumption":
                                    "Year 6+ Drawdown",

                                base_case_name:
                                    base_inputs[
                                        "withdrawal_rate_5_plus"
                                    ],

                                optimised_case_name:
                                    optimised_inputs[
                                        "withdrawal_rate_5_plus"
                                    ],
                            },
                            {
                                "Assumption":
                                    "Years 0-5 Escalation",

                                base_case_name:
                                    base_inputs[
                                        "income_escalation_0_5"
                                    ],

                                optimised_case_name:
                                    optimised_inputs[
                                        "income_escalation_0_5"
                                    ],
                            },
                            {
                                "Assumption":
                                    "Year 6+ Escalation",

                                base_case_name:
                                    base_inputs[
                                        "income_escalation_5_plus"
                                    ],

                                optimised_case_name:
                                    optimised_inputs[
                                        "income_escalation_5_plus"
                                    ],
                            },
                        ]
                    )
                )

                st.dataframe(
                    withdrawal_comparison.style.format(
                        {
                            base_case_name:
                                "{:.2f}%",

                            optimised_case_name:
                                "{:.2f}%",
                        }
                    ),
                    width="stretch",
                    hide_index=True,
                )

                # -----------------------------------------
                # INTERPRETATION
                # -----------------------------------------

                st.write("")

                if (
                    optimised_summary[
                        "final_value"
                    ]
                    > base_summary[
                        "final_value"
                    ]
                ):

                    st.success(
                        f"{optimised_case_name} leaves "
                        f"R "
                        f"{comparison_summary['capital_difference']:,.0f} "
                        f"more capital at the end of the projection "
                        f"than {base_case_name}."
                    )

                elif (
                    optimised_summary[
                        "final_value"
                    ]
                    < base_summary[
                        "final_value"
                    ]
                ):

                    st.warning(
                        f"{optimised_case_name} leaves "
                        f"R "
                        f"{abs(comparison_summary['capital_difference']):,.0f} "
                        f"less capital at the end of the projection "
                        f"than {base_case_name}."
                    )

                else:

                    st.info(
                        "Both scenarios produce the same "
                        "final portfolio value."
                    )

                # -----------------------------------------
                # SAFE FILE NAME
                # -----------------------------------------

                safe_client_name = (
                    client_name.strip()
                    if client_name.strip()
                    else "Client"
                )

                safe_file_name = "".join(
                    character
                    if (
                        character.isalnum()
                        or character in (
                            " ",
                            "-",
                            "_",
                        )
                    )
                    else ""
                    for character in safe_client_name
                ).strip().replace(
                    " ",
                    "_",
                )

                if not safe_file_name:

                    safe_file_name = (
                        "Client"
                    )

                # -----------------------------------------
                # BUILD COMPARISON FILES
                # -----------------------------------------

                pdf_comparison_bytes = (
                    build_pdf_comparison_report(
                        client_name=client_name,
                        adviser_name=adviser_name,
                        report_title=(
                            report_title
                            + " - Scenario Comparison"
                        ),
                        base_name=base_case_name,
                        optimised_name=optimised_case_name,
                        base_inputs=base_inputs,
                        base_projection=base_projection,
                        optimised_inputs=optimised_inputs,
                        optimised_projection=optimised_projection,
                        notes=adviser_notes,
                    )
                )

                word_comparison_bytes = (
                    build_word_comparison_report(
                        client_name=client_name,
                        adviser_name=adviser_name,
                        report_title=(
                            report_title
                            + " - Scenario Comparison"
                        ),
                        base_name=base_case_name,
                        optimised_name=optimised_case_name,
                        base_inputs=base_inputs,
                        base_projection=base_projection,
                        optimised_inputs=optimised_inputs,
                        optimised_projection=optimised_projection,
                        notes=adviser_notes,
                    )
                )

                st.divider()

                st.markdown(
                    "### Download Comparison Report"
                )

                download_col1, download_col2 = (
                    st.columns(2)
                )

                with download_col1:

                    st.download_button(
                        "Download Comparison PDF",
                        data=pdf_comparison_bytes,
                        file_name=(
                            f"{safe_file_name}"
                            "_Living_Annuity_Comparison.pdf"
                        ),
                        mime="application/pdf",
                        width="stretch",
                        type="primary",
                    )

                with download_col2:

                    st.download_button(
                        "Download Comparison Word",
                        data=word_comparison_bytes,
                        file_name=(
                            f"{safe_file_name}"
                            "_Living_Annuity_Comparison.docx"
                        ),
                        mime=(
                            "application/vnd."
                            "openxmlformats-officedocument."
                            "wordprocessingml.document"
                        ),
                        width="stretch",
                    )
# =================================================
# FOOTER
# =================================================

st.markdown(
    '<div class="footer">'
    f'SA Asset Management | Living Annuity Planning Tool | '
    f'Model Version {MODEL_VERSION} | Updated {MODEL_UPDATED}'
    '</div>',
    unsafe_allow_html=True,
)