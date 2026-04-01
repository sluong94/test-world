"""
Survey Dashboard - Interactive visualization of survey data with demographic filters.
Run with: streamlit run app.py
"""
import re
from itertools import groupby

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import openpyxl

DATA_FILE = "Sample data file.xlsx"

PALETTE = px.colors.qualitative.Plotly

# ── Datamap parser ───────────────────────────────────────────────────────────

def parse_datamap(ws):
    individual_questions = {}
    battery_groups = {}

    current_individual = None
    current_battery = None
    current_battery_in_scale = True

    for row in ws.iter_rows(values_only=True):
        col_a, col_b, col_c = row[0], row[1], row[2]

        if col_a and isinstance(col_a, str) and col_a.strip().startswith("["):
            text = col_a.strip()
            try:
                bracket_end = text.index("]")
            except ValueError:
                continue
            var_name = text[1:bracket_end]
            q_text = text[bracket_end + 2:].strip()
            current_individual = var_name
            current_battery = None
            individual_questions[var_name] = {
                "question": clean_question_text(q_text),
                "type_str": None,
                "values": {},
            }

        elif (
            col_a and isinstance(col_a, str) and col_a.strip()
            and not col_a.strip().startswith("[")
            and ":" in col_a and col_b is None
        ):
            raw = col_a.strip()
            colon_idx = raw.index(":")
            base_name = raw[:colon_idx].strip()
            q_text = raw[colon_idx + 1:].strip()

            if re.match(r"^Values\s*:", raw, re.IGNORECASE):
                if current_individual:
                    individual_questions[current_individual]["type_str"] = raw
            else:
                current_battery = base_name
                current_individual = None
                current_battery_in_scale = True
                battery_groups[base_name] = {
                    "question": clean_question_text(q_text),
                    "scale_values": {},
                    "rows": [],
                    "is_multiselect": False,
                }

        elif col_a and isinstance(col_a, str) and col_a.strip() and current_individual and col_b is None:
            if individual_questions[current_individual]["type_str"] is None:
                individual_questions[current_individual]["type_str"] = col_a.strip()

        elif col_b is not None and col_c is not None:
            if isinstance(col_b, str) and col_b.startswith("[") and col_b.endswith("]"):
                inner = col_b[1:-1]
                if current_battery and current_battery in battery_groups:
                    battery_groups[current_battery]["rows"].append((inner, col_c))
                    current_battery_in_scale = False
            else:
                if current_battery and current_battery_in_scale and current_battery in battery_groups:
                    battery_groups[current_battery]["scale_values"][col_b] = col_c
                elif current_individual and current_individual in individual_questions:
                    individual_questions[current_individual]["values"][col_b] = col_c

    for g in battery_groups.values():
        sv = set(g["scale_values"].keys())
        g["is_multiselect"] = sv <= {0, 1}

    return individual_questions, battery_groups


def clean_question_text(text: str) -> str:
    """Remove survey pipe syntax like [pipe:varName] from question text."""
    text = re.sub(r"\[pipe:[^\]]+\]", "…", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ── Data loading ─────────────────────────────────────────────────────────────

@st.cache_data
def load_everything():
    wb = openpyxl.load_workbook(DATA_FILE)

    ws_data = wb["A1"]
    data_rows = list(ws_data.iter_rows(values_only=True))
    headers = data_rows[0]
    df = pd.DataFrame(data_rows[1:], columns=headers)

    ws_map = wb["Datamap"]
    ind_q, bat_g = parse_datamap(ws_map)

    return df, ind_q, bat_g


# ── Visibility filtering ──────────────────────────────────────────────────────

# Variables to always skip regardless of other logic
SKIP_VARS = {
    "record", "uuid", "status", "LangPref", "A7", "A8", "A11",
    "Age_Numeric", "AILearning_4", "Demox7", "A1E90", "A1over21",
    "A1_25_to_75", "hIndustry1", "hIndustry2", "Privacy_1",
}

# Battery group base names to always skip
SKIP_BATTERIES = {
    "QCFlag", "A1_Generation_W33", "TimeSectionr1", "TimeSectionr2",
    "TimeSectionr3", "TimeSectionr4", "TimeSectionr5", "TimeSectionr6",
    "TimeSectionr7", "TimeSectionr8", "TimeSectionr9",
}

HIDDEN_TEXT = re.compile(
    r"\b(hidden|straight.line|attention.check|quota|augment|oversample|"
    r"duration\s+for\s+each\s+section|store\s+duration|pipe)\b",
    re.IGNORECASE,
)

OTHER_SPECIFY = re.compile(r"r\d*98?oe$", re.IGNORECASE)  # r98oe, r27oe, etc.

def is_single_visible(varname: str, q_info: dict) -> bool:
    if varname in SKIP_VARS:
        return False
    if OTHER_SPECIFY.search(varname):
        return False
    combined = varname + " " + q_info.get("question", "")
    if HIDDEN_TEXT.search(combined):
        return False
    return True

def is_battery_visible(base_name: str, group_info: dict) -> bool:
    if base_name in SKIP_BATTERIES:
        return False
    if OTHER_SPECIFY.search(base_name):
        return False
    combined = base_name + " " + group_info.get("question", "")
    if HIDDEN_TEXT.search(combined):
        return False
    if not group_info.get("rows"):
        return False
    return True


# ── Non-response label exclusion ─────────────────────────────────────────────

NON_RESPONSE = re.compile(
    r"^(not\s+applicable|prefer\s+not|invalid|n/a|"
    r"no\s+data|no\s+state|no\s+value|api\s+failure)",
    re.IGNORECASE,
)

def exclude_non_response(series: pd.Series, values_map: dict) -> tuple[pd.Series, int]:
    """
    Remove non-response codes (98/99 with non-answer labels) from series.
    Returns (filtered_series, n_excluded).
    """
    excluded_values = set()
    for code, label in values_map.items():
        if code in (98, 99) and isinstance(label, str) and NON_RESPONSE.match(label.strip()):
            excluded_values.add(code)

    if not excluded_values:
        return series, 0

    mask = series.isin(excluded_values)
    n_excluded = int(mask.sum())
    return series[~mask], n_excluded


# ── Chart helpers ─────────────────────────────────────────────────────────────

def apply_label(series: pd.Series, values_map: dict) -> pd.Series:
    if not values_map:
        return series
    # Fix blank/whitespace labels → use the numeric value as label
    clean_map = {}
    for k, v in values_map.items():
        if isinstance(v, str) and not v.strip():
            clean_map[k] = str(k)
        else:
            clean_map[k] = v
    return series.map(lambda x: clean_map.get(x, x) if pd.notna(x) else x)


def ordered_categories(values_map: dict, present_values) -> list:
    """Return deduplicated, ordered list of labels for charting."""
    seen = set()
    result = []
    for v in values_map.values():
        label = v if (isinstance(v, str) and v.strip()) else str(list(values_map.keys())[list(values_map.values()).index(v)])
        if label in present_values and label not in seen:
            result.append(label)
            seen.add(label)
    extras = [r for r in present_values if r not in seen]
    return result + extras


def truncate(text: str, max_len: int = 120) -> str:
    return text if len(text) <= max_len else text[:max_len].rstrip() + "…"


# ── Chart builders ────────────────────────────────────────────────────────────

def chart_single(df: pd.DataFrame, varname: str, q_info: dict, key: str = None):
    """Horizontal bar chart for a single categorical question."""
    col = df[varname].dropna()
    if col.empty:
        st.info("No responses for this question in the current filter.")
        return

    values_map = q_info.get("values", {})

    # Exclude true non-response codes
    col, n_excluded = exclude_non_response(col, values_map)
    if col.empty:
        st.info("No responses after excluding non-applicable answers.")
        return

    labeled = apply_label(col, values_map)

    counts = labeled.value_counts().reset_index()
    counts.columns = ["Response", "Count"]
    total = counts["Count"].sum()
    counts["Pct"] = (counts["Count"] / total * 100).round(1)

    # Preserve natural order from datamap
    if values_map:
        order = ordered_categories(values_map, counts["Response"].tolist())
        if len(order) == len(set(order)):
            counts["Response"] = pd.Categorical(counts["Response"], categories=order, ordered=True)
            counts = counts.sort_values("Response")

    fig = px.bar(
        counts,
        x="Pct",
        y="Response",
        orientation="h",
        text=counts["Pct"].apply(lambda x: f"{x}%"),
        color="Response",
        color_discrete_sequence=PALETTE,
    )
    fig.update_layout(
        showlegend=False,
        xaxis_title="% of respondents",
        xaxis_range=[0, min(110, counts["Pct"].max() + 15)],
        yaxis_title="",
        margin=dict(l=10, r=30, t=10, b=10),
        height=max(250, len(counts) * 44),
        font=dict(size=13),
    )
    fig.update_traces(textposition="outside")
    st.plotly_chart(fig, width="stretch", key=key or varname)

    if n_excluded > 0:
        pct_excl = round(n_excluded / (len(col) + n_excluded) * 100, 1)
        st.caption(f"ℹ {n_excluded:,} respondents ({pct_excl}%) answered 'Not applicable' or similar — excluded from chart.")


def chart_battery(df: pd.DataFrame, group_info: dict, key: str = None):
    """Stacked bar for battery/scale, or ranked bar for multi-select."""
    rows = group_info["rows"]
    scale = group_info["scale_values"]
    is_multi = group_info["is_multiselect"]

    if not rows:
        return

    if is_multi:
        records = []
        for varname, label in rows:
            if varname not in df.columns:
                continue
            col = df[varname]
            n_checked = (col == 1).sum()
            n_total = col.notna().sum()
            pct = round(n_checked / n_total * 100, 1) if n_total > 0 else 0
            records.append({"Item": truncate(label, 80), "% Selected": pct})

        if not records:
            return
        plot_df = pd.DataFrame(records).sort_values("% Selected", ascending=True)
        fig = px.bar(
            plot_df,
            x="% Selected",
            y="Item",
            orientation="h",
            text=plot_df["% Selected"].apply(lambda x: f"{x}%"),
            color_discrete_sequence=[PALETTE[0]],
        )
        fig.update_layout(
            showlegend=False,
            xaxis_title="% who selected this",
            xaxis_range=[0, min(110, plot_df["% Selected"].max() + 15)],
            yaxis_title="",
            margin=dict(l=10, r=30, t=10, b=10),
            height=max(280, len(records) * 44),
            font=dict(size=13),
        )
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, width="stretch", key=f"{key}_multi")

    else:
        # Filter non-response codes from scale
        non_resp_codes = set()
        for code, label in scale.items():
            if code in (98, 99) and isinstance(label, str) and NON_RESPONSE.match(label.strip()):
                non_resp_codes.add(code)

        scale_labels = [v if (isinstance(v, str) and v.strip()) else str(k)
                        for k, v in scale.items() if k not in non_resp_codes]

        records = []
        for varname, label in rows:
            if varname not in df.columns:
                continue
            col = df[varname].dropna()
            col = col[~col.isin(non_resp_codes)]
            if col.empty:
                continue
            labeled = apply_label(col, {k: v for k, v in scale.items() if k not in non_resp_codes})
            vc = labeled.value_counts(normalize=True) * 100
            for resp_label, pct in vc.items():
                records.append({
                    "Statement": truncate(label, 80),
                    "Response": resp_label,
                    "Pct": round(pct, 1),
                })

        if not records:
            return
        plot_df = pd.DataFrame(records)

        cat_order = [l for l in scale_labels if l in plot_df["Response"].unique()]

        fig = px.bar(
            plot_df,
            x="Pct",
            y="Statement",
            color="Response",
            orientation="h",
            barmode="stack",
            category_orders={"Response": cat_order},
            text=plot_df["Pct"].apply(lambda x: f"{x:.0f}%" if x >= 5 else ""),
            color_discrete_sequence=PALETTE,
        )
        fig.update_layout(
            xaxis_title="% of respondents",
            yaxis_title="",
            legend_title="Response",
            margin=dict(l=10, r=10, t=10, b=10),
            height=max(300, len(rows) * 52),
            font=dict(size=13),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
        )
        fig.update_traces(textposition="inside")
        st.plotly_chart(fig, width="stretch", key=f"{key}_battery")


# ── Build ordered display list ────────────────────────────────────────────────

def build_display_order(df_columns, ind_q, bat_g):
    seen_batteries = set()
    items = []

    for col in df_columns:
        if col is None:
            continue
        matched_battery = None
        for base in bat_g:
            if col in [r[0] for r in bat_g[base]["rows"]]:
                matched_battery = base
                break

        if matched_battery:
            if matched_battery not in seen_batteries:
                seen_batteries.add(matched_battery)
                items.append(("battery", matched_battery))
        elif col in ind_q:
            items.append(("single", col))

    return items


# ── Sidebar ───────────────────────────────────────────────────────────────────

def sidebar_filter(df, ind_q):
    st.sidebar.header("Filters")
    filtered = df.copy()

    def add_filter(varname, label):
        if varname not in df.columns:
            return None
        q_info = ind_q.get(varname, {})
        values_map = q_info.get("values", {})
        raw_options = sorted(df[varname].dropna().unique().tolist())
        if not raw_options:
            return None
        labeled_options = {v: values_map.get(v, str(v)) for v in raw_options}
        # Drop non-response labels from filter options
        labeled_options = {k: v for k, v in labeled_options.items()
                           if not (isinstance(v, str) and NON_RESPONSE.match(v.strip()))}
        display_options = list(labeled_options.values())
        selected_display = st.sidebar.multiselect(label, display_options, default=display_options)
        return [k for k, v in labeled_options.items() if v in selected_display]

    sel = add_filter("hCountry", "Country")
    if sel is not None:
        filtered = filtered[filtered["hCountry"].isin(sel)]

    sel = add_filter("A1", "Age group")
    if sel is not None:
        filtered = filtered[filtered["A1"].isin(sel)]

    sel = add_filter("A2", "Gender")
    if sel is not None:
        filtered = filtered[filtered["A2"].isin(sel)]

    sel = add_filter("A3", "Household income")
    if sel is not None:
        filtered = filtered[filtered["A3"].isin(sel)]

    sel = add_filter("A6", "Race / ethnicity")
    if sel is not None:
        filtered = filtered[filtered["A6"].isin(sel)]

    sel = add_filter("A9", "Urbanicity")
    if sel is not None:
        filtered = filtered[filtered["A9"].isin(sel)]

    st.sidebar.markdown("---")
    st.sidebar.markdown(f"### n = {len(filtered):,}")
    st.sidebar.caption("Qualified respondents matching current filters")

    return filtered


# ── Section assignment ────────────────────────────────────────────────────────

DEMO_VARS = {
    "hCountry", "A1", "A2", "A3", "A4", "A6", "A9", "A10",
    "Urbanicity_US", "Work_gen2", "Work_gen3", "Work_gen4", "Work_gen5",
    "B1", "B1a", "hIndustry1", "hIndustry2",
    "Demox1", "Demox2", "Demox3", "Demox4", "Demox5", "Demox8",
    "DemoActivity_1", "A2r98oe", "A6r6oe",
}

SECTION_MAP = {
    "AI Attitudes & Persona":   re.compile(r"^(AIPersona|AIComboBattery|Psycho|AIBubble|NewAI|AILearning|AITrust|AIContentAnxiety|AISecurity|AIPrivacy)", re.I),
    "AI at Work":               re.compile(r"^(AI_workforce|AIWorkplace|AIPartnership|AIAgentWorkplace|AIROI|NYSE_CEO|Work_sentiment|OrgStructure|workforcefuture|AI_workforcenew)", re.I),
    "AI in Personal Life":      re.compile(r"^(AIPersonalLife|AI_consumer|Futurevision|AIPreference|AIBoundary|AIInterface|AIC_S|AIEnergy)", re.I),
    "Robots & Automation":      re.compile(r"^(AIRobot|Robot_)", re.I),
    "Commerce & Finance":       re.compile(r"^(AICommerce|AIFinTrust|AIFinValue|FinData)", re.I),
    "Mobility & Travel":        re.compile(r"^(MobilityTAI)", re.I),
    "World & Wellbeing":        re.compile(r"^(Feeling|OverallSentiment|Worldevents|techdigital|D70|Aiagent15)", re.I),
}

def get_section(item_name: str) -> str:
    if item_name in DEMO_VARS:
        return "Demographics"
    for section, pattern in SECTION_MAP.items():
        if pattern.match(item_name):
            return section
    return "Other Survey Questions"


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(
        page_title="Survey Dashboard",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.title("Survey Results Dashboard")

    with st.spinner("Loading data…"):
        df, ind_q, bat_g = load_everything()

    df = df[df["status"] == 3].copy()
    filtered_df = sidebar_filter(df, ind_q)

    if filtered_df.empty:
        st.warning("No respondents match the current filters.")
        return

    n_total = len(df)
    n_filtered = len(filtered_df)
    pct = round(n_filtered / n_total * 100, 1)
    st.markdown(f"Showing **{n_filtered:,} of {n_total:,} respondents** ({pct}% of total)")

    # Search box
    search = st.text_input("🔍 Search questions", placeholder="Type a keyword to filter questions…").strip().lower()

    display_items = build_display_order(df.columns.tolist(), ind_q, bat_g)

    # Assign sections and group
    sections: dict[str, list] = {}
    for item_type, item_name in display_items:
        if item_type == "single":
            q_info = ind_q.get(item_name, {})
            if not is_single_visible(item_name, q_info):
                continue
            type_str = q_info.get("type_str", "") or ""
            if "open text" in type_str.lower():
                continue
            if not q_info.get("values"):
                continue
        elif item_type == "battery":
            group_info = bat_g.get(item_name, {})
            if not is_battery_visible(item_name, group_info):
                continue
        sec = get_section(item_name)
        sections.setdefault(sec, []).append((item_type, item_name))

    # Desired section display order
    SECTION_ORDER = [
        "Demographics",
        "AI Attitudes & Persona",
        "AI at Work",
        "AI in Personal Life",
        "Robots & Automation",
        "Commerce & Finance",
        "Mobility & Travel",
        "World & Wellbeing",
        "Other Survey Questions",
    ]

    for section_name in SECTION_ORDER:
        items = sections.get(section_name, [])
        if not items:
            continue

        # Apply search filter
        visible_items = []
        for item_type, item_name in items:
            if search:
                if item_type == "single":
                    haystack = (ind_q.get(item_name, {}).get("question", "") + " " + item_name).lower()
                else:
                    g = bat_g.get(item_name, {})
                    haystack = (g.get("question", "") + " " + item_name + " " +
                                " ".join(lbl for _, lbl in g.get("rows", []))).lower()
                if search not in haystack:
                    continue
            visible_items.append((item_type, item_name))

        if not visible_items:
            continue

        st.header(f"{section_name}  ({len(visible_items)} questions)")

        for item_type, item_name in visible_items:
            if item_type == "single":
                q_info = ind_q.get(item_name, {})
                q_text = q_info.get("question", item_name)
                title = truncate(q_text, 120)
                n = filtered_df[item_name].notna().sum() if item_name in filtered_df.columns else 0

                with st.expander(title, expanded=False):
                    st.caption(f"Variable: `{item_name}`  ·  n = {n:,}")
                    if item_name in filtered_df.columns:
                        chart_single(filtered_df, item_name, q_info, key=item_name)
                    else:
                        st.info("Column not found in data.")

            elif item_type == "battery":
                group_info = bat_g.get(item_name, {})
                q_text = group_info.get("question", item_name)
                q_type = "Select all that apply" if group_info.get("is_multiselect") else "Scale question"
                title = truncate(q_text, 120)

                with st.expander(title, expanded=False):
                    st.caption(f"Variable: `{item_name}`  ·  {q_type}  ·  {len(group_info['rows'])} items")
                    chart_battery(filtered_df, group_info, key=item_name)


if __name__ == "__main__":
    main()
