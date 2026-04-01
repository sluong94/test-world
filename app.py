"""
Survey Dashboard - Interactive visualization of survey data with demographic filters.
Run with: streamlit run app.py
"""
import re
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import openpyxl

DATA_FILE = "Sample data file.xlsx"

# ── Colour palette ──────────────────────────────────────────────────────────
PALETTE = px.colors.qualitative.Plotly

# ── Datamap parser ───────────────────────────────────────────────────────────

def parse_datamap(ws):
    """
    Parse the Datamap sheet into two structures:

    individual_questions : dict  varname → {question, type_str, values}
        Used for simple single-column questions.

    battery_groups : dict  base_name → {question, scale_values, rows}
        Used for battery / multi-select blocks where the group header has NO
        square brackets and individual items are listed as [rN] in col B.
    """
    individual_questions = {}
    battery_groups = {}

    current_individual = None   # varname for a bracketed header
    current_battery = None      # base_name for an unbracketed group header
    current_battery_in_scale = True  # whether we're still reading scale values

    for row in ws.iter_rows(values_only=True):
        col_a, col_b, col_c = row[0], row[1], row[2]

        # ── Bracketed individual question header  [varname]: text ──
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
                "question": q_text,
                "type_str": None,
                "values": {},
            }

        # ── Unbracketed battery / group header  BaseName: text ──
        elif (
            col_a
            and isinstance(col_a, str)
            and col_a.strip()
            and not col_a.strip().startswith("[")
            and ":" in col_a
            and col_b is None
        ):
            raw = col_a.strip()
            colon_idx = raw.index(":")
            base_name = raw[:colon_idx].strip()
            q_text = raw[colon_idx + 1:].strip()

            # Ignore lines like "Values: 1-5" (those belong to current context)
            if re.match(r"^Values\s*:", raw, re.IGNORECASE):
                # It's a type descriptor for the current individual question
                if current_individual:
                    individual_questions[current_individual]["type_str"] = raw
                # Do NOT clear current_battery — Values: lines can describe
                # the shared scale for a battery group
            else:
                current_battery = base_name
                current_individual = None
                current_battery_in_scale = True
                battery_groups[base_name] = {
                    "question": q_text,
                    "scale_values": {},
                    "rows": [],          # list of (varname, label)
                    "is_multiselect": False,
                }

        # ── Type/descriptor row for individual question ──
        elif col_a and isinstance(col_a, str) and col_a.strip() and current_individual and col_b is None:
            if individual_questions[current_individual]["type_str"] is None:
                individual_questions[current_individual]["type_str"] = col_a.strip()

        # ── Value mapping row  (col_b = number or [rN], col_c = label) ──
        elif col_b is not None and col_c is not None:
            # Battery item rows: col_b looks like "[BaseName_rN]"
            if isinstance(col_b, str) and col_b.startswith("[") and col_b.endswith("]"):
                inner = col_b[1:-1]  # strip brackets → "BaseName_rN"
                if current_battery and current_battery in battery_groups:
                    battery_groups[current_battery]["rows"].append((inner, col_c))
                    current_battery_in_scale = False
            else:
                # Numeric value → label
                if current_battery and current_battery_in_scale and current_battery in battery_groups:
                    battery_groups[current_battery]["scale_values"][col_b] = col_c
                elif current_individual and current_individual in individual_questions:
                    individual_questions[current_individual]["values"][col_b] = col_c

    # Post-process: detect multi-select groups (scale is exactly {0, 1} or {1} only)
    for g in battery_groups.values():
        sv = set(g["scale_values"].keys())
        g["is_multiselect"] = sv <= {0, 1}

    return individual_questions, battery_groups


# ── Data loading (cached) ────────────────────────────────────────────────────

@st.cache_data
def load_everything():
    wb = openpyxl.load_workbook(DATA_FILE)

    # Raw data → DataFrame
    ws_data = wb["A1"]
    data_rows = list(ws_data.iter_rows(values_only=True))
    headers = data_rows[0]
    df = pd.DataFrame(data_rows[1:], columns=headers)

    # Datamap
    ws_map = wb["Datamap"]
    ind_q, bat_g = parse_datamap(ws_map)

    return df, ind_q, bat_g


# ── Helpers ──────────────────────────────────────────────────────────────────

HIDDEN_PATTERNS = re.compile(
    r"\b(hidden|flag|virtual|qcflag|straight.line|attention.check|quota|"
    r"url|tracker|identifier|record\s+number|participant\s+status|"
    r"postal\s+code|born\s+in|augment|oversample)\b",
    re.IGNORECASE,
)

def is_visible(varname: str, q_info: dict) -> bool:
    combined = varname + " " + q_info.get("question", "")
    return not bool(HIDDEN_PATTERNS.search(combined))


def apply_label(series: pd.Series, values_map: dict) -> pd.Series:
    """Replace numeric codes with their string labels where available."""
    if not values_map:
        return series
    return series.map(lambda x: values_map.get(x, x) if pd.notna(x) else x)


# ── Chart builders ───────────────────────────────────────────────────────────

def chart_single(df: pd.DataFrame, varname: str, q_info: dict, key: str = None):
    """Bar chart for a single categorical question."""
    col = df[varname].dropna()
    if col.empty:
        st.info("No data for this question in the current filter.")
        return

    values_map = q_info.get("values", {})
    labeled = apply_label(col, values_map)

    counts = labeled.value_counts().reset_index()
    counts.columns = ["Response", "Count"]
    counts["Pct"] = (counts["Count"] / counts["Count"].sum() * 100).round(1)

    # Preserve natural order if values_map is ordered
    if values_map:
        seen = set()
        ordered_labels = []
        for v in values_map.values():
            if v in counts["Response"].values and v not in seen:
                ordered_labels.append(v)
                seen.add(v)
        extra = [r for r in counts["Response"] if r not in seen]
        order = ordered_labels + extra
        if len(order) == len(set(order)):  # only apply if truly unique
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
        yaxis_title="",
        margin=dict(l=10, r=10, t=10, b=10),
        height=max(250, len(counts) * 40),
    )
    fig.update_traces(textposition="outside")
    st.plotly_chart(fig, width='stretch', key=key or varname)


def chart_battery(df: pd.DataFrame, group_info: dict, key: str = None):
    """Stacked bar chart for a battery / grid question."""
    rows = group_info["rows"]          # [(varname, statement_label)]
    scale = group_info["scale_values"] # {1: 'Strongly disagree', ...}
    is_multi = group_info["is_multiselect"]

    if not rows:
        return

    if is_multi:
        # Multi-select: show % who selected each item
        records = []
        for varname, label in rows:
            if varname not in df.columns:
                continue
            col = df[varname]
            n_checked = (col == 1).sum()
            n_total = col.notna().sum()
            pct = round(n_checked / n_total * 100, 1) if n_total > 0 else 0
            records.append({"Item": label, "% Selected": pct, "n": n_total})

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
            xaxis_title="% selected",
            yaxis_title="",
            margin=dict(l=10, r=10, t=10, b=10),
            height=max(250, len(records) * 40),
        )
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, width='stretch', key=f"{key}_multi")

    else:
        # Battery: stacked % bar per statement
        scale_labels = list(scale.values()) if scale else None

        records = []
        for varname, label in rows:
            if varname not in df.columns:
                continue
            col = df[varname].dropna()
            if col.empty:
                continue
            labeled = apply_label(col, scale)
            vc = labeled.value_counts(normalize=True) * 100

            for resp_label, pct in vc.items():
                records.append({
                    "Statement": label,
                    "Response": resp_label,
                    "Pct": round(pct, 1),
                })

        if not records:
            return
        plot_df = pd.DataFrame(records)

        # Order scale from positive to negative for colour consistency
        if scale_labels:
            cat_order = [l for l in scale_labels if l in plot_df["Response"].unique()]
        else:
            cat_order = list(plot_df["Response"].unique())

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
            height=max(300, len(rows) * 50),
        )
        fig.update_traces(textposition="inside")
        st.plotly_chart(fig, width='stretch', key=f"{key}_battery")


# ── Build ordered display list ───────────────────────────────────────────────

def build_display_order(df_columns, ind_q, bat_g):
    """
    Walk the raw-data column order. Emit display items in order:
      - battery groups emitted once when their first rN column is encountered
      - individual questions emitted when their column is encountered
    """
    seen_batteries = set()
    items = []  # list of ("single", varname) | ("battery", base_name)

    for col in df_columns:
        if col is None:
            continue

        # Check if this column belongs to a battery group
        matched_battery = None
        for base in bat_g:
            row_varnames = [r[0] for r in bat_g[base]["rows"]]
            if col in row_varnames:
                matched_battery = base
                break

        if matched_battery:
            if matched_battery not in seen_batteries:
                seen_batteries.add(matched_battery)
                items.append(("battery", matched_battery))
        elif col in ind_q:
            items.append(("single", col))

    return items


# ── Sidebar filter helper ────────────────────────────────────────────────────

def sidebar_filter(df, ind_q):
    st.sidebar.header("Filters")
    filtered = df.copy()

    def add_filter(varname, label):
        if varname not in df.columns:
            return
        q_info = ind_q.get(varname, {})
        values_map = q_info.get("values", {})
        raw_options = sorted(df[varname].dropna().unique().tolist())
        if not raw_options:
            return
        labeled_options = {v: values_map.get(v, v) for v in raw_options}
        display_options = list(labeled_options.values())
        selected_display = st.sidebar.multiselect(label, display_options, default=display_options)
        selected_raw = [k for k, v in labeled_options.items() if v in selected_display]
        return selected_raw

    # Country
    sel = add_filter("hCountry", "Country")
    if sel is not None:
        filtered = filtered[filtered["hCountry"].isin(sel)]

    # Age
    sel = add_filter("A1", "Age group")
    if sel is not None:
        filtered = filtered[filtered["A1"].isin(sel)]

    # Gender
    sel = add_filter("A2", "Gender")
    if sel is not None:
        filtered = filtered[filtered["A2"].isin(sel)]

    # Household income
    sel = add_filter("A3", "Household income")
    if sel is not None:
        filtered = filtered[filtered["A3"].isin(sel)]

    # Urbanicity
    sel = add_filter("Urbanicity_US", "Urban/suburban/rural (US)")
    if sel is not None:
        filtered = filtered[filtered["Urbanicity_US"].isin(sel)]

    st.sidebar.markdown(f"**n = {len(filtered):,}** respondents")

    return filtered


# ── Main app ─────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(
        page_title="Survey Dashboard",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.title("Survey Results Dashboard")

    with st.spinner("Loading data…"):
        df, ind_q, bat_g = load_everything()

    # Only keep qualified respondents (status == 3)
    df = df[df["status"] == 3].copy()

    # Sidebar filters → filtered dataframe
    filtered_df = sidebar_filter(df, ind_q)

    if filtered_df.empty:
        st.warning("No respondents match the current filters.")
        return

    st.markdown(f"Showing **{len(filtered_df):,}** qualified respondents.")

    # Build ordered list of items to display
    display_items = build_display_order(df.columns.tolist(), ind_q, bat_g)

    # Section grouping: auto-detect by variable prefix
    DEMO_VARS = {"hCountry", "A1", "A1E90", "A1over21", "A1_25_to_75", "A2",
                 "A3", "A4", "A6", "A7", "A8", "A9", "A10", "A11",
                 "LangPref", "Age_Numeric", "Urbanicity_US",
                 "Demox1", "Demox2", "Demox3", "Demox4", "Demox5", "Demox7", "Demox8",
                 "DemoActivity_1"}

    def get_section(item_type, item_name):
        if item_type == "single":
            return "Demographics" if item_name in DEMO_VARS else "Survey Questions"
        else:  # battery
            base = item_name
            return "Demographics" if base in DEMO_VARS else "Survey Questions"

    # Group items by section
    from itertools import groupby
    sections = {}
    for item_type, item_name in display_items:
        sec = get_section(item_type, item_name)
        sections.setdefault(sec, []).append((item_type, item_name))

    for section_name, items in sections.items():
        st.header(section_name)

        for item_type, item_name in items:
            if item_type == "single":
                q_info = ind_q.get(item_name, {})
                if not is_visible(item_name, q_info):
                    continue
                # Skip open-text / free numeric (no value map, type says "open")
                type_str = q_info.get("type_str", "") or ""
                if "open text" in type_str.lower():
                    continue

                q_text = q_info.get("question", item_name)
                with st.expander(f"**[{item_name}]** {q_text}", expanded=False):
                    if item_name in filtered_df.columns:
                        n = filtered_df[item_name].notna().sum()
                        st.caption(f"n = {n:,}")
                        chart_single(filtered_df, item_name, q_info, key=item_name)
                    else:
                        st.info("Column not found in data.")

            elif item_type == "battery":
                group_info = bat_g.get(item_name, {})
                q_text = group_info.get("question", item_name)
                q_type = "Multi-select" if group_info.get("is_multiselect") else "Battery"

                with st.expander(f"**[{item_name}]** {q_text}", expanded=False):
                    st.caption(q_type)
                    chart_battery(filtered_df, group_info, key=item_name)


if __name__ == "__main__":
    main()
