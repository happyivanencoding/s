"""Tableaux et présentation des classeurs sectoriels.

1. Valeurs : portefeuille, grille Output, détails et historiques.
2. Présentation : formats et actualisation du Dashboard.
3. Écriture : remplir les classeurs avec Excel pour Windows.

Les scores sont déjà calculés par model_secto. Ce fichier les présente.
"""

from pathlib import Path
from datetime import date
from tempfile import TemporaryDirectory
import shutil

import numpy as np
import pandas as pd
from openpyxl.utils import column_index_from_string, get_column_letter
from local_config import PORTFOLIO_DELTA, PORTFOLIO_TILT
from model_secto import compute_deviation_from_mean
from data_utils import normalize_metadata, preserve_inputs, save_table


PILLAR_RANK_HISTORY_COLUMN = 77  # BY, deux colonnes libres après la grille principale.
PILLAR_RANK_HEADERS = {
    "Leverage": "Low leverage rank",
    "Margin": "Margin rank",
    "Value": "Valuation rank",
    "Momentum": "Momentum rank",
    "Growth": "Growth rank",
    "Volatility": "Low volatility rank",
}
MACRO_REGIME_LABELS = {"C": "Contraction", "R": "Recovery", "E": "Expansion", "SD": "Slowdown"}

# Colonnes de la feuille Output.
PILLAR_COLUMNS = {
    "EU": {
        "Leverage": "E",
        "Margin": "O",
        "Value": "Y",
        "Momentum": "AI",
        "Growth": "AQ",
        "Volatility": "BA",
    },
    "US": {
        "Leverage": "E",
        "Margin": "L",
        "Value": "V",
        "Momentum": "AF",
        "Growth": "AN",
        "Volatility": "BA",
    },
}

# Colonnes du score et de la mesure brute dans Output, puis présence d'un mini-historique.
DETAIL_COLUMNS = {
    "EU": {
        "net_debt_ebitda": ("F", "H", True),
        "fcf_total_debt": ("I", "K", True),
        "debt_equity": ("L", "N", True),
        "operating_margin": ("P", "R", True),
        "net_margin": ("S", "U", True),
        "ebitda_margin": ("V", "X", True),
        "price_fcf": ("Z", "AB", True),
        "ev_ebitda": ("AC", "AE", True),
        "price_sales": ("AF", "AH", True),
        "momentum_6m_1m": ("AJ", "AK", False),
        "momentum_12m_1m": ("AL", "AM", False),
        "earnings_revision_ratio": ("AN", "AP", True),
        "eps_growth": ("AR", "AT", True),
        "sales_growth": ("AU", "AW", True),
        "ebitda_growth": ("AX", "AZ", True),
        "volatility_6m": ("BB", "BC", False),
        "downside_volatility_18m": ("BD", "BE", False),
    },
    "US": {
        "net_debt_ebitda": ("F", "H", True),
        "fcf_total_debt": ("I", "K", True),
        "operating_margin": ("M", "O", True),
        "net_margin": ("P", "R", True),
        "ebitda_margin": ("S", "U", True),
        "price_fcf": ("W", "Y", True),
        "ev_ebitda": ("Z", "AB", True),
        "price_sales": ("AC", "AE", True),
        "momentum_6m_1m": ("AG", "AH", False),
        "momentum_12m_1m": ("AI", "AJ", False),
        "earnings_revision_ratio": ("AK", "AM", True),
        "eps_growth": ("AO", "AQ", True),
        "sales_growth": ("AR", "AT", True),
        "ebitda_growth": ("AU", "AW", True),
        "cash_flow_growth": ("AX", "AZ", True),
        "volatility_6m": ("BB", "BC", False),
        "downside_volatility_18m": ("BD", "BE", False),
    },
}


# 1. Valeurs à écrire dans Output


def compute_portfolio(results, end_date):
    """Applique les recommandations du mois précédent aux poids du benchmark."""
    history = results["history"]
    valid_dates = history.loc[history["score_global_macro"].notna(), "date"].unique()
    recommendation_history = (
        history[history["date"].isin(valid_dates)]
        .pivot(index="date", columns="secteur", values="recommendation")
        .sort_index()
    )
    weight_history = results["benchmark_weights"].sort_index()
    sector_return_history = results["returns"].sort_index()
    benchmark_returns = results["benchmark_returns"]["benchmark"]
    rows = []
    for date, sector_returns in sector_return_history.loc[:end_date].iterrows():
        signal_date = date - pd.offsets.MonthEnd(1)
        if signal_date not in recommendation_history.index:
            continue
        available_weights = weight_history.loc[:date]
        if available_weights.empty:
            continue
        recommendations = (
            recommendation_history.loc[signal_date].reindex(sector_returns.index).fillna("Neutral")
        )
        benchmark_weights = available_weights.iloc[-1].reindex(sector_returns.index)
        adjusted_weights = benchmark_weights.copy()
        positive, negative = recommendations.eq("Positive"), recommendations.eq("Negative")
        adjusted_weights[positive] = np.maximum(
            benchmark_weights[positive] * (1 + PORTFOLIO_TILT), benchmark_weights[positive] + PORTFOLIO_DELTA
        )
        adjusted_weights[negative] = np.minimum(
            benchmark_weights[negative] * (1 - PORTFOLIO_TILT),
            (benchmark_weights[negative] - PORTFOLIO_DELTA).clip(lower=0),
        )
        if benchmark_weights.isna().any() or sector_returns[adjusted_weights > 0].isna().any():
            portfolio = np.nan
        else:
            portfolio = (adjusted_weights * sector_returns).sum() / adjusted_weights.sum()
        rows.append(
            [
                date,
                benchmark_returns.get(date, np.nan),
                portfolio,
                sector_returns[positive].mean(),
                sector_returns[negative].mean(),
            ]
        )
    monthly = pd.DataFrame(
        rows, columns=["date", "benchmark", "portfolio", "top", "bottom"]
    ).set_index("date")
    if monthly.empty:
        raise ValueError("Aucun rendement de portefeuille disponible.")
    monthly["long_short"] = monthly["top"] - monthly["bottom"]
    # Un mois manquant interrompt le cumul plutôt que de créer une performance.
    cumulative = (1 + monthly).cumprod(skipna=False) * 100
    start = monthly.index[0] - pd.offsets.MonthEnd(1)
    cumulative.loc[start] = 100.0
    return monthly, cumulative.sort_index()


def output_layout(config):
    """Place les blocs avec deux lignes libres entre eux."""
    n = len(config["sectors"])
    sparkline_count = (
        sum(with_history for _, _, with_history in DETAIL_COLUMNS[config["name"]].values())
        * n
    )
    measure_count = sum(len(v) for v in config["backtest_variables"].values()) * n
    recommendations = 22
    history = recommendations + n + 3
    details = history + sparkline_count + 3
    curves = details + measure_count + 3
    return dict(recommendations=recommendations, history=history, details=details, curves=curves)


def _set_output_value(grid, address, value):
    column = "".join(char for char in address if char.isalpha())
    row_number = int("".join(char for char in address if char.isdigit()))
    grid.iat[row_number - 1, column_index_from_string(column) - 1] = (
        "n.a." if pd.isna(value) else value
    )


def _write_output_block(grid, row_number, column, values):
    values = pd.DataFrame(values).astype(object).where(pd.notna(values), None)
    start_row, start_column = row_number - 1, column - 1
    grid.iloc[
        start_row:start_row + len(values),
        start_column:start_column + values.shape[1],
    ] = values.to_numpy()


def _month_label(date):
    months = ['Jan', 'Fev', 'Mar', 'Avr', 'Mai', 'Juin', 'Juil', 'Aout', 'Sept', 'Oct', 'Nov', 'Dec']
    return f"{months[date.month - 1]}-{date.year}"


def _write_scorecard(grid, results, config, date):
    """Remplit les scores du mois et leur comparaison avec le mois précédent."""
    sectors = config["sectors"]
    market = config["name"]
    history = results["history"]
    previous = date - pd.offsets.MonthEnd(1)
    current = history[history["date"].eq(date)].set_index("secteur")
    previous_data = history[history["date"].eq(previous)].set_index("secteur")

    returns = results["returns"]
    bench = results["benchmark_returns"]["benchmark"]
    recommendation_codes = {"Negative": -1, "Neutral": 0, "Positive": 1}
    pillar_columns = PILLAR_COLUMNS[market]
    details = DETAIL_COLUMNS[market]
    _set_output_value(grid, "D1", "Secteur")
    for pillar, column in pillar_columns.items():
        _set_output_value(grid, column + "1", pillar)
    for variable, (score, raw, _) in details.items():
        _set_output_value(grid, score + "1", "Score " + variable.replace("_", " "))
        _set_output_value(grid, raw + "1", variable.replace("_", " "))
    for col, title in {
        "BF": "Macro",
        "BI": "Secteur",
        "BJ": "Votes Top",
        "BK": "Votes Worst",
        "BL": "Score global",
        "BM": "Reco",
        "BN": "Variation reco",
        "BQ": "Votes Top précédents",
        "BR": "Votes Worst précédents",
        "BS": "Score précédent",
        "BT": "Reco précédente",
        "BU": _month_label(date) + " EQ Performance",
        "BV": _month_label(date)
        + (
            " XSRet vs FTSE World Europe"
            if market == "EU"
            else " XSRet vs " + config["volatility"]["benchmark_name"]
        ),
    }.items():
        _set_output_value(grid, col + "1", title)
    for row_number, sector in enumerate(sectors, start=2):
        _set_output_value(grid, f"D{row_number}", sector)
        _set_output_value(grid, f"BI{row_number}", sector)
        for pillar, column in pillar_columns.items():
            rank = results["ranks"][pillar].at[date, sector]
            _set_output_value(grid, f"{column}{row_number}", len(sectors) + 1 - rank)
        for variable, (score_col, raw_column, _) in details.items():
            score = results["variable_scores"].get(variable)
            raw = results["variable_raw"].get(variable)
            _set_output_value(
                grid,
                f"{score_col}{row_number}",
                score.at[date, sector] if score is not None else np.nan,
            )
            _set_output_value(
                grid,
                f"{raw_column}{row_number}",
                raw.at[date, sector] if raw is not None else np.nan,
            )
        row = current.loc[sector]
        _set_output_value(grid, f"BF{row_number}", len(sectors) + 1 - row["rang_tilt_macro"])
        for column, field in [
            ("BJ", "top_count"),
            ("BK", "bottom_count"),
            ("BL", "score_global_macro"),
            ("BM", "recommendation"),
        ]:
            _set_output_value(grid, f"{column}{row_number}", row[field])
        for column, field in [
            ("BQ", "top_count"),
            ("BR", "bottom_count"),
            ("BS", "score_global_macro"),
            ("BT", "recommendation"),
        ]:
            _set_output_value(
                grid,
                f"{column}{row_number}",
                (
                    previous_data.at[sector, field]
                    if sector in previous_data.index
                    else np.nan
                ),
            )
        previous_recommendation = (
            previous_data.at[sector, "recommendation"]
            if sector in previous_data.index
            else None
        )
        _set_output_value(
            grid,
            f"BN{row_number}",
            (
                recommendation_codes[row["recommendation"]]
                - recommendation_codes[previous_recommendation]
                if previous_recommendation
                else np.nan
            ),
        )
        ret = returns.at[date, sector]
        _set_output_value(grid, f"BU{row_number}", ret)
        _set_output_value(grid, f"BV{row_number}", ret - bench.at[date])



def _write_indicator_history(grid, results, config, date, layout):
    """Écrit les mini-historiques puis les mesures détaillées, sans modifier les résultats."""
    sectors = config["sectors"]
    details = DETAIL_COLUMNS[config["name"]]
    # Chaque colonne représente un mois, du plus récent au plus ancien.
    history_dates = pd.date_range(end=date, periods=60, freq="ME")[::-1]
    _write_output_block(grid, layout["history"], 4, [["Variable", "Secteur"] + history_dates.tolist()])
    history_row = layout["history"] + 1
    for variable, (_, _, with_history) in details.items():
        if not with_history:
            continue
        raw = results["variable_raw"].get(variable)
        if raw is None:
            raw = pd.DataFrame(index=history_dates, columns=sectors, dtype=float)
        definition = next(
            (
                variables[variable]
                for variables in config["historical_variables"].values()
                if variable in variables
            ),
            None,
        )
        deviation = (
            compute_deviation_from_mean(raw, definition["exclude_financials_from_mean"])
            if definition
            else raw
        )
        deviation = deviation.reindex(history_dates)
        for sector in sectors:
            _write_output_block(grid, history_row, 4, [[variable, sector] + deviation[sector].tolist()])
            history_row += 1

    _write_output_block(grid, layout["details"], 4, [["Date", "Secteur", "Pilier", "Variable", "Mesure", "Score"]])
    rows = []
    for pillar, variables in config["backtest_variables"].items():
        for variable in variables:
            raw = results["variable_raw"].get(variable)
            score = results["variable_scores"].get(variable)
            for sector in sectors:
                rows.append(
                    [
                        date,
                        sector,
                        pillar,
                        variable,
                        raw.at[date, sector] if raw is not None else None,
                        score.at[date, sector] if score is not None else None,
                    ]
                )
    _write_output_block(grid, layout["details"] + 1, 4, rows)



def build_output(results, config):
    """Prépare les scores, les historiques et les séries des graphiques."""
    sectors = config["sectors"]
    market = config["name"]
    history = results["history"]
    if history.empty:
        raise ValueError("Aucune recommandation complète disponible.")
    date = history["date"].max()
    current = history[history["date"].eq(date)].set_index("secteur")
    monthly, cumulative = compute_portfolio(results, date)
    layout = output_layout(config)
    grid = pd.DataFrame(
        None,
        index=range(layout["curves"] + len(cumulative)),
        columns=range(74),
        dtype=object,
    )

    pillar_date = max(df.index.max() for df in results["pillars"].values())
    cycle = current["cycle"].iloc[0]
    rate_signal = current["signal_taux"].iloc[0]
    regime = MACRO_REGIME_LABELS[cycle]
    next_month = date + pd.offsets.MonthBegin(1)
    _write_output_block(grid,
        1,
        1,
        [
            ["Marché", market],
            ["Date modèle", date],
            ["Derniers piliers", pillar_date],
            ["Allocation", next_month],
            ["Cycle", cycle],
            ["Signal taux", rate_signal],
            ["Derniers poids benchmark", results["benchmark_weights"].index.max()],
            ["Derniers rendements", results["returns"].index.max()],
            ["Mois allocation", _month_label(next_month)],
            ["Mois signal", _month_label(date)],
            ["Classement courant", "Sectors Ranking " + _month_label(next_month)],
            ["Classement précédent", "Sectors Ranking " + _month_label(date)],
            ["Classement macro", "Macro rank - Currently in " + regime],
            ["Référence", "Bench"],
            ["Top", monthly.at[date, "top"]],
            ["Short", -monthly.at[date, "bottom"]],
            ["Long / Short", monthly.at[date, "long_short"]],
            ["Portefeuille", monthly.at[date, "portfolio"]],
            ["Benchmark", monthly.at[date, "benchmark"]],
        ],
    )

    _write_scorecard(grid, results, config, date)

    returns = results["returns"]
    recommendation_codes = {"Negative": -1, "Neutral": 0, "Positive": 1}
    recommendation_dates = pd.date_range(end=date, periods=15, freq="ME")
    recommendations = history.pivot(index="secteur", columns="date", values="recommendation")
    _write_output_block(grid,
        layout["recommendations"],
        4,
        [[market + " Reco"] + [d + pd.offsets.MonthBegin(1) for d in recommendation_dates]],
    )
    for i, sector in enumerate(sectors):
        _write_output_block(grid,
            layout["recommendations"] + 1 + i,
            4,
            [
                [sector]
                + [
                    (
                        recommendation_codes.get(recommendations.at[sector, d], None)
                        if d in recommendations.columns
                        else None
                    )
                    for d in recommendation_dates
                ]
            ],
        )

    title = ("Europe" if market == "EU" else "US") + " equity sectors Performance"
    _set_output_value(grid, f"W{layout['recommendations']}", title)
    _write_output_block(grid, layout["recommendations"] + 1, 22, [[""] + sectors])
    series = returns.loc[returns.index <= date].sort_index()
    horizons = [("1M", 1), ("3M", 3), ("YTD", date.month), ("1Y", 12), ("3Y", 36), ("5Y", 60)]
    for i, (name, period_count) in enumerate(horizons):
        perf = (1 + series.tail(period_count)).prod(min_count=period_count) - 1
        _write_output_block(grid,
            layout["recommendations"] + 2 + i,
            22,
            [[name] + [v if pd.notna(v) else "n.a." for v in perf]],
        )

    _write_indicator_history(grid, results, config, date, layout)

    titles = [
        "Date",
        "CumRet_" + config["volatility"]["benchmark_name"],
        "CumRet_Sector deviations portfolio",
        "Top 3 Sectors" if market == "EU" else "CumRet_Top",
        "Worst 3 sectors" if market == "EU" else "CumRet_Bottom",
        "CumRet_Long Short",
    ]
    _write_output_block(grid, layout["curves"], 4, [titles])
    _write_output_block(grid, layout["curves"] + 1, 4, cumulative.reset_index().values.tolist())
    one_year = cumulative.loc[
        cumulative.index >= date - pd.offsets.MonthEnd(12), ["benchmark", "portfolio", "top", "bottom"],
    ]
    one_year = one_year / one_year.iloc[0] * 100
    _write_output_block(grid, layout["curves"], 13, [[titles[0], titles[1], titles[2], titles[3], titles[4]]])
    _write_output_block(grid, layout["curves"] + 1, 13, one_year.reset_index().values.tolist())
    return grid, monthly, cumulative


def build_pillar_rank_history(results, config):
    """Exporte les rangs par secteur, du mois le plus récent au plus ancien."""
    sectors = config["sectors"]
    ranks = {
        header: results["ranks"][pillar][sectors]
        for pillar, header in PILLAR_RANK_HEADERS.items()
    }
    dates = pd.concat(ranks, axis=1).dropna(how="all").index.sort_values(ascending=False)
    index = pd.MultiIndex.from_product([dates, sectors], names=["Date", "Secteur"])
    rank_history = pd.DataFrame(
        {
            # Même convention que le scorecard : les rangs faibles sont meilleurs.
            header: len(sectors) + 1 - frame.loc[dates].to_numpy().ravel()
            for header, frame in ranks.items()
        },
        index=index,
    )
    macro = results["history"].set_index(["date", "secteur"]).reindex(index)
    rank_history["Macro rank"] = len(sectors) + 1 - macro["rang_tilt_macro"]
    rank_history["Macro regime"] = macro["cycle"].map(MACRO_REGIME_LABELS)
    rank_history = rank_history.reset_index()
    rank_history["Date"] = rank_history["Date"].dt.date
    return rank_history


def save_excel(results, output_dir, config):
    """Exporte la feuille de valeurs et les rendements mensuels."""
    directory = Path(output_dir)
    directory.mkdir(parents=True, exist_ok=True)
    grid, monthly, _ = build_output(results, config)
    rank_history = build_pillar_rank_history(results, config)
    file_path = directory / f"{config['output_prefix']}_output.xlsx"
    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        grid.to_excel(writer, sheet_name="Output", index=False, header=False)
        rank_history.to_excel(
            writer, sheet_name="Output", index=False, startcol=PILLAR_RANK_HISTORY_COLUMN - 1
        )
        sheet = writer.sheets["Output"]
        for column, header in enumerate(rank_history.columns, start=PILLAR_RANK_HISTORY_COLUMN):
            width = 20 if header == "Secteur" else max(13, len(header) + 3)
            sheet.column_dimensions[get_column_letter(column)].width = width
    normalize_metadata(file_path)
    save_table(monthly.reset_index(), directory / f"{config['output_prefix']}_performance_portefeuille.xlsx")
    return file_path


# 2. Présentation du classeur


def excel_value(value):
    if pd.isna(value):
        return None
    if isinstance(value, date):
        return (pd.Timestamp(value) - pd.Timestamp("1899-12-30")).total_seconds() / 86400
    return value


def _write_excel_pillar_rank_history(sheet, rank_history):
    first_column = PILLAR_RANK_HISTORY_COLUMN
    last_column = first_column + len(rank_history.columns) - 1
    last_row = len(rank_history) + 1
    destination = sheet.Range(sheet.Cells(1, first_column), sheet.Cells(last_row, last_column))
    values = tuple(
        tuple(excel_value(value) for value in row)
        for row in rank_history.itertuples(index=False, name=None)
    )
    destination.Value2 = (tuple(rank_history.columns), *values)
    destination.Rows(1).Font.Bold = True
    if last_row > 1:
        sheet.Range(
            sheet.Cells(2, first_column), sheet.Cells(last_row, first_column)
        ).NumberFormat = "yyyy-mm-dd"
    destination.Columns.AutoFit()


def append_recommendations(sheet, history, sectors):
    """Ajoute les nouveaux mois sans modifier les recommandations archivées."""
    last_row = sheet.Cells(sheet.Rows.Count, 1).End(-4162).Row
    last_date = pd.Timestamp("1899-12-30") + pd.Timedelta(days=sheet.Cells(last_row, 1).Value2)
    new_recommendations = history[history["date"] > last_date]
    rows = []
    for date, group in new_recommendations.groupby("date", sort=True):
        recommendations = group.set_index("secteur")["recommendation"].reindex(sectors)
        if recommendations.isna().any():
            raise ValueError(f"Recommandations incomplètes : {date:%d/%m/%Y}.")
        rows.append(
            [excel_value(date)]
            + recommendations.eq("Positive").astype(int).tolist()
            + recommendations.eq("Negative").astype(int).tolist()
        )
    if rows:
        width = 1 + 2 * len(sectors)
        end = get_column_letter(width)
        destination = sheet.Range(f"A{last_row+1}:{end}{last_row+len(rows)}")
        sheet.Range(f"A{last_row}:{end}{last_row}").Copy()
        destination.PasteSpecial(Paste=-4122)
        destination.Value2 = tuple(tuple(row_number) for row_number in rows)
    return len(rows)


def fill_workbook(workbook, results, config):
    """Remplace les valeurs en conservant la présentation du modèle Excel."""

    workbook.Activate()

    grid, _, _ = build_output(results, config)
    sheet = workbook.Worksheets("Output")

    # La colonne D se termine avec les courbes, indépendamment de l'historique des rangs.
    last_row = sheet.Cells(sheet.Rows.Count, 4).End(-4162).Row
    last_column = get_column_letter(grid.shape[1])

    # Effacer les anciennes valeurs sans supprimer les formats.
    sheet.UsedRange.ClearContents()

    if len(grid) > last_row:
        # Prolonger le format uniquement si de nouvelles lignes sont nécessaires.
        sheet.Range(f"A{last_row}:{last_column}{last_row}").Copy()
        sheet.Range(
            f"A{last_row + 1}:{last_column}{len(grid)}"
        ).PasteSpecial(Paste=-4122)
        workbook.Application.CutCopyMode = False

    # Écrire directement les valeurs dans le modèle.
    values = tuple(
        tuple(excel_value(value) for value in row)
        for row in grid.to_numpy()
    )
    sheet.Range(f"A1:{last_column}{len(grid)}").Value2 = values
    _write_excel_pillar_rank_history(sheet, build_pillar_rank_history(results, config))

    if (
        sheet.Range("B2").Value2 != excel_value(results["history"]["date"].max())
        or sheet.Range("D1").Value2 != "Secteur"
    ):
        raise RuntimeError("Les valeurs n'ont pas été écrites dans Output.")

    # Ajouter les nouvelles recommandations à l'historique.
    added_months = append_recommendations(
        workbook.Worksheets("Reco_histo"),
        results["history"],
        config["sectors"],
    )

    # Actualiser le Dashboard et ses graphiques.
    dashboard = workbook.Worksheets("Dashboard")
    sheet.Calculate()
    dashboard.Calculate()

    for chart in dashboard.ChartObjects():
        chart.Chart.Refresh()

    workbook.Activate()
    dashboard.Activate()
    workbook.Save()

    return added_months


# 3. Mise à jour des deux classeurs avec Excel pour Windows


def update_workbooks(models):
    """Prépare les deux fichiers, puis remplace les originaux après succès."""
    import win32com.client

    added_months = {}

    with TemporaryDirectory(prefix="sector_excel_") as temporary:
        work_dir = Path(temporary)

        app = win32com.client.gencache.EnsureDispatch(
            win32com.client.DispatchEx("Excel.Application")
        )
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False

        blank_workbook = app.Workbooks.Add()
        app.Calculation = -4135  # Calcul manuel.
        app.CalculateBeforeSave = False

        try:
            for model in models:
                print(
                    f"Mise à jour Excel {model.universe}...",
                    flush=True,
                )

                original = model.excel_file
                copy_path = work_dir / original.name

                # Travailler sur une copie avant de remplacer l'original.
                shutil.copy2(original, copy_path)

                wb = app.Workbooks.Open(
                    str(copy_path),
                    UpdateLinks=0,
                    ReadOnly=False,
                )

                try:
                    if wb.ReadOnly:
                        raise RuntimeError(
                            f"Classeur en lecture seule : {copy_path.name}"
                        )

                    added_months[model.universe] = fill_workbook(
                        wb,
                        model.results,
                        model.config,
                    )
                finally:
                    wb.Close(False)

                preserve_inputs(original, copy_path)
                normalize_metadata(copy_path)

        finally:
            blank_workbook.Close(False)
            app.Quit()

        # Remplacer les deux originaux après réussite des deux mises à jour.
        for model in models:
            shutil.copy2(
                work_dir / model.excel_file.name,
                model.excel_file,
            )

    return added_months
