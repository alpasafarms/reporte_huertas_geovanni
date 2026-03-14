import pandas as pd
from pathlib import Path
import unicodedata


def make_week_label(dt_series: pd.Series) -> pd.Series:
    # ISO week label: YYYY W##
    iso = dt_series.dt.isocalendar()
    return iso["year"].astype(str) + " W" + iso["week"].astype(str).str.zfill(2)


def normalize_categoria(series: pd.Series) -> pd.Series:
    def strip_accents(text: str) -> str:
        return "".join(
            c
            for c in unicodedata.normalize("NFKD", text)
            if not unicodedata.combining(c)
        )

    normalized = series.fillna("").astype(str).str.lower().map(strip_accents)
    normalized = normalized.str.replace("pt", "", regex=False)
    normalized = normalized.str.replace("fruta", "", regex=False)
    normalized = normalized.str.replace("/", " ", regex=False)
    normalized = normalized.str.replace(r"\\s+", " ", regex=True).str.strip()

    def map_categoria(val: str) -> str:
        if "zarzamora" in val:
            return "zarzamora"
        if "arandano" in val:
            return "arandano"
        return val

    return normalized.map(map_categoria)


def main() -> None:
    src = Path("reporte.xlsx")
    out = Path("reporte_ejecutivo_de_huertas_propias.xlsx")

    header_cols = pd.read_excel(src, engine="openpyxl", nrows=0).columns.tolist()
    if "Fecha correctiva" in header_cols:
        fecha_col = "Fecha correctiva"
    elif "Fecha" in header_cols:
        fecha_col = "Fecha"
    else:
        raise ValueError(
            "No se encontró la columna de fecha. Se esperaba 'Fecha correctiva' o 'Fecha'."
        )

    usecols = [
        fecha_col,
        "Productor",
        "Entradas",
        "Cajas 6oz",
        "Unidad de medida",
        "Producto",
        "Clase",
        "Categoria",
        "Manejo",
        "Empresa",
    ]

    df = pd.read_excel(src, engine="openpyxl", usecols=usecols)
    if fecha_col != "Fecha correctiva":
        df = df.rename(columns={fecha_col: "Fecha correctiva"})

    if df["Fecha correctiva"].dtype != "datetime64[ns]":
        df["Fecha correctiva"] = pd.to_datetime(df["Fecha correctiva"], errors="coerce")

    df = df.dropna(subset=["Productor"])

    df["Semana"] = make_week_label(df["Fecha correctiva"])
    df["Categoria"] = normalize_categoria(df["Categoria"])

    summary_cols = ["Entradas", "Cajas 6oz"]

    producer_summary = (
        df.groupby("Productor", dropna=False)[summary_cols]
        .sum()
        .reset_index()
        .sort_values("Cajas 6oz", ascending=False)
    )

    weekly_summary = (
        df.groupby("Semana", dropna=False)[summary_cols]
        .sum()
        .reset_index()
        .sort_values("Semana", ascending=False)
    )

    categoria_summary = (
        df.groupby("Categoria", dropna=False)[summary_cols]
        .sum()
        .reset_index()
        .sort_values("Cajas 6oz", ascending=False)
    )

    weekly_categoria = (
        df.groupby(["Semana", "Categoria"])[summary_cols]
        .sum()
        .reset_index()
        .pivot(index="Semana", columns="Categoria", values="Cajas 6oz")
        .fillna(0)
        .reset_index()
        .sort_values("Semana", ascending=False)
    )

    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        wb = writer.book

        palette = ["#2E75B6", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"]
        fmt_header = wb.add_format(
            {"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1}
        )
        fmt_title = wb.add_format({"bold": True, "font_size": 14})
        fmt_num = wb.add_format({"num_format": "#,##0.00"})
        fmt_week = wb.add_format({"num_format": "@"})

        producer_summary.to_excel(writer, sheet_name="Resumen_productor", index=False)
        weekly_summary.to_excel(writer, sheet_name="Resumen_semanal", index=False)
        categoria_summary.to_excel(writer, sheet_name="Resumen_categoria", index=False)
        weekly_categoria.to_excel(
            writer, sheet_name="Resumen_semanal_categoria", index=False
        )

        ws = writer.sheets["Resumen_productor"]
        ws.set_column("A:A", 45)
        ws.set_column("B:C", 16, fmt_num)
        ws.freeze_panes(1, 0)
        for col, val in enumerate(producer_summary.columns):
            ws.write(0, col, val, fmt_header)
        ws.autofilter(0, 0, len(producer_summary), len(producer_summary.columns) - 1)

        top_n = min(10, len(producer_summary))
        chart = wb.add_chart({"type": "column"})
        chart.add_series(
            {
                "name": "Cajas 6oz",
                "categories": ["Resumen_productor", 1, 0, top_n, 0],
                "values": ["Resumen_productor", 1, 2, top_n, 2],
                "fill": {"color": palette[0]},
                "border": {"color": palette[0]},
            }
        )
        chart.set_title({"name": "Top 10 productores por Cajas 6oz"})
        chart.set_y_axis({"num_format": "#,##0"})
        chart.set_style(10)
        ws.insert_chart("E2", chart, {"x_scale": 1.2, "y_scale": 1.2})

        ws = writer.sheets["Resumen_semanal"]
        ws.set_column("A:A", 12, fmt_week)
        ws.set_column("B:C", 16, fmt_num)
        ws.freeze_panes(1, 0)
        for col, val in enumerate(weekly_summary.columns):
            ws.write(0, col, val, fmt_header)
        ws.autofilter(0, 0, len(weekly_summary), len(weekly_summary.columns) - 1)

        weekly_summary_chart = weekly_summary.sort_values("Semana", ascending=True)
        chart_data_start = len(weekly_summary) + 2
        weekly_summary_chart.to_excel(
            writer, sheet_name="Resumen_semanal", index=False, startrow=chart_data_start
        )
        for r in range(
            chart_data_start, chart_data_start + len(weekly_summary_chart) + 1
        ):
            ws.set_row(r, None, None, {"hidden": True})

        chart = wb.add_chart({"type": "line"})
        chart.add_series(
            {
                "name": "Cajas 6oz",
                "categories": [
                    "Resumen_semanal",
                    chart_data_start + 1,
                    0,
                    chart_data_start + len(weekly_summary_chart),
                    0,
                ],
                "values": [
                    "Resumen_semanal",
                    chart_data_start + 1,
                    2,
                    chart_data_start + len(weekly_summary_chart),
                    2,
                ],
                "line": {"color": palette[0], "width": 2.25},
            }
        )
        chart.set_title({"name": "Produccion semanal total (Cajas 6oz)"})
        chart.set_y_axis({"num_format": "#,##0"})
        chart.set_style(10)
        ws.insert_chart("E2", chart, {"x_scale": 1.2, "y_scale": 1.2})

        ws = writer.sheets["Resumen_categoria"]
        ws.set_column("A:A", 26)
        ws.set_column("B:C", 16, fmt_num)
        ws.freeze_panes(1, 0)
        for col, val in enumerate(categoria_summary.columns):
            ws.write(0, col, val, fmt_header)
        ws.autofilter(0, 0, len(categoria_summary), len(categoria_summary.columns) - 1)

        top_n = min(10, len(categoria_summary))
        chart = wb.add_chart({"type": "column"})
        chart.add_series(
            {
                "name": "Cajas 6oz",
                "categories": ["Resumen_categoria", 1, 0, top_n, 0],
                "values": ["Resumen_categoria", 1, 2, top_n, 2],
                "fill": {"color": palette[1]},
                "border": {"color": palette[1]},
            }
        )
        chart.set_title({"name": "Top categorias por Cajas 6oz"})
        chart.set_y_axis({"num_format": "#,##0"})
        chart.set_style(10)
        ws.insert_chart("E2", chart, {"x_scale": 1.2, "y_scale": 1.2})

        ws = writer.sheets["Resumen_semanal_categoria"]
        ws.set_column("A:A", 12, fmt_week)
        if weekly_categoria.shape[1] > 1:
            ws.set_column(1, weekly_categoria.shape[1] - 1, 14, fmt_num)
        ws.freeze_panes(1, 0)
        for col, val in enumerate(weekly_categoria.columns):
            ws.write(0, col, val, fmt_header)
        ws.autofilter(0, 0, len(weekly_categoria), len(weekly_categoria.columns) - 1)

        if weekly_categoria.shape[1] > 2:
            weekly_categoria_chart = weekly_categoria.sort_values(
                "Semana", ascending=True
            )
            chart_data_start = len(weekly_categoria) + 2
            weekly_categoria_chart.to_excel(
                writer,
                sheet_name="Resumen_semanal_categoria",
                index=False,
                startrow=chart_data_start,
            )
            for r in range(
                chart_data_start, chart_data_start + len(weekly_categoria_chart) + 1
            ):
                ws.set_row(r, None, None, {"hidden": True})

            chart = wb.add_chart({"type": "column", "subtype": "stacked"})
            for i in range(1, weekly_categoria_chart.shape[1]):
                color = palette[(i - 1) % len(palette)]
                chart.add_series(
                    {
                        "name": ["Resumen_semanal_categoria", chart_data_start, i],
                        "categories": [
                            "Resumen_semanal_categoria",
                            chart_data_start + 1,
                            0,
                            chart_data_start + len(weekly_categoria_chart),
                            0,
                        ],
                        "values": [
                            "Resumen_semanal_categoria",
                            chart_data_start + 1,
                            i,
                            chart_data_start + len(weekly_categoria_chart),
                            i,
                        ],
                        "fill": {"color": color},
                        "border": {"color": color},
                    }
                )
            chart.set_title({"name": "Cajas 6oz por categoria (semanal)"})
            chart.set_y_axis({"num_format": "#,##0"})
            chart.set_style(10)
            ws.insert_chart("E2", chart, {"x_scale": 1.2, "y_scale": 1.2})

        for productor, g in df.groupby("Productor"):
            g = g.copy().sort_values("Fecha correctiva")

            weekly = (
                g.groupby("Semana")[summary_cols]
                .sum()
                .reset_index()
                .sort_values("Semana", ascending=False)
            )

            weekly_class = (
                g.groupby(["Semana", "Clase"])["Cajas 6oz"]
                .sum()
                .reset_index()
                .pivot(index="Semana", columns="Clase", values="Cajas 6oz")
                .fillna(0)
                .reset_index()
                .sort_values("Semana", ascending=False)
            )

            weekly_categoria_g = (
                g.groupby(["Semana", "Categoria"])["Cajas 6oz"]
                .sum()
                .reset_index()
                .pivot(index="Semana", columns="Categoria", values="Cajas 6oz")
                .fillna(0)
                .reset_index()
                .sort_values("Semana", ascending=False)
            )

            weekly_unit = (
                g.groupby(["Semana", "Unidad de medida"])["Cajas 6oz"]
                .sum()
                .reset_index()
                .pivot(index="Semana", columns="Unidad de medida", values="Cajas 6oz")
                .fillna(0)
                .reset_index()
                .sort_values("Semana", ascending=False)
            )

            base = str(productor).strip() or "SIN_NOMBRE"
            for ch in [":", "\\", "/", "?", "*", "[", "]"]:
                base = base.replace(ch, " ")
            name = base[:31]
            existing = set(writer.book.sheetnames)
            if name in existing:
                suffix = 1
                while True:
                    suffix_str = f"_{suffix}"
                    candidate = name[: 31 - len(suffix_str)] + suffix_str
                    if candidate not in existing:
                        name = candidate
                        break
                    suffix += 1

            start = 0
            ws = wb.add_worksheet(name)
            writer.sheets[name] = ws

            ws.write(start, 0, "Resumen semanal", fmt_title)
            start += 2
            weekly.to_excel(writer, sheet_name=name, index=False, startrow=start)

            for col, val in enumerate(weekly.columns):
                ws.write(start, col, val, fmt_header)
            ws.set_column(0, 0, 12, fmt_week)
            ws.set_column(1, 2, 16, fmt_num)
            # Freeze only the first row for easier scrolling through sections
            ws.freeze_panes(1, 0)
            ws.autofilter(start, 0, start + len(weekly), len(weekly.columns) - 1)

            weekly_chart = weekly.sort_values("Semana", ascending=True)
            chart_data_start = start + len(weekly) + 2
            weekly_chart.to_excel(
                writer, sheet_name=name, index=False, startrow=chart_data_start
            )
            for r in range(chart_data_start, chart_data_start + len(weekly_chart) + 1):
                ws.set_row(r, None, None, {"hidden": True})

            chart = wb.add_chart({"type": "line"})
            chart.add_series(
                {
                    "name": "Cajas 6oz",
                    "categories": [
                        name,
                        chart_data_start + 1,
                        0,
                        chart_data_start + len(weekly_chart),
                        0,
                    ],
                    "values": [
                        name,
                        chart_data_start + 1,
                        2,
                        chart_data_start + len(weekly_chart),
                        2,
                    ],
                    "line": {"color": palette[0], "width": 2.25},
                }
            )
            chart.set_title({"name": "Produccion semanal (Cajas 6oz)"})
            chart.set_y_axis({"num_format": "#,##0"})
            chart.set_style(10)
            ws.insert_chart("E2", chart, {"x_scale": 1.1, "y_scale": 1.1})

            start = chart_data_start + len(weekly_chart) + 4
            ws.write(start, 0, "Desglose semanal por clase (Cajas 6oz)", fmt_title)
            start += 2
            weekly_class.to_excel(writer, sheet_name=name, index=False, startrow=start)
            for col, val in enumerate(weekly_class.columns):
                ws.write(start, col, val, fmt_header)
            ws.set_column(0, 0, 12, fmt_week)
            if weekly_class.shape[1] > 1:
                ws.set_column(1, weekly_class.shape[1] - 1, 14, fmt_num)
            ws.autofilter(
                start, 0, start + len(weekly_class), len(weekly_class.columns) - 1
            )

            if weekly_class.shape[1] > 2:
                weekly_class_chart = weekly_class.sort_values("Semana", ascending=True)
                chart_data_start = start + len(weekly_class) + 2
                weekly_class_chart.to_excel(
                    writer, sheet_name=name, index=False, startrow=chart_data_start
                )
                for r in range(
                    chart_data_start, chart_data_start + len(weekly_class_chart) + 1
                ):
                    ws.set_row(r, None, None, {"hidden": True})

                chart = wb.add_chart({"type": "column", "subtype": "stacked"})
                for i in range(1, weekly_class_chart.shape[1]):
                    color = palette[(i - 1) % len(palette)]
                    chart.add_series(
                        {
                            "name": [name, chart_data_start, i],
                            "categories": [
                                name,
                                chart_data_start + 1,
                                0,
                                chart_data_start + len(weekly_class_chart),
                                0,
                            ],
                            "values": [
                                name,
                                chart_data_start + 1,
                                i,
                                chart_data_start + len(weekly_class_chart),
                                i,
                            ],
                            "fill": {"color": color},
                            "border": {"color": color},
                        }
                    )
                chart.set_title({"name": "Cajas 6oz por clase"})
                chart.set_y_axis({"num_format": "#,##0"})
                chart.set_style(10)
                ws.insert_chart(
                    max(start - 2, 1), 4, chart, {"x_scale": 1.1, "y_scale": 1.1}
                )

            if weekly_class.shape[1] > 2:
                start = chart_data_start + len(weekly_class_chart) + 4
            else:
                start = start + len(weekly_class) + 4
            ws.write(start, 0, "Desglose semanal por categoria (Cajas 6oz)", fmt_title)
            start += 2
            weekly_categoria_g.to_excel(
                writer, sheet_name=name, index=False, startrow=start
            )
            for col, val in enumerate(weekly_categoria_g.columns):
                ws.write(start, col, val, fmt_header)
            ws.set_column(0, 0, 12, fmt_week)
            if weekly_categoria_g.shape[1] > 1:
                ws.set_column(1, weekly_categoria_g.shape[1] - 1, 14, fmt_num)
            ws.autofilter(
                start,
                0,
                start + len(weekly_categoria_g),
                len(weekly_categoria_g.columns) - 1,
            )

            if weekly_categoria_g.shape[1] > 2:
                weekly_categoria_chart = weekly_categoria_g.sort_values(
                    "Semana", ascending=True
                )
                chart_data_start = start + len(weekly_categoria_g) + 2
                weekly_categoria_chart.to_excel(
                    writer, sheet_name=name, index=False, startrow=chart_data_start
                )
                for r in range(
                    chart_data_start,
                    chart_data_start + len(weekly_categoria_chart) + 1,
                ):
                    ws.set_row(r, None, None, {"hidden": True})

                chart = wb.add_chart({"type": "column", "subtype": "stacked"})
                for i in range(1, weekly_categoria_chart.shape[1]):
                    color = palette[(i - 1) % len(palette)]
                    chart.add_series(
                        {
                            "name": [name, chart_data_start, i],
                            "categories": [
                                name,
                                chart_data_start + 1,
                                0,
                                chart_data_start + len(weekly_categoria_chart),
                                0,
                            ],
                            "values": [
                                name,
                                chart_data_start + 1,
                                i,
                                chart_data_start + len(weekly_categoria_chart),
                                i,
                            ],
                            "fill": {"color": color},
                            "border": {"color": color},
                        }
                    )
                chart.set_title({"name": "Cajas 6oz por categoria"})
                chart.set_y_axis({"num_format": "#,##0"})
                chart.set_style(10)
                ws.insert_chart(
                    max(start - 2, 1), 4, chart, {"x_scale": 1.1, "y_scale": 1.1}
                )

            if weekly_categoria_g.shape[1] > 2:
                start = chart_data_start + len(weekly_categoria_chart) + 4
            else:
                start = start + len(weekly_categoria_g) + 4
            ws.write(
                start, 0, "Desglose semanal por unidad de medida (Cajas 6oz)", fmt_title
            )
            start += 2
            weekly_unit.to_excel(writer, sheet_name=name, index=False, startrow=start)
            for col, val in enumerate(weekly_unit.columns):
                ws.write(start, col, val, fmt_header)
            ws.set_column(0, 0, 12, fmt_week)
            if weekly_unit.shape[1] > 1:
                ws.set_column(1, weekly_unit.shape[1] - 1, 16, fmt_num)
            ws.autofilter(
                start, 0, start + len(weekly_unit), len(weekly_unit.columns) - 1
            )

            unit_end_row = start + len(weekly_unit)
            if weekly_unit.shape[1] > 2:
                weekly_unit_chart = weekly_unit.sort_values("Semana", ascending=True)
                chart_data_start = start + len(weekly_unit) + 2
                weekly_unit_chart.to_excel(
                    writer, sheet_name=name, index=False, startrow=chart_data_start
                )
                for r in range(
                    chart_data_start, chart_data_start + len(weekly_unit_chart) + 1
                ):
                    ws.set_row(r, None, None, {"hidden": True})

                chart = wb.add_chart({"type": "column", "subtype": "stacked"})
                for i in range(1, weekly_unit_chart.shape[1]):
                    color = palette[(i - 1) % len(palette)]
                    chart.add_series(
                        {
                            "name": [name, chart_data_start, i],
                            "categories": [
                                name,
                                chart_data_start + 1,
                                0,
                                chart_data_start + len(weekly_unit_chart),
                                0,
                            ],
                            "values": [
                                name,
                                chart_data_start + 1,
                                i,
                                chart_data_start + len(weekly_unit_chart),
                                i,
                            ],
                            "fill": {"color": color},
                            "border": {"color": color},
                        }
                    )
                chart.set_title({"name": "Cajas 6oz por unidad"})
                chart.set_y_axis({"num_format": "#,##0"})
                chart.set_style(10)
                ws.insert_chart(
                    max(start - 2, 1), 4, chart, {"x_scale": 1.1, "y_scale": 1.1}
                )
                unit_end_row = chart_data_start + len(weekly_unit_chart)

            start = unit_end_row + 4
            ws.write(
                start,
                0,
                "Detalle diario ultimas 3 semanas (secciones por semana)",
                fmt_title,
            )
            start += 2

            max_fecha = g["Fecha correctiva"].max()
            cutoff = max_fecha - pd.Timedelta(days=21)
            daily_last3w = g[g["Fecha correctiva"] >= cutoff].copy()
            daily_last3w["Fecha"] = daily_last3w["Fecha correctiva"].dt.date

            # Reuse ISO week label for visual sections by week
            daily_last3w["Semana"] = make_week_label(daily_last3w["Fecha correctiva"])
            semanas = (
                daily_last3w["Semana"]
                .dropna()
                .drop_duplicates()
                .sort_values(ascending=False)
            )
            semanas = list(semanas[:3])

            ws.set_column(0, 0, 12)
            ws.set_column(1, 2, 18)
            ws.set_column(3, 4, 16, fmt_num)

            for semana in semanas:
                ws.write(start, 0, f"Semana {semana}", fmt_title)
                start += 1

                daily_week = daily_last3w[daily_last3w["Semana"] == semana]
                daily_detail = (
                    daily_week.groupby(["Fecha", "Unidad de medida", "Clase"])[
                        ["Entradas", "Cajas 6oz"]
                    ]
                    .sum()
                    .reset_index()
                    .sort_values("Fecha", ascending=False)
                )

                daily_detail.to_excel(
                    writer, sheet_name=name, index=False, startrow=start
                )
                for col, val in enumerate(daily_detail.columns):
                    ws.write(start, col, val, fmt_header)
                ws.autofilter(
                    start, 0, start + len(daily_detail), len(daily_detail.columns) - 1
                )

                start = start + len(daily_detail) + 3

    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
