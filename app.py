import io
import json
import re

import pandas as pd
import numpy as np
import streamlit as st
import matplotlib.pyplot as plt
import matplotlib.colors as mcolors
from matplotlib.cm import ScalarMappable
from matplotlib.patches import Polygon as MplPolygon
from matplotlib.ticker import FuncFormatter

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


st.set_page_config(
    page_title="TÜBİTAK 2209-A Destek Analizi",
    page_icon="📊",
    layout="wide",
)

YEAR_RE = re.compile(r"^(19|20)\d{2}$")
GEO_NAME_FIX = {"Afyonkarahisar": "Afyon"}

MANUAL_OVERRIDES = {
    "NİŞANTAŞI Ü": "İSTANBUL NİŞANTAŞI ÜNİVERSİTESİ",
    "BEYKENT Ü": "İSTANBUL BEYKENT ÜNİVERSİTESİ",
}


def normalize(name):
    if not isinstance(name, str):
        return ""
    n = name.upper()
    n = (
        n.replace("Ü", "U")
        .replace("Ö", "O")
        .replace("Ş", "S")
        .replace("Ç", "C")
        .replace("Ğ", "G")
        .replace("İ", "I")
    )
    n = n.replace("ÜNİVERSİTESİ", "").replace("UNIVERSITESI", "")
    n = re.sub(r"\bU\b", "", n)
    n = re.sub(r"[^A-Z0-9 ]", "", n)
    n = re.sub(r"\s+", " ", n).strip()
    return n


def load_destek(file, n_years=5):
    raw = pd.read_excel(file, header=0)

    if raw.shape[1] < 3:
        raise ValueError("2209-A dosyasında en az Üniversite, Şehir ve yıl sütunları bulunmalı.")

    cols = list(raw.columns)
    uni_col, sehir_col = cols[0], cols[1]

    year_cols = []
    for c in cols[2:]:
        cs = str(c).strip()
        cs_num = cs.replace(".0", "")
        if YEAR_RE.match(cs_num):
            year_cols.append((int(cs_num), c))

    year_cols.sort(key=lambda x: x[0])

    if not year_cols:
        raise ValueError("2209-A dosyasında 4 haneli yıl sütunu bulunamadı.")

    year_cols = year_cols[-n_years:]
    used_years = [y for y, _ in year_cols]

    out = raw[[uni_col, sehir_col]].copy()
    out.columns = ["universite", "sehir"]

    for y, c in year_cols:
        out[str(y)] = pd.to_numeric(raw[c], errors="coerce").fillna(0)

    out = out[out["universite"].notna()].reset_index(drop=True)
    return out, used_years


def load_ogrenci(file):
    # Streamlit UploadedFile için dosya konumuna ihtiyaç yoktur.
    # Dosyanın uzantısına göre xlrd/openpyxl seçilir.
    name = getattr(file, "name", "")
    ext = str(name).lower().rsplit(".", 1)[-1] if "." in name else "xlsx"
    engine = "xlrd" if ext == "xls" else "openpyxl"

    raw = pd.read_excel(file, header=None, engine=engine)

    header_row = None
    uni_col = onlisans_col = lisans_col = None

    search_rows = min(15, len(raw))
    for r in range(search_rows):
        for c, v in enumerate(raw.iloc[r, :]):
            if isinstance(v, str):
                vs = v.strip()
                if vs == "Üniversite Adı":
                    header_row, uni_col = r, c
                if vs == "Okuyan Önlisans":
                    onlisans_col = c
                if vs == "Okuyan Lisans":
                    lisans_col = c

        if header_row is not None and onlisans_col is not None and lisans_col is not None:
            break

    if header_row is None or onlisans_col is None or lisans_col is None:
        raise ValueError(
            "Öğrenci dosyasında 'Üniversite Adı', 'Okuyan Önlisans' ve/veya "
            "'Okuyan Lisans' başlığı bulunamadı."
        )

    subheader_row = header_row + 1
    sub_vals = raw.iloc[subheader_row, onlisans_col:onlisans_col + 3].tolist()

    if [str(x).strip().upper() for x in sub_vals] == ["E", "K", "T"]:
        onlisans_t_col = onlisans_col + 2
        lisans_t_col = lisans_col + 2
        data_start = subheader_row + 1
    else:
        onlisans_t_col = onlisans_col
        lisans_t_col = lisans_col
        data_start = header_row + 1

    data = raw.iloc[data_start:, [uni_col, onlisans_t_col, lisans_t_col]].copy()
    data.columns = ["univ", "onlisans_t", "lisans_t"]

    data = data[
        data["univ"].notna()
        & (data["univ"].astype(str).str.strip() != "")
    ]

    data["onlisans_t"] = pd.to_numeric(data["onlisans_t"], errors="coerce").fillna(0)
    data["lisans_t"] = pd.to_numeric(data["lisans_t"], errors="coerce").fillna(0)
    data["genel_toplam_t"] = data["onlisans_t"] + data["lisans_t"]

    ogrenci = data.groupby("univ", as_index=False)["genel_toplam_t"].sum()
    return ogrenci


def merge_data(destek, ogrenci, used_years):
    destek = destek.copy()
    ogrenci = ogrenci.copy()

    destek["key"] = destek["universite"].apply(normalize)
    ogrenci["key"] = ogrenci["univ"].apply(normalize)

    merged = destek.merge(
        ogrenci[["univ", "genel_toplam_t", "key"]],
        on="key",
        how="left",
    )

    unmatched = merged[merged["genel_toplam_t"].isna()].index

    for idx in unmatched:
        uni_upper = str(merged.loc[idx, "universite"]).strip().upper()
        full = MANUAL_OVERRIDES.get(uni_upper)
        if full:
            m = ogrenci[ogrenci["univ"] == full]
            if len(m):
                merged.loc[idx, "genel_toplam_t"] = m["genel_toplam_t"].values[0]

    merged["ogrenci_sayisi"] = merged["genel_toplam_t"]

    year_str_cols = [str(y) for y in used_years]
    merged["toplam"] = merged[year_str_cols].sum(axis=1)

    merged["normalize_1000"] = np.where(
        merged["ogrenci_sayisi"].fillna(0) > 0,
        merged["toplam"] / merged["ogrenci_sayisi"] * 1000,
        np.nan,
    )

    return merged.sort_values("toplam", ascending=False).reset_index(drop=True)


def iter_polygon_rings(geometry):
    gtype = geometry["type"]
    coords = geometry["coordinates"]

    if gtype == "Polygon":
        polygons = [coords]
    elif gtype == "MultiPolygon":
        polygons = coords
    else:
        return

    for poly in polygons:
        if poly:
            yield poly[0]


def build_map(merged, geo_file, used_years):
    geo_file.seek(0)
    geo = json.load(geo_file)

    il = merged.groupby("sehir", as_index=False)["toplam"].sum()
    il["sehir_geo"] = il["sehir"].replace(GEO_NAME_FIX)
    totals_by_name = dict(zip(il["sehir_geo"], il["toplam"]))

    vmax = max(list(totals_by_name.values()) + [1])
    cmap = plt.cm.YlOrRd
    norm = mcolors.Normalize(vmin=0, vmax=vmax)

    # Etiketlenecek iller: en yüksek destekli ilk 15 il
    top_labels = set(
        il.sort_values("toplam", ascending=False).head(15)["sehir_geo"].tolist()
    )

    fig, ax = plt.subplots(figsize=(12, 6.5))
    all_x, all_y = [], []

    for feat in geo["features"]:
        name = feat["properties"].get("name", "")
        value = totals_by_name.get(name, 0)
        face_color = cmap(norm(value)) if name in totals_by_name else "#eeeeee"

        ring_points_for_label = []
        for ring in iter_polygon_rings(feat["geometry"]):
            xs = [pt[0] for pt in ring]
            ys = [pt[1] for pt in ring]

            all_x.extend(xs)
            all_y.extend(ys)
            ring_points_for_label.append((xs, ys))

            patch = MplPolygon(
                list(zip(xs, ys)),
                closed=True,
                facecolor=face_color,
                edgecolor="white",
                linewidth=0.7,
            )
            ax.add_patch(patch)

        if name in top_labels and ring_points_for_label:
            # En büyük halkanın merkez noktasına il adı + değer etiketi
            xs, ys = max(ring_points_for_label, key=lambda r: len(r[0]))
            cx, cy = sum(xs) / len(xs), sum(ys) / len(ys)
            ax.annotate(
                f"{name}\n{int(value):,}",
                (cx, cy),
                fontsize=6.8,
                fontweight="bold",
                color="#1a1a1a",
                ha="center",
                va="center",
                bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.7),
            )

    if all_x and all_y:
        ax.set_xlim(min(all_x), max(all_x))
        ax.set_ylim(min(all_y), max(all_y))

    ax.set_aspect("equal")
    ax.axis("off")

    sm = ScalarMappable(cmap=cmap, norm=norm)
    sm._A = []
    cbar = fig.colorbar(sm, ax=ax, fraction=0.032, pad=0.02)
    cbar.set_label(
        f"Toplam Destek Sayısı ({used_years[0]}-{used_years[-1]})",
        fontsize=9,
    )
    cbar.ax.tick_params(labelsize=8)

    ax.set_title(
        f"İllere Göre TÜBİTAK 2209-A Destek Sayısı "
        f"({used_years[0]}-{used_years[-1]})",
        fontsize=14,
        fontweight="bold",
        color="#1F4E78",
        pad=14,
    )
    fig.patch.set_facecolor("white")

    plt.tight_layout()
    return fig, il


def make_bar_chart(df, category_col, value_col, title, x_title, value_fmt="{:,.0f}", cmap_name="Blues"):
    """Renk geçişli, veri etiketli, alt bilgi çubuklu güzelleştirilmiş yatay bar grafiği."""
    chart_df = df.iloc[::-1].reset_index(drop=True)
    n = len(chart_df)
    fig, ax = plt.subplots(figsize=(10, max(4.5, 0.45 * n + 1.2)))

    values = chart_df[value_col].astype(float).values
    vmax = values.max() if len(values) else 1
    cmap = plt.get_cmap(cmap_name)
    colors = [cmap(0.35 + 0.6 * (v / vmax if vmax else 0)) for v in values]

    bars = ax.barh(chart_df[category_col], values, color=colors, edgecolor="white", linewidth=0.6, height=0.68)

    for bar, v in zip(bars, values):
        ax.text(
            bar.get_width() + vmax * 0.012,
            bar.get_y() + bar.get_height() / 2,
            value_fmt.format(v),
            va="center",
            ha="left",
            fontsize=9,
            color="#333333",
            fontweight="medium",
        )

    ax.set_xlim(0, vmax * 1.14 if vmax else 1)
    ax.set_xlabel(x_title, fontsize=10, color="#444444")
    ax.set_title(title, fontsize=13, fontweight="bold", color="#1F4E78", pad=12)
    ax.grid(axis="x", alpha=0.2, linestyle="--")
    ax.set_axisbelow(True)
    ax.tick_params(axis="y", labelsize=9.5)
    ax.tick_params(axis="x", labelsize=8.5)
    for spine in ["top", "right", "left"]:
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#cccccc")
    ax.xaxis.set_major_formatter(FuncFormatter(lambda x, _: f"{x:,.0f}"))
    fig.patch.set_facecolor("white")

    plt.tight_layout()
    return fig


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(name="Arial", bold=True, size=15, color="1F4E78")
SUBTITLE_FONT = Font(name="Arial", italic=True, size=9.5, color="808080")
NORMAL_FONT = Font(name="Arial", size=10)
RANK_FONT = Font(name="Arial", bold=True, size=10, color="1F4E78")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ALT_FILL = PatternFill("solid", fgColor="F2F6FA")
GOLD_FILL = PatternFill("solid", fgColor="FFF2CC")


def _style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 30


def _style_body_row(ws, row, ncols, zebra=True):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = NORMAL_FONT
        cell.border = BORDER
        if zebra and row % 2 == 0:
            cell.fill = ALT_FILL


def _autosize(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _add_top15_bar_chart(ws, anchor, min_col, min_row, max_row, cat_col, title, x_title, color="1F4E78", num_fmt="#,##0"):
    chart = BarChart()
    chart.type = "bar"
    chart.style = 11
    chart.title = title
    chart.y_axis.title = None
    chart.x_axis.title = x_title
    chart.height = 14
    chart.width = 22
    chart.legend = None
    chart.gapWidth = 45

    data = Reference(ws, min_col=min_col, min_row=min_row - 1, max_row=max_row)
    cats = Reference(ws, min_col=cat_col, min_row=min_row, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)

    series = chart.series[0]
    series.graphicalProperties.solidFill = color
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showLegendKey = False
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    series.dLbls.showPercent = False
    series.dLbls.showBubbleSize = False
    series.dLbls.numFmt = num_fmt

    ws.add_chart(chart, anchor)


def create_excel(merged, used_years, il_totals, map_fig):
    # Raporu indirilebilir Excel'e dönüştürmek için geçici PNG oluşturuyoruz.
    import tempfile
    import os

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
        map_png = tmp.name

    map_fig.savefig(map_png, dpi=200, bbox_inches="tight", facecolor="white")

    try:
        n_years = len(used_years)
        wb = Workbook()

        # ==================== Ham_Veri ====================
        ws = wb.active
        ws.title = "Ham_Veri"

        headers = (
            ["Üniversite", "Şehir"]
            + [str(y) for y in used_years]
            + [
                "Toplam (Formül)",
                "Öğrenci Sayısı (Önlisans+Lisans)",
                "Normalize (/1000 Öğrenci)",
            ]
        )
        for j, h in enumerate(headers, 1):
            ws.cell(1, j, h)
        _style_header(ws, 1, len(headers))

        year_start_col = 3
        year_end_col = 2 + n_years
        toplam_col = year_end_col + 1
        ogrenci_col = toplam_col + 1
        normalize_col = ogrenci_col + 1

        for i, row in merged.iterrows():
            r = i + 2
            ws.cell(r, 1, row["universite"])
            ws.cell(r, 2, row["sehir"])
            for k, y in enumerate(used_years):
                ws.cell(r, 3 + k, float(row[str(y)]))

            yr_range = f"{get_column_letter(year_start_col)}{r}:{get_column_letter(year_end_col)}{r}"
            ws.cell(r, toplam_col, f"=SUM({yr_range})")

            ogr_val = row["ogrenci_sayisi"]
            if not pd.isna(ogr_val):
                ws.cell(r, ogrenci_col, float(ogr_val))

            ogr_cell = f"{get_column_letter(ogrenci_col)}{r}"
            tot_cell = f"{get_column_letter(toplam_col)}{r}"
            ws.cell(r, normalize_col, f'=IF(OR({ogr_cell}="",{ogr_cell}=0),"",{tot_cell}/{ogr_cell}*1000)')

            _style_body_row(ws, r, len(headers))

        last_row = len(merged) + 1
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last_row}"

        widths = [42, 14] + [9] * n_years + [16, 24, 22]
        _autosize(ws, widths)

        for r in range(2, last_row + 1):
            for c in range(3, year_end_col + 1):
                ws.cell(r, c).number_format = "#,##0"
            ws.cell(r, toplam_col).number_format = "#,##0"
            ws.cell(r, ogrenci_col).number_format = "#,##0"
            ws.cell(r, normalize_col).number_format = "0.00"

        # Toplam sütununa görsel veri çubuğu
        ws.conditional_formatting.add(
            f"{get_column_letter(toplam_col)}2:{get_column_letter(toplam_col)}{last_row}",
            DataBarRule(start_type="min", end_type="max", color="638EC6"),
        )

        # ==================== Üni_Top15_Toplam ====================
        ws2 = wb.create_sheet("Üni_Top15_Toplam")
        ws2["A1"] = f"Son {n_years} Yılın Toplam Destek Sayısına Göre İlk 15 Üniversite ({used_years[0]}-{used_years[-1]})"
        ws2["A1"].font = TITLE_FONT
        ws2.merge_cells("A1:D1")
        ws2["A2"] = "Sıralama, seçilen yıl aralığındaki toplam TÜBİTAK 2209-A destek sayısına göre yapılmıştır."
        ws2["A2"].font = SUBTITLE_FONT
        ws2.merge_cells("A2:D2")

        hdr_row = 4
        for j, h in enumerate(["Sıra", "Üniversite", "Toplam Destek Sayısı", "Toplam İçindeki Pay"], 1):
            ws2.cell(hdr_row, j, h)
        _style_header(ws2, hdr_row, 4)

        top15 = merged.nlargest(15, "toplam")[["universite", "toplam"]].reset_index(drop=True)
        grand_total = merged["toplam"].sum()
        for i, row in top15.iterrows():
            r = hdr_row + 1 + i
            ws2.cell(r, 1, i + 1)
            ws2.cell(r, 2, row["universite"])
            ws2.cell(r, 3, float(row["toplam"]))
            ws2.cell(r, 4, float(row["toplam"]) / grand_total if grand_total else 0)
            ws2.cell(r, 3).number_format = "#,##0"
            ws2.cell(r, 4).number_format = "0.0%"
            _style_body_row(ws2, r, 4)
            ws2.cell(r, 1).font = RANK_FONT
            if i < 3:
                for c in range(1, 5):
                    ws2.cell(r, c).fill = GOLD_FILL

        last_r = hdr_row + len(top15)
        _autosize(ws2, [8, 42, 20, 18])
        ws2.conditional_formatting.add(
            f"C{hdr_row + 1}:C{last_r}",
            DataBarRule(start_type="min", end_type="max", color="1F4E78"),
        )
        _add_top15_bar_chart(
            ws2, "F4", min_col=3, min_row=hdr_row + 1, max_row=last_r, cat_col=2,
            title="Toplam Destek Sayısı - İlk 15 Üniversite", x_title="Toplam Destek Sayısı",
            color="1F4E78",
        )

        # ==================== Üni_Top15_Normalize ====================
        ws3 = wb.create_sheet("Üni_Top15_Normalize")
        ws3["A1"] = "Bin Öğrenciye Düşen (Normalize) Destek Sayısına Göre İlk 15 Üniversite"
        ws3["A1"].font = TITLE_FONT
        ws3.merge_cells("A1:D1")
        ws3["A2"] = "Öğrenci sayısı = Önlisans + Lisans öğrenci toplamı. Küçük üniversiteler bu sıralamada öne çıkabilir."
        ws3["A2"].font = SUBTITLE_FONT
        ws3.merge_cells("A2:D2")

        hdr_row = 4
        for j, h in enumerate(["Sıra", "Üniversite", "Toplam Destek", "Bin Öğrenciye Düşen Destek"], 1):
            ws3.cell(hdr_row, j, h)
        _style_header(ws3, hdr_row, 4)

        norm15 = (
            merged.dropna(subset=["normalize_1000"])
            .nlargest(15, "normalize_1000")
            .reset_index(drop=True)
        )
        for i, row in norm15.iterrows():
            r = hdr_row + 1 + i
            ws3.cell(r, 1, i + 1)
            ws3.cell(r, 2, row["universite"])
            ws3.cell(r, 3, float(row["toplam"]))
            ws3.cell(r, 4, float(row["normalize_1000"]))
            ws3.cell(r, 3).number_format = "#,##0"
            ws3.cell(r, 4).number_format = "0.00"
            _style_body_row(ws3, r, 4)
            ws3.cell(r, 1).font = RANK_FONT
            if i < 3:
                for c in range(1, 5):
                    ws3.cell(r, c).fill = GOLD_FILL

        last_r = hdr_row + len(norm15)
        _autosize(ws3, [8, 42, 16, 24])
        ws3.conditional_formatting.add(
            f"D{hdr_row + 1}:D{last_r}",
            DataBarRule(start_type="min", end_type="max", color="2E7D32"),
        )
        _add_top15_bar_chart(
            ws3, "F4", min_col=4, min_row=hdr_row + 1, max_row=last_r, cat_col=2,
            title="Bin Öğrenciye Düşen Destek - İlk 15 Üniversite", x_title="Bin Öğrenciye Düşen Destek",
            color="2E7D32", num_fmt="0.00",
        )

        # ==================== İl_Listesi ====================
        ws4 = wb.create_sheet("İl_Listesi")
        ws4["A1"] = f"Tüm İllerin Toplam Destek Sayısı ({used_years[0]}-{used_years[-1]})"
        ws4["A1"].font = TITLE_FONT
        ws4.merge_cells("A1:B1")
        hdr_row = 3
        for j, h in enumerate(["İl", "Toplam Destek"], 1):
            ws4.cell(hdr_row, j, h)
        _style_header(ws4, hdr_row, 2)

        il_sorted = il_totals.sort_values("toplam", ascending=False).reset_index(drop=True)
        for i, row in il_sorted.iterrows():
            r = hdr_row + 1 + i
            ws4.cell(r, 1, row["sehir"])
            ws4.cell(r, 2, float(row["toplam"]))
            ws4.cell(r, 2).number_format = "#,##0"
            _style_body_row(ws4, r, 2)

        last_r = hdr_row + len(il_sorted)
        _autosize(ws4, [24, 18])
        ws4.conditional_formatting.add(
            f"B{hdr_row + 1}:B{last_r}",
            DataBarRule(start_type="min", end_type="max", color="C55A11"),
        )
        ws4.auto_filter.ref = f"A{hdr_row}:B{last_r}"

        # ==================== İl_Top15 ====================
        ws5 = wb.create_sheet("İl_Top15")
        ws5["A1"] = f"Toplam Destek Sayısına Göre İlk 15 İl ({used_years[0]}-{used_years[-1]})"
        ws5["A1"].font = TITLE_FONT
        ws5.merge_cells("A1:C1")
        hdr_row = 3
        for j, h in enumerate(["Sıra", "İl", "Toplam Destek Sayısı"], 1):
            ws5.cell(hdr_row, j, h)
        _style_header(ws5, hdr_row, 3)

        il15 = il_totals.nlargest(15, "toplam").reset_index(drop=True)
        for i, row in il15.iterrows():
            r = hdr_row + 1 + i
            ws5.cell(r, 1, i + 1)
            ws5.cell(r, 2, row["sehir"])
            ws5.cell(r, 3, float(row["toplam"]))
            ws5.cell(r, 3).number_format = "#,##0"
            _style_body_row(ws5, r, 3)
            ws5.cell(r, 1).font = RANK_FONT
            if i < 3:
                for c in range(1, 4):
                    ws5.cell(r, c).fill = GOLD_FILL

        last_r = hdr_row + len(il15)
        _autosize(ws5, [8, 24, 20])
        ws5.conditional_formatting.add(
            f"C{hdr_row + 1}:C{last_r}",
            DataBarRule(start_type="min", end_type="max", color="C55A11"),
        )
        _add_top15_bar_chart(
            ws5, "E3", min_col=3, min_row=hdr_row + 1, max_row=last_r, cat_col=2,
            title="Toplam Destek Sayısı - İlk 15 İl", x_title="Toplam Destek Sayısı",
            color="C55A11",
        )

        # ==================== Türkiye_Haritası ====================
        ws6 = wb.create_sheet("Türkiye_Haritası")
        ws6["A1"] = f"İllere Göre Destek Yoğunluk Haritası ({used_years[0]}-{used_years[-1]})"
        ws6["A1"].font = TITLE_FONT
        img = XLImage(map_png)
        img.width = 1000
        img.height = 545
        ws6.add_image(img, "A3")
        ws6["A40"] = "Not: Bu harita, uygulama her çalıştırıldığında güncel veriyle yeniden üretilir."
        ws6["A40"].font = SUBTITLE_FONT

        # ==================== Rehber ====================
        ws7 = wb.create_sheet("Rehber", 0)
        ws7["A1"] = "TÜBİTAK 2209-A Destek Analizi"
        ws7["A1"].font = Font(name="Arial", bold=True, size=17, color="1F4E78")

        guide = [
            f"Bu rapor {used_years[0]}-{used_years[-1]} yıllarını kapsayan son {n_years} yıllık veriyle otomatik oluşturulmuştur.",
            "",
            "Sekmeler:",
            "  • Ham_Veri: Üniversite bazında yıllık destek, öğrenci sayısı ve formülle hesaplanan normalize destek.",
            "    (Toplam sütununa veri çubuğu eklenmiştir; filtre/dondurulmuş satır aktiftir.)",
            "  • Üni_Top15_Toplam: Toplam desteğe göre ilk 15 üniversite + bar grafik + toplam içindeki pay (%).",
            "  • Üni_Top15_Normalize: Bin öğrenciye düşen desteğe göre ilk 15 üniversite + bar grafik.",
            "  • İl_Listesi: Tüm illerin toplam destek sayısı (filtre aktif, veri çubuklu).",
            "  • İl_Top15: İllere göre ilk 15 il + bar grafik.",
            "  • Türkiye_Haritası: İllere göre destek yoğunluk haritası (ilk 15 il etiketlenmiştir).",
            "",
            "İlk üç sıradaki üniversite/il satırları altın renkle vurgulanmıştır.",
            "Tüm Top-15 sayfalarındaki bar grafikler, sayfa içindeki tablo verisinden üretilmiştir; ",
            "veriyi değiştirirseniz raporu yeniden indirmeniz yeterlidir.",
        ]
        for i, line in enumerate(guide, 3):
            ws7.cell(i, 1, line).font = NORMAL_FONT
        ws7.column_dimensions["A"].width = 110

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output.getvalue()

    finally:
        try:
            os.remove(map_png)
        except OSError:
            pass


# ---------------------- UI ----------------------

st.title("📊 TÜBİTAK 2209-A Destek Analizi")
st.caption(
    "2209-A destek verilerini üniversite ve il bazında analiz eder, "
    "öğrenci sayısına göre normalize eder ve Excel raporu oluşturur."
)

with st.sidebar:
    st.header("Dosyalar")

    destek_file = st.file_uploader(
        "2209-A destek Excel dosyası",
        type=["xlsx", "xls"],
        help="İlk sütun Üniversite, ikinci sütun Şehir; sonraki sütunlarda yıllar bulunmalı.",
    )

    ogrenci_file = st.file_uploader(
        "Öğrenci sayıları dosyası",
        type=["xlsx", "xls"],
        help="YÖK öğrenci sayıları raporu.",
    )

    geo_file = st.file_uploader(
        "Türkiye il sınırları GeoJSON",
        type=["geojson", "json"],
        help="tr_iller.geojson dosyasını yükleyebilirsiniz.",
    )

    n_years = st.number_input(
        "Analiz edilecek son yıl sayısı",
        min_value=1,
        max_value=20,
        value=5,
        step=1,
    )

    run = st.button("🚀 Analizi Başlat", type="primary", use_container_width=True)

if not run:
    st.info("Sol menüden gerekli dosyaları yükleyip **Analizi Başlat** butonuna basın.")
    st.markdown(
        """
        ### Beklenen dosyalar

        1. **2209-A destek Excel'i**
        - Üniversite
        - Şehir
        - 2022, 2023, 2024, 2025 gibi yıllık destek sütunları

        2. **Öğrenci sayıları Excel/XLS'i**
        - `Üniversite Adı`
        - `Okuyan Önlisans`
        - `Okuyan Lisans`

        3. **Türkiye il sınırları GeoJSON**
        - Harita oluşturmak için kullanılır.
        """
    )
    st.stop()

if not destek_file or not ogrenci_file or not geo_file:
    st.error("Lütfen üç dosyayı da yükleyin: 2209-A, öğrenci sayıları ve GeoJSON.")
    st.stop()

try:
    with st.spinner("Veriler okunuyor ve analiz ediliyor..."):
        destek, used_years = load_destek(desk := destek_file, int(n_years))
        ogrenci = load_ogrenci(ogrenci_file)
        merged = merge_data(destek, ogrenci, used_years)
        map_fig, il_totals = build_map(merged, geo_file, used_years)

    st.success(
        f"Analiz tamamlandı. Kullanılan yıllar: "
        f"{used_years[0]}–{used_years[-1]}"
    )

    # KPI
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.metric("Üniversite Sayısı", f"{len(merged):,}")

    with col2:
        st.metric("Toplam Destek", f"{merged['toplam'].sum():,.0f}")

    with col3:
        st.metric("İl Sayısı", f"{merged['sehir'].nunique():,}")

    with col4:
        matched = merged["ogrenci_sayisi"].notna().sum()
        st.metric("Öğrenci Verisi Eşleşen", f"{matched:,} / {len(merged):,}")

    st.divider()

    # Üniversite toplam
    st.header("🏫 Üniversiteler")

    top15_total = (
        merged.nlargest(15, "toplam")
        [["universite", "sehir", "toplam"]]
        .reset_index(drop=True)
    )
    top15_total.insert(0, "Sıra", range(1, len(top15_total) + 1))
    top15_total["Pay"] = top15_total["toplam"] / merged["toplam"].sum()

    st.subheader("🥇 Toplam desteğe göre ilk 15 üniversite")
    st.dataframe(
        top15_total.rename(
            columns={
                "universite": "Üniversite",
                "sehir": "Şehir",
                "toplam": "Toplam Destek",
            }
        ),
        use_container_width=True,
        hide_index=True,
        column_config={
            "Sıra": st.column_config.NumberColumn("Sıra", width="small"),
            "Toplam Destek": st.column_config.ProgressColumn(
                "Toplam Destek",
                format="%d",
                min_value=0,
                max_value=float(top15_total["toplam"].max()),
            ),
            "Pay": st.column_config.NumberColumn("Toplam İçindeki Pay", format="%.1f%%"),
        },
    )

    st.pyplot(
        make_bar_chart(
            top15_total,
            "universite",
            "toplam",
            "Toplam Destek Sayısı - İlk 15 Üniversite",
            "Toplam Destek Sayısı",
            cmap_name="Blues",
        ),
        use_container_width=True,
    )

    # Normalize
    st.subheader("🎯 Bin öğrenciye düşen desteğe göre ilk 15 üniversite")
    st.caption("Öğrenci sayısı = Önlisans + Lisans toplamı. Küçük üniversiteler bu sıralamada öne çıkabilir.")

    top15_norm = (
        merged.dropna(subset=["normalize_1000"])
        .nlargest(15, "normalize_1000")
        [["universite", "sehir", "toplam", "normalize_1000"]]
        .reset_index(drop=True)
    )
    top15_norm.insert(0, "Sıra", range(1, len(top15_norm) + 1))

    st.dataframe(
        top15_norm.rename(
            columns={
                "universite": "Üniversite",
                "sehir": "Şehir",
                "toplam": "Toplam Destek",
                "normalize_1000": "Bin Öğrenciye Düşen Destek",
            }
        ),
        use_container_width=True,
        hide_index=True,
        column_config={
            "Sıra": st.column_config.NumberColumn("Sıra", width="small"),
            "Toplam Destek": st.column_config.NumberColumn("Toplam Destek", format="%d"),
            "Bin Öğrenciye Düşen Destek": st.column_config.ProgressColumn(
                "Bin Öğrenciye Düşen Destek",
                format="%.2f",
                min_value=0,
                max_value=float(top15_norm["normalize_1000"].max()),
            ),
        },
    )

    st.pyplot(
        make_bar_chart(
            top15_norm,
            "universite",
            "normalize_1000",
            "Bin Öğrenciye Düşen Destek - İlk 15 Üniversite",
            "Bin Öğrenciye Düşen Destek",
            value_fmt="{:,.2f}",
            cmap_name="Greens",
        ),
        use_container_width=True,
    )

    # İller
    st.header("📍 İller")

    top15_il = il_totals.nlargest(15, "toplam").reset_index(drop=True)
    top15_il.insert(0, "Sıra", range(1, len(top15_il) + 1))
    top15_il["Pay"] = top15_il["toplam"] / il_totals["toplam"].sum()

    st.subheader("🏙️ Toplam desteğe göre ilk 15 il")
    st.dataframe(
        top15_il.rename(
            columns={
                "sehir": "İl",
                "toplam": "Toplam Destek",
            }
        ),
        use_container_width=True,
        hide_index=True,
        column_config={
            "Sıra": st.column_config.NumberColumn("Sıra", width="small"),
            "Toplam Destek": st.column_config.ProgressColumn(
                "Toplam Destek",
                format="%d",
                min_value=0,
                max_value=float(top15_il["toplam"].max()),
            ),
            "Pay": st.column_config.NumberColumn("Toplam İçindeki Pay", format="%.1f%%"),
        },
    )

    st.pyplot(
        make_bar_chart(
            top15_il,
            "sehir",
            "toplam",
            "Toplam Destek Sayısı - İlk 15 İl",
            "Toplam Destek Sayısı",
            cmap_name="Oranges",
        ),
        use_container_width=True,
    )

    st.subheader("🗺️ Türkiye destek yoğunluk haritası")
    st.caption("En yüksek destekli ilk 15 il, harita üzerinde adı ve destek sayısıyla etiketlenmiştir.")
    st.pyplot(map_fig, use_container_width=True)

    # Ham veri
    with st.expander("🔎 Ham analiz verisini görüntüle"):
        display_df = merged[
            ["universite", "sehir"]
            + [str(y) for y in used_years]
            + ["toplam", "ogrenci_sayisi", "normalize_1000"]
        ].copy()

        display_df.columns = (
            ["Üniversite", "Şehir"]
            + [str(y) for y in used_years]
            + [
                "Toplam Destek",
                "Öğrenci Sayısı",
                "Bin Öğrenciye Düşen Destek",
            ]
        )

        col_cfg = {
            "Toplam Destek": st.column_config.NumberColumn("Toplam Destek", format="%d"),
            "Öğrenci Sayısı": st.column_config.NumberColumn("Öğrenci Sayısı", format="%d"),
            "Bin Öğrenciye Düşen Destek": st.column_config.NumberColumn(
                "Bin Öğrenciye Düşen Destek", format="%.2f"
            ),
        }
        for y in used_years:
            col_cfg[str(y)] = st.column_config.NumberColumn(str(y), format="%d")

        st.dataframe(
            display_df,
            use_container_width=True,
            hide_index=True,
            column_config=col_cfg,
        )

    # Excel export
    st.divider()
    st.header("📥 Excel Raporu")

    with st.spinner("Excel raporu hazırlanıyor..."):
        excel_bytes = create_excel(
            merged,
            used_years,
            il_totals,
            map_fig,
        )

    st.download_button(
        "📥 Excel Raporunu İndir",
        data=excel_bytes,
        file_name=f"TUBITAK_2209A_Analiz_Raporu_{used_years[0]}_{used_years[-1]}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

except Exception as e:
    st.error(f"Analiz sırasında hata oluştu: {e}")
    st.exception(e)
