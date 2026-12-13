"""Refresh the bundled map from a local input directory (Python + pyshp, xlrd, openpyxl).

Inputs (rename the annual files to YEAR.xls or YEAR.xlsx):
geo.zip   https://naturalearth.s3.amazonaws.com/50m_cultural/ne_50m_admin_0_countries.zip
1995_2020.csv  https://github.com/sergiopedrazaj/Index-of-Economic-Freedom-1995-2020
2021–23   https://indexdotnet.azurewebsites.net/index/download (annual data)
2024–26   https://static.heritage.org/index/data/YEAR/YEAR_indexofeconomicfreedom_data.xlsx
"""
import csv
import json
import math
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import openpyxl
import shapefile
import xlrd

ALIASES = {
    "Bahamas":"BHS", "Brunei Darussalam":"BRN", "Burma":"MMR", "Cabo Verde":"CPV",
    "China":"CHN", "Congo, Democratic Republic of the Congo":"COD",
    "Democratic Republic of Congo":"COD", "Congo, Republic of":"COG", "Republic of Congo":"COG",
    "Côte d'Ivoire":"CIV", "Gambia":"GMB", "Korea, North":"PRK", "Korea, South":"KOR",
    "Kyrgyz Republic":"KGZ", "Micronesia":"FSM", "Saint Vincent and The Grenadines":"VCT",
    "The Philippines":"PHL", "Timor-Leste":"TLS", "Türkiye":"TUR", "United States":"USA",
}


def project(lon, lat):
    # Natural Earth I, integer grid shared across adjacent country borders.
    p = math.radians(lat)
    t = p * p
    x = math.radians(lon) * (0.8707 - 0.131979*t + t*t*(-0.013791 + t**3*(0.003971 - 0.001529*t)))
    y = p * (1.007226 + t*(0.015085 + t*t*(-0.044475 + 0.028874*t - 0.005916*t*t)))
    return round(x*900), round(-y*900)


def outline(shape):
    commands = []
    ends = [*shape.parts, len(shape.points)]
    for start, stop in zip(ends, ends[1:]):
        ring = []
        for point in shape.points[start:stop]:
            xy = project(*point)
            if not ring or ring[-1] != xy:
                ring.append(xy)
        if len(ring) < 4:
            continue
        commands.append("M%d %d" % ring[0])
        commands.append("l" + " ".join(f"{x-a} {y-b}" for (a,b),(x,y) in zip(ring,ring[1:-1])) + "z")
    return "".join(commands)


def annual_rows(folder):
    with (folder / "1995_2020.csv").open(encoding="utf-8-sig", newline="") as file:
        reader = csv.reader(file)
        next(reader)
        for name, year, *values in reader:
            yield int(year), name, values
    for year in range(2021, 2027):
        if year < 2023:
            sheet = xlrd.open_workbook(str(folder / f"{year}.xls")).sheet_by_index(0)
            rows = [sheet.row_values(i) for i in range(sheet.nrows)]
        else:
            book = openpyxl.load_workbook(folder / f"{year}.xlsx", read_only=True, data_only=True)
            rows = list(book.active.values)
            book.close()
        for row in rows[1 if year <= 2023 else 2:]:
            if year <= 2023:
                # The 2023 sheet has an extra year-on-year change column.
                yield year, row[1], [row[6], *(row[8:20] if year == 2023 else row[7:19])]
            else:
                values = list(row[-13:])
                if year == 2024:
                    values[2], values[3] = values[3], values[2]
                yield year, row[0], values


def score(value):
    if value in (None, "", "N/A", "N/N"):
        return None
    n = float(Decimal(str(value)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
    if not 0 <= n <= 100:
        raise ValueError(value)
    return int(n) if n.is_integer() else n


def build(folder):
    countries, index, years = {}, {}, {}
    with shapefile.Reader(str(folder / "geo.zip")) as geo:
        for feature in geo.iterShapeRecords():
            rec = feature.record
            code = rec["ADM0_A3"]
            if code == "ATA":
                continue
            index[rec["NAME_EN"]] = code
            name = {"TWN":"Tayvan", "CHN":"Çin", "BLR":"Belarus"}.get(code, rec["NAME_TR"])
            countries[code] = [name, outline(feature.shape)]
    index.update(ALIASES)
    for year, name, values in annual_rows(folder):
        code = index[name.strip().replace("’", "'")]
        scores = years.setdefault(year, {})
        if not countries[code][1] or code in scores or len(values) != 13:
            raise ValueError((year, code, values))
        scores[code] = list(map(score, values))
    if sorted(years) != list(range(1995, 2027)) or any(len(s) < 180 for s in years.values()):
        raise ValueError("Incomplete Heritage archive")
    return {"countries":countries, "years":years}


if __name__ == "__main__":
    data = build(Path(sys.argv[1]))
    target = Path(__file__).resolve().parents[1] / "assets/heritage/data.json"
    target.write_text(json.dumps(data, ensure_ascii=False, separators=(",",":")), encoding="utf-8")
