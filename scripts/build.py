#!/usr/bin/env python3
"""Excel から CSV と RDF(Turtle) を作る。
使い方: python build.py 降水量まとめ.xlsx 出力フォルダ https://ベースURI/
必要: openpyxl
"""
import calendar, csv, io, sys, zipfile
from datetime import datetime, timedelta
from multiprocessing import Pool
from pathlib import Path
import openpyxl

STATIONS = {  # 地点名: (番号, 英字, 気象官署, Wikidata, Wikipedia見出し)
    "福岡": ("47807", "fukuoka", "福岡管区気象台", "Q26600", "福岡市"),
    "熊本": ("47819", "kumamoto", "熊本地方気象台", "Q199889", "熊本市"),
    "大阪": ("47772", "osaka", "大阪管区気象台", "Q35765", "大阪市"),
    "名古屋": ("47636", "nagoya", "名古屋地方気象台", "Q11751", "名古屋市"),
    "東京": ("47662", "tokyo", "東京管区気象台", "Q1490", "東京都"),
}
SOURCE = "https://www.data.jma.go.jp/risk/obsdl/index.php"
LIMITED = {("福岡", 1953), ("福岡", 1954), ("福岡", 1955)}

def fmt(v):
    assert v >= 0 and abs(v * 10 - round(v * 10)) < 1e-6, v
    return f"{v:.1f}"

def prefixes(base):
    return f"""@prefix sosa: <http://www.w3.org/ns/sosa/> .
@prefix qudt: <http://qudt.org/schema/qudt/> .
@prefix unit: <http://qudt.org/vocab/unit/> .
@prefix xsd: <http://www.w3.org/2001/XMLSchema#> .
@prefix rdfs: <http://www.w3.org/2000/01/rdf-schema#> .
@prefix dct: <http://purl.org/dc/terms/> .
@prefix dcat: <http://www.w3.org/ns/dcat#> .
@prefix prov: <http://www.w3.org/ns/prov#> .
@prefix skos: <http://www.w3.org/2004/02/skos/core#> .
@prefix jp: <{base}def/> .
@prefix st: <{base}station/> .
@prefix ds: <{base}dataset/> .
"""

def read_hourly(ws):
    rows = list(ws.iter_rows(values_only=True, max_row=8785))
    city, data = None, {}
    for c, v in enumerate(rows[0]):
        if v is None: continue
        if not str(v).isdigit(): city = v; continue
        year = int(v); col = [r[c] for r in rows[1:]]
        assert len(col) == 8784
        if not calendar.isleap(year):
            assert all(x is None for x in col[1415:1439]), (city, year)
            col = col[:1415] + col[1439:]
        assert all(x == "NaN" or isinstance(x, (int, float)) for x in col), (city, year)
        data.setdefault(city, {})[year] = col
    return data

def write_station(args):
    city, years, base, out = args
    code, en = STATIONS[city][:2]
    text = io.StringIO(); w = csv.writer(text, lineterminator="\n")
    w.writerow(["station_id", "station_name", "data_year", "interval_end_jst", "precipitation_mm", "status"])
    ttl_zip = zipfile.ZipFile(out / "rdf" / f"hourly_{code}_{en}_ttl.zip", "w", zipfile.ZIP_DEFLATED)
    for year, col in years.items():
        t = [prefixes(base)]
        for i, v in enumerate(col, 1):
            end = datetime(year, 1, 1) + timedelta(hours=i)
            stamp = end.strftime("%Y-%m-%dT%H:00:00+09:00")
            missing = v == "NaN"
            w.writerow([code, city, year, stamp, "" if missing else fmt(v), "missing" if missing else "observed"])
            result = ("jp:status jp:Missing" if missing else
                      f"sosa:hasResult [ a qudt:QuantityValue ; qudt:numericValue {fmt(v)} ; qudt:unit unit:MilliM ]")
            t.append(f'<{base}obs/{code}/{year}/{i:04d}> a sosa:Observation ; sosa:hasFeatureOfInterest st:{code} ; '
                     f'sosa:observedProperty jp:hourlyPrecipitation ; sosa:usedProcedure jp:hourlyTotal ; '
                     f'dct:isPartOf ds:hourly ; sosa:resultTime "{stamp}"^^xsd:dateTime ; {result} .\n')
        ttl_zip.writestr(f"{code}_{year}.ttl", "".join(t))
    ttl_zip.close()
    head, *lines = text.getvalue().splitlines(keepends=True)
    with zipfile.ZipFile(out / "csv" / f"hourly_{code}_{en}.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for first, last in ((1891, 1958), (1959, 2025)):  # Excelの行数上限(約104万行)以内に分割
            part = [x for x in lines if first <= int(x.split(",")[2]) <= last]
            y0 = min(int(x.split(",")[2]) for x in part)
            z.writestr(f"hourly_{code}_{en}_{y0}-{last}.csv", "\ufeff" + head + "".join(part))

def main(xlsx, out, base):
    out = Path(out); (out / "csv").mkdir(parents=True, exist_ok=True); (out / "rdf").mkdir(exist_ok=True)
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    s_max, s_hour = wb.worksheets
    hourly = read_hourly(s_hour)
    with Pool(5) as p:
        p.map(write_station, [(c, y, base, out) for c, y in hourly.items()])

    rows = list(s_max.iter_rows(values_only=True))
    ttl = [prefixes(base)]
    with open(out / "csv" / "annual_max.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["station_id", "station_name", "year", "duration_hours", "max_precipitation_mm",
                    "completeness_percent", "limited_observation_times"])
        for c, head in enumerate(rows[0]):
            if head not in STATIONS: continue
            code = STATIONS[head][0]
            assert list(rows[0][c + 1:c + 25]) == list(range(1, 25))
            for r in rows[1:]:
                year = r[c]
                if not isinstance(year, int): continue
                for n in range(1, 25):
                    v = r[c + n]
                    if v is None: continue
                    col = hourly[head][year]
                    comp = f"{100 * sum(x != 'NaN' for x in col) / len(col):.2f}"
                    lim = (head, year) in LIMITED
                    w.writerow([code, head, year, n, fmt(v), comp, str(lim).lower()])
                    ttl.append(f'<{base}annualmax/{code}/{year}/{n}h> a sosa:Observation ; sosa:hasFeatureOfInterest st:{code} ; '
                               f'sosa:observedProperty jp:annualMaxPrecipitation ; sosa:usedProcedure jp:movingSumAnnualMax ; '
                               f'dct:isPartOf ds:annualmax ; dct:temporal "{year}"^^xsd:gYear ; jp:duration "PT{n}H"^^xsd:duration ; '
                               f'jp:completenessPercent {comp} ; jp:limitedObservationTimes {str(lim).lower()} ; '
                               f'sosa:hasResult [ a qudt:QuantityValue ; qudt:numericValue {fmt(v)} ; qudt:unit unit:MilliM ] .\n')
    (out / "rdf" / "annual_max.ttl").write_text("".join(ttl), encoding="utf-8")

    m = [prefixes(base), f"""
<{base}creator> a prov:Person ; rdfs:label "小野 凌空"@ja, "Ono, Riku"@en .
ds:all a dcat:Dataset ;
  dct:title "日本5都市の長期毎時降水量および年最大1～24時間降水量データセット"@ja,
    "Long-term hourly and annual maximum 1-24 h precipitation at five Japanese stations"@en ;
  dct:description "気象庁の過去の気象データを加工したデータセット。観測条件は期間を通じて同一ではない。"@ja ;
  dct:creator <{base}creator> ; dct:source <{SOURCE}> ; prov:wasDerivedFrom <{SOURCE}> ;
  dct:license <https://creativecommons.org/licenses/by/4.0/> ;
  dct:hasPart ds:hourly, ds:annualmax .
ds:hourly a dcat:Dataset ; dct:title "毎時降水量"@ja .
ds:annualmax a dcat:Dataset ; dct:title "年最大1～24時間降水量"@ja .
jp:hourlyPrecipitation a sosa:ObservableProperty ; rdfs:label "1時間降水量"@ja .
jp:annualMaxPrecipitation a sosa:ObservableProperty ; rdfs:label "年最大継続時間降水量"@ja .
jp:hourlyTotal a sosa:Procedure ; rdfs:comment "resultTime までの前1時間の降水量(日本標準時)。0は降水現象なしと0.0 mmを区別しない。観測方法・観測回数は時代により異なる。"@ja .
jp:movingSumAnnualMax a sosa:Procedure ; rdfs:comment "各年内で連続N時間の合計を1時間ずつずらして求めた最大値。欠測を含む窓は除外。年の最後の値は12月31日24時。"@ja .
jp:status a <http://www.w3.org/1999/02/22-rdf-syntax-ns#Property> ; rdfs:label "観測値の状態"@ja .
jp:Missing a skos:Concept ; rdfs:label "欠測"@ja .
jp:duration a <http://www.w3.org/1999/02/22-rdf-syntax-ns#Property> ; rdfs:label "継続時間"@ja .
jp:completenessPercent a <http://www.w3.org/1999/02/22-rdf-syntax-ns#Property> ; rdfs:label "年間の有効時間の割合(%)"@ja .
jp:limitedObservationTimes a <http://www.w3.org/1999/02/22-rdf-syntax-ns#Property> ; rdfs:label "1日の一部の時刻しか値がない年"@ja .
"""]
    wards = {'47807': '40133A1972', '47819': '43101A2012', '47772': '27128A1989', '47636': '23101A1968', '47662': '13101A1968'}  # Geoshape の市区町村(現在の所在地)
    for city, (code, en, office, qid, page) in STATIONS.items():
        link = f" ; dct:spatial <https://geoshape.ex.nii.ac.jp/city/resource/{wards[code]}> ; skos:related <http://www.wikidata.org/entity/{qid}>"
        m.append(f'st:{code} a sosa:FeatureOfInterest ; rdfs:label "{city}"@ja, "{en.title()}"@en ; dct:identifier "{code}" ; '
                 f'rdfs:comment "気象庁の観測地点({office})。都市全域の代表値ではない。"@ja ; '
                 f'rdfs:seeAlso <https://ja.wikipedia.org/wiki/{page}>{link} .\n')
    (out / "rdf" / "metadata.ttl").write_text("".join(m), encoding="utf-8")

if __name__ == "__main__":
    if len(sys.argv) != 4 or not sys.argv[3].endswith("/"):
        sys.exit(__doc__)
    main(*sys.argv[1:])
