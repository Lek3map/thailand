# -*- coding: utf-8 -*-
"""
makeMap — 地図日記メーカー v2 (PC用ローカルアプリ)
=====================================================
「makeMap.xlsx」と GPXファイル(yyyymmdd.gpx) から、
1日分の地図日記HTML(sample.htmlと同じ様式)を作るアプリです。
他の国や他の地図にも使えるよう、ファイル名は makeMap.xlsx です。

フォルダ構成(想定):
  <作業フォルダ>/makeMap.xlsx          … データ(作りたい分だけ入れる)
  <作業フォルダ>/基本データ.xlsx       … icon No / icon Name の対応表
  <作業フォルダ>/GPX/yyyymmdd.gpx     … 1日1本(2009年後半から)
  <作業フォルダ>/map_diary.py         … このアプリ
  <サイトルート>/map/yyyy/yyyymmdd.html … 出力(年別フォルダ)
  <サイトルート>/map/yyyy/thumbs/    … Image欄の画像(サムネイル)
  <サイトルート>/map/yyyy/picture/   … Google+URLが画像の時の画像
  <サイトルート>/picture/            … 交通手段などの画像
  <サイトルート>/icon/               … アイコン

使い方(Windows):
  1. Python 3 をインストールする (python.org から。「Add Python to PATH」にチェック)。
  2. コマンドプロンプトで  pip install openpyxl
     (.xls のまま使う場合は  pip install xlrd==1.2.0  も)
  3. 「起動.bat」をダブルクリックする。
  4. makeMap.xlsx を選ぶ(基本データ.xlsx と GPXフォルダは同じ場所から自動で探す)。
  5. 出力先(サイトのルート)を選ぶ。
  6. 「作る」→ 全日分を作る。「サンプルを作る」→ 最初の一日分だけ
     サンプル.html として作業フォルダに作る。

コマンドラインでも使えます:
  python map_diary.py "C:\\makeMap\\makeMap.xlsx" --out "C:\\Thailand"
  python map_diary.py "C:\\makeMap\\makeMap.xlsx" sample --out "C:\\Thailand"

仕様(ユーザーの指定):
  ・交通手段: その日のメニュートップ(右の画像メニューの一番上)に使う画像。
    /picture/ にある。GPXがある日は出発点マーカー(アイコンNo58)へリンク、
    GPXがない日はリンクなし。
  ・icon: 基本データ.xlsx の H(icon No) / I(icon Name) に対応。
  ・Image: サムネイル画像。/map/yyyy/thumbs/ にある。
  ・Google+URL: サムネイルのリンク先。URLがあればそちら、
    画像(ファイル名)なら /map/yyyy/picture/ にある画像へリンク。
  ・GPX: ファイル名 yyyymmdd は作成日。中身の日にちもチェックする。
    点の上限はなし(間引かない)。日をまたぐものはないはず。
    GPXがあってもなくてもHTMLは作る(軌跡があるかないかの違い)。
    エクセルに写真が無い日でも、GPXがあれば軌跡だけのページを作る。
    データの並びとGPXの並びが違えばGPXの並びを採用。
    国境を跨いでもタイ国外の軌跡も入れる。エンドアイコンNo59は使わない。
  ・GPXの時刻はUTCとして記録されているので、指定した時差で現地時間に
    直して日にちを判定する。時差は画面の欄で変えられる(初期値+7=タイ、
    日本なら+9)。国によって変えること。時差を変えたら makeMap.xlsx を
    選び直す(コマンドラインでは --tz +9)。
  ・列名: Name は「Name」でも「名称」でも、Pref は「Pref」でも「場所」でも
    対応します(以前のタイのエクセルは Name/Pref、makeMap.xlsx は 名称/場所)。
  ・ポップアップ: 上から 名称、tname(あれば)、サムネイル、場所、
    以上中央揃え、des(あれば)、Google Mapsへのリンク
    + Google Maps(タイ語)へのリンク。
  ・出力ファイル名は yyyymmdd.html で年別フォルダに。

画像・アイコンのURLの先頭は設定で変えられます。
初期値は https://lek3map.github.io/thailand/ です。
"""

import html as htmlmod
import json
import math
import os
import re
import sys
import traceback
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta

DEFAULT_SITE_BASE = "https://lek3map.github.io/thailand/"
START_ICON_NO = 58   # 出発点アイコン
# END_ICON_NO = 59   # 使わない

# 基本データ.xlsx が無い場合の代替(icon No -> icon Name)
ICON_MAP = {
    1: "tera.png", 3: "funsui.png", 4: "monument.png", 5: "postbox.png",
    6: "station.png", 7: "plane.png", 8: "bus.png", 9: "fune.png",
    10: "clock.png", 11: "starr.png", 12: "parks.png", 13: "beach.png",
    14: "matsuri.png", 15: "gaitou.png", 16: "hyoushiki.png",
    17: "sekihi.png", 18: "inori.png", 19: "ctemp.png", 20: "mosk.png",
    21: "border.png", 22: "market.png", 23: "yakata.png", 24: "hind.png",
    25: "lakmuang.png", 26: "shiro.png", 27: "tam.png", 28: "iseki.png",
    29: "charch.png", 30: "dam.png", 31: "jinjya.png", 32: "sazare.png",
    33: "hakab.png", 34: "gate.png", 35: "zuidou.png",
    36: "koushintou.png", 38: "jizou.png", 39: "futa.png",
    40: "toudai.png", 45: "bikered.png", 46: "post.png",
    49: "onsen.png", 50: "haka.png",
    58: "start.png", 59: "end.png", 60: "other.png",
}
FALLBACK_ICON = "other.png"


# ----------------------------------------------------------------------
# エクセルの読み込み (.xlsx は openpyxl、.xls は xlrd)
# 戻り値: {シート名: (見出しリスト, 行リスト)}
# ----------------------------------------------------------------------
def load_workbook(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        try:
            import openpyxl
        except ImportError:
            raise RuntimeError(
                "openpyxl がありません。コマンドプロンプトで "
                "`pip install openpyxl` を実行してください。")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        out = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            headers = [str(v).strip() if v is not None else ""
                       for v in rows[0]]
            out[name] = (headers, [list(r) for r in rows[1:]])
        wb.close()
        return out
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise RuntimeError(
                ".xls を読むには xlrd が必要です。`pip install xlrd==1.2.0` を\n"
                "実行するか、Excelで「名前を付けて保存」→ .xlsx で保存し直してください。")
        wb = xlrd.open_workbook(path)
        out = {}
        for name in wb.sheet_names():
            sh = wb.sheet_by_name(name)
            if sh.nrows == 0:
                continue
            headers = [str(sh.cell_value(0, c)).strip()
                       for c in range(sh.ncols)]
            rows = []
            for r in range(1, sh.nrows):
                vals = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        vals.append(xlrd.xldate_as_datetime(
                            cell.value, wb.datemode))
                    else:
                        vals.append(cell.value if cell.value != "" else None)
                rows.append(vals)
            out[name] = (headers, rows)
        return out
    raise RuntimeError("対応しているのは .xlsx / .xls です: %s" % path)


def _col(headers, *names):
    for n in names:
        if n in headers:
            return headers.index(n)
    return None


def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def _parse_gps(value):
    if value is None:
        return None
    try:
        lat_s, lon_s = str(value).split(",")
        return float(lat_s.strip()), float(lon_s.strip())
    except Exception:
        return None


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _is_url(value):
    v = _text(value)
    return v.startswith("http://") or v.startswith("https://")


# ----------------------------------------------------------------------
# GPX の読み込み
# 戻り値: {"points": [(lat, lon, time_or_None), ...], "dates": {date, ...}}
# ----------------------------------------------------------------------
def load_gpx(path, tz_offset_hours=7.0):
    """GPXを読む。時刻はUTCとして扱い、指定した時差で現地時間に直して
    日付を出す(タイなら+7、日本なら+9)。国によって変えられるように
    時差は固定せず引数で受け取る。"""
    tree = ET.parse(path)
    root = tree.getroot()
    ns = ""
    if root.tag.startswith("{"):
        ns = root.tag.split("}")[0] + "}"
    points = []
    for pt in root.iter(ns + "trkpt"):
        try:
            lat = float(pt.get("lat"))
            lon = float(pt.get("lon"))
        except (TypeError, ValueError):
            continue
        t = None
        time_el = pt.find(ns + "time")
        if time_el is not None and time_el.text:
            txt = time_el.text.strip()
            try:
                t = datetime.strptime(txt, "%Y-%m-%dT%H:%M:%SZ")
            except ValueError:
                try:
                    t = datetime.fromisoformat(txt.replace("Z", "+00:00"))
                except ValueError:
                    t = None
        points.append((lat, lon, t))
    dates = set()
    for _, _, t in points:
        if t is not None:
            if t.tzinfo is not None:
                # タイムゾーン付きならUTCに直してから時差を足す
                t = (t - t.utcoffset()).replace(tzinfo=None)
            # GPXの時刻はUTCとして記録されているので、現地時間に直す
            local = t + timedelta(hours=tz_offset_hours)
            dates.add(local.date())
    return {"points": points, "dates": dates}


def _nearest_track_index(lat, lon, points):
    """写真の位置に一番近い軌跡上の点の番号を返す。"""
    best_i, best_d = 0, None
    for i, (plat, plon, _) in enumerate(points):
        d = (lat - plat) ** 2 + (lon - plon) ** 2
        if best_d is None or d < best_d:
            best_i, best_d = i, d
    return best_i


# ----------------------------------------------------------------------
# データの整理
# ----------------------------------------------------------------------
class DiaryData:
    def __init__(self, xlsx_path, basic_path=None, gpx_dir=None,
                 tz_offset_hours=7.0):
        self.xlsx_path = xlsx_path
        self.folder = os.path.dirname(os.path.abspath(xlsx_path))
        self.icon_map = dict(ICON_MAP)
        self.warnings = []
        # GPXの時刻を現地時間に直す時差(時間)。タイ+7、日本+9など。
        # 国によって変えられるよう、ここで固定しない。
        self.tz_offset_hours = tz_offset_hours

        # 基本データ.xlsx (icon No / icon Name)
        if basic_path and os.path.exists(basic_path):
            try:
                sheets = load_workbook(basic_path)
                for headers, rows in sheets.values():
                    no_i = _col(headers, "icon No")
                    name_i = _col(headers, "icon Name")
                    if no_i is None or name_i is None:
                        continue
                    for r in rows:
                        try:
                            no = int(float(r[no_i]))
                        except (TypeError, ValueError):
                            continue
                        nm = _text(r[name_i])
                        if nm:
                            self.icon_map[no] = nm
            except Exception as e:
                self.warnings.append(
                    "基本データ.xlsx を読めませんでした(%s)。内蔵の表を使います。" % e)

        sheets = load_workbook(xlsx_path)
        # データのシートを探す(Date + GPS + Name/名称/Image のあるシート)
        data_headers = data_rows = None
        for headers, rows in sheets.values():
            if (_col(headers, "Date") is not None
                    and _col(headers, "GPS") is not None
                    and (_col(headers, "Name", "名称") is not None
                         or _col(headers, "Image") is not None)):
                data_headers, data_rows = headers, rows
                break
        if data_headers is None:
            raise RuntimeError(
                "データのシートが見つかりません。"
                "(Date / GPS / Name の列があるシートが必要です)")

        idx = {
            # makeMap.xlsx では Name→名称、Pref→場所と列名が違うので
            # 両方の名前に対応する
            "pref": _col(data_headers, "Pref", "場所"),
            "gps": _col(data_headers, "GPS"),
            "date": _col(data_headers, "Date"),
            "icon": _col(data_headers, "Icon"),
            "name": _col(data_headers, "Name", "名称"),
            "tname": _col(data_headers, "tname"),
            "image": _col(data_headers, "Image"),
            "des": _col(data_headers, "des"),
            "album": _col(data_headers, "Google+URL"),
            "blog": _col(data_headers, "Blog URL"),
            "transport": _col(data_headers, "交通手段"),
        }
        self.by_date = {}
        self.no_gps = 0
        for r in data_rows:
            d = _as_date(r[idx["date"]])
            if d is None:
                continue
            gps = _parse_gps(r[idx["gps"]])
            if gps is None:
                self.no_gps += 1
                continue
            item = {"date": d,
                    "time": r[idx["date"]] if isinstance(r[idx["date"]], datetime) else None,
                    "gps": gps}
            for key in ("pref", "icon", "name", "tname", "image",
                        "des", "album", "blog", "transport"):
                i = idx[key]
                item[key] = r[i] if i is not None else None
            self.by_date.setdefault(d, []).append(item)
        for d in self.by_date:
            self.by_date[d].sort(key=lambda x: (x["time"] is None, x["time"]))

        # ツーリング(旅)情報 — 交通手段の代替
        self.trips = []
        for headers, rows in sheets.values():
            if _col(headers, "出発日") is None or _col(headers, "帰着日") is None:
                continue
            nm_i = _col(headers, "名称")
            tr_i = _col(headers, "移動手段")
            dep_i = _col(headers, "出発日")
            ret_i = _col(headers, "帰着日")
            for r in rows:
                dep = _as_date(r[dep_i])
                ret = _as_date(r[ret_i])
                if dep is None:
                    continue
                self.trips.append({
                    "name": _text(r[nm_i]) if nm_i is not None else "",
                    "transport": _text(r[tr_i]) if tr_i is not None else "",
                    "depart": dep, "return": ret or dep})

        # GPX
        self.gpx_dir = gpx_dir or os.path.join(self.folder, "GPX")
        self.gpx = {}          # date -> {"points": [...], "dates": {...}}
        self.gpx_warnings = []
        self.gpx_only = []     # エクセルに写真が無いがGPXがある日(軌跡だけのページを作る)
        if os.path.isdir(self.gpx_dir):
            for fn in sorted(os.listdir(self.gpx_dir)):
                if not fn.lower().endswith(".gpx"):
                    continue
                m = re.match(r"(\d{8})\.gpx$", fn)
                if not m:
                    self.gpx_warnings.append(
                        "GPXファイル名が yyyymmdd.gpx ではありません: %s" % fn)
                    continue
                y, mo, dd = int(m.group(1)[:4]), int(m.group(1)[4:6]), int(m.group(1)[6:8])
                try:
                    fdate = date(y, mo, dd)
                except ValueError:
                    self.gpx_warnings.append("GPXファイル名の日付が不正です: %s" % fn)
                    continue
                try:
                    g = load_gpx(os.path.join(self.gpx_dir, fn),
                                 self.tz_offset_hours)
                except Exception as e:
                    self.gpx_warnings.append("GPXを読めませんでした %s (%s)" % (fn, e))
                    continue
                if not g["points"]:
                    self.gpx_warnings.append("GPXに軌跡の点がありません: %s" % fn)
                if g["dates"] and fdate not in g["dates"]:
                    self.gpx_warnings.append(
                        "%s: ファイル名は %s ですが中身の日付は %s です"
                        % (fn, fdate.isoformat(),
                           ", ".join(sorted(d.isoformat() for d in g["dates"]))))
                if len(g["dates"]) > 1:
                    self.gpx_warnings.append(
                        "%s: 中身が複数の日にまたがっています(%s)"
                        % (fn, ", ".join(sorted(d.isoformat() for d in g["dates"]))))
                if fdate not in self.by_date and g["points"]:
                    # エクセルに写真が無くても、GPXがあればその日のページを作る
                    # (軌跡と出発点マーカーだけのページになる)
                    self.by_date[fdate] = []
                    self.gpx_only.append((fdate, fn))
                self.gpx[fdate] = g

    def dates(self):
        return sorted(self.by_date)

    def trip_for(self, d):
        for t in self.trips:
            if t["depart"] <= d <= t["return"]:
                return t
        return None

    def transport_for(self, d, rows):
        for r in rows:
            v = _text(r.get("transport"))
            if v:
                return v
        trip = self.trip_for(d)
        return trip["transport"] if trip else ""

    def icon_file(self, icon_value):
        try:
            no = int(float(icon_value))
        except (TypeError, ValueError):
            return FALLBACK_ICON
        return self.icon_map.get(no, FALLBACK_ICON)

    def ordered_rows(self, d):
        """その日の写真の並び。GPXがあればGPXの並び、無ければ時刻順。"""
        rows = list(self.by_date.get(d, []))
        g = self.gpx.get(d)
        if g and g["points"]:
            pts = g["points"]
            for r in rows:
                r["_track_i"] = _nearest_track_index(r["gps"][0], r["gps"][1], pts)
            rows.sort(key=lambda x: (x["_track_i"], x["time"] is None, x["time"]))
        return rows


# ----------------------------------------------------------------------
# HTML生成 (sample.html と同じ様式)
# ----------------------------------------------------------------------
def _join_base(base, path):
    if not base:
        return path
    return base if base.endswith("/") else base + "/"


def generate_html(d, rows, trip, transport, gpx, site_base, icon_map):
    year = "%04d" % d.year
    title = "%d年%d月%d日の地図日記" % (d.year, d.month, d.day)
    date_label = "%d年%d月%d日" % (d.year, d.month, d.day)
    base = _join_base(site_base, "")
    thumb_base = base + "map/" + year + "/thumbs/"
    picture_base = base + "map/" + year + "/picture/"
    icon_base = base + "icon/"
    transport_base = base + "picture/"

    def thumb_url(image):
        v = _text(image)
        if not v:
            return ""
        if _is_url(v):
            return v
        return thumb_base + v

    def picture_url(image, album):
        # 大きい画像: Google+URLが画像ファイル名ならそれ、無ければImageと同じ名前
        a = _text(album)
        if a and not _is_url(a):
            return picture_base + a
        v = _text(image)
        if _is_url(v):
            return v.replace("/s680/", "/s1600/").replace("/s400/", "/s1600/")
        return picture_base + v if v else ""

    def album_url(image, album):
        a = _text(album)
        if _is_url(a):
            return a
        if a:
            return picture_base + a
        return picture_url(image, album)

    # マーカー一覧 (0番は出発点。GPXがある日のみ)
    markers = []
    has_start = bool(gpx and gpx["points"])
    if has_start:
        lat, lon, _ = gpx["points"][0]
        t_img = ""
        if transport:
            t_img = transport if _is_url(transport) else transport_base + transport
        markers.append({
            "lat": lat, "lon": lon,
            "icon": icon_map.get(START_ICON_NO, "start.png"),
            "name": "出発地",
            "tname": _text(trip["name"]) if trip else "",
            "pref": _text(rows[0].get("pref")) if rows else "",
            "thumb": t_img, "large": t_img, "album": t_img, "des": "",
        })
    for r in rows:
        markers.append({
            "lat": r["gps"][0], "lon": r["gps"][1],
            "icon": icon_map.get(_icon_no(r), FALLBACK_ICON),
            "name": _text(r.get("name")),
            "tname": _text(r.get("tname")),
            "pref": _text(r.get("pref")),
            "thumb": thumb_url(r.get("image")),
            "large": picture_url(r.get("image"), r.get("album")),
            "album": album_url(r.get("image"), r.get("album")),
            "des": _text(r.get("des")),
        })

    # 右の画像メニュー: 一番上は交通手段の画像
    # サムネイルは画像が無くても痕跡が残るよう、名前ラベルを付ける。
    # 画像が読み込めない(404等)時は img を隠し、ラベルだけの箱を残す。
    sidebar = ["<div style='color:white; text-align:center; "
               "margin-bottom:15px;'>%s</div>" % htmlmod.escape(date_label)]
    transport_img = ""
    if transport:
        transport_img = transport if _is_url(transport) else transport_base + transport
    if transport_img:
        if has_start:
            sidebar.append(
                "<div class='photo-thumb' onclick='moveToMarker(0)'>"
                "<img src='%s' title='出発地' alt='出発地' "
                "onerror=\"this.style.display='none'\">"
                "<div class='thumb-label'>出発地</div></div>"
                % htmlmod.escape(transport_img, quote=True))
        else:
            sidebar.append(
                "<div class='photo-thumb'>"
                "<img src='%s' title='交通手段' alt='交通手段' "
                "onerror=\"this.style.display='none'\"></div>"
                % htmlmod.escape(transport_img, quote=True))
    elif has_start:
        # 写真も交通手段も無い日(GPXだけの日)は、アイコン画像を置くと
        # 小さいアイコンが横幅いっぱいに引き伸ばされてしまうので、
        # 画像は置かず「軌跡のみ」の文字だけの箱にする
        # (クリックで出発点へ飛ぶ)
        sidebar.append(
            "<div class='photo-thumb' onclick='moveToMarker(0)'>"
            "<div class='thumb-label'>軌跡のみ</div></div>")
    for i, m in enumerate(markers):
        if has_start and i == 0:
            continue  # 出発地は上の交通手段画像が兼ねる
        if m["thumb"]:
            thumb_html = (
                "<img src='%s' title='%s' alt='%s' "
                "onerror=\"this.style.display='none'\">"
                % (htmlmod.escape(m["thumb"], quote=True),
                   htmlmod.escape(m["name"], quote=True),
                   htmlmod.escape(m["name"], quote=True)))
        else:
            thumb_html = ""
        sidebar.append(
            "<div class='photo-thumb' onclick='moveToMarker(%d)'>%s"
            "<div class='thumb-label'>%s</div></div>"
            % (i, thumb_html, htmlmod.escape(m["name"])))

    head = ("<!DOCTYPE html>\n<html lang='ja'>\n<head>\n"
            "<meta charset='utf-8'>\n"
            "<meta property=\"og:title\" content=\"__TITLE__\">\n"
            "<meta property=\"og:type\" content=\"website\">\n"
            "<title>__TITLE__</title>\n"
            "<link rel='stylesheet' href='https://unpkg.com/leaflet@1.9.4/dist/leaflet.css' />\n"
            "<script src='https://unpkg.com/leaflet@1.9.4/dist/leaflet.js'></script>\n"
            "<style>\n"
            "    body { display: flex; height: 100vh; margin: 0; background: #111; font-family: sans-serif; }\n"
            "    #map { flex: 1; }\n"
            "    #sidebar { width: 200px; overflow-y: auto; background: #111; padding: 10px; border-left: 1px solid #333; }\n"
            "    .photo-thumb { margin-bottom: 10px; cursor: pointer; border: 2px solid transparent; min-height: 40px; background: #222; }\n"
            "    .photo-thumb:hover { border-color: #007bff; }\n"
            "    .photo-thumb img { width: 100%; border-radius: 4px; display: block; }\n"
            "    .thumb-label { color: #ccc; font-size: 12px; text-align: center; padding: 4px 2px; word-break: break-word; }\n"
            "</style>\n</head>\n<body>\n"
            "<div id='map'></div>\n<div id='sidebar'>__SIDEBAR__</div>\n<script>\n")
    parts = [head.replace("__TITLE__", htmlmod.escape(title, quote=True))
                 .replace("__SIDEBAR__", "".join(sidebar))]
    parts.append(
        "var map = L.map('map');\n"
        "L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {\n"
        "    attribution: '© <a href=\"https://www.openstreetmap.org/copyright\">OpenStreetMap</a> contributors'\n"
        "}).addTo(map);\n\n"
        "var markers = {};\n"
        "var markerGroup = L.featureGroup().addTo(map);\n")
    if gpx and gpx["points"]:
        pts = [[lat, lon] for lat, lon, _ in gpx["points"]]
        parts.append("var pathPoints = %s;\n\n"
                     % json.dumps(pts, ensure_ascii=False))
    else:
        parts.append("var pathPoints = [];\n\n")

    def icon_var(fname):
        return "icon_" + fname.replace(".png", "_png").replace("-", "_")

    used_icons = sorted({m["icon"] for m in markers})
    for fname in used_icons:
        parts.append(
            "var %s = L.icon({\n"
            "    iconUrl: '%s%s',\n"
            "    iconSize: [30, 30],\n"
            "    iconAnchor: [15, 30],\n"
            "    popupAnchor: [0, -30]\n"
            "});\n" % (icon_var(fname), icon_base, fname))

    for i, m in enumerate(markers):
        # ポップアップ: 名称、tname(あれば)、サムネイル、場所、以上中央揃え、
        # des(あれば)、Google Maps + Google Maps(タイ語)
        inner = ["<div style='width:250px; text-align:center;'>"]
        # 名称は英語とタイ語(あれば)を2段で表示する(繋げない)
        if m["tname"]:
            name_html = "%s<br>%s" % (htmlmod.escape(m["name"]),
                                      htmlmod.escape(m["tname"]))
        else:
            name_html = htmlmod.escape(m["name"])
        inner.append("<h3 style='margin:10px 0 5px 0;'>%s</h3>" % name_html)
        if m["thumb"]:
            inner.append(
                "<a href='%s' target='_blank'>"
                "<img src='%s' style='width:100%%; border-radius:4px;'></a>"
                % (htmlmod.escape(m["album"], quote=True),
                   htmlmod.escape(m["thumb"], quote=True)))
        if m["pref"]:
            inner.append("<div style='color:#666; font-size:1.1em;'>%s</div>"
                         % htmlmod.escape(m["pref"]))
        if m["des"]:
            inner.append("<div style='text-align:left; margin-top:8px;'>%s</div>"
                         % htmlmod.escape(m["des"]))
        inner.append(
            "<hr style='border:0; border-top:1px solid #eee;'>"
            "<a href='https://www.google.com/maps?q=%s,%s' target='_blank' "
            "style='font-weight:bold;'>📍 Google Maps</a>　"
            "<a href='https://www.google.com/maps?q=%s,%s&hl=th' target='_blank' "
            "style='font-weight:bold;'>タイ語</a>"
            % (m["lat"], m["lon"], m["lat"], m["lon"]))
        inner.append("</div>")
        popup_js = json.dumps("".join(inner), ensure_ascii=False)
        parts.append(
            "markers[%d] = L.marker([%s, %s], {icon: %s})"
            ".addTo(markerGroup).bindPopup(%s);\n"
            % (i, m["lat"], m["lon"], icon_var(m["icon"]), popup_js))

    parts.append(
        "\nif (pathPoints.length > 0) {\n"
        "    var polyline = L.polyline(pathPoints, {color: '#ff0000', weight: 4, opacity: 0.8}).addTo(map);\n"
        "    map.fitBounds(polyline.getBounds(), {padding: [30, 30]});\n"
        "} else if (Object.keys(markers).length > 0) {\n"
        "    map.fitBounds(markerGroup.getBounds(), {padding: [50, 50]});\n"
        "} else {\n"
        "    map.setView([13.7563, 100.5018], 6);\n"
        "}\n\n"
        "function moveToMarker(id) { \n"
        "    var m = markers[id]; \n"
        "    if(m) { map.flyTo(m.getLatLng(), 15); m.openPopup(); } \n"
        "}\n</script>\n</body>\n</html>\n")
    return "".join(parts)


def _icon_no(row):
    try:
        return int(float(row.get("icon")))
    except (TypeError, ValueError):
        return None


def generate_one(data, d, out_root, site_base, progress_log=None):
    rows = data.ordered_rows(d)
    trip = data.trip_for(d)
    transport = data.transport_for(d, rows)
    gpx = data.gpx.get(d)
    html_text = generate_html(d, rows, trip, transport, gpx, site_base,
                              data.icon_map)
    year_dir = os.path.join(out_root, "map", "%04d" % d.year)
    os.makedirs(year_dir, exist_ok=True)
    fname = "%04d%02d%02d.html" % (d.year, d.month, d.day)
    out_path = os.path.join(year_dir, fname)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html_text)
    return out_path, len(rows), bool(gpx and gpx["points"])


def generate_sample(data, site_base):
    """最初の一日分をサンプル.htmlとして作業フォルダに作る。"""
    dates = data.dates()
    if not dates:
        raise RuntimeError("データがありません。")
    d = dates[0]
    rows = data.ordered_rows(d)
    trip = data.trip_for(d)
    transport = data.transport_for(d, rows)
    gpx = data.gpx.get(d)
    html_text = generate_html(d, rows, trip, transport, gpx, site_base,
                              data.icon_map)
    out_path = os.path.join(data.folder, "サンプル.html")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html_text)
    return out_path, d, len(rows)


def generate_all(data, out_root, site_base, progress=None):
    made = []
    for i, d in enumerate(data.dates()):
        p, n, has_track = generate_one(data, d, out_root, site_base)
        made.append((d, p, n, has_track))
        if progress:
            progress(i + 1, len(data.dates()), d)
    return made


# ----------------------------------------------------------------------
# GUI (tkinter)
# ----------------------------------------------------------------------
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    state = {"data": None, "last_out": None}

    root = tk.Tk()
    root.title("makeMap — 地図日記メーカー")
    root.geometry("700x660")

    def log(msg):
        log_box.insert(tk.END, msg + "\n")
        log_box.see(tk.END)
        root.update_idletasks()

    def default_out_root(folder):
        cand = os.path.join(os.path.dirname(folder.rstrip(os.sep)), "Thailand")
        return cand if os.path.isdir(cand) else folder

    def choose_excel():
        p = filedialog.askopenfilename(
            title="makeMap.xlsx を選ぶ",
            filetypes=[("Excel", "*.xlsx *.xls"), ("すべて", "*.*")])
        if not p:
            return
        excel_var.set(p)
        load_excel()

    def load_excel():
        p = excel_var.get()
        if not p or not os.path.exists(p):
            messagebox.showwarning("注意", "makeMap.xlsx を選んでください。")
            return
        folder = os.path.dirname(os.path.abspath(p))
        basic = os.path.join(folder, "基本データ.xlsx")
        if not os.path.exists(basic):
            basic = ""
        basic_var.set(basic)
        gpx_var.set(os.path.join(folder, "GPX"))
        if not out_var.get():
            out_var.set(default_out_root(folder))
        try:
            tz = float(tz_var.get().replace("＋", "+").strip())
        except ValueError:
            tz = 7.0
            tz_var.set("+7")
        try:
            data = DiaryData(p, basic or None, gpx_var.get(), tz)
        except Exception as e:
            messagebox.showerror("読み込みエラー", str(e))
            return
        state["data"] = data
        date_list.delete(0, tk.END)
        for d in data.dates():
            g = "GPXあり" if d in data.gpx else "GPXなし"
            n = len(data.by_date[d])
            label = "%s  (%d件, %s)" % (d.isoformat(), n, g)
            if n == 0 and d in data.gpx:
                label += " 写真なし・軌跡のみ"
            date_list.insert(tk.END, label)
        log("読み込みました: %s" % os.path.basename(p))
        log("  日付: %d日分, 写真ポイント: %d件, GPSなしで除外: %d件"
            % (len(data.dates()),
               sum(len(v) for v in data.by_date.values()), data.no_gps))
        log("  GPX: %d日分 (時差 UTC%+.1f)" % (len(data.gpx), tz))
        for w in data.warnings + data.gpx_warnings:
            log("  注意: " + w)
        for fdate, fn in data.gpx_only:
            log("  GPXのみ: %s (%s) — 写真が無いので軌跡だけのページを作ります"
                % (fn, fdate.isoformat()))

    def make_all():
        data = state["data"]
        if data is None:
            messagebox.showwarning("注意", "まず makeMap.xlsx を読み込んでください。")
            return
        out_root = out_var.get() or "."
        try:
            made = generate_all(
                data, out_root, site_var.get(),
                progress=lambda i, total, d: log("  %d/%d  %s"
                                                % (i, total, d.isoformat())))
        except Exception:
            messagebox.showerror("エラー", traceback.format_exc())
            return
        with_track = sum(1 for _, _, _, t in made if t)
        gpx_only = sum(1 for _, _, n, t in made if n == 0 and t)
        log("完了: %d日分を %s に作りました。(軌跡あり %d日分、うちGPXのみ %d日分)"
            % (len(made), out_root, with_track, gpx_only))
        messagebox.showinfo("完了", "%d日分作りました。\n%s" % (len(made), out_root))

    def make_sample():
        data = state["data"]
        if data is None:
            messagebox.showwarning("注意", "まず makeMap.xlsx を読み込んでください。")
            return
        try:
            p, d, n = generate_sample(data, site_var.get())
        except Exception:
            messagebox.showerror("エラー", traceback.format_exc())
            return
        state["last_out"] = p
        log("サンプルを作りました: %s (%s, 写真 %d件)" % (p, d.isoformat(), n))

    def open_last():
        p = state["last_out"]
        if p and os.path.exists(p):
            import webbrowser
            webbrowser.open("file://" + os.path.abspath(p).replace("\\", "/"))
        else:
            messagebox.showinfo("お知らせ", "まだ作ったHTMLがありません。")

    def choose_out():
        d = filedialog.askdirectory(title="出力先(サイトのルート)を選ぶ")
        if d:
            out_var.set(d)

    excel_var = tk.StringVar()
    basic_var = tk.StringVar()
    gpx_var = tk.StringVar()
    out_var = tk.StringVar()
    site_var = tk.StringVar(value=DEFAULT_SITE_BASE)
    tz_var = tk.StringVar(value="+7")

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill=tk.BOTH, expand=True)

    ttk.Label(frm, text="1. makeMap.xlsx").pack(anchor=tk.W)
    row = ttk.Frame(frm); row.pack(fill=tk.X)
    ttk.Entry(row, textvariable=excel_var).pack(side=tk.LEFT, fill=tk.X, expand=True)
    ttk.Button(row, text="選ぶ", command=choose_excel).pack(side=tk.LEFT)

    ttk.Label(frm, text="基本データ.xlsx / GPXフォルダ (同じ場所から自動で探します)").pack(anchor=tk.W, pady=(6, 0))
    ttk.Entry(frm, textvariable=basic_var).pack(fill=tk.X)
    ttk.Entry(frm, textvariable=gpx_var).pack(fill=tk.X)

    ttk.Label(frm, text="2. 日付の一覧 (GPXの有無も表示)").pack(anchor=tk.W, pady=(8, 0))
    lst_frame = ttk.Frame(frm); lst_frame.pack(fill=tk.BOTH, expand=True)
    sb = ttk.Scrollbar(lst_frame); sb.pack(side=tk.RIGHT, fill=tk.Y)
    date_list = tk.Listbox(lst_frame, yscrollcommand=sb.set, height=9)
    date_list.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    sb.config(command=date_list.yview)

    ttk.Label(frm, text="3. 出力先 (サイトのルート。/map/yyyy/yyyymmdd.html を作ります)").pack(anchor=tk.W, pady=(8, 0))
    row = ttk.Frame(frm); row.pack(fill=tk.X)
    ttk.Entry(row, textvariable=out_var).pack(side=tk.LEFT, fill=tk.X, expand=True)
    ttk.Button(row, text="選ぶ", command=choose_out).pack(side=tk.LEFT)

    ttk.Label(frm, text="画像・アイコンのURLの先頭").pack(anchor=tk.W, pady=(8, 0))
    ttk.Entry(frm, textvariable=site_var).pack(fill=tk.X)

    ttk.Label(frm, text="GPXの時差 (時間。タイ +7、日本 +9 など。国によって変えてください)").pack(anchor=tk.W, pady=(8, 0))
    ttk.Entry(frm, textvariable=tz_var).pack(fill=tk.X)

    btns = ttk.Frame(frm); btns.pack(fill=tk.X, pady=(8, 0))
    ttk.Button(btns, text="作る", command=make_all).pack(side=tk.LEFT)
    ttk.Button(btns, text="サンプルを作る", command=make_sample).pack(side=tk.LEFT, padx=6)
    ttk.Button(btns, text="作ったHTMLを開く", command=open_last).pack(side=tk.LEFT)

    log_box = tk.Text(frm, height=8)
    log_box.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
    root.mainloop()


# ----------------------------------------------------------------------
# コマンドライン
# ----------------------------------------------------------------------
def main(argv):
    if len(argv) < 2:
        run_gui()
        return 0
    path = argv[1]
    target = argv[2] if len(argv) > 2 and not argv[2].startswith("--") else "all"
    out_root = "."
    site_base = DEFAULT_SITE_BASE
    basic_path = None
    gpx_dir = None
    tz_offset = 7.0
    if "--out" in argv:
        out_root = argv[argv.index("--out") + 1]
    if "--site-base" in argv:
        site_base = argv[argv.index("--site-base") + 1]
    if "--basic" in argv:
        basic_path = argv[argv.index("--basic") + 1]
    if "--gpx-dir" in argv:
        gpx_dir = argv[argv.index("--gpx-dir") + 1]
    if "--tz" in argv:
        try:
            tz_offset = float(argv[argv.index("--tz") + 1])
        except ValueError:
            pass
    folder = os.path.dirname(os.path.abspath(path))
    if basic_path is None:
        cand = os.path.join(folder, "基本データ.xlsx")
        basic_path = cand if os.path.exists(cand) else None
    data = DiaryData(path, basic_path, gpx_dir, tz_offset)
    print("日付: %d日分, 写真ポイント: %d件, GPSなしで除外: %d件, GPX: %d日分 (時差 UTC%+.1f)"
          % (len(data.dates()),
             sum(len(v) for v in data.by_date.values()), data.no_gps,
             len(data.gpx), tz_offset))
    for w in data.warnings + data.gpx_warnings:
        print("注意: " + w)
    for fdate, fn in data.gpx_only:
        print("GPXのみ: %s (%s) — 写真が無いので軌跡だけのページを作ります"
              % (fn, fdate.isoformat()))
    if target == "sample":
        p, d, n = generate_sample(data, site_base)
        print("サンプルを作りました: %s (%s, 写真 %d件)" % (p, d.isoformat(), n))
    else:
        made = generate_all(data, out_root, site_base)
        with_track = sum(1 for _, _, _, t in made if t)
        gpx_only = sum(1 for _, _, n, t in made if n == 0 and t)
        print("完了: %d日分作りました -> %s (軌跡あり %d日分、うちGPXのみ %d日分)"
              % (len(made), out_root, with_track, gpx_only))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
