#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
高齢者向け弁当 メニュー違反チェック（Streamlit画面）

menu_checker.run_all_checks() を呼び出して結果を表示するだけの薄いUI層。
判定ロジックは一切ここに書かない（ルールの追加・修正は menu_checker.py 側で行う）。

■ 画面構成
  サイドバー：マスタの接続状態 / ファイルのアップロード / 実行ボタン
  メイン    ：KPI（対象月・検査日数・違反候補数）＋ タブ（違反一覧 / ルール別 / 注記）

■ 毎回アップロードするファイル
  必須：メニューワークブック（新構成ルール確認.xlsx など）
  推奨：食材CSV（7月昼.csv / 7月夜.csv …）※CSVがある月だけが判定対象になる
  マスタ3種（野菜マスタ・調味料・食材データ）は設定シートのタブから自動取得
  （タブが無いときだけ、MASTER_SHEET_URLS の旧URLにフォールバック）
"""
import inspect
import io
import os
import re
import tempfile
import urllib.error
import urllib.parse
import urllib.request

import pandas as pd
import streamlit as st

# チェックエンジンのモジュール名はリポジトリによって menu_checker.py / menu_check_core.py の
# どちらの場合もあるため、両方を試す（どちらか片方があれば動く）。
try:
    import menu_checker as mc
except ImportError:  # pragma: no cover
    import menu_check_core as mc

# ============================================================================
# ★ 3つのマスタの参照先URL ★
#   ・Googleスプレッドシートの編集画面URL（.../edit#gid=0）でも、
#     Googleドライブのファイル共有URL（.../file/d/xxx/view）でもそのまま貼れます。
#   ・いずれも共有設定を「リンクを知っている全員」→「閲覧者」にしてください。
#   ・空文字にすると、そのマスタは画面からの手動アップロードになります。
# ============================================================================
#
#   ★2026/11：3つのマスタは設定シート（SETTINGS_BOOK_URL）のタブに一本化しました。
#     設定シートに下のタブがあれば、そちらを優先して読みます。
#       野菜マスタ … タブ名に「野菜マスタ」または「野菜の色」を含むタブ
#       調味料     … タブ名が「調味料」のタブ（「…該当」は除く）
#       食材データ … 「調理法（当日揚げ）」タブ（元のブックのタブ名のままコピーしてください）
#     タブが無いマスタだけ、下の旧URLから読みます（移行期間のための保険）。
# ============================================================================
MASTER_SHEET_URLS = {
    # 野菜マスタ_テンプレート（No.9 色の2日連続 / No.17 赤黄緑）
    'veg': 'https://docs.google.com/spreadsheets/d/11taIDQoH-ibT1pJ9ewUkBK7IcAEWhThmX4kEPVD-vrY/edit?gid=519185715#gid=519185715',
    # 調味料（確認アラート：同じ調味料が1食で2品以上／食材と調味料の素材被り）
    'seasoning': 'https://docs.google.com/spreadsheets/d/1B_N6oLULtCHT_s9Ob6HkQ6Y-6IlU0i2wJ6RBR_Ukufs/edit?gid=952926231#gid=952926231',
    # 食材データ（No.12 当日揚げ / No.21 禁止食材 / No.14 レシピ別栄養価）
    # 複数タブを使うため、ブック全体をxlsxとして取得します（gidは不要）。
    'shoku': 'https://docs.google.com/spreadsheets/d/1bPju1fjNDDV59eCFrzStjGFoM0RhVzzrPk_MMLu20v0/edit?gid=1718859394#gid=1718859394',
}

# ============================================================================
# ★ 月ごとの「商品枠」シート ★
#   チェック対象の月（食材CSVの名称欄から判定）に合わせて、ブック内の
#   タブ「YY年M月商品枠」（例：27年2月商品枠）を自動で探して読みます。
#   ・毎月は「YY年M月商品枠」というタブを足すだけでOK（コード修正は不要）。
#   ・タブ名で見つからない場合の保険として、FRAME_SHEET_GIDS（タブのgid）も使えます。
#   ・どちらでも読めない場合は、画面にCSVのアップロード欄が出ます。
#   ・ブックは「リンクを知っている全員（閲覧者）」にしてください。
# ============================================================================
FRAME_BOOK_URL = 'https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY/edit'
FRAME_TAB_FORMAT = '{yy}年{m}月商品枠'
FRAME_SHEET_GIDS = {   # (西暦下2桁, 月): gid  ※無くても動く。タブ名で取れないときの保険
    (26, 12): 2037364563,
    (27, 1): 1069506425,
    (27, 2): 762388340,
}

# ============================================================================
# ★ 設定シート（数値・商品ID例外・キーワード）★
#   「メニューチェッカー設定」ブックのURLを入れると、コードに書いてある数値や例外の
#   既定値を、シートの内容で上書きします（タブ名：数値／商品ID例外／キーワード）。
#   空文字のままなら、これまでどおりコードの既定値で動きます。
#   ブックは「リンクを知っている全員（閲覧者）」にしてください。
# ============================================================================
SETTINGS_BOOK_URL = 'https://docs.google.com/spreadsheets/d/1SCqW9BttOKdIo-YAowcAEKMpsRnw0al-7NKfir58qLE/edit'
SETTINGS_TABS = ('数値', '商品ID例外', 'キーワード')
SETTINGS_EXTRA_TABS = ('終売',)    # 見出しが違うタブ（終売の一覧）
SETTINGS_OPTIONAL_TABS = ('言葉の一覧', '野菜名')   # あとから足したタブ。無くても（読めなくても）既定値で動き、お知らせは出さない
SETTINGS_HISTORY_TAB = '履歴'     # 過去メニューの一覧（月｜URL｜有効）

# ============================================================================
# ★ 過去メニュー（履歴）の管理 ★
#   違反判定には使わず、代替え案の候補と「直近いつ使ったか」の参照にだけ使います。
#
#   HISTORY_REGISTRY_URL に「管理用スプレッドシート」のURLを設定すると、
#   そこに並んだ行が過去メニューの一覧になります。行を足す＝月を追加、
#   行を消す（または「有効」を空にする）＝月を削除、です。コードの修正は不要です。
#
#   管理用シートの形式（1行目は見出し）:
#       月      | URL                                   | 有効
#       2603    | https://docs.google.com/spreadsheets/… | ○
#       2604    | https://docs.google.com/spreadsheets/… | ○
#   ・「月」は 2604 のような年月4桁（26年4月）。表示用なので他の書き方でも動きます。
#   ・「有効」は ○/はい/TRUE/1 で有効。空欄や × は読み込みません。列自体が無ければ全て有効。
#   ・管理用シートも「リンクを知っている全員（閲覧者）」にしてください。
#
#   HISTORY_REGISTRY_URL が空の場合は、下の HISTORY_SHEET_URLS を使います。
# ============================================================================
HISTORY_REGISTRY_URL = ''

#   左の名前は目印です。実際の月は取り込んだデータの名称欄（例:26年4月1日）から
#   自動判定して表示するので、多少ずれていても判定には影響しません。
HISTORY_SHEET_URLS = [
    ('2604', 'https://docs.google.com/spreadsheets/d/1xJQRuCBesO6dqTdLjBjx1QIZQ3BA_fjC0XNT_nV1mBA/edit?gid=1390280937#gid=1390280937'),
    ('2605', 'https://docs.google.com/spreadsheets/d/1_KLuG2AqF37fNSskyP-BrHIUKoJQtpeDISvpqChBPBo/edit?gid=1241683169#gid=1241683169'),
    ('2606', 'https://docs.google.com/spreadsheets/d/1BKW8BzkUujyIPbrmXo9mgzc5Zr5Pi6H2n-KwOT5ELCk/edit?gid=66760815#gid=66760815'),
    ('追加1', 'https://docs.google.com/spreadsheets/d/1nFthViWDJ76XbRBJ6Zriwel1hGXovpI_TGL5AyTjGSU/edit?gid=748510641#gid=748510641'),
    ('追加2', 'https://docs.google.com/spreadsheets/d/14p8krKoARZz1cv7ixURUxg_tdSHgoww3esS5EU-GelA/edit?gid=1263604096#gid=1263604096'),
    ('追加3', 'https://docs.google.com/spreadsheets/d/1Hl8USvY6nb0czO_nBksLJXkXIqIVhitRrzpAnpyQHZ8/edit?gid=2107519398#gid=2107519398'),
]

# ============================================================================
# ★ 過去メニューブック（月ごとのタブ「26年12月」など） ★
#   過去メニューを1つのブックにまとめたもの。チェック対象の月より前の月のタブ（「26年12月」「26年11月」…）を
#   新しいほうから順に読みます（新しい順に HISTORY_LOOKBACK_MONTHS か月分まで。途中でタブが無い月に当たったら、そこで止めます）。
#   月が増えたら、ブックに「27年1月」のようにタブを足すだけです（設定シートの「履歴」タブは要りません）。
#   URLは設定シートの「参照先」タブ（名前＝過去メニューブック）で差し替えられます。
#   このブックが読めないときは、従来の設定シートの「履歴」タブ→コード内の一覧の順に使います。
# ============================================================================
HISTORY_BOOK_URL = 'https://docs.google.com/spreadsheets/d/18LZOZaVT9bPKfwoaIVU5yu5hHDxyRKTls5IGTNB6rgE/edit?gid=0#gid=0'
HISTORY_TAB_FORMAT = '{yy}年{m}月'
HISTORY_LOOKBACK_MONTHS = 6

# ============================================================================
# ★ 野菜の使用間隔（No.30）のシート ★
#   担当者が直して社内で共有している「FDメニュールール（野菜）」のタブを、そのまま読みます。
#   （設定シートに移さず、元のシートを見に行きます。シートの形は変えなくてOK）
#   読めなかったとき・読み取れなかったときは、コード内の表で判定し、画面に出します。
# ============================================================================
VEG_TIER_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY/edit?gid=1671677088#gid=1671677088'

# ============================================================================
# ★ 新商品・終売のシート（月ごとのタブ「27年2月」など） ★
#   担当者が月ごとに「■新商品」「■切替」「■値上げ」「■終売」をまとめているブック。
#   チェック対象の月と、それ以前のタブをすべて読み、「■終売」の欄の商品ID（MLのもの）を終売として扱います。
#   （設定シートの「終売」タブは、このブックが読めないときの保険になります）
#   URLは設定シートの「参照先」タブ（名前：新商品・終売ブック）でも指定できます。
# ============================================================================
DISC_BOOK_URL = 'https://docs.google.com/spreadsheets/d/1PdY1Ibwwl7C3apPGEtTn0sG6KCVqWv0AYj8d_ogrZqY/edit?gid=167806867#gid=167806867'

MASTER_META = {
    'veg':       ('野菜マスタ', 'csv',  '野菜マスタ_テンプレート.csv', 'No.9 / No.17'),
    'seasoning': ('調味料',     'csv',  '調味料.csv',                  '確認アラート'),
    'shoku':     ('食材データ', 'xlsx', '食材データ.xlsx',             'No.12 / No.21 / No.14'),
}

ACCENT = '#B4622F'

st.set_page_config(page_title='メニュー違反チェック', page_icon='🍱', layout='wide')

st.markdown(
    """
    <style>
      /* 余白を詰めて情報密度を上げる */
      .block-container { padding-top: 2.2rem; padding-bottom: 2rem; max-width: 1500px; }
      /* 見出し */
      h1 { font-size: 1.45rem !important; font-weight: 700 !important;
           letter-spacing: .01em; margin-bottom: .1rem !important; }
      h2 { font-size: 1.05rem !important; font-weight: 600 !important; }
      h3 { font-size: .92rem !important; font-weight: 600 !important; }
      .app-sub { color:#6B7280; font-size:.8rem; margin:0 0 1.1rem 0; }
      /* KPI カード */
      div[data-testid="stMetric"] {
        background:#FFFFFF; border:1px solid #E5E7EB; border-radius:8px;
        padding:.6rem .85rem;
      }
      div[data-testid="stMetricLabel"] p {
        font-size:.72rem !important; color:#6B7280 !important; font-weight:500 !important;
      }
      div[data-testid="stMetricValue"] {
        font-size:1.45rem !important; font-weight:650 !important; color:#111827 !important;
      }
      /* タブ */
      button[data-baseweb="tab"] { font-size:.85rem !important; padding:.35rem .1rem !important; }
      /* 表・入力まわりの文字 */
      div[data-testid="stDataFrame"] { font-size:.82rem; }
      .stCaption, div[data-testid="stCaptionContainer"] p { font-size:.75rem !important; }
      /* マスタ・過去メニューの接続状態（1行表示） */
      .statusline { font-size:.78rem; margin:.15rem 0; color:#374151; }
      .statusline b { font-weight:600; color:#111827; margin-right:.2rem; }
      .ms-ok { color:#15803D; } .ms-ng { color:#B45309; }
      .muted { color:#9CA3AF; }
      /* 入力の折りたたみ見出し */
      details summary p { font-size:.9rem !important; font-weight:600 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

TMP_DIR = tempfile.mkdtemp(prefix='menu_check_')

_SHEET_ID_RE = re.compile(r'/spreadsheets/d/([A-Za-z0-9_-]+)')
_DRIVE_FILE_RE = re.compile(r'drive\.google\.com/file/d/([A-Za-z0-9_-]+)')
_GID_RE = re.compile(r'[#&?]gid=(\d+)')


# ----------------------------------------------------------------------------
# ユーティリティ
# ----------------------------------------------------------------------------
def save_upload(uploaded, subdir=''):
    """アップロードされたファイルを一時ディレクトリに保存し、そのパスを返す。
    menu_checker 側のローダーはすべて『ファイルパス』を受け取る設計のため、
    UploadedFile をそのまま渡さずここで実体化する。"""
    if uploaded is None:
        return None
    d = os.path.join(TMP_DIR, subdir) if subdir else TMP_DIR
    os.makedirs(d, exist_ok=True)
    path = os.path.join(d, uploaded.name)
    with open(path, 'wb') as f:
        f.write(uploaded.getbuffer())
    return path


def gsheet_export_url(url, fmt='xlsx'):
    """共有URLをダウンロード用URLに変換する（スプレッドシート／ドライブのファイル）。"""
    s = str(url)
    m = _DRIVE_FILE_RE.search(s)
    if m:
        return f'https://drive.google.com/uc?export=download&id={m.group(1)}'
    m = _SHEET_ID_RE.search(s)
    if not m:
        raise ValueError('GoogleスプレッドシートまたはGoogleドライブのURLではありません')
    sheet_id = m.group(1)
    if fmt == 'csv':
        g = _GID_RE.search(s)
        return (f'https://docs.google.com/spreadsheets/d/{sheet_id}'
                f'/export?format=csv&gid={g.group(1) if g else "0"}')
    return f'https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx'


def gviz_csv_url(url):
    """1タブをCSVで取得する代替エンドポイント（/export が空を返す場合のフォールバック）。"""
    m = _SHEET_ID_RE.search(str(url))
    if not m:
        raise ValueError('GoogleスプレッドシートのURLではありません')
    g = _GID_RE.search(str(url))
    return (f'https://docs.google.com/spreadsheets/d/{m.group(1)}'
            f'/gviz/tq?tqx=out:csv&gid={g.group(1) if g else "0"}')


FETCH_TIMEOUT = 20   # 1件あたりの取得タイムアウト（秒）。長すぎると起動が固まるため短めにする


def _download(url, timeout=None):
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(req, timeout=timeout or FETCH_TIMEOUT) as res:
        data = res.read()
    head = data[:200].lstrip().lower()
    if head.startswith(b'<!doctype html') or head.startswith(b'<html'):
        raise PermissionError('HTMLが返ってきました（共有設定が不十分な可能性があります）')
    if not data.strip():
        raise ValueError('中身が空でした')
    return data


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_master_bytes(url, fmt):
    """マスタの中身をダウンロードして bytes で返す（1時間キャッシュ）。
    /export が空を返す場合は gviz、ドライブのファイルは別ドメインにフォールバックする。"""
    try:
        return _download(gsheet_export_url(url, fmt))
    except (PermissionError, ValueError, urllib.error.HTTPError) as first_err:
        if fmt == 'csv' and _SHEET_ID_RE.search(str(url)):
            try:
                return _download(gviz_csv_url(url))
            except Exception:  # noqa: BLE001
                pass
        m = _DRIVE_FILE_RE.search(str(url))
        if m:
            try:
                return _download(f'https://drive.usercontent.google.com/download'
                                 f'?id={m.group(1)}&export=download')
            except Exception:  # noqa: BLE001
                pass
        raise PermissionError(
            f'読み込めませんでした（{first_err}）。共有設定を'
            '「リンクを知っている全員（閲覧者）」にしてください。') from first_err


# 設定シートの中でマスタのタブを探すときのタブ名（完全一致を優先、次に部分一致）
MASTER_TAB_HINTS = {
    'veg':       (('野菜マスタ_テンプレート', '野菜マスタ', '野菜の色'), ()),
    'seasoning': (('調味料',), ('該当',)),
}
SHOKU_MARKER_TAB = '調理法（当日揚げ）'   # 食材データのブックにある目印のタブ


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_book_xlsx(book_url):
    """設定シート全体をxlsxで取得して bytes で返す（1時間キャッシュ）。"""
    m = _SHEET_ID_RE.search(str(book_url))
    if not m:
        raise ValueError('設定シートのURLが正しくありません')
    return _download(f'https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx',
                     timeout=60)


def _find_master_tab(sheet_names, hints, excludes):
    for h in hints:                       # ①完全一致
        if h in sheet_names:
            return h
    for h in hints:                       # ②部分一致（「…のコピー」など）
        for n in sheet_names:
            if h in n and not any(x in n for x in excludes):
                return n
    return None


def master_from_settings(key):
    """設定シートのタブからマスタを作る。見つかれば (パス, 状態メッセージ, True)、
    設定シートが読めない／該当タブが無い場合は None（旧URLにフォールバックする）。"""
    url = (SETTINGS_BOOK_URL or '').strip()
    if not url:
        return None
    try:
        xl = pd.ExcelFile(io.BytesIO(fetch_book_xlsx(url)))
    except Exception:  # noqa: BLE001
        return None
    label, fmt, filename, rules = MASTER_META[key]
    path = os.path.join(TMP_DIR, filename)
    if key == 'shoku':
        if SHOKU_MARKER_TAB not in xl.sheet_names:
            return None
        with open(path, 'wb') as f:
            f.write(fetch_book_xlsx(url))
        return path, f'{label}（{rules}）＝設定シート', True
    hints, excludes = MASTER_TAB_HINTS[key]
    tab = _find_master_tab(xl.sheet_names, hints, excludes)
    if not tab:
        return None
    try:
        df = xl.parse(tab, header=0, dtype=str)
    except Exception:  # noqa: BLE001
        return None
    df = df.dropna(how='all')
    if not len(df):
        return None
    df.to_csv(path, index=False)
    return path, f'{label}（{rules}）＝設定シート「{tab}」', True


def resolve_master(key):
    """マスタ1つ分を解決して (パス, 状態メッセージ, 成否) を返す。
    設定シートにタブがあればそれを使い、無ければ MASTER_SHEET_URLS の旧URLから読む。"""
    label, fmt, filename, rules = MASTER_META[key]
    got = master_from_settings(key)
    if got:
        return got
    url = (MASTER_SHEET_URLS.get(key) or '').strip()
    if not url:
        return None, f'{label}：設定シートにタブがなく、URLも未設定です', False
    try:
        data = fetch_master_bytes(url, fmt)
    except PermissionError as e:
        return None, f'{label}：{e}', False
    except (urllib.error.URLError, ValueError, TimeoutError) as e:
        return None, f'{label}：取得に失敗（{e}）', False
    path = os.path.join(TMP_DIR, filename)
    if fmt == 'csv' and data[:2] == b'PK':
        # 実体がxlsxでも読めるようCSVに変換して保存する
        try:
            pd.read_excel(io.BytesIO(data)).to_csv(path, index=False)
        except Exception as e:  # noqa: BLE001
            return None, f'{label}：Excel形式の変換に失敗（{e}）', False
    else:
        with open(path, 'wb') as f:
            f.write(data)
    old_note = '（設定シートにタブが無いため旧URLから）' if (SETTINGS_BOOK_URL or '').strip() else ''
    return path, f'{label}（{rules}）{old_note}', True


def resolve_veg_tier():
    """野菜の使用間隔シートを取得して (パス or None, チップHTML) を返す。"""
    url, from_refs = ref_url('野菜の使用間隔', VEG_TIER_SHEET_URL)
    url = (url or '').strip()
    if not url:
        return None, '<span class="muted">野菜の使用間隔：コード内の表で判定</span>'
    try:
        data = fetch_master_bytes(url, 'csv')
        path = os.path.join(TMP_DIR, '野菜の使用間隔.csv')
        with open(path, 'wb') as f:
            f.write(data)
        entries, _flex, _notes = mc.load_veg_tier_csv(path)
        if not entries:
            raise ValueError('判定対象の野菜を読み取れませんでした')
    except Exception as e:  # noqa: BLE001
        return None, (f'<span class="ms-ng">▲ 野菜の使用間隔：シートを読めませんでした（{e}）。'
                      'コード内の表で判定します</span>')
    return path, (f'<span class="ms-ok">● 野菜の使用間隔（No.30）＝シート（{len(entries)}品目'
                  f'{"・設定シートの参照先" if from_refs else ""}）</span>')


def resolve_discontinued(months):
    """新商品・終売ブックの、対象月以前のタブを読んで ({タブ名: 行のリスト} or None, チップHTML) を返す。
    読めない／月が分からないときは None（設定シートの『終売』タブで動く）。"""
    import unicodedata
    url, from_refs = ref_url('新商品・終売ブック', DISC_BOOK_URL)
    url = (url or '').strip()
    if not url:
        return None, ''
    months = [(int(y), int(m)) for y, m in months]
    if not months:
        return None, '<span class="muted">終売：月が分かると、新商品・終売ブックを読みます</span>'
    try:
        xl = pd.ExcelFile(io.BytesIO(fetch_book_xlsx(url)))
    except Exception as e:  # noqa: BLE001
        return None, (f'<span class="ms-ng">▲ 終売：新商品・終売ブックを読めませんでした（{e}）。'
                      '設定シートの「終売」タブで判定します</span>')
    limit = max(y * 12 + m for y, m in months)
    tabs = []
    for name in xl.sheet_names:
        mm = re.match(r'^\s*(\d{2})年\s*(\d{1,2})月', unicodedata.normalize('NFKC', name))
        if mm and int(mm.group(1)) * 12 + int(mm.group(2)) <= limit:
            tabs.append((int(mm.group(1)) * 12 + int(mm.group(2)), name))
    tabs.sort()
    rows = {}
    for _k, name in tabs:
        try:
            df = xl.parse(name, header=None, dtype=str).fillna('')
            rows[name] = df.values.tolist()
        except Exception:  # noqa: BLE001
            continue
    target_names = [f'{y}年{m}月' for y, m in months]
    miss = [t for t in target_names
            if not any(unicodedata.normalize('NFKC', n).replace(' ', '').startswith(t) for n in rows)]
    note = '・設定シートの参照先' if from_refs else ''
    if not rows:
        return None, ('<span class="ms-ng">▲ 終売：新商品・終売ブックに「◯◯年◯月」のタブが見つかりません。'
                      '設定シートの「終売」タブで判定します</span>')
    chip = (f'<span class="ms-ok">● 終売＝新商品・終売ブック（{len(rows)}タブ：{"・".join(rows)}{note}）</span>')
    if miss:
        chip += (f'<span class="ms-ng">▲ 終売：{"・".join(miss)}のタブがありません'
                 '（それ以前のタブの終売だけで判定します）</span>')
    return rows, chip


def detect_target_months(uploaded_files):
    """食材CSVの名称欄（例：高齢者 S・M 27年2月1日(月)の昼）から [(西暦下2桁, 月)] を拾う。"""
    found = set()
    for f in uploaded_files or []:
        try:
            raw = f.getvalue()
        except Exception:  # noqa: BLE001
            continue
        for enc in ('utf-8-sig', 'cp932'):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                text = ''
        for yy, m in re.findall(r'(\d{2})年(\d{1,2})月\d{1,2}日', text):
            if 1 <= int(m) <= 12:
                found.add((int(yy), int(m)))
    return sorted(found)


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_frame_csv(book_url, yy, month, gid):
    """月の商品枠タブを取得して (CSVのbytes, 取得方法) を返す（1時間キャッシュ）。
    ①タブ名で取得（gviz）→ ②gidで取得。どちらも「商品枠の行が読めた」ものだけ採用する。
    ※gvizはタブ名が無いと先頭のタブを返すため、中身に『N月』が含まれるかも確認する。"""
    m = _SHEET_ID_RE.search(str(book_url))
    if not m:
        raise ValueError('商品枠ブックのURLが正しくありません')
    sid = m.group(1)
    tab = FRAME_TAB_FORMAT.format(yy=yy, m=month)
    tries = [('タブ名「%s」' % tab,
              f'https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&sheet='
              + urllib.parse.quote(tab))]
    if gid:
        tries.append((f'gid={gid}',
                      f'https://docs.google.com/spreadsheets/d/{sid}/export?format=csv&gid={gid}'))
    errs = []
    for how, url in tries:
        try:
            data = _download(url)
            path = os.path.join(TMP_DIR, f'_probe_{yy}_{month}.csv')
            with open(path, 'wb') as fh:
                fh.write(data)
            entries, _notes = mc.load_product_frame_csv(path)
            if not entries:
                raise ValueError('商品の行が見つかりません')
            text = data.decode('utf-8-sig', errors='ignore')
            if f'{month}月' not in text:
                raise ValueError(f'中身に「{month}月」が無く、別のタブの可能性があります')
            return data, how
        except Exception as e:  # noqa: BLE001
            errs.append(f'{how}：{e}')
    raise PermissionError('／'.join(errs))


REFS_TAB = '参照先'


def settings_refs():
    """設定シートの「参照先」タブ（名前, URL）を {名前: URL} で返す。無い・読めない・形が違うときは {}。"""
    url = (SETTINGS_BOOK_URL or '').strip()
    if not url:
        return {}
    try:
        text = fetch_settings_csv(url, REFS_TAB).decode('utf-8-sig', errors='ignore')
        import csv as _csv
        rows = list(_csv.reader(io.StringIO(text)))
    except Exception:  # noqa: BLE001
        return {}
    # gviz はタブ名が無いと先頭のタブを返すため、見出しが『名前, URL』かを確かめる
    if not rows or [c.strip() for c in rows[0][:2]] != ['名前', 'URL']:
        return {}
    out = {}
    for r in rows[1:]:
        if len(r) >= 2 and r[0].strip() and _SHEET_ID_RE.search(r[1] or ''):
            out[r[0].strip()] = r[1].strip()
    return out


def ref_url(name, default):
    """設定シートの「参照先」タブにあればそのURL、無ければコード内の既定URL。(URL, 参照先タブから取ったか) を返す。"""
    u = settings_refs().get(name)
    return (u, True) if u else (default, False)


def resolve_frames(months, manual=None):
    """月ごとの商品枠を解決して ({月: パス}, チップ, 失敗した[(yy, 月)]) を返す。"""
    manual = manual or {}
    paths, chips, failed = {}, [], []
    book_url, from_refs = ref_url('商品枠ブック', FRAME_BOOK_URL)
    same_book = (_SHEET_ID_RE.search(book_url or '') or [None, 1])[1] == (_SHEET_ID_RE.search(FRAME_BOOK_URL) or [None, 2])[1]
    for yy, mo in months:
        tab = FRAME_TAB_FORMAT.format(yy=yy, m=mo)
        if (yy, mo) in manual:
            paths[mo] = manual[(yy, mo)]
            chips.append(f'<span class="ms-ok">● 商品枠 {tab}（手動指定）</span>')
            continue
        try:
            data, how = fetch_frame_csv(book_url, yy, mo, FRAME_SHEET_GIDS.get((yy, mo)) if same_book else None)
        except (PermissionError, ValueError, urllib.error.URLError, TimeoutError) as e:
            failed.append((yy, mo))
            chips.append(f'<span class="ms-ng">▲ 商品枠 {tab}：読めませんでした（{e}）</span>')
            continue
        path = os.path.join(TMP_DIR, f'商品枠_{yy}_{mo}.csv')
        with open(path, 'wb') as fh:
            fh.write(data)
        paths[mo] = path
        chips.append(f'<span class="ms-ok">● 商品枠 {tab}（{how}で取得{"・設定シートの参照先" if from_refs else ""}）</span>')
    return paths, chips, failed


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_settings_csv(book_url, tab):
    """設定シートの1タブをCSVで取得して bytes で返す（1時間キャッシュ）。"""
    m = _SHEET_ID_RE.search(str(book_url))
    if not m:
        raise ValueError('設定シートのURLが正しくありません')
    url = (f'https://docs.google.com/spreadsheets/d/{m.group(1)}/gviz/tq?tqx=out:csv&sheet='
           + urllib.parse.quote(tab))
    return _download(url)


def resolve_settings():
    """設定シートを解決して ({タブ名: パス}, チップ) を返す。URL未設定なら何もしない。"""
    url = (SETTINGS_BOOK_URL or '').strip()
    if not url:
        return {}, ['<span class="muted">設定シート：未設定（コードの既定値で動作）</span>']
    paths, ng = {}, []
    for tab in SETTINGS_TABS + SETTINGS_EXTRA_TABS + SETTINGS_OPTIONAL_TABS:
        try:
            data = fetch_settings_csv(url, tab)
            path = os.path.join(TMP_DIR, f'設定_{tab}.csv')
            with open(path, 'wb') as fh:
                fh.write(data)
            if tab == '終売':                # 見出し行があるか確認
                mc.load_discontinued_csv(path)
            else:
                _rows = mc.load_settings_csv(path)
                if tab in SETTINGS_OPTIONAL_TABS:
                    # タブ名が無いと、Googleは先頭のタブを返す。このタブの項目が1つも無ければ「まだ作っていない」と見なす
                    _spec = {lab: t for lab, t, *_r in getattr(mc, 'SETTINGS_SPEC', [])}
                    if not any(_spec.get(lab) == tab for lab, _v, _n in _rows):
                        continue
            paths[tab] = path
        except Exception as e:  # noqa: BLE001
            if tab not in SETTINGS_OPTIONAL_TABS:
                ng.append(f'{tab}（{e}）')
    chips = []
    if paths:
        chips.append(f'<span class="ms-ok">● 設定シート（{"・".join(paths)}）</span>')
    if ng:
        chips.append('<span class="ms-ng">▲ 設定シート：' + '／'.join(ng)
                     + '。読めなかったタブは既定値で動きます</span>')
    return paths, chips


def history_label(code):
    """'2604' → '26年4月' のように読みやすくする。解釈できなければそのまま返す。"""
    m = re.fullmatch(r'(\d{2})(\d{2})', str(code))
    return f'{m.group(1)}年{int(m.group(2))}月' if m else str(code)


def detect_history_month(data_bytes):
    """取り込んだCSVの名称欄（例:高齢者 S・M 26年4月1日(月)の昼【M】）から
    '26年4月' を取り出す。コード側の名前が実態とずれていても正しく表示するため。"""
    try:
        head = pd.read_csv(io.BytesIO(data_bytes), usecols=['名称'], nrows=300, dtype=str)
    except Exception:  # noqa: BLE001
        return None
    ext = head['名称'].astype(str).str.extract(r'(\d{2})年\s*(\d{1,2})月').dropna()
    if not len(ext):
        return None
    return f'{ext.iloc[0, 0]}年{int(ext.iloc[0, 1])}月'


_TRUE_WORDS = {'○', '◯', '〇', 'o', 'O', '有効', 'はい', 'yes', 'YES', 'true', 'TRUE',
               '1', '1.0', 'y', 'Y', '✓'}


@st.cache_data(ttl=600, show_spinner=False)
def load_history_registry(url):
    """管理用スプレッドシート（URL直指定）から [(月ラベル, URL), ...] を読む。"""
    return parse_history_registry(fetch_master_bytes(url, 'csv'))


def parse_history_registry(data):
    """管理用の表（CSVのbytes）から [(月ラベル, URL), ...] を読む。
    列名は「月」「URL」「有効」を想定するが、見つからない場合は
    1列目=月・URLらしき列=URL として推定する。"""
    df = pd.read_csv(io.BytesIO(data), dtype=str).fillna('')
    if df.empty:
        return []
    cols = {str(c).strip(): c for c in df.columns}

    def pick(*names):
        for n in names:
            for c in cols:
                if n in c:
                    return cols[c]
        return None

    c_url = pick('URL', 'url', 'リンク')
    if c_url is None:   # URLらしい値が最も多い列を採用
        c_url = max(df.columns, key=lambda c: df[c].astype(str).str.contains('docs.google').sum())
    c_month = pick('月', 'ラベル', '名前') or df.columns[0]
    c_on = pick('有効', '使用', 'ON')

    out = []
    for _, r in df.iterrows():
        u = str(r[c_url]).strip()
        if 'docs.google' not in u and 'drive.google' not in u:
            continue
        if c_on is not None and str(r[c_on]).strip() not in _TRUE_WORDS:
            continue
        out.append((str(r[c_month]).strip() or '過去メニュー', u))
    return out


def history_sources():
    """過去メニューの一覧を返す。設定シートのタブ「履歴」→管理用シート→コード内の一覧の順に使う。"""
    url = (HISTORY_REGISTRY_URL or '').strip()
    book = (SETTINGS_BOOK_URL or '').strip()
    if not url and book:
        try:
            rows = parse_history_registry(fetch_settings_csv(book, SETTINGS_HISTORY_TAB))
        except Exception as e:  # noqa: BLE001
            return list(HISTORY_SHEET_URLS), f'設定シートのタブ「履歴」を読めませんでした（{e}）。コード内の一覧を使用します。'
        if not rows:
            return (list(HISTORY_SHEET_URLS),
                    '設定シートのタブ「履歴」に有効な行がありません（タブが無い可能性があります）。コード内の一覧を使用します。')
        return rows, None
    if not url:
        return list(HISTORY_SHEET_URLS), None
    try:
        rows = load_history_registry(url)
    except Exception as e:  # noqa: BLE001
        return list(HISTORY_SHEET_URLS), f'管理用シートを読めませんでした（{e}）。コード内の一覧を使用します。'
    if not rows:
        return list(HISTORY_SHEET_URLS), '管理用シートに有効な行がありません。コード内の一覧を使用します。'
    return rows, None


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_history_tab(book_url, yy, month):
    """過去メニューブックの月のタブ「26年12月」をCSVで取得して bytes で返す（1時間キャッシュ）。
    gviz はタブ名が無いと先頭のタブを返すため、中身の名称欄の月が一致するかも確認する。"""
    m = _SHEET_ID_RE.search(str(book_url))
    if not m:
        raise ValueError('過去メニューブックのURLが正しくありません')
    tab = HISTORY_TAB_FORMAT.format(yy=yy, m=month)
    data = _download(f'https://docs.google.com/spreadsheets/d/{m.group(1)}/gviz/tq?tqx=out:csv&sheet='
                     + urllib.parse.quote(tab), timeout=60)
    detected = detect_history_month(data)
    if detected != f'{int(yy):02d}年{int(month)}月':
        raise LookupError(f'タブ「{tab}」が見つかりません')
    return data


def history_from_book(book_url, from_refs, months):
    """過去メニューブックから、チェック対象の月より前の月のタブを新しいほうから順に読む。
    (パス一覧, 状態メッセージ一覧, 月ラベル一覧) を返す。1つも読めなければ (None, 理由) を返す。"""
    first = min(int(y) * 12 + int(m) - 1 for y, m in months)   # 月を通し番号にした、チェック対象の最初の月
    got, miss_in_row, errs = [], 0, []
    for k in range(1, HISTORY_LOOKBACK_MONTHS + 4):      # 直近の月にタブが無い場合の余裕として3か月分多く探す
        if len(got) >= HISTORY_LOOKBACK_MONTHS:
            break
        idx = first - k
        yy, mo = idx // 12, idx % 12 + 1
        try:
            data = fetch_history_tab(book_url, f'{yy:02d}', mo)
        except LookupError:
            miss_in_row += 1
            errs.append(f'{yy:02d}年{mo}月')
            if got:
                break          # 見つかったあとでタブが無い月に当たったら、そこで止める
            if not got and k >= 3:
                break          # 直近3か月にタブが無ければ、このブックには無いとみなす
            continue
        except Exception as e:  # noqa: BLE001
            return None, f'過去メニューブックを読めませんでした（{e}）'
        miss_in_row = 0
        got.append((yy, mo, data))
    if not got:
        return None, '過去メニューブックに、チェック対象の月より前の「◯◯年◯月」のタブが見つかりません'
    got.reverse()
    paths, msgs, labels = [], [], []
    for yy, mo, data in got:
        path = os.path.join(TMP_DIR, f'履歴_{yy:02d}_{mo}メニュー.csv')
        with open(path, 'wb') as f:
            f.write(data)
        paths.append(path)
        label = f'{yy:02d}年{mo}月'
        labels.append(label)
        msgs.append((True, label))
    # 直前の月のタブが無いときは知らせる
    prev_idx = first - 1
    if (got[-1][0] * 12 + got[-1][1] - 1) != prev_idx:
        msgs.append((False, f'{prev_idx // 12:02d}年{prev_idx % 12 + 1}月：過去メニューブックにタブがありません（それ以前の月だけを使います）'))
    if from_refs:
        msgs.insert(0, (True, '過去メニューブック（設定シートの参照先）'))
    return paths, msgs, labels


def resolve_history(months=()):
    """過去メニューを取得して一時ファイルに書き出し、(パス一覧, 状態メッセージ一覧, 月ラベル一覧) を返す。
    過去メニューブック（月ごとのタブ）→設定シートの「履歴」タブ→コード内の一覧の順に使う。"""
    url, from_refs = ref_url('過去メニューブック', HISTORY_BOOK_URL)
    url = (url or '').strip()
    months = [(int(y), int(m)) for y, m in (months or [])]
    note = None
    if url and not months:
        return [], [(True, '月が分かると、過去メニューブックを読みます')], []
    if url:
        got = history_from_book(url, from_refs, months)
        if got[0] is not None:
            return got
        note = got[1]
    paths, msgs, labels = _resolve_history_old()
    if note:
        msgs.insert(0, (False, note + '。設定シートの「履歴」タブ（なければコード内の一覧）で代わりに読みます'))
    return paths, msgs, labels


def _resolve_history_old():
    """旧方式：過去メニューを取得して一時ファイルに書き出し、
    (パス一覧, 状態メッセージ一覧, 月ラベル一覧) を返す。"""
    paths, msgs, labels = [], [], []
    sources, note = history_sources()
    if note:
        msgs.append((False, note))
    for code, url in sources:
        url = (url or '').strip()
        if not url:
            continue
        label = history_label(code)
        try:
            data = fetch_master_bytes(url, 'csv')
        except Exception as e:  # noqa: BLE001
            msgs.append((False, f'{label}：取得に失敗（{e}）'))
            continue
        # 実データから月を判定し、コード側の名前より優先して表示する
        detected = detect_history_month(data)
        if detected:
            label = detected
        safe = re.sub(r'[^0-9A-Za-z一-龥ぁ-んァ-ヶ]', '_', str(code)) or f'hist{len(paths)}'
        path = os.path.join(TMP_DIR, f'{safe}メニュー.csv')
        with open(path, 'wb') as f:
            f.write(data)
        paths.append(path)
        msgs.append((True, label))
        labels.append(label)
    return paths, msgs, labels


def parse_month_slot(filename):
    """ファイル名から (月, '昼'|'夜') を推定する。'7月昼.csv' → (7, '昼')。"""
    name = os.path.basename(str(filename))
    m = re.search(r'(\d{1,2})\s*月', name)
    month = int(m.group(1)) if m else None
    if '昼' in name:
        slot = '昼'
    elif '夜' in name or '夕' in name:
        slot = '夜'
    else:
        slot = None
    return month, slot


def date_sort_key(v):
    return mc._date_sort_key(v)


# ----------------------------------------------------------------------------
# ヘッダ
# ----------------------------------------------------------------------------
st.markdown('# 高齢者向け弁当 メニュー違反チェック')
st.markdown(
    '<p class="app-sub">メニュー構成ルールに照らして違反候補を抽出し、'
    'レシピ単位の代替え案を提示します。</p>',
    unsafe_allow_html=True)

# ----------------------------------------------------------------------------
# 入力（1カラム・上部にまとめる）
#   結果が出たあとは自動でたたむ
# ----------------------------------------------------------------------------
with st.expander('入力ファイルと設定', expanded=('result' not in st.session_state)):
    u1, u2 = st.columns(2)
    with u1:
        menu_xlsx = st.file_uploader(
            'メニューワークブック（任意）', type=['xlsx'],
            help='「N月昼夕」「N月栄養価」シートがあれば、枠（メイン/サブ/副菜/サラダ）と'
                 '栄養価をそちらから読みます。無い場合は食材CSVから復元します。')
    with u2:
        day_csvs = st.file_uploader(
            '食材CSV（チェック対象・必須／複数可）', type=['csv'], accept_multiple_files=True,
            help='例：7月昼.csv / 7月夜.csv、または 2607MLメニュー.csv のような'
                 '「S・M混在・昼夜1ファイル」形式。中身から月・昼夜・サイズを判定します。'
                 'アップロードした月だけが判定対象になります。')

    # ---- マスタ・過去メニューの接続状態 ----
    #   ここで取得しに行くと、ページを開くたびに9ファイル分のダウンロードが走り、
    #   画面が表示されるまで固まる（Streamlit Cloudでは起動失敗に見える）。
    #   そのため取得は「チェックを実行」時か、明示的に確認ボタンを押したときだけ行う。
    status = st.session_state.get('conn_status')
    if status:
        st.markdown(
            '<div class="statusline"><b>マスタ</b>　' + '　'.join(status['master_chips']) + '</div>'
            '<div class="statusline"><b>過去メニュー</b>　' + '　'.join(status['hist_chips'])
            + '　<span class="muted">※判定には使わず、代替え案の候補にのみ使用</span></div>'
            + '<div class="statusline"><b>設定</b>　' + '　'.join(status.get('settings_chips', [])) + '</div>'
            + '<div class="statusline"><b>商品枠</b>　'
            + ('　'.join(status.get('frame_chips', [])) or '<span class="muted">（月を判定できませんでした。食材CSVを入れて「チェックを実行」すると表示されます。CSVを入れても出る場合は、CSVの「名称」欄に「27年2月1日(月)」のような日付があるか確認してください）</span>')
            + '</div>',
            unsafe_allow_html=True)
    else:
        st.markdown(
            '<div class="statusline"><b>マスタ・過去メニュー</b>　'
            '<span class="muted">実行時にスプレッドシートから自動取得します'
            '（先に確認したい場合は右の「接続を確認」）</span></div>',
            unsafe_allow_html=True)

    o1, o2, o3, o4 = st.columns([1.1, 1.1, 1.6, 1.4])
    with o1:
        check_conn = st.button('接続を確認', use_container_width=True)
    with o2:
        if st.button('再読込', use_container_width=True):
            fetch_master_bytes.clear()
            fetch_frame_csv.clear()
            fetch_settings_csv.clear()
            load_history_registry.clear()
            st.session_state.pop('conn_status', None)
            st.rerun()
    with o3:
        use_ai = st.checkbox('No.1の酷似判定にAIを使う', value=False,
                             help='ANTHROPIC_API_KEY が設定されている場合のみ有効です。')
    with o4:
        run = st.button('チェックを実行', type='primary', use_container_width=True)

    # 手動アップロード欄は、接続確認で失敗したマスタがある場合だけ出す
    manual_paths = {}
    failed = (status or {}).get('master_failed', [])
    if failed:
        st.caption('取得できなかったマスタを手動で指定してください')
        m1, m2, m3 = st.columns(3)
        ups = {
            'veg': m1.file_uploader('野菜マスタ', type=['xlsx', 'csv'],
                                    disabled='veg' not in failed),
            'seasoning': m2.file_uploader('調味料', type=['csv'],
                                          disabled='seasoning' not in failed),
            'shoku': m3.file_uploader('食材データ', type=['xlsx'],
                                      disabled='shoku' not in failed),
        }
        for key, up in ups.items():
            if up is not None:
                manual_paths[key] = save_upload(up, 'master')

    manual_frames = {}
    frame_failed = (status or {}).get('frame_failed', [])
    if frame_failed:
        st.caption('取得できなかった月の商品枠シートは、そのタブをCSVで書き出して指定してください'
                   '（ファイル → ダウンロード → CSV）')
        for yy, mo in frame_failed:
            up = st.file_uploader(f'商品枠：{FRAME_TAB_FORMAT.format(yy=yy, m=mo)}',
                                  type=['csv'], key=f'frame_up_{yy}_{mo}')
            if up is not None:
                manual_frames[(yy, mo)] = save_upload(up, 'frame')


def load_sources(months=(), manual_frames=None):
    """マスタと過去メニューを取得し、状態を session_state に残して返す。
    ページ表示時ではなく、実行時・確認時にだけ呼ぶ。"""
    master_paths, master_failed, chips = {}, [], []
    for key in MASTER_META:
        path, msg, ok = resolve_master(key)
        master_paths[key] = path
        if not ok:
            master_failed.append(key)
        chips.append(f'<span class="{"ms-ok" if ok else "ms-ng"}">'
                     f'{"●" if ok else "▲"} {msg}</span>')
    veg_tier_path, veg_tier_chip = resolve_veg_tier()
    chips.append(veg_tier_chip)
    master_paths['veg_tier'] = veg_tier_path
    hist_paths, hist_msgs, hist_labels = resolve_history(list(months))
    hchips = [f'<span class="{"ms-ok" if ok else "ms-ng"}">'
              f'{"●" if ok else "▲"} {msg}</span>' for ok, msg in hist_msgs]
    frame_paths, frame_chips, frame_failed = resolve_frames(list(months), manual_frames)
    settings_paths, settings_chips = resolve_settings()
    disc_rows, disc_chip = resolve_discontinued(list(months))
    if disc_chip:
        settings_chips = list(settings_chips) + [disc_chip]
    master_paths['disc_rows'] = disc_rows
    st.session_state['conn_status'] = {
        'master_chips': chips, 'hist_chips': hchips, 'master_failed': master_failed,
        'frame_chips': frame_chips, 'frame_failed': frame_failed,
        'settings_chips': settings_chips,
    }
    return master_paths, hist_paths, hist_labels, frame_paths, settings_paths


if check_conn:
    with st.spinner('スプレッドシートに接続しています…'):
        load_sources(detect_target_months(day_csvs), manual_frames)
    st.rerun()

# ----------------------------------------------------------------------------
# 実行
# ----------------------------------------------------------------------------
if run:
    if menu_xlsx is None and not day_csvs:
        st.error('食材CSV（またはメニューワークブック）をアップロードしてください。')
        st.stop()

    with st.spinner('マスタ・過去メニューを取得しています…'):
        target_months = detect_target_months(day_csvs)
        master_paths, history_paths, history_labels, frame_paths, settings_paths = load_sources(
            target_months, manual_frames)
        master_paths.update(manual_paths)   # 手動指定があれば優先

    with st.spinner('チェック中…'):
        xlsx_path = save_upload(menu_xlsx)

        # 月・昼夜・サイズはCSVの中身（名称欄）から判定するため、パスの一覧を渡すだけでよい。
        # ファイル名に依存しないので、bentos_xxx.csv のような名前でも読み込める。
        # ただし menu_checker.py が古いとリストを受け取れないため、その場合は
        # 従来どおりファイル名から推定した {(月, 昼夜): パス} を渡す。
        content_split = hasattr(mc, '_split_day_csv')
        day_csv_paths = [] if content_split else {}
        night_csv_paths, unnamed = {}, []
        for f in (day_csvs or []):
            path = save_upload(f, 'daycsv')
            month, slot = parse_month_slot(f.name)
            if content_split:
                day_csv_paths.append(path)
            elif month and slot:
                day_csv_paths[(month, slot)] = path
            else:
                unnamed.append(f.name)
            if month and slot == '夜':
                night_csv_paths[month] = path

        if unnamed:
            st.warning(
                'menu_checker.py が古いため、ファイル名から月・昼夜を判定できないCSVを'
                'スキップしました：' + '、'.join(unnamed)
                + '。menu_checker.py を最新版に差し替えると、ファイル名に関係なく読み込めます。')

        # 過去メニューは過去メニューブック（参照先タブ）からの取得のみ（アップロード欄は無し）
        hist_paths = list(history_paths)

        ai_client = mc.get_anthropic_client() if use_ai else None
        if use_ai and ai_client is None:
            st.warning('ANTHROPIC_API_KEY が見つからないため、AI判定なしで実行します。')

        kwargs = {
            'night_csv_paths': night_csv_paths or None,
            'day_csv_paths': day_csv_paths or None,
            'veg_master_path': master_paths.get('veg'),
            'seasoning_csv_path': master_paths.get('seasoning'),
            'fried_master_path': master_paths.get('shoku'),
            'ai_client': ai_client,
            'history_csv_paths': hist_paths or None,
            'product_frame_paths': frame_paths or None,
            'settings_paths': ({k: v for k, v in (settings_paths or {}).items()
                                if not (k == '終売' and master_paths.get('disc_rows') is not None)} or None),
            'discontinued_book': master_paths.get('disc_rows'),
            'veg_tier_path': master_paths.get('veg_tier'),
        }
        # menu_checker.py が古い場合に落ちないよう、対応していない引数は落とす
        supported = set(inspect.signature(mc.run_all_checks).parameters)
        dropped = [k for k in kwargs if k not in supported]
        kwargs = {k: v for k, v in kwargs.items() if k in supported}

        try:
            combined, summary = mc.run_all_checks(xlsx_path, **kwargs)
        except Exception as e:  # noqa: BLE001
            st.error(f'チェック中にエラーが発生しました：{e}')
            st.stop()

        if 'settings_paths' in dropped and settings_paths:
            st.warning('menu_checker.py が設定シートに未対応のため、既定値で実行しました。'
                       'menu_checker.py も最新版に差し替えてください。')
        if 'product_frame_paths' in dropped:
            st.warning('menu_checker.py が月ごとの商品枠シートに未対応です（コード内の12月分で判定します）。'
                       'menu_checker.py も最新版に差し替えてください。')
        if 'history_csv_paths' in dropped and hist_paths:
            st.warning('menu_checker.py が過去メニューに未対応のため、履歴を使わずに実行しました。'
                       'menu_checker.py も最新版に差し替えてください。')

        out_path = os.path.join(TMP_DIR, '弁当メニューチェック_代替案付き.xlsx')
        rules_df = summary.get('rules')
        try:
            mc.write_report(combined, summary['n_days'], out_path, rules_df=rules_df)
        except TypeError:      # 旧 menu_checker.py（ルール一覧シート未対応）
            mc.write_report(combined, summary['n_days'], out_path)

    st.session_state['result'] = {
        'combined': combined, 'summary': summary,
        'out_path': out_path, 'history_labels': list(history_labels),
    }
    # 上の「マスタ・商品枠」の接続状態の行は、この実行より前に描画済みで1回前の状態のままなので、
    # 画面を描き直して最新にする（結果は session_state に保存済み）
    st.rerun()

# ----------------------------------------------------------------------------
# 結果表示
# ----------------------------------------------------------------------------
result = st.session_state.get('result')

if not result:
    st.info('上の「入力ファイルと設定」からファイルを指定し、「チェックを実行」を押してください。')
    st.stop()

combined = result['combined']
summary = result['summary']
out_path = result['out_path']
by_rule = summary['by_rule']

# ---- KPI ----
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric('違反候補', f'{summary["total"]:,}')
k2.metric('対象月', '、'.join(f'{m}月' for m in summary['months']) or '—')
k3.metric('検査日数', f'{summary["n_days"]}日')
k4.metric('該当ルール数', f'{len(by_rule)}件')
hist_labels = result.get('history_labels', [])
# チェック対象と同じ月が履歴に入っている場合は、実質の過去分が減るので注記する
target_months = set(summary['months'])
overlap = [x for x in hist_labels
           if (m := re.search(r'(\d+)月', x)) and int(m.group(1)) in target_months]
k5.metric('過去メニュー', '・'.join(hist_labels) if hist_labels else 'なし',
          help='違反判定には使わず、代替え案の候補と「直近いつ使ったか」の参照にのみ使います。'
               + ('　※' + '・'.join(overlap) + ' はチェック対象月と重複しています' if overlap else ''))


if overlap:
    st.warning('過去メニューの ' + '・'.join(overlap)
               + ' は、いまチェックしている月と同じです。実質の過去データが減るため、'
               '設定シートの「履歴」タブから外すか、別の月に差し替えることを検討してください。')

# ---- マスタ・設定の確認（担当者がシート側で直せるものを、結果の先頭に出す） ----
master_checks = summary.get('master_checks') or []
if master_checks:
    n_warn = sum(1 for lv, _ in master_checks if lv == '警告')
    with st.expander(f'マスタ・設定の確認（{len(master_checks)}件）'
                     + (f'　うち警告 {n_warn}件' if n_warn else ''), expanded=bool(n_warn)):
        st.caption('チェック結果ではなく、商品枠・マスタ側の設定に関するお知らせです。'
                   'シートを直すと、次回のチェックから反映されます。')
        for lv, msg in sorted(master_checks, key=lambda x: {'警告': 0, '注意': 1}.get(x[0], 2)):
            (st.warning if lv == '警告' else st.info)(msg)

st.write('')
rules_df = summary.get('rules')
has_rules = rules_df is not None and len(rules_df)
tabs = ['違反一覧', 'ルール別', '注記・出力'] + (['ルール定義'] if has_rules else [])
tab_objs = st.tabs(tabs)
tab_list, tab_rule, tab_note = tab_objs[0], tab_objs[1], tab_objs[2]
tab_def = tab_objs[3] if has_rules else None

# ---- 違反一覧 ----
with tab_list:
    if not len(combined):
        st.success('違反候補は見つかりませんでした。')
    else:
        view = combined.copy()
        f1, f2, f3 = st.columns([3, 1, 1])
        with f1:
            rule_opts = sorted(view['No'].unique())
            sel_rules = st.multiselect(
                'ルール', rule_opts, default=rule_opts,
                format_func=lambda n: f'No.{n} {mc.RULE_NAME_JP.get(n, "")}')
        with f2:
            slot_opts = [s for s in ['昼', '夜', '昼夜', '-'] if s in set(view['昼夜'])]
            sel_slots = st.multiselect('昼夜', slot_opts, default=slot_opts)
        with f3:
            month_opts = sorted({date_sort_key(v)[0] for v in view['日付']})
            sel_months = st.multiselect('月', month_opts, default=month_opts,
                                        format_func=lambda m: f'{m}月')

        view = view[view['No'].isin(sel_rules)]
        view = view[view['昼夜'].isin(sel_slots)]
        view = view[[date_sort_key(v)[0] in sel_months for v in view['日付']]]

        if len(view):
            slot_order = {'昼': 0, '昼夜': 1, '夜': 2, '-': 3}
            view = view.assign(
                _k=view['日付'].map(date_sort_key),
                _s=view['昼夜'].map(lambda x: slot_order.get(x, 9)),
            ).sort_values(['_k', '_s', 'No']).drop(columns=['_k', '_s']).reset_index(drop=True)

        st.caption(f'{len(view):,} / {len(combined):,} 件（日付順）')
        st.dataframe(
            view, use_container_width=True, hide_index=True, height=560,
            column_config={
                '日付': st.column_config.TextColumn('日付', width='small'),
                '昼夜': st.column_config.TextColumn('昼夜', width='small'),
                'No': st.column_config.NumberColumn('No', width='small', format='%d'),
                'ルール': st.column_config.TextColumn('ルール', width='medium'),
                '該当箇所': st.column_config.TextColumn('該当箇所', width='large'),
                '理由': st.column_config.TextColumn('理由', width='medium'),
                '修正提案': st.column_config.TextColumn('代替えメニュー', width='large'),
            })

# ---- ルール別 ----
with tab_rule:
    if not by_rule:
        st.info('検出はありません。')
    else:
        rows = [{'No': f'No.{no}', 'ルール': mc.RULE_NAME_JP.get(no, ''), '件数': cnt}
                for no, cnt in sorted(by_rule.items(), key=lambda x: -x[1])]
        rdf = pd.DataFrame(rows)
        st.dataframe(
            rdf, use_container_width=True, hide_index=True,
            height=min(560, 38 * len(rdf) + 40),
            column_config={
                'No': st.column_config.TextColumn('No', width='small'),
                'ルール': st.column_config.TextColumn('ルール', width='medium'),
                '件数': st.column_config.ProgressColumn(
                    '件数', format='%d', min_value=0,
                    max_value=int(max(by_rule.values())), width='large'),
            })
        st.caption('件数の多い順。判定内容の詳細は menu_checker.py のルール定義を参照してください。')

# ---- 注記・出力 ----
with tab_note:
    c_dl, _ = st.columns([1, 2])
    with c_dl:
        with open(out_path, 'rb') as f:
            st.download_button('Excelレポートをダウンロード', data=f.read(),
                               file_name='弁当メニューチェック_代替案付き.xlsx',
                               mime='application/vnd.openxmlformats-officedocument.'
                                    'spreadsheetml.sheet',
                               use_container_width=True)

    if summary['warnings']:
        st.markdown('##### 注記・スキップした判定')
        for w in summary['warnings']:
            st.markdown(f'- {w}')
    else:
        st.caption('注記はありません。')

    if not has_rules:
        st.caption('メニューワークブックをアップロードすると、'
                   'ルールの正文と実装状況を「ルール定義」タブに表示します。')

    st.markdown('##### このチェックについて')
    st.markdown(
        '- 判定は可能な限りキーワード推測ではなく、実際のマスタデータ（商品ID / レシピID）で行っています。\n'
        '- 重要度は付けていません。結果は日付順に並びます（月次集計の行はその月の先頭）。\n'
        '- 代替え案は商材名ではなくレシピ（メニュー）名で、その日時点で最も長く使われていないものを選びます。\n'
        '- 食材CSVをアップロードした月だけが判定対象です。\n'
        '- 商品枠（No.27 / No.32）は、チェック対象の月のタブ「YY年M月商品枠」を自動で読みます。'
        '月が替わったら、そのタブをシートに足すだけでOKです（読めない月は警告を出し、判定しません）。\n'
        '- メニューワークブックは任意です。無い場合は、枠（メイン/サブ/副菜1/副菜2/サラダ）を'
        '食材CSVのレシピ出現順から復元し、栄養価もCSVの列から集計します。'
        '同じ枠に複数の選択肢がある日は名寄せし、6枠目以降（混ぜご飯）は対象外です。\n'
        '- マスタ・過去メニューは1時間キャッシュします。'
        '更新直後は「入力ファイルと設定」の再読込ボタンを押してください。\n'
        '- 対象外：No.2（見た目酷似。商品IDが異なるものは検出しない方針）／No.23（食べにくさ）。'
        '未対応：No.13 / No.33〜35。')

# ---- ルール定義（ワークブックのルールシート） ----
if tab_def is not None:
    with tab_def:
        st.caption('メニューワークブックの「新メニュー構成ルール」シートを読み込んでいます。'
                   'ルールが変わったらワークブックを差し替えてください。')
        c1, c2, c3 = st.columns(3)
        vc = rules_df['実装状況'].value_counts()
        c1.metric('ルール総数', len(rules_df))
        c2.metric('実装済み', int(vc.get('実装済み', 0)))
        c3.metric('未実装・対象外', int(len(rules_df) - vc.get('実装済み', 0)))

        only_todo = st.checkbox('未実装・対象外だけ表示', value=False)
        view_r = rules_df if not only_todo else rules_df[rules_df['実装状況'] != '実装済み']
        st.dataframe(
            view_r, use_container_width=True, hide_index=True, height=520,
            column_config={
                'No': st.column_config.NumberColumn('No', width='small', format='%d'),
                '目的': st.column_config.TextColumn('目的', width='small'),
                'ルール': st.column_config.TextColumn('ルール（正文）', width='large'),
                '実装状況': st.column_config.TextColumn('実装状況', width='small'),
                '適用中の数値': st.column_config.TextColumn('適用中の数値', width='medium'),
            })
        st.caption(
            '「適用中の数値」は判定に使っている閾値です。ルールシートに '
            '「間隔日数」「上限」「下限」「同曜日日数」「月最低回数」 の列を足して数値を入れると、'
            'コードを直さずにその値で判定します（列が無い場合は既定値）。'
            '判定の条件そのものを変える場合はロジックの改修が必要です。')
