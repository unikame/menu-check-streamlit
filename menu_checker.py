#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
やどかり弁当 メニュー違反チェック（月非依存・汎用版）

アップロードされたワークブックのシート名から月を自動検出し、何ヶ月分でもまとめて処理する。
判定は可能な限りキーワード推測ではなく「実際のマスタデータ（商品ID/レシピID）」で行う方針。

■ 入力（run_all_checks / load_workbook_data の引数）
  xlsx_path         : メインのメニューワークブック（必須）
      - "{月}月使用食材"  : 食材データ（day_csvが無い月のフォールバック用）
      - "{月}月昼夕..."   : 昼夜ペアのメニュー名一覧（No.2/3/5/24/28/29に必要）
      - "{月}月栄養価"    : 日別の栄養価（No.14で優先使用）
  day_csv_paths     : {(月, '昼'|'夜'): csv} 食材CSV。**最重要**。
      商品ID単位で判定する全ルール（No.1/10/12/18/19/20/21/30）の主データ源。
      「N月使用食材」シートが別ライン（DX等）と混ざる問題を避けるため、
      渡された場合は常にこちらを優先する。
  veg_master_path   : 野菜マスタ_テンプレート.xlsx（色列）→ No.9 / No.17
  seasoning_csv_path: 調味料.csv（商品ID）        → No.8 / No.19
  fried_master_path : 食材データ.xlsx             → No.12「調理法（当日揚げ）」シート、
                                                    No.21「禁止食材・調味料該当」シート
  night_csv_paths   : {月: csv} 旧形式の夜食材CSV（day_csv_pathsがあれば不要）
  history_csv_paths : [過去メニューCSV, ...]（任意）。基本は代替え案の候補選定にしか使わない
      （商品名/レシピ名ベース）が、No.32の「隔月1回」「3カ月1回」周期チェックだけは例外で、
      商品ID単位の履歴として実際の判定にも使う（商品名は変更されることがあるため。
      ユーザー確認済み）。渡さなければNo.32の周期チェックは何も検出しない（判定不能として
      スキップする、誤検出よりも検出漏れを優先する方針）。

■ 実装済みルール（マスタ照合ベース）
  No.1  同一商品ID（個数カウントの単体商材）をメイン/サブで1週間以内に再使用
  No.3/5 挽肉・鶏豚牛のメイン/サブ同日重複（昼夜別）
  No.4/36 コロッケ連日（同日の複数サイズ登録は対象外）
  No.6/8 1食内の食材/調味料重複（調味料.csv。基礎野菜も対象）
  No.7  大豆系は半日空ける（同じ日の昼と夜の両方に大豆系＝約6時間でNG。
        夜→翌日昼は対象外。同じ食事内の複数使用はNo.7では見ず、No.37で別途違反にする）
  No.9  野菜マスタの「色」が同じものの2日連続（昼夜別・基礎色/定番食材は除外）
  No.10 単一食材のみの副菜/サラダを1週間空けず再使用（ポテサラ・マカサラは例外：同じ週に同じ方が2回／
        月全体の並びが交互になっていなければ違反。週をまたいで確認）
  No.11 自然解凍品が1食に0品
  No.12 当日揚げが3品超（当日揚げレシピIDマスタ照合）
  No.14 栄養素の月平均（「N月栄養価」シート優先。夜はデータ未入手のため昼のみ）
  No.15 健康食材 週1回以上
  No.16 メイン・サブメイン・副菜1のうち固形（食材CSVでそのレシピの先頭行のユニット名が「個」「切」「枚」）は
        同じ食事内で2種まで（2026/10・定義はユーザー確認済み。違反時は副菜1を固形でないメニューに差し替える提案）
  No.17 1食で赤・黄・緑を使用（野菜マスタの色列・昼夜別。黄(卵焼き)は毎食入っている前提のため
        常にクリア済みとして扱う。赤は赤パプリカ/かに風味蒲鉾ほぐし/花がんもも野菜マスタ未登録でも加味）
  No.18 1食の重量下限（M=212g・容器18.0g込みの総重量で判定。カップ重量は考慮しない。
        Sは容器17.5gのみ判明・下限値未確定のため判定しない → BENTO_SIZE_SPEC）
  No.19 同じ調味料のみでの味付け禁止
  No.20 だし味付け1品以上
  No.21 禁止食材・調味料（禁止食材マスタ照合／無ければキーワード判定）
  No.22 魚メニュー3日に1回  No.24 白和えの分類
  No.25 かぼちゃ週1回  No.26 かにのふわふわ5日以上
  No.27 FD専用魚商材の平日縛り＋★商材の月内使用回数クオータ（FDメニュールール準拠。平日/土日祝・昼/夜すべて数え、同日の昼夜は2回）
  No.28 本日の魚料理は夜（平日換算2回以上。土日祝2回＝平日1回分）  No.29 おまかせ月2回以上
  No.30 野菜の使用間隔（FDメニュールール（野菜）シート準拠・商品ID単位。
        メニュー名記載時は必要日数2倍、芋類/かぼちゃは昼夜連続OK）
  No.31 マッシュ系同日重複
  No.32 商品枠クオータ（月ごとの商品枠シート「YY年M月商品枠」・商品ID単位）。
        D列下限/E列上限は月内延べ使用回数で判定、「隔月1回」「3カ月1回」は
        過去メニュー履歴（history_csv_paths・商品ID単位）と比較する周期チェック（参考実装・低重要度）
  No.40 同じ食事に、片栗粉でとろみの付いた煮物（副菜1・副菜2・サブ・サラダ）が2品以上（2026/12・担当者指摘で追加。2/27昼のカレーボール×かぶとチンゲン菜のコンソメ煮）。
        とろみの煮物＝片栗粉を使い、かつメニュー名に煮・あん・とろみが入る、または副菜で食材に水を使う。提案は、片栗粉を使わない同じ枠のメニュー
  No.39 メイン・サブメインに同じ商材の言葉（ハンバーグなど）が、同じ日の昼→夜、夜→翌日昼で続く（2026/12・担当者指摘で追加）。
        提案は、変更できる側を、その言葉を使わない自然解凍メニューに変える案
  No.37 1食内（昼/夜別）で大豆・豆腐系（SOY_KW）のレシピが複数使用（2026/10・ユーザー報告で追加。
        No.6は食材単位の重複しか見ないため、系統が同じ大豆・豆腐系の重複は検出できなかった）

■ 未対応
  No.2  実装済みだがユーザー指示によりALL_RULESから除外中
  No.23 実装済みだがユーザー指示によりチェック対象外（ALL_RULESから除外中）
  No.13 盛付工程（工程データが無いためスキップ）
  No.33〜35（未着手）

■ NG時の代替え案
  違反行の「修正提案」列には、可能な場合『直近使われていない具体的な代替商材/レシピ名』を出す。
  同系統(cm.group_from_name)・同色・同カテゴリ等の候補から、その日時点で最も長く
  使われていないものを選ぶ（終売商品は候補から除外）。
"""
import os
import re
import sys
import json
import datetime
from collections import Counter
import pandas as pd
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'scripts'))
import check_menu as cm  # noqa: E402

# ---- check_menu.group_from_name のパッチ（同梱スクリプトは読み取り専用のため、こちら側で拡張） ----
# 実データ（新構成ルール確認.xlsx 7-8月）を全件確認して見つかったキーワード漏れを追加。
# 見つかり次第ここに追記していく。
_ORIG_GROUP_FROM_NAME = cm.group_from_name
_GROUP_PATCH_HIKINIKU = ['肉詰め']
_GROUP_PATCH_SHIROMI = ['タラ', 'たら', '鯛', 'サワラ', 'さわら', '金目鯛', 'ほっけ', 'ホッケ']


def _patched_group_from_name(n):
    n = str(n)
    if any(k in n for k in _GROUP_PATCH_HIKINIKU):
        return 'ひき肉系'
    if any(k in n for k in _GROUP_PATCH_SHIROMI):
        return '白身魚系'
    return _ORIG_GROUP_FROM_NAME(n)


cm.group_from_name = _patched_group_from_name

WD_JP = ['月', '火', '水', '木', '金', '土', '日']
# 各ルール関数が返す内部形式（曜日欄には slot や 曜日 が混在する）
cols_std = ['日付', '曜日', 'No', 'ルール', '該当箇所', '理由', '修正提案', '重要度']
# 最終出力の形式。「曜日」ではなく「昼夜」を出し、「重要度」は出さない（ユーザー指定）。
# 各ルール関数は内部的に '重要度' を持ち続けるが、最終出力では落として日付順のみで並べる。
OUT_COLS = ['日付', '昼夜', 'No', 'ルール', '該当箇所', '理由', '修正提案']


def _derive_slot(row):
    """行の内容から昼/夜を判定する。
    ルール関数によって slot の持ち方が違う（曜日欄に'昼'/'夜/火'、該当箇所に'[昼]'/'夜サブ:'等）ため、
    曜日欄→該当箇所→理由 の順に探す。昼夜を区別しない日単位ルールは'昼夜'、
    月単位の集計行は'-'を返す。"""
    wd = str(row.get('曜日', ''))
    if '昼' in wd and '夜' in wd:
        return '昼夜'
    if '昼' in wd:
        return '昼'
    if '夜' in wd:
        return '夜'
    # 該当箇所は「夜サブ:○○ ← 前回 7/2 昼サブ:△△」のように前回分の昼夜も含むため、
    # 最初に出てくる方（＝その違反行の当該食事）を採用する。
    for col in ('該当箇所', '理由'):
        s = str(row.get(col, ''))
        i_l, i_n = s.find('昼'), s.find('夜')
        if i_l < 0 and i_n < 0:
            continue
        if i_n < 0 or (0 <= i_l < i_n):
            return '昼'
        return '夜'
    return '-' if str(row.get('日付', '')).endswith('月') else '昼夜'


def _date_sort_key(v):
    """'7/1'→(7,1,1) / '7月(月次)'→(7,0,0)（月次集計行はその月の先頭）で並べ替えるキーを返す。"""
    s = str(v)
    m = re.match(r'^(\d{1,2})月', s)
    if m:
        return (int(m.group(1)), 0, 0)
    m = re.match(r'^(\d{1,2})/(\d{1,2})', s)
    if m:
        return (int(m.group(1)), int(m.group(2)), 1)
    return (99, 99, 9)

BASE_SEASONING_KW = ['だし', '醤油', '塩こしょう', '片栗粉', '上白糖', 'コンソメ', 'ウスターソース',
                      'ごま油', '味覇', 'シャンタン', 'みりん', '料理酒', '食塩', 'こしょう', '胡椒',
                      '酢', 'マヨネーズ', 'ケチャップ', 'ソース', 'たれ', 'ダレ', 'あん', 'スパイス',
                      '昆布茶', 'スープ', '味噌', '砂糖', 'サラダ油', '唐辛子', 'わさび',
                      '辛子', 'からし', 'ラー油', '豆板醤', 'オイスター', 'ポン酢', 'カレー粉', '小麦粉']
# 「下ごしらえ済みの基礎野菜」（No.6 同一食材複数レシピ重複の判定から除外する）
# 以前は『重複してもNo.6の対象にしない』扱いだったが、担当者回答（2026/11）で
# 『1食の中では基礎野菜を含む全ての野菜で被りNG』と判明したため、No.6では使っていない
# （定義だけ残してある）。
BASE_VEG_KW = ['白ネギ', 'ネギ', 'ねぎ', '玉ねぎ', 'たまねぎ', 'オニオン', '生姜', 'しょうが', 'ショウガ',
               '人参', 'にんじん', 'えのき', 'インゲン', 'いんげん', 'ピーマン', 'パプリカ', 'にんにく', 'ニンニク']
SOY_KW = ['豆腐', 'がんも', 'おから', '卯の花', 'うの花', '豆乳', '高野豆腐', '厚揚げ', '油揚げ', '生揚げ', '湯葉', '大豆', '納豆']
FISH_KW = ['鮭', 'サーモン', 'さば', 'サバ', 'あじ', 'アジ', 'ぶり', 'ブリ', '白身魚', 'カレイ', 'かれい',
           'まぐろ', 'マグロ', '鮪', 'さわら', 'サワラ', 'たら', 'タラ', 'いわし', 'イワシ', 'さんま', 'サンマ',
           'ほっけ', 'ホッケ', '金目鯛', '鯛', 'タイ', 'アブラカレイ', 'ししゃも', 'シシャモ']
NG_WORDS = ['餅', 'ヤングコーン', 'パスタこんにゃく', '旨辛ジャン', '麻婆']
HEALTH_KW = ['アジ', 'あじ', 'イワシ', 'いわし', 'サバ', 'さば', 'サンマ', 'さんま', 'マグロ', 'まぐろ',
             'レモン', '酢の物', 'ほうれん草', 'あさり', 'アサリ', '豆乳', 'ひじき']
EAT_NG = {
    'イカ': '硬さ(歯で嚙み切れない)', 'ビーフジャーキー': '硬さ(歯で嚙み切れない)',
    'こんにゃく': '弾力が強すぎる', 'ナタデココ': '弾力が強すぎる', 'ホルモン': '弾力が強すぎる',
    'ごぼう': '繊維質', 'セロリ': '繊維質', '牛すじ': '繊維質',
    'もち': '口に張り付く', '海苔': '口に張り付く', 'ウエハース': '口に張り付く',
    '鶏むね': 'パサつく', '焼き魚': 'パサつく', '茹でたまご': 'パサつく', 'ゆで卵': 'パサつく',
    'おから': 'ぼそぼそする', '玄米': 'ぼそぼそする', 'スコーン': 'ぼそぼそする',
    '春巻き': '口腔内を傷つける', 'チップス': '口腔内を傷つける', '乾燥した小魚': '口腔内を傷つける', '田作り': '口腔内を傷つける',
}
LOOKALIKE_PAIRS = [
    (['海老カツ', '海老タラカツ'], 8),
    (['塩じゃがコロッケ', 'ビーフ入りコロッケ'], 8),
    (['さつまいもコロッケ', 'かぼちゃコロッケ'], 8),
    (['ガツンとジューシーメンチ', 'ビーフ入りメンチカツ'], 8),
]
# 「枠タイトル＋☆(または※)＋実際の料理名」形式のメニュー。
# 枠タイトルだけを見ると別料理が同一判定される誤検知の元になるため、
# canon_name ではこれらのプレフィックスを検出したら☆/※より後ろの実料理名を名寄せキーにする。
# (新構成ルール確認.xlsx 7月/8月の実データを全件走査して確認した一覧。新しい枠タイトルが
#  出てきた場合はここに追加する)
FRAME_TITLES = ['お楽しみの1品', 'お楽しみの揚げ物', '店主おすすめの1品', 'おまかせの副菜',
                'おまかせの揚げ物', '本日の魚料理']
VEG_TIERS = [
    (1, ['ほうれん草']),
    (1, ['インゲンカット', 'ミニミニブロッコリー', 'オクラ', 'ささがきごぼう', '大根乱切り', '冷凍かぶ', '竹の子千切り', 'スナップピース']),
]

# No.30用: 「FDメニュールール（野菜）」シート
# (https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY/edit?gid=1671677088)
# の内容をもとにした間隔マスタ（ユーザー確認済み・2026/8/5時点の内容を反映）。
# 「昼･夜、夜･昼使用可能」「半日空いていればOK」の2階層（ほうれん草を除く）は、日付単位の
# チェックでは実質常に満たされるため対象外とし、1.5日以上の間隔が必要な階層のみ判定する。
# 各要素: (match_type('id'/'name'), key(商品ID or レシピ名に含むキーワード), 名寄せ用キーワード,
#          基本必要日数, メニュー名に記載がある場合の必要日数, 昼夜連続(半日)は例外的にOKか, 表示名)
# 同シートの「昼･夜、夜･昼使用可能」「連続OK（半日空いていればOK）」階層の商品ID。
# 間隔制約がほぼ無いため、No.30違反時の『代わりに使える野菜』候補として使う。
VEG_FLEXIBLE_IDS = [
    3001891, 3002435, 3001871, 3002300, 3002403, 3001844, 3002158,     # 昼夜/夜昼 使用可能
    3000096,  # ↑赤パプリカ。FDメニュールール（野菜）シート記載のID(3001871「ピーマンスライス赤
              # (赤パプリカ) 1kg」)は実際の11月メニューCSVでは1件も使われておらず、代わりに
              # 商品ID 3000096「レッドピーマンスライス(赤パプリカ)500g※水研」が使われていた
              # （同じ赤パプリカの別規格/別仕入先と判断・実データで確認済み）。No.9がこのIDを
              # 除外対象外のままにしていたため、赤パプリカの色重複が検出され続けていた。
    3001945, 3001944, 3002217, 3000080, 3000914, 3000001, 3002357,     # 連続OK（半日）
    3002248, 3003055, 3002192, 3003057, 3001890, 3000024, 3003009, 3001403,
    # インゲンカット：要加熱(3002303)も自然解凍(3000097)と同じ『半日空いていればOK』に変更
    # （担当者がシートを更新・2026/11。以前は要加熱だけ1.5日空ける区分だった）
    3002303, 3000097,
]

# 「昼夜使用可能」「連続OK」階層の野菜が、メニュー名に入っている（前回・今回とも）ときに空ける日数。
# シートの注記『※メニュー名に記載がある場合は倍の日数を空ける』＝半日(0.5)の倍で1日。0にすると見ない（担当者指摘・2026/11）
FLEX_TIER_NAMED_DAYS = 1.0

# 「連続OK(昼･昼、夜･夜)※メニュー名に記載がない場合 半日空いている」階層（インゲン・小松菜など）：
# 昼→翌日昼・夜→翌日夜はOK（開始から1日）。昼→夜（同日）・夜→翌日昼の続けて使うのはNG（担当者指摘・2026/12）。
# メニュー名に野菜名が入るときは『半日空ける』の倍＝1日空ける（開始から1.5日。シートにキャベツの例『昼に使用したら翌日の夜から』あり。
# 日数の指定が無い野菜は、この倍ルールに合わせた仮置き）。
CONSEC_TIER_BASE_DAYS = 1.0
CONSEC_TIER_NAMED_DAYS = 1.5
# 昼夜どちらの連続もOKな階層（昼･夜、夜･昼使用可能）の商品ID。No.30違反時の『代わりの野菜』候補に使う
VEG_FREE_IDS = [3001891, 3002435, 3001871, 3002300, 3002403, 3001844, 3002158, 3000096]

VEG_TIER_MASTER = [
    # 1.5日空けばOK階層。ユーザー確認済み：この階層はメニュー名に記載があっても2倍にせず
    # 常に1.5日でよい（doubled_days も 1.5 にしてある）。
    # 3000071=自然解凍 ほうれん草 ファーストシダーズ。シート記載の3002349とは別ID（別仕入先・同じ冷凍ほうれん草）で、
    # 1月CSVでは3000071の方が使われていたため、両方を同じほうれん草として扱う（担当者確認・2026/11）。
    ('id', (3002349, 3000071), 'ほうれん草', 1.5, 1.5, False, '自然解凍 ほうれん草IQF 500g'),
    ('id', 3003003, 'ミニミニブロッコリー', 1.5, 1.5, False, '冷凍ミニミニブロッコリー 500g'),
    # 3000094=【自然解凍】オクラスライスIQF 500g 青山。シート記載の3002371とは別ID（別仕入先・同じオクラスライス）で、
    # 1月CSVでは3000094の方が実際に使われていたため、両方を同じオクラとして扱う（担当者指摘・2026/11：1/6〜8夜の連日使用）。
    ('id', (3002371, 3000094), 'オクラ', 1.5, 1.5, False, 'オクラスライス 500g'),
    ('id', 3002267, 'ささがきごぼう', 1.5, 1.5, False, '前川 冷凍ささがきごぼう 500g'),
    ('id', 3002290, '大根乱切り', 1.5, 1.5, False, '大根乱切り 500g'),
    ('id', 3002287, 'かぶ', 1.5, 1.5, False, '冷凍かぶ 銀杏切り 500g'),
    ('id', 3001594, '竹の子', 1.5, 1.5, False, '冷凍竹の子千切り 500g'),
    ('id', 3000084, 'スナップ', 1.5, 1.5, False, 'アイガースナップピース 500g'),
    # 3日空けばOK（メニュー名に無ければ2日でも可）階層。
    # シート注記「芋（じゃがいも・さつまいも・里芋）とかぼちゃは昼と夜の連続でもOK」は『芋類とかぼちゃの組み合わせ
    # （別の野菜どうし）なら昼と夜に続いてもOK』の意味（担当者確認・2026/11）。野菜ごとに別々に判定するので
    # 組み合わせは元々チェックされず、同じ野菜の昼→夜の連続は例外にしない（以前の版は例外にしていた）。
    ('id', 3002377, '油調ナス', 2, 3, False, '油調ナス(自然解凍) 500g'),
    ('id', 3003062, ('さといも', '里芋'), 2, 3, False, 'さといもSS 500g'),
    ('id', 3002214, 'じゃがいも', 2, 3, False, '乱切りじゃがいも 500g'),
    ('id', 3001814, ('さつま芋', 'さつまいも'), 2, 3, False, 'ひとくち焼きいも(さつま芋)'),
    ('id', 3001964, 'スイートポテト', 2, 3, False, 'スイートポテト 1kg'),
    ('id', 3002355, 'れんこん', 2, 3, False, 'れんこん乱切り 500g'),
    # 2日空けばOK（かぼちゃ3商品）階層。同上、昼夜連続はOK。
    # 「栗南瓜コロッケ」のように「南瓜」表記の商品もあるため、両表記で拾う（ユーザー確認済み）。
    ('name', ('かぼちゃ', '南瓜'), ('かぼちゃ', '南瓜'), 2, 2, False,
     'かぼちゃ系（皮つき乱切り/かぼちゃの煮物/栗南瓜コロッケ）'),
]
_VEG_TIER_MASTER_DEFAULT = list(VEG_TIER_MASTER)   # シートが読めないときに使うコード内の表（実行のたびにここへ戻す）

# ----------------------------------------------------------------------------
# No.30：野菜の使用間隔を、担当者が直している「FDメニュールール（野菜）」シートから読む（2026/11）。
#   シートの書き方（階層の見出し行＋商品ID行）をそのまま読む。シートの形を変える必要はない。
#   ・見出し行（A列に文章）で階層を決める：
#       「昼･夜、夜･昼使用可能」「連続OK」  → 間隔の制約がほぼ無い野菜（判定しない・代わりの野菜の候補になる）
#       「◯日空けばOK」                      → ◯日の階層（◯＝1.5, 2, 3 など。見出しの数字から読む）
#       「メニュー名に入っていなければ◯日でも可」とあれば、メニュー名に無いときは◯日、ある（前回・今回とも）ときは階層の日数
#       1.5日の階層は、メニュー名に関係なく1.5日（担当者確認・2026/11）
#   ・商品ID行（A列が数字）：同じ階層で同じ野菜名の行は、IDを複数持つ1品目にまとめる（担当者指示・2026/11：
#     ミニミニブロッコリーの2商品は、どちらかが表から消えるまでは2つのIDを持つ1つの野菜として、1.5日空ける）。
#     同じ商品の別ID（PRODUCT_ID_ALIASES・組み込み分）も1商品として扱う。
#   ・A列が空でB列だけある行（かぼちゃの煮物など）：名前だけの行。同じ階層で同じ野菜名のIDの行と1つの品目にまとめ、
#     野菜名で判定する（かぼちゃ3商品＝「2日空けばOK（かぼちゃの商品が3種類あるため）」）。
#   ・連続OKの階層の商品に注記「カリフラワー添えの場合は1.5日空ける」「…メニュー名に入る場合間1日空けて」があれば、
#     添え（付け合わせ）のとき／メニュー名に入るとき（前回・今回とも）だけ、その日数を空ける。それ以外は階層どおり。
#   ・シートの注記「芋（じゃがいも・さつまいも・里芋）とかぼちゃは昼と夜の連続でもOK」は、
#     『芋類とかぼちゃの組み合わせ（別の野菜どうし）が昼と夜に続いてもOK』という意味（担当者確認・2026/11）。
#     野菜ごとに別々に間隔を見るので、組み合わせは元々チェックされない。同じ野菜の昼→夜の連続はOKにしない
#     （以前の版は、同じ野菜の昼→夜もOKにしていた）。
# ----------------------------------------------------------------------------
# シートのIDと、実際のメニューで使われるIDが違う野菜（別仕入先・同じ商品）。設定シートの『IDの別名』と合わせて使う。
VEG_TIER_ID_ALIASES_BUILTIN = {
    3002349: (3002349, 3000071),   # ほうれん草。3000071=自然解凍 ほうれん草 ファーストシダーズ（担当者確認・2026/11）
    3002371: (3002371, 3000094),   # オクラ。3000094=【自然解凍】オクラスライスIQF 青山（担当者指摘・2026/11）
    3002303: (3002303, 3000097, 3000914),   # インゲンカット。3002303=要加熱、3000097=自然解凍、3000914=シート17行目の冷凍インゲン（同じインゲン・担当者指摘・2026/12：2/22夜→2/23昼）
}


def _veg_is_sozoe(recipe_name, canon):
    """メニュー名に『添え』の字とその野菜名の両方がある（例：鶏の照り焼き カリフラワー添え）ものだけ『添え』とする
    （担当者確認・2026/11）。☆以降の注記にだけ野菜名があるもの（照り焼きチキンステーキ☆カリフラワー）は添えと見ない。"""
    n = _nfkc(str(recipe_name))
    for c, rx in _NAME_VEG_RE:
        if c in set(canon) and re.search(r'(?:' + rx.pattern + r')[^☆※]{0,2}添え|添え[^☆※]{0,1}(?:' + rx.pattern + r')', n):
            return True
    return False


def _veg_alias_ids(pid):
    """商品IDと、同じ商品とみなす別ID（PRODUCT_ID_ALIASES＋組み込み）をまとめた集合。"""
    out = {pid}
    for src in (PRODUCT_ID_ALIASES, VEG_TIER_ID_ALIASES_BUILTIN):
        for k, t in src.items():
            if pid == k or pid in t:
                out |= set(t) | {k}
    return out


def _veg_tier_clean_name(name):
    n = _nfkc(str(name)).split('※')[0]
    n = re.sub(r'[☆★]', '', n)
    n = re.sub(r'【[^】]*】', '', n)
    n = re.sub(r'\s+', ' ', n).strip()
    return n


def _classify_veg_tier_header(text):
    """見出し行の文章から階層を決める。(kind, base_days, doubled_days) または None。kind='flex'/'days'。"""
    t = _nfkc(str(text))
    if re.search(r'昼・夜.*夜・昼使用可能', t):
        return ('flex', None, None)       # 昼→夜・夜→昼の連続もOK（メニュー名に入るときだけ半日の倍＝1日）
    if '連続OK' in t:
        # 「連続OK(昼･昼、夜･夜)」＝昼→翌日昼、夜→翌日夜はOK。昼→夜（同日）・夜→翌日昼の続けて使うのはNG
        # （担当者指摘・2026/12：インゲンが22日夜→23日昼で連続）。メニュー名に入るときはその倍。
        return ('consec', None, None)
    m = re.search(r'(\d+(?:\.\d+)?)日空けばOK', t)
    if not m:
        return None
    n = float(m.group(1))
    if n < 2:
        return ('days', n, n)     # 1.5日の階層は、メニュー名に関係なく常に同じ日数
    m2 = re.search(r'入っていなければ(\d+(?:\.\d+)?)日', t)
    return ('days', float(m2.group(1)) if m2 else n, n)


def parse_veg_tier_rows(rows):
    """野菜の使用間隔シート（CSVの行）を読み、(VEG_TIER_MASTER形式のリスト, 制約が無い商品IDの集合, 注意メッセージ) を返す。"""
    notes, tiers, cur = [], [], None
    for r in rows:
        r = [str(c).strip() for c in list(r)] + [''] * 4
        a, b = _nfkc(r[0]), _nfkc(r[1])
        if re.fullmatch(r'\d{5,8}', a):
            if cur is not None:
                cur['items'].append((int(a), b, _nfkc(r[3])))
            else:
                notes.append(f'野菜の使用間隔：階層の見出しより前にある行（商品ID {a}）は読みませんでした')
        elif a:
            c = _classify_veg_tier_header(a)
            if c is None:
                cur = None
                notes.append(f'野菜の使用間隔：見出し「{a[:24]}」の階層を読み取れませんでした（その下の行は判定に使いません）。'
                             '「◯日空けばOK」「連続OK」「昼・夜、夜・昼使用可能」のいずれかを含む書き方にしてください')
            else:
                cur = {'kind': c[0], 'base': c[1], 'doubled': c[2], 'items': [], 'head': a}
                tiers.append(cur)
        elif b and cur is not None:
            cur['items'].append((None, b, ''))
        elif not a and not b and r[3] and cur is not None and cur['items']:
            # 商品の行の下に続く注記の行（例：「→昼に使用したら翌日の夜から。…」）は、直前の商品の注記に足す
            pid0, nm0, note0 = cur['items'][-1]
            cur['items'][-1] = (pid0, nm0, (note0 + ' ' + _nfkc(r[3])).strip())
    def _kw(name):
        canon = tuple(sorted(_name_veg_set(name)))
        if canon:
            return canon
        core = re.sub(r'\s*\d[\d.\-]*\s*(?:kg|g|ｇ|㎏|個|枚|切|cm|mm|ml|l|L|本|袋)\S*', '', _veg_tier_clean_name(name)).strip()
        return (core or _veg_tier_clean_name(name),)

    entries, flex, free = [], set(), set()
    _seen_flex_ids = set()
    for t in tiers:
        if t['kind'] in ('flex', 'consec'):
            _consec = t['kind'] == 'consec'
            _base = CONSEC_TIER_BASE_DAYS if _consec else 0.5
            _named = CONSEC_TIER_NAMED_DAYS if _consec else FLEX_TIER_NAMED_DAYS
            for pid, _n, note in t['items']:
                if pid is None:
                    continue
                ids = _veg_alias_ids(pid)
                flex |= ids
                _dup = tuple(sorted(ids)) in _seen_flex_ids   # 同じ商品（別IDも含む）が2行に載っているときは1回だけ判定
                _seen_flex_ids.add(tuple(sorted(ids)))
                if not _consec:
                    free |= ids       # 連続使用も自由な野菜（No.30の『代わりの野菜』候補はこちらだけ）
                # 注記で「メニュー名に入る（添え）場合は◯日空ける」とあれば、その野菜だけ条件つきで判定する
                #   ・「間◯日空けてから使用」＝間に◯日（昼→翌日の夜が1.5日。◯＋0.5日）／「◯日空ける」＝◯日
                #   ・メニュー名に入っていない場合は制約なし（半日空いていればOK）
                if _dup:
                    continue
                mg = re.search(r'間(\d+(?:\.\d+)?)日空けて', note)
                md = re.search(r'(\d+(?:\.\d+)?)日空ける', note)
                req = float(mg.group(1)) + 0.5 if mg else (float(md.group(1)) if md else None)
                if req:
                    kind = 'sozoe' if '添え' in note else ('named' if 'メニュー名' in note else None)
                    entries.append(('id', tuple(sorted(ids)), _kw(_n), _base if (kind or _consec) else req, req, False,
                                    _veg_tier_clean_name(_n) + ('（添えのとき）' if kind == 'sozoe' else
                                                                 '（メニュー名記載のとき）' if kind else ''), kind))
                elif _named or _consec:
                    # 昼夜使用可能の階層：メニュー名に野菜名が入っている（前回・今回とも）ときは、倍の日数（半日の倍＝1日）空ける
                    # （担当者指摘・2026/11：「しらすとほうれん草のサラダ」はほうれん草が名前に入る）。
                    # 連続OKの階層（昼昼・夜夜のみOK）：基本は開始から1日（昼→夜・夜→昼の続けては不可）、メニュー名記載のときは1.5日。
                    entries.append(('id', tuple(sorted(ids)), _kw(_n), _base, float(_named), False,
                                    _veg_tier_clean_name(_n) + ('（連続OK階層）' if _consec else '（メニュー名記載のとき）'),
                                    None if _consec else 'named'))
            continue
        name_only = {}
        for pid, name, _note in t['items']:
            if pid is None:
                canon = tuple(sorted(_name_veg_set(name)))
                if canon:
                    g = name_only.setdefault(canon, {'ids': set(), 'texts': [], 'label': _veg_tier_clean_name(name)})
                    g['texts'].append(name)
                else:
                    notes.append(f'野菜の使用間隔：「{_veg_tier_clean_name(name)[:20]}」は野菜名を読み取れないため、判定に使いません')
        id_groups = {}   # 同じ階層で同じ野菜名の商品（例：ミニミニブロッコリーの2商品）は、IDを2つ持つ1品目にまとめる
        for pid, name, _note in t['items']:
            if pid is None:
                continue
            canon = tuple(sorted(_name_veg_set(name)))
            if canon in name_only:
                g = name_only[canon]
                g['ids'] |= _veg_alias_ids(pid)
                g['texts'].append(name)
                continue
            key = canon if canon else ('pid', pid)
            g = id_groups.setdefault(key, {'ids': set(), 'texts': [], 'canon': canon, 'name': name})
            g['ids'] |= _veg_alias_ids(pid)
            g['texts'].append(name)
        for key, g in id_groups.items():
            entries.append(('id', tuple(sorted(g['ids'])), _kw(g['name']), t['base'], t['doubled'],
                            False, _veg_tier_clean_name(g['name'])))
        for canon, g in name_only.items():
            _lab = canon[0] + '系（' + '／'.join(dict.fromkeys(re.sub(r'\s*\d[\d.\-]*\s*(?:kg|g|ｇ|㎏|個|枚|切|cm|mm).*$', '', _veg_tier_clean_name(x))[:14] for x in g['texts'])) + '）'
            entries.append(('veg', (canon, tuple(sorted(g['ids']))), canon, t['base'], t['doubled'],
                            False, _lab))
    globals()['_VEG_FREE_IDS_PARSED'] = set(free)
    return entries, flex, notes


def load_veg_tier_csv(path):
    import csv
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    return parse_veg_tier_rows(rows)


def apply_veg_tier(path):
    """野菜の使用間隔シートの内容を VEG_TIER_MASTER / VEG_FLEXIBLE_IDS に反映する。
    path が無い・読めない場合は、コード内の表のまま。[(レベル, 内容)] を返す。"""
    g = globals()
    g['VEG_TIER_MASTER'] = list(_VEG_TIER_MASTER_DEFAULT)
    if not path:
        return []
    try:
        entries, flex, notes = load_veg_tier_csv(path)
    except Exception as e:  # noqa: BLE001
        return [('警告', f'野菜の使用間隔シートを読めなかったため、コード内の表で判定します（{e}）')]
    if not entries:
        return [('警告', '野菜の使用間隔シートから判定対象の野菜を1つも読み取れなかったため、コード内の表で判定します'
                         '（「◯日空けばOK」の見出しと商品IDの行があるか確認してください）')]
    g['VEG_TIER_MASTER'] = entries
    if flex:
        g['VEG_FLEXIBLE_IDS'] = sorted(flex)
    g['VEG_FREE_IDS'] = sorted(g.get('_VEG_FREE_IDS_PARSED') or flex)
    out = [('注意', n) for n in notes]
    out.append(('情報', f'野菜の使用間隔（No.30）：シートから読み込みました（判定対象{len(entries)}品目・'
                        f'間隔の制約がほぼ無い商品{len(flex)}件）'))
    return out


# No.27用: 「FDメニュールール」シート（★マーク商品のうち備考欄に「平日夜に◯回は入れる」という
# 明示クオータがある商品のみ・ユーザー確認済みスコープ）。
# (https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY/edit?gid=1597935310)
# 商品IDは1つの整数のほか、同じ商品で複数のIDが使われている場合はタプルで複数指定できる（_pid_set参照）。
# 各要素: (商品ID or None, 名寄せキーワード, 月内の最低使用回数（平日/土日祝・昼/夜すべて数える。同日の昼夜は2回）, 枠)
FD_WEEKDAY_NIGHT_QUOTA = [
    (3002318, '7品目具材の豆腐ハンバーグ', 2, 'サブ'),
    ((3001677, 3000183), 'ピーマン肉詰めフライ', 1, 'メイン'),  # 3000183=DKピーマン肉詰めフライ(大京食品)。12月CSVで実際に使われているID
    (3002409, '三元豚ロｰストンカツ', 2, 'メイン'),
    (3001155, 'チキン八幡巻', 2, 'メイン'),
    (None, '魚弁当', 1, 'サブ'),
    (3001449, 'かにのふわふわ豆腐', 1, 'サブ'),
    (3001909, '生姜入り豆腐ステーキ', 2, 'サブ'),
    (3002155, '豆乳と野菜のふわふわ真丈', 2, '副菜'),
    (3003053, '栗かぼちゃ旨煮', 3, '副菜'),
]

# No.32用: 「26年12月商品枠シート」（商品ID・使用頻度(D列)・最大使用回数(E列)）。
# (https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY/edit?gid=2037364563)
# ユーザー確認済みスコープ：
#   ・D列が「毎月◯回以上」の商品のみ、月内使用回数の下限としてmin_countに反映
#   ・E列に具体的な回数（◯回）が入っている商品のみ、月内使用回数の上限としてmax_countに反映
#   ・D列が「毎月」「毎月◯回」（「以上」の記載が無いもの）は対象外（下限/上限どちらとも断定できないため）
#   ・「隔月1回」「3カ月1回」は下のPRODUCT_FRAME_DEC2026_PERIODICで別途、商品ID単位の
#     過去メニュー履歴（history_csv_paths）と組み合わせて周期チェックする
#   ・備考(F列)に「YD」を含む行のうち、12月商品枠に含まれるもの（＝隔月/3カ月周期の4品）は
#     PRODUCT_FRAME_DEC2026_PERIODICで判定。「12月商品枠外」の2品（極厚ハムカツ、
#     境港産紅ずわい蟹クリームコロッケ）は12月の枠そのものに含まれないため対象外のまま。
# 各要素: (商品ID, 商材名, min_count(月内下限。Noneなら無し), max_count(月内上限。Noneなら無し))
PRODUCT_FRAME_DEC2026_QUOTA = [
    (3002409, 'ケイハン 三元豚ロｰストンカツ', 2, None),
    ((3001677, 3000183), 'ピーマン肉詰めフライ', 2, None),  # 3000183=DKピーマン肉詰めフライ(大京食品)。12月CSVで実際に使われているID
    (3001155, 'チキン八幡巻', 2, None),
    (3002318, '7品目具材の豆腐ハンバーグ', 2, 2),
    (3001449, 'かにのふわふわ豆腐', 2, None),
    (3001909, '生姜入り豆腐ステーキ', 2, None),
    (3002155, '豆乳と野菜のふわふわ真丈', 3, None),
    (3003053, '栗かぼちゃ旨煮', 4, None),
    (1002199, '業務用水煮大豆', 2, None),
    (1002259, 'カンタン白和えの素', 2, None),
    (3002392, 'フライドチキン', None, 2),
    (3002180, '自然解凍チキン', None, 2),
    (3001556, '【自然解凍】豚肉甘辛和え', None, 2),
    (3002415, '日本ミート販売 豚小間', None, 4),
    (3000173, 'サバ塩焼き', None, 2),
    (3002296, '合鴨スライス', None, 2),
    (3000190, '冷凍厚揚げミニ', None, 2),
    (3000153, 'ひとくち白身天ぷら', None, 2),
    (3002309, 'アジ粉付き切身', None, 1),
    (3003001, 'さわら粉付き切身', None, 1),
    (3002362, '粉付アブラカレイ', None, 2),
]

# No.32用: 「26年12月商品枠シート」でD列が「隔月1回」「3カ月1回」の商品（商品ID単位の周期チェック）。
# 「12月商品枠外」と注記されている2品（極厚ハムカツ、境港産紅ずわい蟹クリームコロッケ）は
# 12月の枠そのものに含まれないため対象外（ユーザー確認済み）。
# 判定には過去メニュー履歴（run_all_checksのhistory_csv_pathsで渡した過去メニューCSV）が必要。
# 履歴が無い商品は「判定不能」として何も出さない（誤検出を避けるため）。
# 備考に「YD使用翌月に使用可」等の在庫持ち越し例外があり、それは在庫データが無いと判定できない
# ため、この周期チェックは重要度「低（参考実装）」として扱う（ユーザー確認済み）。
# 各要素: (商品ID, 商材名, 最低でも空けるべき月数（隔月1回=2、3カ月1回=3）)
PRODUCT_FRAME_DEC2026_PERIODIC = [
    (3002070, 'ビーフ入りメンチカツ', 2),
    (3002073, 'オマール海老のビスク風コロッケ', 3),
    (3001497, 'ひとくち磯辺白身フライ', 2),
    (3000016, '十勝産サックリ衣のポテトコロッケ', 2),
]

# ============================================================================
# 商品枠シート（月ごとのタブ「YY年M月商品枠」）の読み込み（2026/11・毎月のコード修正をなくすため）
#   No.27（★商材の平日夜クオータ）と No.32（商品枠クオータ・周期）は、このシートの内容で判定する。
#   列：A=カテゴリー B=商品ID C=名称（★…MLのみ使用商材） D=使用頻度 E=最大使用回数(月) F=備考
#   ・D列「毎月◯回以上」→月内の下限、E列「◯回」→月内の上限（以前からのユーザー確認済みスコープ）。
#     「毎月」「毎月◯回」（以上なし）は下限・上限どちらとも断定できないため対象外。
#   ・D列「隔月1回」「3カ月1回」→過去メニュー履歴との周期チェック（参考実装）。
#   ・「在庫状況次第」など数値にできない表記は対象外（画面の『マスタ・設定の確認』に出す）。
#   ・No.27は、名称に★があり、備考に「平日夜に◯回は入れる」とある商品が対象。
#   ・「ここからは◯月商品枠外…」と書かれた行より下は、その月の商品枠に含まれないため判定しない。
# 1つの商品に複数のIDが使われている場合（シートのID以外が実際のメニューで使われている等）は、
# PRODUCT_ID_ALIASES に足す（今後は設定シートに出す予定）。
# ============================================================================
PRODUCT_ID_ALIASES = {
    3001677: (3001677, 3000183),   # ピーマン肉詰めフライ。3000183=DKピーマン肉詰めフライ(大京食品)。実際に使われているID
}
FRAME_CATEGORIES = ('メイン', 'サブ', '副菜', 'サラダ')
# No.27にはシートに載らない商材（備考にだけ書かれている）が1つあるため、コード側に残す。
# (商品ID or None, 名前に含むキーワード, 月内の最低使用回数, 枠)
# 「平日に◯回は入れる」を、平日（月〜金の祝日扱いでない日）の昼・夜だけで数える★商材の商品ID（担当者回答・2026/12：
# 2/27(土)夜の八幡巻。2/12(金)夜と合わせて2回あるが、土日祝は数えず、平日に2回必要）。
# ここに無い★商材は、従来どおり土日祝・昼夜すべて数える。設定シート「商品ID例外」で編集できる。
FD_QUOTA_WEEKDAY_ONLY_IDS = [3001155]   # 3001155=チキン八幡巻
FD_QUOTA_EXTRA = [
    (None, '魚弁当', 1, 'サブ'),
]


def _frame_clean_name(name):
    n = _nfkc(str(name)).replace('★', '')
    return re.sub(r'\s+', ' ', n).strip()


def parse_product_frame_rows(rows):
    """商品枠シート（CSVを読んだ行のリスト）を解釈し、(商品のリスト, 注意メッセージのリスト) を返す。
    見出し行（A列が「カテゴリー」）の位置や列の並びが多少ずれても、見出しの文言から列を探す。"""
    notes = []
    hdr_i, hdr = None, None
    for i, r in enumerate(rows):
        cells = [str(c).strip() for c in r]
        if cells and cells[0].startswith('カテゴリー'):
            hdr_i, hdr = i, cells
            break

    def col(prefix, default):
        if hdr:
            for j, c in enumerate(hdr):
                if c.startswith(prefix):
                    return j
        return default
    c_pid, c_name = col('商品ID', 1), col('名称', 2)
    c_freq, c_max, c_note = col('使用頻度', 3), col('最大使用回数', 4), col('備考', 5)
    start = (hdr_i + 1) if hdr_i is not None else 0
    out, out_of_frame = [], False
    for r in rows[start:]:
        cells = [str(c).strip() for c in r] + [''] * 8
        # 「ここからは◯月商品枠外…」はG列（使用日）に書かれている。その行以降は商品枠の対象外
        if any(('ここからは' in c and '商品枠外' in c) for c in cells):
            out_of_frame = True
        cat = cells[0]
        if cat not in FRAME_CATEGORIES:
            continue
        name_raw = cells[c_name]
        freq = _nfkc(cells[c_freq]).replace(' ', '')
        mx = _nfkc(cells[c_max]).replace(' ', '')
        note = cells[c_note].replace('\n', ' ')
        pid_txt = re.sub(r'[,\s]', '', _nfkc(cells[c_pid]))
        pid = int(pid_txt) if pid_txt.isdigit() else None
        e = {'cat': cat, 'pid': pid, 'name': _frame_clean_name(name_raw), 'star': '★' in name_raw,
             'freq': freq, 'max_raw': mx, 'note': note, 'out_of_frame': out_of_frame,
             'min_count': None, 'max_count': None, 'period_months': None, 'weekday_night_min': None}
        m = re.fullmatch(r'毎月(\d+)回以上', freq)
        if m:
            e['min_count'] = int(m.group(1))
        m = re.fullmatch(r'(\d+)回', mx)
        if m:
            e['max_count'] = int(m.group(1))
        m = re.fullmatch(r'隔月(\d+)回', freq)
        if m:
            e['period_months'] = 2
        m = re.fullmatch(r'(\d+)[カヶケか]月(\d+)回', freq)
        if m:
            e['period_months'] = int(m.group(1))
        if e['star']:
            m = re.search(r'平日夜に(\d+)回', _nfkc(note))
            if m:
                e['weekday_night_min'] = int(m.group(1))
            elif '平日夜に入れる' in _nfkc(note):
                e['weekday_night_min'] = 1
        # --- 注意メッセージ ---
        label = e['name'][:22] or '(名称なし)'
        known = (freq == '' or freq == '毎月' or re.fullmatch(r'毎月\d+回(以上)?', freq)
                 or e['period_months'] is not None)
        if not known:
            notes.append(f'商品枠「{label}」：使用頻度「{cells[c_freq]}」は回数に直せないため、回数の判定から外しました')
        elif mx and e['max_count'] is None:
            notes.append(f'商品枠「{label}」：最大使用回数「{cells[c_max]}」は回数に直せないため、上限の判定から外しました')
        m2 = re.search(r'(\d+)回(?:使用)?(?:OK|ok|まで|可)', _nfkc(note))
        if m2 and e['max_count'] is not None and int(m2.group(1)) != e['max_count'] and not out_of_frame:
            notes.append(f'商品枠「{label}」：最大使用回数は{e["max_count"]}回ですが、備考に「{m2.group(0)}」とあり食い違っています'
                         '（最大使用回数の列の値で判定します）')
        e['pids'] = PRODUCT_ID_ALIASES.get(pid, (pid,)) if pid is not None else ()
        out.append(e)
    if not out:
        notes.append('商品枠シートに商品の行が見つかりませんでした（別のタブを読み込んだ可能性があります）')
    return out, notes


def load_product_frame_csv(path):
    """商品枠シートのCSV（Googleスプレッドシート1タブの書き出し）を読み、(商品のリスト, 注意メッセージ) を返す。"""
    import csv
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    return parse_product_frame_rows(rows)


def _legacy_frame_entries():
    """product_frame_paths が渡されなかった場合（旧app.py）の代わり：コードに残してある26年12月分の値。"""
    ents = []
    for pid, name, mn, mx in PRODUCT_FRAME_DEC2026_QUOTA:
        pids = tuple(pid) if isinstance(pid, (tuple, list, set, frozenset)) else (pid,)
        ents.append({'cat': '', 'pid': pids[0], 'pids': pids, 'name': name, 'star': False, 'freq': '', 'max_raw': '',
                     'note': '', 'out_of_frame': False, 'min_count': mn, 'max_count': mx, 'period_months': None,
                     'weekday_night_min': None})
    for pid, name, gap in PRODUCT_FRAME_DEC2026_PERIODIC:
        ents.append({'cat': '', 'pid': pid, 'pids': (pid,), 'name': name, 'star': False, 'freq': '', 'max_raw': '',
                     'note': '', 'out_of_frame': False, 'min_count': None, 'max_count': None, 'period_months': gap,
                     'weekday_night_min': None})
    for pid, kw, mn, waku in FD_WEEKDAY_NIGHT_QUOTA:
        if pid is None:
            continue
        pids = tuple(pid) if isinstance(pid, (tuple, list, set, frozenset)) else (pid,)
        ents.append({'cat': waku, 'pid': pids[0], 'pids': pids, 'name': kw, 'star': True, 'freq': '', 'max_raw': '',
                     'note': '', 'out_of_frame': False, 'min_count': None, 'max_count': None, 'period_months': None,
                     'weekday_night_min': mn})
    return ents


def product_frame_for_month(data, month):
    """その月の商品枠（商品のリスト）を返す。シートが無い月は None。
    product_frame_paths が渡されなかった場合だけ、26年12月分のコード内の値を12月に使う（旧app.py対応）。"""
    frames = getattr(data, 'product_frames', None)
    if frames:
        return frames.get(month)
    if frames is None and month == 12 and getattr(data, 'frame_legacy', True):
        return _legacy_frame_entries()
    return None


FISH_FD_ONLY = ['いわしの梅煮', 'マスの塩焼き', 'サーモン塩焼き', 'ぶりのみぞれ', 'さばの味噌煮',
                'さわらの西京焼き', 'タラの香草焼き', 'あじみりん焼き', 'あじの塩焼き']
# No.14用の栄養素基準（2026/9時点・ユーザー指定で昼夜共通に変更）。
# エネルギー：343～465kcal、たんぱく質：12g以上、食塩相当量：3.0g以下（いずれも昼夜共通）。
NUTRI_BOUNDS = {'昼': {'kcal': (343, 465), 'salt_max': 3.0, 'protein_min': 12},
                '夜': {'kcal': (343, 465), 'salt_max': 3.0, 'protein_min': 12}}
# No.17: 1食につき赤・黄・緑を必ず使用（キーワード方式・暫定版。商材マスタの「色」列が整備され次第、
# そちらを正とする判定に切り替える想定）
RED_KW = ['人参', 'にんじん', '3色ピーマン', '3色パプリカ', '赤パプリカ', 'レッドピーマン',
          '紅芯大根', 'トマト', 'ミニトマト', '紅生姜', 'いちご']
YELLOW_KW = ['3色ピーマン', '3色パプリカ', '黄パプリカ', '黄ピーマン', 'イエローピーマン', 'コーン', 'とうもろこし',
             'かぼちゃ', '卵', 'たまご', '玉子', 'たくあん', 'パイナップル', 'レモン']
GREEN_KW = ['ほうれん草', '小松菜', 'ブロッコリー', 'いんげん', 'インゲン', 'オクラ', 'きゅうり', 'キュウリ',
            'ピーマン', '枝豆', 'さやえんどう', 'スナップ', 'アスパラ', '春菊', '水菜', 'チンゲン菜']


def _nfkc(s):
    """半角カタカナ(ｺﾝｿﾒ等)・全角英数字などを正規化する。商品名データには半角カタカナ表記が
    多く混ざっており、全角キーワードでのin判定が素通りしてしまう不具合があったため、
    キーワード一致判定の前段に必ずこれを通す。"""
    import unicodedata
    return unicodedata.normalize('NFKC', str(s))


def _normalize_text_columns(df, cols=('商品名', 'レシピ名', '名称')):
    """食材データの商品名/レシピ名/名称列を読み込み直後にNFKC正規化する（半角カタカナ対策）。
    これにより、以降のキーワード一致判定（is_base_seasoning等）が全角/半角の表記ゆれを
    気にせず動くようになる。データソースの入口1箇所で正規化することで、個々のルール
    関数側での対応漏れを防ぐ。"""
    df = df.copy()
    for c in cols:
        if c in df.columns:
            df[c] = df[c].astype(str).map(_nfkc)
    return df


def is_base_seasoning(prod):
    return any(k in _nfkc(prod) for k in BASE_SEASONING_KW)


def is_base_veg(prod):
    return any(k in _nfkc(prod) for k in BASE_VEG_KW)


def is_soy(name):
    return any(k in _nfkc(name) for k in SOY_KW)


def is_fish(name):
    return any(k in _nfkc(name) for k in FISH_KW)


def is_health(name):
    return any(k in _nfkc(name) for k in HEALTH_KW)


def _to_date(v):
    """セルの値をdatetimeに変換する。日付書式のセルはdatetime.datetimeで返るが、
    書式が数値のままの一部ファイルではExcelのシリアル値（整数/浮動小数）で返ってくるため、
    その場合も1899-12-30起点で変換する。"""
    if isinstance(v, datetime.datetime):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0:
        try:
            return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=v)
        except (OverflowError, ValueError):
            return None
    return None


def canon_name(name):
    name = str(name)
    stripped = name.replace('　', ' ').strip()
    # 枠タイトル形式（お楽しみの1品☆xxx 等）は、枠タイトルではなく☆/※の後ろの
    # 実料理名を名寄せキーにする（枠タイトルだけで名寄せすると別料理を同一視してしまうため）
    for ft in FRAME_TITLES:
        if stripped.startswith(ft):
            rest = stripped[len(ft):]
            rest = re.sub(r'^[\s☆※]+', '', rest)
            if rest:
                for group, _ in LOOKALIKE_PAIRS:
                    for g in group:
                        if g in rest:
                            return group[0]
                return cm.norm_recipe(rest) or rest
            break
    for group, _ in LOOKALIKE_PAIRS:
        for g in group:
            if g in name:
                return group[0]
    return cm.norm_recipe(name)


AI_MODEL = 'claude-haiku-4-5-20251001'
_AI_SIM_CACHE = {}


def get_anthropic_client():
    """Streamlit CloudのSecrets（ANTHROPIC_API_KEY）か環境変数からAPIキーを取得してクライアントを作る。
    キーが無い/anthropicパッケージが未インストールならNoneを返す（呼び出し側はAI判定をスキップする）。"""
    try:
        import anthropic
    except ImportError:
        return None
    api_key = os.environ.get('ANTHROPIC_API_KEY')
    if not api_key:
        try:
            import streamlit as st
            api_key = st.secrets.get('ANTHROPIC_API_KEY')
        except Exception:
            api_key = None
    if not api_key:
        return None
    try:
        return anthropic.Anthropic(api_key=api_key)
    except Exception:
        return None


def ai_similar_candidates(client, new_name, candidate_names, model=AI_MODEL):
    """new_name と candidate_names の中から『同じ/酷似した料理』とAIに判定させ、
    酷似すると判定された候補名の集合を返す。API呼び出しに失敗した場合は空集合（＝AI判定なし）。
    同じ組み合わせは再度APIを呼ばずキャッシュから返す。"""
    candidate_names = [c for c in dict.fromkeys(candidate_names) if c and c != new_name]
    if not candidate_names or client is None:
        return set()
    cache_key = (new_name, tuple(sorted(candidate_names)))
    if cache_key in _AI_SIM_CACHE:
        return _AI_SIM_CACHE[cache_key]
    numbered = '\n'.join(f'{i + 1}. {n}' for i, n in enumerate(candidate_names))
    prompt = (
        'あなたは高齢者向け配食弁当のメニュー構成をチェックしている担当者です。\n'
        '以下の「新しく使う商品名」が、「直近使用済みリスト」の中の商品と、'
        '同じ料理・酷似した料理（主原料・調理法・味付けの系統が同じ）とみなせる場合、'
        'その番号をすべて挙げてください。\n'
        '例：「コク深い味噌の甘辛ハンバーグ」と「おろしハンバーグ」は、どちらも'
        '「ハンバーグ」が主役なので酷似とみなします。「大葉おろしチキンカツ」と'
        '「おろしチキンカツ」も、大葉の有無だけの違いなので酷似とみなします。\n'
        '単に同じ食材カテゴリ（両方とも肉料理、等）というだけでは酷似とみなさず、'
        '料理として同じ系統（ハンバーグ同士、コロッケ同士、唐揚げ同士 等）の場合のみ酷似と判定してください。\n\n'
        f'新しく使う商品名: {new_name}\n\n'
        f'直近使用済みリスト:\n{numbered}\n\n'
        '酷似すると判定した番号のみをJSON配列で出力してください（例: [1, 3]）。'
        '酷似するものが無ければ [] と出力してください。JSON以外は一切出力しないでください。'
    )
    try:
        resp = client.messages.create(
            model=model, max_tokens=200,
            messages=[{'role': 'user', 'content': prompt}],
        )
        text = resp.content[0].text.strip()
        m = re.search(r'\[.*?\]', text, re.S)
        idxs = json.loads(m.group(0)) if m else []
        result = {candidate_names[i - 1] for i in idxs if isinstance(i, int) and 1 <= i <= len(candidate_names)}
    except Exception:
        result = set()
    _AI_SIM_CACHE[cache_key] = result
    return result


class MenuData:
    """1つのアップロードから抽出した、月ごとのデータをまとめて保持する"""

    def __init__(self):
        self.months = []                 # [7, 8, ...]
        self.product_frames = None       # {月: 商品枠の商品リスト}。product_frame_paths を渡すと辞書になる（渡さなければNone＝旧方式）
        self.frame_legacy = True         # Noneのとき12月だけコード内の26年12月分を使う（旧app.py対応）
        self.master_checks = []          # [(レベル, 内容)] 画面の先頭に出す『マスタ・設定の確認』
        self.shoku = {}                  # month -> DataFrame (昼, build_day_index済み)
        self.shoku_night = {}            # month -> DataFrame (夜, build_day_index済み) ※無ければキー無し
        self.menu_lunch_tagged = {}      # month -> (df, pos_def) 調理法/タグ付き昼メニュー ※無ければキー無し
        self.rows = []                   # [(date, weekday_jp, slot, pos, name), ...] 全月分
        self.warnings = []               # 注記（画面に表示する）
        self.date_range = None
        self.ai_client = None            # Anthropic clientが設定されていればAI酷似判定を使う（予備・現状未使用）
        self.day_csv = {}                # {(month, '昼'/'夜'): DataFrame}　'md'列付き。No.1(商品ID単位)判定用
        self.premium_meals = set()       # {(月, 日, '昼'/'夜')} 名称に「プレミアム」を含む食事（プレミアム日）
        self.nutrition_shoku = {}        # month -> DataFrame（カロリー等の列を持つ「N月使用食材」シートがあれば。No.14専用。
                                          # 2026/9〜：たんぱく質/食塩相当量のみ使用。エネルギーは_monthly_avg_kcal_new参照）
        self.nutrition_daily = {}        # month -> DataFrame(date,kcal,protein,salt)。「N月栄養価」シート由来。No.14専用（優先使用）。
                                          # 2026/9〜：たんぱく質/食塩相当量のみ使用。エネルギーは_monthly_avg_kcal_new参照
        self.veg_color_map = []          # [(正規化名, {色,...}), ...] 野菜マスタ由来。No.9専用
        self.seasoning_ids = set()       # 調味料.csv由来の商品ID集合。No.8専用（キーワードでなく実データで判定）
        self.fried_recipe_ids = set()    # 食材データ.xlsx「調理法（当日揚げ）」由来のレシピID集合。No.12専用
        self.seasoning_names = {}        # 調味料.csv由来の 商品ID -> 商品名。No.19の代替案提案用
        self.ng_product_ids = set()      # 食材データ.xlsx「禁止食材・調味料該当」由来の商品ID集合。No.21専用
        self.ng_product_names = {}       # 同シート由来の 商品ID -> 商品名
        self.recipe_nutrition = None     # 食材データ.xlsx由来のレシピ別栄養価。No.14の代替メニュー提案用
        self.history = None              # 過去メニューCSV由来の使用履歴（代替え案の候補選定専用）
        self.suggested = {}              # 今回の実行で提案済みの候補と回数（提案の分散用）
        self.base_year = datetime.date.today().year   # 食材CSVの名称欄（例:26年6月1日）から設定
        self._usage_hist = None          # 商品名(NFKC) -> 使用日リスト（キャッシュ、代替案提案用）


def _find_month_sheets(sheet_names, suffix_regex):
    result = {}
    for sn in sheet_names:
        m = re.match(r'^(\d{1,2})月' + suffix_regex, sn)
        if m:
            month = int(m.group(1))
            result.setdefault(month, sn)
    return result


def _detect_lunchdinner_layout(ws, date_col=2, label_col=1, sample_rows=30):
    """列構成が「タグ,名前」のペア型(7月昼夕比較: 名前列=4,6,8,10,12、5品分で列Lまで使う)か、
    「名前のみ」の単列型(8月昼夕: 名前列=4,5,6,7,8、5品分で列Hまでしか使わない)かを判定する。
    ペア型は5品目の名前が列12(L)付近まで伸びるのに対し、単列型は列8(H)までしか埋まらない
    ため、列9〜13(I〜M)に値があるかどうかを判定材料にする（奇偶列だけを見ると
    単列型でも偶然半分が奇数列に当たってしまい誤判定するため使わない）。"""
    cur_date = None
    paired_votes = 0
    straight_votes = 0
    checked = 0
    for r in range(1, ws.max_row + 1):
        if checked >= sample_rows:
            break
        label = ws.cell(row=r, column=label_col).value
        if label is None:
            continue
        d = ws.cell(row=r, column=date_col).value
        dd = _to_date(d)
        if dd is not None:
            cur_date = dd
        if cur_date is None:
            continue
        vals_3_8 = [ws.cell(row=r, column=c).value for c in range(3, 9)]
        if sum(1 for v in vals_3_8 if v not in (None, '')) == 0:
            continue
        checked += 1
        beyond8 = any(ws.cell(row=r, column=c).value not in (None, '') for c in range(9, 14))
        if beyond8:
            paired_votes += 1
        else:
            straight_votes += 1
    if paired_votes >= straight_votes:
        return {4: 'メイン', 6: 'サブ', 8: '副菜1', 10: '副菜2', 12: 'サラダ'}
    return {4: 'メイン', 5: 'サブ', 6: '副菜1', 7: '副菜2', 8: 'サラダ'}


def _parse_lunch_dinner_sheet(ws, date_col=2, label_col=1):
    """「N月昼夕...」系シートを (date, weekday_jp, slot, pos, name) のリストにする。
    列構成は 7月昼夕比較(タグ,名前 の2列セット×5) と 8月昼夕(名前のみ×5) の両パターンに対応。"""
    pos_map = _detect_lunchdinner_layout(ws, date_col, label_col)
    rows = []
    cur_date = None
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=label_col).value
        if label is None:
            continue
        d = ws.cell(row=r, column=date_col).value
        dd = _to_date(d)
        if dd is not None:
            cur_date = dd
        if cur_date is None:
            continue
        slot = '夜' if '夜' in str(label) else ('昼' if '昼' in str(label) else str(label))
        for c, pos in pos_map.items():
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.strip():
                rows.append((cur_date.date(), WD_JP[cur_date.weekday()], slot, pos, _nfkc(v.strip())))
    return rows


def load_veg_color_map(veg_master_path):
    """野菜マスタ_テンプレート.xlsx（列の説明・対応ルールシート準拠）を読み込み、
    [(正規化名, {色1, 色2, ...}), ...] のリストを返す（色が「赤・黄・緑」等の場合は分割）。
    正規化名が長い順に並べ替えて返す（後段の部分一致で、短い名前が長い名前の一部に
    誤って先にマッチしないようにするため。例：「ピーマン」が「ピーマン肉詰めフライ」に
    誤爆しないよう、より具体的な名前を優先する）。"""
    # CSV（Googleスプレッドシートの1タブをCSVで取得した場合）にも対応する。
    # 列構成は xlsx と同じ：A=商品コード / B=商品名（原文）/ C=正規化名 / D=色（彩り）
    if str(veg_master_path).lower().endswith(('.csv', '.tsv')):
        df = pd.read_csv(veg_master_path, header=0, dtype=str).fillna('')
        data_rows = [tuple(r) for r in df.itertuples(index=False, name=None)]
    else:
        wb = openpyxl.load_workbook(veg_master_path, data_only=True)
        sheet = next((s for s in wb.sheetnames if 'マスタ' in s and 'テンプレート' in s), wb.sheetnames[0])
        data_rows = list(wb[sheet].iter_rows(min_row=2, values_only=True))
    out = []
    for row in data_rows:
        if not row or row[0] is None or str(row[0]).strip() == '':
            continue
        name = row[2] if len(row) > 2 else None
        color = row[3] if len(row) > 3 else None
        if not name or not color:
            continue
        colors = set(re.split(r'[・,、]', str(color)))
        out.append((_nfkc(str(name)), colors))
    out.sort(key=lambda x: -len(x[0]))
    return out


def veg_colors_for(name, veg_color_map):
    """商品名/レシピ名からマッチする野菜マスタの色集合を返す（複数ヒットしうる）"""
    n = _nfkc(str(name))
    colors = set()
    for veg_name, cset in veg_color_map:
        if veg_name in n:
            colors |= cset
    return colors


def load_seasoning_ids(seasoning_csv_path):
    """調味料.csv（商品ID/商品名/カテゴリ名列を含む）から商品ID集合を返す。No.8専用。
    キーワード一致(is_base_seasoning)より正確に『実際に調味料マスタに登録された商品』を判定できる。"""
    df = pd.read_csv(seasoning_csv_path)
    return set(pd.to_numeric(df['商品ID'], errors='coerce').dropna().astype(int))


def load_seasoning_names(seasoning_csv_path):
    """調味料.csv から 商品ID -> 商品名 の辞書を返す。No.19の代替案提案用。"""
    df = pd.read_csv(seasoning_csv_path)
    df = _normalize_text_columns(df, cols=('商品名',))
    ids = pd.to_numeric(df['商品ID'], errors='coerce')
    out = {}
    for i, name in zip(ids, df['商品名']):
        if pd.isna(i):
            continue
        out[int(i)] = str(name)
    return out


def _find_nutrition_daily_sheet(wb_raw, sheet_name):
    """「N月栄養価」シートから日別のエネルギー/たんぱく質/食塩相当量を抽出する。
    ヘッダ位置（7月栄養価はB1に説明文＋列名なしのタイトル行、8月栄養価は明示的な列名行）が
    月によって微妙に違うため、『エネルギー』という文字列を含むセルを探してその行を
    ヘッダ行とみなし、列位置を動的に検出する（ユーザー指定：7月栄養価/8月栄養価シート参照）。"""
    ws = wb_raw[sheet_name]
    header_row, col_kcal, col_protein, col_salt = None, None, None, None
    for r in range(1, min(ws.max_row, 5) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and 'エネルギー' in v:
                header_row, col_kcal = r, c
            if isinstance(v, str) and 'たんぱく質' in v:
                col_protein = c
            if isinstance(v, str) and '食塩' in v:
                col_salt = c
        if header_row:
            break
    if not header_row or not col_kcal:
        return pd.DataFrame(columns=['date', 'kcal', 'protein', 'salt'])
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        d = ws.cell(row=r, column=1).value
        dd = _to_date(d)
        if dd is None:
            continue
        kcal = ws.cell(row=r, column=col_kcal).value
        protein = ws.cell(row=r, column=col_protein).value if col_protein else None
        salt = ws.cell(row=r, column=col_salt).value if col_salt else None
        if kcal is None:
            continue
        rows.append({'date': dd.date(), 'kcal': kcal, 'protein': protein, 'salt': salt})
    return pd.DataFrame(rows)


def load_fried_recipe_ids(shoku_data_path, sheet='調理法（当日揚げ）'):
    """食材データ.xlsx の「調理法（当日揚げ）」シート（ヘッダはB1に説明文、B3行目が列名、
    A4行目以降が実データ、A列=レシピID）からレシピID集合を返す。No.12専用。"""
    wb = openpyxl.load_workbook(shoku_data_path, data_only=True)
    ws = wb[sheet]
    rows = list(ws.iter_rows(min_row=3, values_only=True))
    df = pd.DataFrame(rows[1:], columns=rows[0])
    df = df.dropna(subset=['レシピID'])
    return set(df['レシピID'].astype(int))


def load_ng_product_ids(shoku_data_path, sheet='禁止食材・調味料該当'):
    """食材データ.xlsx の「禁止食材・調味料該当」シート（ヘッダはB1に説明文、B3行目が列名
    '食材ID'/'商品名'、A4行目以降が実データ）から (商品ID集合, {商品ID: 商品名}) を返す。No.21専用。
    従来のキーワード判定(NG_WORDS)より正確に『実際に禁止マスタに登録された商品』を判定できる。"""
    wb = openpyxl.load_workbook(shoku_data_path, data_only=True)
    ws = wb[sheet]
    rows = list(ws.iter_rows(min_row=3, values_only=True))
    df = pd.DataFrame(rows[1:], columns=rows[0])
    df = df.dropna(subset=['食材ID'])
    ids = pd.to_numeric(df['食材ID'], errors='coerce').dropna().astype(int)
    names = df.get('商品名')
    name_map = {}
    if names is not None:
        for i, nm in zip(ids, names.loc[ids.index]):
            name_map[int(i)] = str(nm)
    return set(ids), name_map


def load_recipe_nutrition(shoku_data_path):
    """食材データ.xlsx の「レシピID/名称/カロリー/たんぱく質/食塩相当量」列を持つ全シート
    （調理法（当日揚げ）／調理法（前日揚げ）／マッシュ該当 等）を統合し、
    レシピ単位の栄養価一覧DataFrameを返す。No.14の具体的な代替メニュー提案に使う。"""
    wb = openpyxl.load_workbook(shoku_data_path, data_only=True)
    frames = []
    for s in wb.sheetnames:
        ws = wb[s]
        rows = list(ws.iter_rows(min_row=3, values_only=True))
        if not rows or not rows[0]:
            continue
        cols = [str(c) if c is not None else '' for c in rows[0]]
        if 'レシピID' not in cols or 'カロリー' not in cols:
            continue
        df = pd.DataFrame(rows[1:], columns=cols)
        keep = [c for c in ['レシピID', '名称', 'カロリー', 'たんぱく質', '食塩相当量'] if c in df.columns]
        df = df[keep].dropna(subset=['レシピID', '名称'])
        frames.append(df)
    if not frames:
        return pd.DataFrame(columns=['レシピID', '名称', 'カロリー', 'たんぱく質', '食塩相当量'])
    out = pd.concat(frames, ignore_index=True).drop_duplicates(subset='レシピID')
    for c in ['カロリー', 'たんぱく質', '食塩相当量']:
        if c in out.columns:
            out[c] = pd.to_numeric(out[c], errors='coerce')
        else:
            out[c] = pd.NA
    out['名称'] = out['名称'].astype(str).apply(_nfkc)
    return out


_FULLDATE_RE = re.compile(r'(\d{2})年\s*(\d{1,2})月\s*(\d{1,2})日')
_SIZE_RE = re.compile(r'【([SML])】')
_SLOT_RE = re.compile(r'の(昼|夜|夕)')


def _parse_full_date(name):
    """名称欄（例：高齢者 S・M 26年4月1日(水)の昼【M】）から実日付を返す。取れなければNone。"""
    m = _FULLDATE_RE.search(str(name))
    if not m:
        return None
    yy, mm, dd = (int(x) for x in m.groups())
    try:
        return pd.Timestamp(2000 + yy, mm, dd)
    except ValueError:
        return None


def _parse_slot(name):
    m = _SLOT_RE.search(str(name))
    if not m:
        return None
    return '夜' if m.group(1) in ('夜', '夕') else '昼'


def _filter_size(df, size='M'):
    """名称欄の【S】【M】表記でサイズを絞る。サイズ表記が無いファイルはそのまま返す。"""
    if '名称' not in df.columns:
        return df
    sz = df['名称'].astype(str).str.extract(_SIZE_RE)[0]
    if not sz.notna().any():
        return df
    return df[sz.isna() | (sz == size)]


def _read_day_csv(path):
    df = pd.read_csv(path)
    df = _normalize_text_columns(df)
    df['md'] = df['名称'].apply(cm.yobento_md)
    return df


def _split_day_csv(df, size='M'):
    """1つのCSVを {(月, '昼'|'夜'): DataFrame} に分割する。
    「S・M混在／昼夜1ファイル」形式（例：2604MLメニュー.csv）にも、
    従来の「昼だけ・Mだけ」形式（例：7月昼.csv）にも同じ処理で対応できる。"""
    df = _filter_size(df, size)
    if not len(df):
        return {}
    slots = df['名称'].apply(_parse_slot)
    months = df['md'].map(lambda x: x[0] if isinstance(x, tuple) else None)
    work = df.assign(_slot=slots, _month=months).dropna(subset=['_slot', '_month'])
    out = {}
    for (month, slot), grp in work.groupby(['_month', '_slot'], sort=False):
        out[(int(month), str(slot))] = grp.drop(columns=['_slot', '_month'])
    return out


def _slot_key(name):
    """同じ枠に入っている選択肢を1つにまとめるためのキーを返す。
    ・「店主おすすめの1品☆○○」のような枠タイトル形式は、枠タイトル自体をキーにする
      （同じ枠に別料理が複数登録されるため）
    ・「さばの竜田揚げ 豆乳坦々ソース☆ジャパンフード」のような仕入先違いは、
      cm.norm_recipe が☆以降を落とすので同じキーになる"""
    s = str(name).replace('　', ' ').strip()
    for ft in FRAME_TITLES:
        if s.startswith(ft):
            return ft
    return cm.norm_recipe(s) or s


# 副菜1/副菜2優先判定用：「個」扱いとして同等に見るユニット（ユーザー確認済み。
# 「切」も個数カウントの意味合いは同じなので「個」と同じ扱いでOKとのこと）
FUKUSAI_PIECE_UNITS = {'個', '切'}


def _is_fukusai_priority(row):
    """副菜1/副菜2の優先判定（ユーザー確認済みルール）：
    その副菜レシピ名の一番上の行の J列「食材数量」が30未満かつK列「ユニット名」が'g'、
    または K列「ユニット名」が個数カウント系（'個'/'切'。FUKUSAI_PIECE_UNITS参照）
    のいずれかを満たすものが副菜1に来る。
    ユニット名は全角/半角が混在する（WEIGHT_UNITS参照）ため_nfkcで正規化して比較する。"""
    if row is None:
        return False
    qty = pd.to_numeric(row.get('食材数量'), errors='coerce')
    unit = _nfkc(str(row.get('ユニット名', '')).strip())
    return (pd.notna(qty) and qty < 30 and unit == 'g') or unit in FUKUSAI_PIECE_UNITS


def rows_from_day_csv(data, size='M'):
    """食材CSVだけから (date, 曜日, slot, pos, レシピ名) のリストを作る。
    メニューワークブックの「N月昼夕」シートが無い月でも、No.3/5・No.10・No.24・
    No.28・No.29 のような『枠（メイン/サブ/副菜/サラダ）』を見るルールを動かすために使う。
    枠はCSVのレシピ出現順に割り当てる（ユーザー確認済みの並び）：
        メイン → サブ → 副菜1 → 副菜2 → サラダ →（6枠目以降は混ぜご飯とみなし対象外）
    同じ枠に複数の選択肢（仕入先違い・枠タイトル形式）が並ぶため、_slot_key で名寄せしてから割り当てる。
    ただし副菜1/副菜2（3枠目・4枠目）については例外があり（ユーザー確認済み）：
    各副菜候補について、そのレシピ名が最初に出現する行のJ列「食材数量」とK列「ユニット名」を見て、
    (食材数量が30未満 かつ ユニット名が'g') または (ユニット名が'個') を満たす方を副菜1として優先する。
    両方満たす・両方満たさない場合は従来通りCSV出現順のままにする（ユーザー確認済み）。"""
    rows = []
    for (month, slot), df in sorted(data.day_csv.items()):
        sub = df[~df['レシピ名'].astype(str).str.contains('備品', na=False)]
        for md, grp in sub.groupby('md', sort=False):
            if not isinstance(md, tuple):
                continue
            keys, first_name, first_row = [], {}, {}
            for _, r in grp.iterrows():
                rn = str(r['レシピ名'])
                k = _slot_key(rn)
                if k not in keys:
                    keys.append(k)
                    first_name[k] = rn
                    first_row[k] = r
            if len(keys) > 3:
                k2, k3 = keys[2], keys[3]
                p2 = _is_fukusai_priority(first_row.get(k2))
                p3 = _is_fukusai_priority(first_row.get(k3))
                if p3 and not p2:
                    keys[2], keys[3] = k3, k2
                # p2とp3が両方True/両方Falseの場合は従来通り（何もしない）
            try:
                d = datetime.date(data.base_year, int(md[0]), int(md[1]))
            except ValueError:
                continue
            for i, k in enumerate(keys):
                if i >= len(POS_ORDER_5):
                    break   # 6枠目以降（混ぜご飯）は対象外
                rows.append((d, WD_JP[d.weekday()], slot, POS_ORDER_5[i], _nfkc(first_name[k])))
    return rows


def nutrition_from_day_csv(data):
    """食材CSVが栄養価列（カロリー/たんぱく質/食塩相当量）を持つ場合に、
    昼の日別栄養価を集計して {月: DataFrame(date,kcal,protein,salt)} を返す。No.14用。
    同じ枠の選択肢が複数並ぶと二重計上になるため、_slot_key で1枠1レシピに絞る。"""
    NUTRI = ['カロリー', 'たんぱく質', '食塩相当量']
    out = {}
    for (month, slot), df in data.day_csv.items():
        if slot != '昼' or not all(c in df.columns for c in NUTRI):
            continue
        sub = df[~df['レシピ名'].astype(str).str.contains('備品', na=False)]
        recs = []
        for md, grp in sub.groupby('md', sort=False):
            if not isinstance(md, tuple):
                continue
            seen, keep = set(), []
            for rn, g2 in grp.groupby('レシピ名', sort=False):
                k = _slot_key(rn)
                if k in seen:
                    continue
                seen.add(k)
                keep.append(g2)
            if not keep:
                continue
            one = pd.concat(keep)
            try:
                d = datetime.date(data.base_year, int(md[0]), int(md[1]))
            except ValueError:
                continue
            recs.append({
                'date': d,
                'kcal': pd.to_numeric(one['カロリー'], errors='coerce').sum(),
                'protein': pd.to_numeric(one['たんぱく質'], errors='coerce').sum(),
                'salt': pd.to_numeric(one['食塩相当量'], errors='coerce').sum(),
            })
        if recs:
            out[month] = pd.DataFrame(recs)
    return out


def _drop_history_months(history, exclude_months):
    """履歴から、指定した月のデータを取り除く。
    チェック対象の月が履歴にも含まれていると『過去』として機能しないため、
    判定対象月が確定した時点で除外する（ユーザー指定）。
    その月にしか登場しないレシピ／商品は履歴から消えるが、
    判定対象月のデータは day_csv 側から候補に入るため問題ない。"""
    if not history or not exclude_months:
        return history, 0
    dropped = 0

    def _filt(dmap):
        nonlocal dropped
        out = {}
        for name, dates in dmap.items():
            keep = [d for d in dates if pd.Timestamp(d).month not in exclude_months]
            dropped_here = len(dates) - len(keep)
            dropped += dropped_here
            if keep:
                out[name] = keep
        return out

    kept_dish = _filt(history['dish'])
    removed_names = set(history['dish']) - set(kept_dish)
    return {
        'dish': kept_dish,
        'prod': _filt(history['prod']),
        'prod_id': _filt(history.get('prod_id', {})),
        'recipe_products': {k: v for k, v in history['recipe_products'].items()
                            if k not in removed_names},
        'all_names': history['all_names'] - removed_names,
        'recipe_ids': {k: v for k, v in history['recipe_ids'].items()
                       if k not in removed_names},
    }, len(removed_names)


def load_history(history_csv_paths, size='M'):
    """過去メニューCSV（複数月分）を読み、代替え案の候補選定・周期チェックに使う履歴を返す。
    判定（違反チェック）に使うのは商品ID単位の履歴（prod_id・No.32の周期チェック専用）のみで、
    それ以外（dish/prod等）は代替え案の候補選定にしか使わない。
    商品名は変更されることがあるため、商品IDが取れる場合は商品ID単位でも履歴を保持する
    （ユーザー確認済み：商品名より商品IDの方が追跡として確実）。
    戻り値: dict(dish=..., prod=..., prod_id=..., recipe_products=..., all_names=..., fried_names=...)"""
    dish, prod, prod_id, recipe_prods = {}, {}, {}, {}
    recipe_pids = {}
    all_names, fried_ids_by_name = set(), {}
    for path in history_csv_paths or []:
        df = pd.read_csv(path)
        df = _normalize_text_columns(df)
        df = _filter_size(df, size)
        df = df.assign(_dt=df['名称'].apply(_parse_full_date)).dropna(subset=['_dt'])
        df = df[~df['レシピ名'].astype(str).str.contains('備品', na=False)]
        if not len(df):
            continue
        for recipe, grp in df.groupby('レシピ名', sort=False):
            rn = str(recipe)
            dish.setdefault(rn, set()).update(grp['_dt'].tolist())
            recipe_prods.setdefault(rn, set()).update(grp['商品名'].astype(str).tolist())
            if '商品ID' in grp.columns:
                _pi = pd.to_numeric(grp['商品ID'], errors='coerce').dropna().astype(int)
                recipe_pids.setdefault(rn, set()).update(_pi.tolist())
            all_names.add(rn)
            if 'レシピID' in grp.columns:
                ids = pd.to_numeric(grp['レシピID'], errors='coerce').dropna().astype(int)
                if len(ids):
                    fried_ids_by_name.setdefault(rn, set()).update(ids.tolist())
        for p, grp in df.groupby('商品名', sort=False):
            pn = str(p)
            if cm.is_noise(pn) or '終売' in pn:
                continue
            prod.setdefault(pn, set()).update(grp['_dt'].tolist())
            if '商品ID' in grp.columns:
                ids = pd.to_numeric(grp['商品ID'], errors='coerce').dropna().unique()
                for pid in ids:
                    prod_id.setdefault(int(pid), set()).update(grp['_dt'].tolist())
    return {
        'dish': {k: sorted(v) for k, v in dish.items()},
        'prod': {k: sorted(v) for k, v in prod.items()},
        'prod_id': {k: sorted(v) for k, v in prod_id.items()},
        'recipe_products': recipe_prods,
        'recipe_prod_ids': recipe_pids,
        'all_names': all_names,
        'recipe_ids': fried_ids_by_name,
    }


def load_workbook_data(xlsx_path, night_csv_paths=None, day_csv_paths=None, veg_master_path=None,
                        seasoning_csv_path=None, fried_master_path=None, history_csv_paths=None,
                        size='M', product_frame_paths=None, settings_paths=None, veg_tier_path=None,
                        discontinued_book=None):
    """xlsx_path: メインのメニューワークブック。
    night_csv_paths: {month: csv_path} 夜食材CSV（任意）。
    day_csv_paths: {(month, '昼'|'夜'): csv_path} 商品ID単位のNo.1判定用CSV（任意）。
        「N月使用食材」シートが別商品ライン（例:DXライン）と混ざっている場合など、
        メニュー一覧と同じラインの食材CSVを明示的に渡したい時に使う。
    veg_master_path: 野菜マスタ_テンプレート.xlsx のパス（任意）。No.9（見た目色の2日連続判定）用。
    seasoning_csv_path: 調味料.csv のパス（任意）。No.8（食材+調味料の重複判定）で、
        キーワードでなく実際の調味料マスタの商品IDで調味料かどうかを判定するために使う。"""
    night_csv_paths = night_csv_paths or {}
    day_csv_paths = day_csv_paths or {}
    data = MenuData()
    # 設定シート（数値・商品ID例外・キーワード）。渡されなければコードの既定値に戻す
    reset_settings()
    if settings_paths:
        _tab_rows, _disc_rows = {}, None
        for _tab, _pth in dict(settings_paths).items():
            try:
                if _tab == '終売':
                    _disc_rows = load_discontinued_csv(_pth)
                else:
                    _tab_rows[_tab] = load_settings_csv(_pth)
            except Exception as e:
                data.master_checks.append(('警告', f'設定シートのタブ「{_tab}」を読み込めませんでした（{e}）。既定値で動かします'))
        data.master_checks.extend(apply_settings(_tab_rows))
        if _disc_rows is not None:
            data.master_checks.extend(apply_discontinued(_disc_rows))
    # 終売の一覧：月ごとのシート（{タブ名: 行のリスト}）。渡されたら設定シートの『終売』タブより優先する
    if discontinued_book is not None:
        _prods, _used = [], []
        for _tabname, _rows in discontinued_book.items():
            _got = parse_discontinued_book_rows(_rows, _tabname)
            _prods += _got
            _used.append(f'{_tabname}（{len(_got)}件）')
        data.master_checks.extend(apply_discontinued({'products': _prods, 'kw': []}))
        if not _used:
            data.master_checks.append(('情報', '終売の一覧：月ごとのシートに該当するタブがありませんでした'))
    # 野菜の使用間隔シート（No.30）。設定シートより後に反映する（シートの内容を優先）。渡されなければコード内の表
    _veg_msgs = apply_veg_tier(veg_tier_path)
    data.master_checks.extend(m for m in _veg_msgs if m[0] != '情報')   # 「シートから読み込みました」は画面に出さない（接続状態の●で分かる）
    if veg_tier_path and any(lv == '情報' for lv, _m in _veg_msgs) and settings_paths:
        if any(lab == '間隔の制約がほぼ無い野菜の商品ID' for rows in locals().get('_tab_rows', {}).values() for lab, _v, _n in rows):
            data.master_checks.append(('注意', '設定シートの「間隔の制約がほぼ無い野菜の商品ID」は、野菜の使用間隔シートを読んでいるため'
                                               '使われていません（野菜の使用間隔シートの方を直してください。設定シート側の行は消して構いません）'))
    if product_frame_paths is not None:
        # 月ごとの商品枠シート（{月: CSVのパス}）。渡されたら、No.27/No.32はこのシートの内容で判定する。
        data.product_frames = {}
        for _m, _pth in dict(product_frame_paths).items():
            try:
                _ents, _notes = load_product_frame_csv(_pth)
            except Exception as e:
                data.master_checks.append(('警告', f'{_m}月の商品枠シートを読み込めませんでした（{e}）'))
                continue
            for _n in _notes:
                data.master_checks.append(('注意', _n))
            if _ents:
                data.product_frames[int(_m)] = _ents
    if veg_master_path:
        try:
            data.veg_color_map = load_veg_color_map(veg_master_path)
        except Exception as e:
            data.warnings.append(f'野菜マスタの読み込みに失敗しました（{e}）')
    if seasoning_csv_path:
        try:
            data.seasoning_ids = load_seasoning_ids(seasoning_csv_path)
            data.seasoning_names = load_seasoning_names(seasoning_csv_path)
        except Exception as e:
            data.warnings.append(f'調味料.csvの読み込みに失敗しました（{e}）')
    if fried_master_path:
        try:
            data.fried_recipe_ids = load_fried_recipe_ids(fried_master_path)
        except Exception as e:
            data.warnings.append(f'食材データ.xlsx（当日揚げ）の読み込みに失敗しました（{e}）')
        try:
            data.ng_product_ids, data.ng_product_names = load_ng_product_ids(fried_master_path)
        except Exception as e:
            data.warnings.append(f'食材データ.xlsx（禁止食材・調味料該当）の読み込みに失敗しました（{e}）')
        try:
            data.recipe_nutrition = load_recipe_nutrition(fried_master_path)
        except Exception as e:
            data.warnings.append(f'食材データ.xlsx（レシピ別栄養価）の読み込みに失敗しました（{e}）')
    # day_csv_paths は {(月, '昼'|'夜'): path} でも、パスのリストでも受け付ける。
    # 中身の名称欄から月・昼夜・サイズを判定するため、「S・M混在／昼夜1ファイル」形式でも読める。
    items = (list(day_csv_paths.items()) if isinstance(day_csv_paths, dict)
             else [(None, p) for p in (day_csv_paths or [])])
    for key, path in items:
        try:
            df = _read_day_csv(path)
            # 名称が「☆プレミアム）高齢者 S・M 26年11月24日(火)の夜【M】」のようにプレミアム表記の食事は
            # プレミアム日として覚えておく（11月以降のメニューから名称で判別できる）
            try:
                _prem = df[df['名称'].astype(str).str.contains('プレミアム', na=False)]
                for _nm, _md in zip(_prem['名称'], _prem['md']):
                    _sl = _parse_slot(_nm)
                    if isinstance(_md, tuple) and _sl:
                        data.premium_meals.add((int(_md[0]), int(_md[1]), _sl))
            except Exception:
                pass
            parts = _split_day_csv(df, size)
            if not parts and isinstance(key, tuple):
                # 名称から昼夜を判定できない旧形式は、指定されたキーをそのまま使う
                parts = {key: _filter_size(df, size)}
            if not parts:
                data.warnings.append(
                    f'{os.path.basename(str(path))}：月・昼夜を判定できず読み込めませんでした')
                continue
            # 名称欄（例:高齢者 S・M 26年6月1日(月)の昼【M】）から年を拾っておく
            for nm in df['名称'].astype(str).head(50):
                dt = _parse_full_date(nm)
                if dt is not None:
                    data.base_year = dt.year
                    break
            for k, sub in parts.items():
                if k in data.day_csv:
                    data.day_csv[k] = pd.concat([data.day_csv[k], sub], ignore_index=True)
                else:
                    data.day_csv[k] = sub
        except Exception as e:
            data.warnings.append(f'{key or path}：day_csv読み込みに失敗しました（{e}）')
    if history_csv_paths:
        try:
            data.history = load_history(history_csv_paths, size)
            n_dish = len(data.history['dish'])
            data.warnings.append(
                f'過去メニュー{len(history_csv_paths)}ファイル（レシピ{n_dish}種類）を'
                '代替え案の候補として読み込みました（違反判定には使いません）')
        except Exception as e:
            data.warnings.append(f'過去メニューの読み込みに失敗しました（{e}）')
    # メニューワークブックは任意。無い場合は食材CSVだけで判定する（ユーザー指定）。
    if xlsx_path:
        xl = pd.ExcelFile(xlsx_path)
        wb_raw = openpyxl.load_workbook(xlsx_path, data_only=True)
        sheet_names = xl.sheet_names
    else:
        xl = wb_raw = None
        sheet_names = []
    shoku_sheets = _find_month_sheets(sheet_names, r'使用食材$')
    lunchdinner_sheets = _find_month_sheets(sheet_names, r'昼夕')
    lunch_tagged_sheets = _find_month_sheets(sheet_names, r'昼$')
    night_sheets = _find_month_sheets(sheet_names, r'.*夜食材$')
    nutrition_daily_sheets = _find_month_sheets(sheet_names, r'栄養価$')
    months = sorted(set(shoku_sheets) | set(lunchdinner_sheets))
    if not months:
        # ワークブックが無い（または該当シートが無い）場合は、食材CSVの月を対象にする
        months = sorted({m for (m, _slot) in data.day_csv})
        if not months:
            raise ValueError(
                'チェックする月を特定できませんでした。食材CSV（または「N月使用食材」'
                '「N月昼夕...」シートを含むワークブック）をアップロードしてください。')
        data.warnings.append(
            'メニューワークブックが無いため、食材CSVだけで判定しました（対象: '
            + '、'.join(f'{m}月' for m in months) + '）。'
            'メイン/サブ/副菜/サラダの枠はCSVのレシピ出現順から復元しています。')
    # 食材CSVが渡された場合は、そのCSVがある月だけを判定対象にする（ユーザー指定）。
    # 1ヶ月分だけアップロードした時に、ワークブック内の他の月まで（使用食材シートへの
    # フォールバックで）判定されてしまうのを防ぐ。
    # 判定対象月は、実際に読み込めた食材CSVの中身（名称欄の日付）から決める。
    # 引数のキーはファイル名由来で当てにならない場合があるため使わない。
    if data.day_csv:
        csv_months = {m for (m, _slot) in data.day_csv}
        excluded = [m for m in months if m not in csv_months]
        if any(m in csv_months for m in months):
            if excluded:
                months = [m for m in months if m in csv_months]
                data.warnings.append(
                    '食材CSVがある月のみを判定対象にしました（対象外: '
                    + '、'.join(f'{m}月' for m in excluded)
                    + '）。全期間を見る場合はその月の食材CSVも追加してください。')
        else:
            # ワークブックと食材CSVの月がまったく噛み合っていない＝設定ミスの可能性が高い。
            # 黙って食材CSVを無視すると、古い月の結果が出て誤解を招くため明示的に警告する。
            data.warnings.append(
                '【要確認】食材CSVの月（'
                + '、'.join(f'{m}月' for m in sorted(csv_months))
                + '）が、メニューワークブックの月（'
                + '、'.join(f'{m}月' for m in months)
                + '）と一致しません。食材CSVは判定に使われていません。'
                '同じ月のワークブックをアップロードしてください。')
    data.months = months
    # チェック対象月が履歴にも入っていると「過去」として機能しないため取り除く（ユーザー指定）
    if data.history:
        before = len(data.history['dish'])
        data.history, removed = _drop_history_months(data.history, set(months))
        if removed:
            data.warnings.append(
                'チェック対象月（' + '、'.join(f'{m}月' for m in months)
                + '）と重なる過去メニューを候補から除外しました'
                f'（レシピ {before}→{len(data.history["dish"])}種類）')
    NUTRI_COLS = ['カロリー', 'たんぱく質', '食塩相当量']
    for month in months:
        # 食材ベースの判定（No.4/6/7/21/25/27/28/29/30/31等）は、メニュー一覧と同じ商品ライン
        # であることが保証されている day_csv_paths を常に最優先で使う。
        # 「N月使用食材」シートは、DX弁当など別ラインのデータが同名パターンで紛れ込んでいる
        # ことがある（実データで確認済み）ため、day_csvが無い場合のみフォールバックで使う。
        if (month, '昼') in data.day_csv:
            data.shoku[month] = cm.build_day_index(data.day_csv[(month, '昼')])
        elif month in shoku_sheets:
            df = pd.read_excel(xl, shoku_sheets[month], header=0)
            df = _normalize_text_columns(df)
            data.shoku[month] = cm.build_day_index(df)
            data.warnings.append(f'{month}月：昼のday_csvが無いため「{month}月使用食材」シートを使用（別ラインの混在に注意）')
        else:
            data.warnings.append(f'{month}月：「{month}月使用食材」シートが見つからず、食材ベースの判定をスキップしました')
        if (month, '夜') in data.day_csv:
            data.shoku_night[month] = cm.build_day_index(data.day_csv[(month, '夜')])
        elif month in night_sheets:
            df = pd.read_excel(xl, night_sheets[month], header=0)
            df = _normalize_text_columns(df)
            data.shoku_night[month] = cm.build_day_index(df)
        elif month in night_csv_paths:
            try:
                df = pd.read_csv(night_csv_paths[month])
                df = _normalize_text_columns(df)
                data.shoku_night[month] = cm.build_day_index(df)
            except Exception as e:
                data.warnings.append(f'{month}月：夜食材CSVの読み込みに失敗しました（{e}）')
        else:
            data.warnings.append(f'{month}月：夜（夕）の食材データが見つからず、昼夜合算が必要な一部ルールをスキップしました')
        # No.14（栄養素基準）専用。優先順位：
        #   1) 「N月栄養価」シート（1日1行に集計済みのkcal/protein/salt。ユーザー指定）
        #   2) 「N月使用食材」シート（カロリー等の列を持つ場合、食材単位で合算）
        if month in nutrition_daily_sheets:
            df_daily = _find_nutrition_daily_sheet(wb_raw, nutrition_daily_sheets[month])
            if len(df_daily):
                data.nutrition_daily[month] = df_daily
            else:
                data.warnings.append(f'{month}月：「{nutrition_daily_sheets[month]}」からエネルギー列を検出できませんでした')
        elif month in shoku_sheets:
            df_n = pd.read_excel(xl, shoku_sheets[month], header=0)
            df_n = _normalize_text_columns(df_n)
            if all(c in df_n.columns for c in NUTRI_COLS):
                data.nutrition_shoku[month] = cm.build_day_index(df_n)
            else:
                data.warnings.append(f'{month}月：「{month}月使用食材」シートに栄養価列が無いため、No.14（栄養素基準）は{month}月をスキップしました')
        if month in lunchdinner_sheets:
            ws = wb_raw[lunchdinner_sheets[month]]
            data.rows += _parse_lunch_dinner_sheet(ws)
        if month in lunch_tagged_sheets:
            df = pd.read_excel(xl, lunch_tagged_sheets[month], header=None)
            data.menu_lunch_tagged[month] = df
    # 「N月昼夕」シートが無い月は、食材CSVのレシピ出現順から枠を復元する
    missing_rows_months = [m for m in months if m not in lunchdinner_sheets]
    if missing_rows_months and data.day_csv:
        derived = [r for r in rows_from_day_csv(data, size) if r[0].month in missing_rows_months]
        if derived:
            data.rows += derived
            data.warnings.append(
                '、'.join(f'{m}月' for m in missing_rows_months)
                + '：「N月昼夕...」シートが無いため、食材CSVのレシピ出現順から'
                'メイン/サブ/副菜1/副菜2/サラダを復元しました'
                '（同じ枠の選択肢は名寄せし、6枠目以降＝混ぜご飯は対象外）')
    elif missing_rows_months:
        data.warnings.append(
            '、'.join(f'{m}月' for m in missing_rows_months)
            + '：「N月昼夕...」シートも食材CSVも無く、No.3/5・No.24・No.28・No.29 をスキップしました')
    # 栄養価シートが無い月は、栄養価列を持つ食材CSVから日別に集計する
    if data.day_csv:
        for month, df_n in nutrition_from_day_csv(data).items():
            if month in months and month not in data.nutrition_daily and len(df_n):
                data.nutrition_daily[month] = df_n
                data.warnings.append(
                    f'{month}月：「{month}月栄養価」シートが無いため、'
                    '食材CSVの栄養価列から日別に集計しました（昼のみ・同じ枠の選択肢は1つに名寄せ）')
    all_dates = [r[0] for r in data.rows]
    if all_dates:
        data.date_range = pd.date_range(min(all_dates), max(all_dates))
    else:
        # rowsが無い場合はshokuの日付から範囲を作る
        mds = []
        for month, shoku in data.shoku.items():
            for md in shoku['md'].dropna().unique():
                try:
                    mds.append(datetime.date(data.base_year, int(md[0]), int(md[1])))
                except Exception:
                    pass
        if mds:
            data.date_range = pd.date_range(min(mds), max(mds))
    return data


def _shoku_for(data, month, night=False):
    d = data.shoku_night if night else data.shoku
    return d.get(month)


def raw_dish_names(data, date):
    names = set()
    month = date.month
    md = (date.month, date.day)
    for shoku in [data.shoku.get(month), data.shoku_night.get(month)]:
        if shoku is None:
            continue
        sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
        for _, r in sub.iterrows():
            prod = str(r['商品名'])
            qty = r.get('食材数量')
            if pd.isna(qty) or qty == 0 or cm.is_noise(prod):
                continue
            rn = str(r['レシピ名'])
            if rn and '備品' not in rn:
                names.add(rn)
    return names


def dishes_products(data, date):
    """(レシピ名 -> [商品名,...]) を昼夜合算で返す（基礎調味料含む）"""
    month = date.month
    md = (date.month, date.day)
    out = {}
    for shoku in [data.shoku.get(month), data.shoku_night.get(month)]:
        if shoku is None:
            continue
        sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
        for _, r in sub.iterrows():
            prod = str(r['商品名'])
            qty = r.get('食材数量')
            if pd.isna(qty) or qty == 0 or cm.is_noise(prod):
                continue
            out.setdefault(str(r['レシピ名']), []).append(prod)
    return out


def _min_gap_check(data, match_fn, min_gap, rule_no, rule_name, severity='中'):
    """スペーシング型：min_gap日以内の再使用はNG（例：かにのふわふわ5日以上空ける）"""
    dr = data.date_range
    dates_with = []
    for d in dr:
        names = raw_dish_names(data, d)
        hit = sorted(n for n in names if match_fn(n))   # 順番を固定（実行のたびに表示が変わらないように）
        if hit:
            dates_with.append((d, hit))
    viol = []
    for i in range(1, len(dates_with)):
        d0, _ = dates_with[i - 1]
        d1, h1 = dates_with[i]
        gap = (d1 - d0).days
        if gap <= min_gap:
            pool = _filtered_dish_hist(data, match_fn)
            # 平日昼と土日祝（＋平日夜）で近い場合は、平日昼を動かさず前回側を差し替える（担当者判断・2026/10）
            sl1 = [sl for sl in ('昼', '夜') if any(match_fn(n) for n in raw_dish_names_slot(data, d1, sl))]
            sl0 = [sl for sl in ('昼', '夜') if any(match_fn(n) for n in raw_dish_names_slot(data, d0, sl))]
            _n0 = (sorted(n for n in raw_dish_names_slot(data, d0, _rep_slot(d0, sl0)) if match_fn(n)) or [dates_with[i - 1][1][0]])[0]
            side, _r0, _r1 = _pair_target(data, d0, sl0, _n0, d1, sl1, h1[0])
            if side is None:
                suggestion = _both_fixed_text((d0, _r0, _n0), (d1, _r1, h1[0]))
            elif side == 'prev':
                r0 = _n0
                cand = _pick_least_recent(pool.keys(), pool, d0, exclude={r0, h1[0]}, spread=data.suggested, data=data)
                tgt = f'{d0.strftime("%-m/%-d")}({WD_JP[d0.weekday()]}){_r0}'
                suggestion = (f'{tgt}の「{r0[:18]}」を「{cand[:20]}」等に変更（平日昼は変更しない）' if cand
                              else f'{tgt}の使用日をずらす（平日昼は変更しない）')
            else:
                cand = _pick_least_recent(pool.keys(), pool, d1, exclude={h1[0]}, spread=data.suggested, data=data)
                suggestion = f'代わりに「{cand[:20]}」等に変更' if cand else '使用日をずらす'
            viol.append({
                '日付': d1.strftime('%-m/%-d'), '曜日': WD_JP[d1.weekday()], 'No': rule_no, 'ルール': rule_name,
                '該当箇所': f'前回{d0.strftime("%-m/%-d")} → 今回{d1.strftime("%-m/%-d")}:{h1[0][:16]}',
                '理由': f'{gap}日しか空いていない（要{min_gap + 1}日以上）',
                '修正提案': suggestion, '重要度': severity,
            })
    return pd.DataFrame(viol)


def _max_gap_check(data, match_fn, max_gap, rule_no, rule_name, severity='中'):
    """頻度型：max_gap日を超えて使用が無いとNG（例：魚メニューは3日に1回以上）"""
    dr = data.date_range
    dates_with = []
    for d in dr:
        names = raw_dish_names(data, d)
        hit = sorted(n for n in names if match_fn(n))   # 順番を固定（実行のたびに表示が変わらないように）
        if hit:
            dates_with.append((d, hit))
    viol = []
    pool = _filtered_dish_hist(data, match_fn)
    if dates_with:
        gap0 = (dates_with[0][0] - dr[0]).days
        if gap0 > max_gap:
            cand = _pick_least_recent(pool.keys(), pool, dr[0], spread=data.suggested)
            suggestion = f'「{cand[:20]}」等を追加検討' if cand else '追加を検討'
            viol.append({
                '日付': dr[0].strftime('%-m/%-d'), '曜日': WD_JP[dr[0].weekday()], 'No': rule_no,
                'ルール': rule_name + '（期間開始〜初回）',
                '該当箇所': f'{dr[0].strftime("%-m/%-d")}〜{dates_with[0][0].strftime("%-m/%-d")}',
                '理由': f'{gap0}日間使用なし', '修正提案': suggestion, '重要度': severity,
            })
    for i in range(1, len(dates_with)):
        d0, _ = dates_with[i - 1]
        d1, h1 = dates_with[i]
        gap = (d1 - d0).days
        if gap > max_gap:
            cand = _pick_least_recent(pool.keys(), pool, d1, spread=data.suggested)
            suggestion = f'間隔内に「{cand[:20]}」等を追加' if cand else '間隔内に追加'
            viol.append({
                '日付': d1.strftime('%-m/%-d'), '曜日': WD_JP[d1.weekday()], 'No': rule_no, 'ルール': rule_name,
                '該当箇所': f'前回{d0.strftime("%-m/%-d")} → 今回{d1.strftime("%-m/%-d")}:{h1[0][:16]}',
                '理由': f'{gap}日間使用なし（上限{max_gap}日）',
                '修正提案': suggestion, '重要度': severity,
            })
    return pd.DataFrame(viol)


# ---------------- 各ルールの判定関数（run_check.py の最終版ロジックを月非依存化） ----------------

WEIGHT_UNITS = {'g', 'cc', 'ｇ', 'ｍｌ', 'ml'}
POS_ORDER_5 = ['メイン', 'サブ', '副菜1', '副菜2', 'サラダ']


def _usage_history(data):
    """商品名(NFKC)ごとに使用日(Timestamp)のソート済みリストを返す（day_csv全体から構築、キャッシュ有）。
    代替え案（NG時の具体的な代替商材提案）で『直近使われていない候補』を選ぶために使う。
    day_csvが渡されていない場合は、「N月使用食材」シート由来のdata.shoku/shoku_nightから
    同じ形の履歴を作る（day_csv無しでも代替え案を具体名で出せるようにするため）。"""
    if data._usage_hist is not None:
        return data._usage_hist
    md2date = {(ts.month, ts.day): ts for ts in (data.date_range if data.date_range is not None else [])}
    hist = {}
    sources = list(data.day_csv.values())
    if not sources:
        # フォールバック：day_csvが無い場合は使用食材シート（build_day_index済み）を使う
        sources = [df for df in list(data.shoku.values()) + list(data.shoku_night.values())
                   if df is not None]
    for df in sources:
        if df is None or '商品名' not in df.columns:
            continue
        for _, r in df.iterrows():
            name = str(r['商品名'])
            if cm.is_noise(name) or '終売' in name:
                continue
            md = r.get('md')
            if not isinstance(md, tuple):
                continue
            dt = md2date.get(md)
            if dt is None:
                continue
            hist.setdefault(name, set()).add(dt)
    # 過去メニュー（履歴）があれば統合する。判定には使わず、代替え案の候補選定にだけ効く。
    if data.history:
        for name, dates in data.history['prod'].items():
            hist.setdefault(name, set()).update(dates)
    data._usage_hist = {k: sorted(v) for k, v in hist.items()}
    return data._usage_hist


def _usage_history_by_id(data):
    """商品ID(int)ごとに使用日(Timestamp)のソート済みリストを返す（キャッシュ有）。
    _usage_history（商品名ベース）と同じ考え方だが、商品名は変更されることがあるため、
    複数月にわたる周期チェック（No.32の「隔月1回」「3カ月1回」等）には商品IDで追跡する
    （ユーザー確認済み）。day_csv/shoku・shoku_night由来の当期データに、過去メニュー履歴
    （data.history['prod_id']・history_csv_pathsで渡した場合のみ）を統合する。"""
    if getattr(data, '_usage_hist_id', None) is not None:
        return data._usage_hist_id
    md2date = {(ts.month, ts.day): ts for ts in (data.date_range if data.date_range is not None else [])}
    hist = {}
    sources = list(data.day_csv.values())
    if not sources:
        sources = [df for df in list(data.shoku.values()) + list(data.shoku_night.values())
                   if df is not None]
    for df in sources:
        if df is None or '商品ID' not in df.columns:
            continue
        for _, r in df.iterrows():
            pid = pd.to_numeric(r.get('商品ID'), errors='coerce')
            if pd.isna(pid):
                continue
            md = r.get('md')
            if not isinstance(md, tuple):
                continue
            dt = md2date.get(md)
            if dt is None:
                continue
            # date_range側はdatetime.date、履歴側（history_csv_paths由来）はpd.Timestampのため、
            # 同じ集合内で混在すると比較・ソート時にTypeErrorになる。pd.Timestampに統一する。
            hist.setdefault(int(pid), set()).add(pd.Timestamp(dt))
    # 過去メニュー履歴（history_csv_paths）があれば統合する。No.32の周期チェック専用。
    if data.history and 'prod_id' in data.history:
        for pid, dates in data.history['prod_id'].items():
            hist.setdefault(pid, set()).update(pd.Timestamp(dt) for dt in dates)
    data._usage_hist_id = {k: sorted(v) for k, v in hist.items()}
    return data._usage_hist_id


def _days_since_last_use(hist, name, before_date):
    """before_date時点で、その商品(name)が最後に使われたのが何日前か。未使用なら大きな値を返す。
    hist側はTimestamp、呼び出し側はdatetime.dateの場合があるため型を揃えて比較する。"""
    bd = pd.Timestamp(before_date)
    uses = [pd.Timestamp(d) for d in hist.get(name, [])]
    uses = [d for d in uses if d < bd]
    if not uses:
        return 10 ** 6
    return (bd - uses[-1]).days


def _day_recipe_names(data, date):
    """その日（昼・夜の両方）に実際に使われているレシピ名の集合（生の表記とNFKC正規化後の両方。
    キャッシュ有）。代替え案の候補から『同じ日の別の食事に既に入っているレシピ』を外すために使う。
    データ源は、使用食材シート由来（raw_dish_names）・食材CSV（day_csv）・data.rows の全て。"""
    if date is None:
        return set()
    cache = getattr(data, '_day_names_cache', None)
    if cache is None:
        cache = {}
        data._day_names_cache = cache
    key = (date.month, date.day)
    if key in cache:
        return cache[key]
    names = set(raw_dish_names(data, date))
    for slot in ('昼', '夜'):
        df = data.day_csv.get((date.month, slot))
        if df is None:
            continue
        sub = df[(df['md'] == key) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
        names |= set(sub['レシピ名'].astype(str))
    dk = _date_key(date)
    for (dd, _wd, _ss, _pos, nm) in data.rows:
        if _date_key(dd) == dk:
            names.add(nm)
    names |= {_nfkc(n) for n in names}
    cache[key] = names
    return names


NEAR_DAYS_WINDOW = 3   # 代替え案に「前後3日以内に既に入っているレシピ」を出さない（担当者指定・2026/10）
NEAR_FALLBACK_NOTE = f'（※他に提案できる候補が無く、前後{NEAR_DAYS_WINDOW}日以内に同じメニューが入っているものを提案しています）'


def _note_near_fallback(data, date, name, veg_conflict=None):
    """他に候補が無くて、(a)前後NEAR_DAYS_WINDOW日以内に既に入っているレシピ、または
    (b)前後の日のメニュー名と同じ野菜名が被るレシピを提案した場合に記録する。
    最終的に run_all_checks の後処理（_apply_near_fallback_note）で修正提案の末尾に注記を付ける。
    veg_conflict: (b)の野菜名リスト。Noneなら(a)として記録する。"""
    if data is None or date is None or not name:
        return
    store = getattr(data, '_near_fallback', None)
    if store is None:
        store = {}
        data._near_fallback = store
    ts = pd.Timestamp(date)
    kind = 'near' if veg_conflict is None else ('veg:' + '/'.join(veg_conflict))
    for nm in (name, _nfkc(name)):
        store.setdefault(nm, {}).setdefault(kind, set()).add((ts.month, ts.day))


def _note_candidate_fallback(data, date, name, near=(), removed=()):
    """候補 name が『前後の日と近い』または『前後の日のメニュー名と野菜名が被る』場合に注記用の記録をする。"""
    if data is None or date is None or name is None:
        return
    if near and (name in near or _nfkc(name) in near):
        _note_near_fallback(data, date, name)
    vc = _veg_name_conflict(data, date, name, removed)
    if vc:
        _note_near_fallback(data, date, name, veg_conflict=vc)


def _apply_near_fallback_note(combined, data):
    """修正提案が『前後3日以内に同じメニューが入っているものしか出せなかった』『前後の日のメニュー名と
    野菜名が被るものしか出せなかった』場合に、その旨を末尾に付ける。
    記録（data._near_fallback）の (レシピ名, 月日) が、行の日付または修正提案文中の M/D と一致し、
    かつ修正提案文にそのレシピ名が含まれる行だけが対象（担当者指定・2026/10）。"""
    store = getattr(data, '_near_fallback', None)
    if not store or combined is None or not len(combined):
        return combined

    def _fix(row):
        sug = row.get('修正提案')
        if not isinstance(sug, str) or not sug or '※他に提案できる候補が無く' in sug:
            return sug
        mds = set()
        for m, d in re.findall(r'(\d{1,2})/(\d{1,2})', str(row.get('日付', '')) + ' ' + sug):
            mds.add((int(m), int(d)))
        sug_n = _nfkc(sug)
        notes = []
        for name, kinds in store.items():
            if not (name in sug or name in sug_n):
                continue
            for kind, dates in kinds.items():
                if not (dates & mds):
                    continue
                if kind == 'near':
                    n = f'前後{NEAR_DAYS_WINDOW}日以内に同じメニューが入っているものを提案しています'
                else:
                    n = f'前後の日のメニュー名と同じ野菜名（{kind[4:]}）が被るものを提案しています'
                if n not in notes:
                    notes.append(n)
        if not notes:
            return sug
        return sug + '（※他に提案できる候補が無く、' + '／'.join(notes) + '）'
    combined = combined.copy()
    combined['修正提案'] = combined.apply(_fix, axis=1)
    return combined


def _near_day_recipe_names(data, date, window=NEAR_DAYS_WINDOW):
    """date の前後 window 日以内（当日は除く）に、メニュー表で既に使われているレシピ名の集合。
    代替え案に出したレシピが、数日後（前）に同じものが入っていて間隔が近すぎる問題の対策
    （担当者指摘・2026/10：1/11夜の代替案「かぼちゃの煮物」が2日後の1/13夜に入っていた）。
    _day_recipe_names を前後の日付で束ねるだけで、検出ルール（No.30等）の判定には影響しない。"""
    if date is None or not window:
        return set()
    out = set()
    base = pd.Timestamp(date)
    for k in range(1, int(window) + 1):
        for sign in (-1, 1):
            out |= _day_recipe_names(data, base + pd.Timedelta(days=sign * k))
    return out


# メニュー名に出てくる野菜名（表記ゆれは正規名にまとめる）。代替え案が、前後の日のメニュー名と
# 同じ野菜名で被る（例：1/2昼「青菜とコーンのバター醤油」→1/3夜「キャベツとコーンの和風クリーミーサラダ」）
# のを避けるために使う（担当者指摘・2026/10）。検出ルールには影響しない。
NAME_VEG_PATTERNS = [
    ('コーン', r'(?<!ス)(?:ヤング)?コーン|とうもろこし'),
    ('人参', r'人参|にんじん|ニンジン|キャロット'),
    ('ほうれん草', r'ほうれん草|ほうれんそう|ホウレン草|ホウレンソウ'),
    ('小松菜', r'小松菜|こまつな'),
    ('青菜', r'青菜'),
    ('チンゲン菜', r'チンゲン菜|ちんげん菜|チンゲンサイ|青梗菜'),
    ('キャベツ', r'キャベツ|きゃべつ'),
    ('白菜', r'白菜'),
    ('ブロッコリー', r'ブロッコリー'),
    ('カリフラワー', r'カリフラワー|花野菜'),
    ('大根', r'大根(?!葉)|だいこん(?!葉)'),   # 大根葉は別の食材（担当者確認・2026/11：切干大根と大根葉は被りではない）
    ('かぶ', r'蕪|(?<![ぁ-んァ-ン])かぶ(?![ぁ-んァ-ン])|(?<![ぁ-んァ-ン])カブ(?![ぁ-んァ-ン])'),
    ('ごぼう', r'ごぼう|ゴボウ|牛蒡'),
    ('れんこん', r'れんこん|レンコン|蓮根'),
    ('ピーマン', r'ピーマン'),
    ('パプリカ', r'パプリカ'),
    ('なす', r'(?<![ァ-ン])ナス(?![ァ-ン])|茄子|(?<![ぁ-ん])なす(?=[のとやをが・、 ]|$)'),
    ('かぼちゃ', r'かぼちゃ|カボチャ|南瓜'),
    ('じゃがいも', r'じゃがいも|ジャガイモ|じゃが芋|男爵いも|男爵芋'),
    ('さつま芋', r'さつま芋|さつまいも|サツマイモ|薩摩芋'),
    ('里芋', r'里芋|さといも|サトイモ'),
    ('玉ねぎ', r'玉ねぎ|たまねぎ|玉葱|オニオン'),
    ('ねぎ', r'(?<![玉])ねぎ|(?<![玉])ネギ|長ねぎ|白ねぎ'),
    ('ニラ', r'(?<![ァ-ン])ニラ|(?<![ぁ-ん])にら(?=[のとやをが・、 ]|$)'),
    ('もやし', r'もやし|モヤシ'),
    ('水菜', r'水菜'),
    ('きのこ', r'きのこ|キノコ'),
    ('しいたけ', r'しいたけ|シイタケ|椎茸'),
    ('えのき', r'えのき|エノキ'),
    ('しめじ', r'しめじ|シメジ'),
    ('舞茸', r'舞茸|まいたけ|マイタケ'),
    ('インゲン', r'インゲン|いんげん|隠元'),
    ('オクラ', r'オクラ'),
    ('アスパラ', r'アスパラ'),
    ('ズッキーニ', r'ズッキーニ'),
    ('きゅうり', r'きゅうり|キュウリ|胡瓜'),
    ('トマト', r'トマト'),
    ('セロリ', r'セロリ'),
    ('枝豆', r'枝豆|えだまめ'),
    ('竹の子', r'竹の子|たけのこ|筍'),
    ('ゴーヤ', r'ゴーヤ|にがうり'),
    ('山芋', r'山芋|長芋|やまいも|ながいも'),
    ('春菊', r'春菊'),
    ('大葉', r'大葉|しそ|シソ|紫蘇'),
    ('しょうが', r'生姜|しょうが|ショウガ'),
]
NAME_VEG_EXCLUDES = {}   # 野菜名 -> 『この言葉は別物（取り除いてから判定する）』の正規表現（設定シート「野菜名」の「除外」）
NAME_ING_EXCLUDES = {}
_NAME_VEG_RE = [(c, re.compile(pt)) for c, pt in NAME_VEG_PATTERNS]
_NAME_VEG_EXCL_RE = {}
_NAME_ING_EXCL_RE = {}


def _rebuild_name_regex():
    """NAME_VEG_PATTERNS / NAME_ING_EXTRA_PATTERNS（と除外）から、判定用の正規表現を作り直す。"""
    global _NAME_VEG_RE, _NAME_ING_EXTRA_RE, _NAME_VEG_EXCL_RE, _NAME_ING_EXCL_RE
    _NAME_VEG_RE = [(c, re.compile(pt)) for c, pt in NAME_VEG_PATTERNS]
    _NAME_ING_EXTRA_RE = [(c, re.compile(pt)) for c, pt in NAME_ING_EXTRA_PATTERNS]
    _NAME_VEG_EXCL_RE = {c: re.compile(x) for c, x in NAME_VEG_EXCLUDES.items() if x}
    _NAME_ING_EXCL_RE = {c: re.compile(x) for c, x in NAME_ING_EXCLUDES.items() if x}
VEG_NAME_CONFLICT_DAYS = 1   # 『連日』＝当日のもう一方の食事＋前日＋翌日（担当者指定・2026/10）


def _name_veg_set(name):
    """レシピ名に含まれる野菜名（正規名）の集合。"""
    n = _nfkc(str(name)).replace('葉大根', '大根葉')   # 葉大根＝大根葉の別表記（商品名『自然解凍大根葉(葉大根)』）。大根とは別の食材
    out = set()
    for c, rx in _NAME_VEG_RE:
        ex = _NAME_VEG_EXCL_RE.get(c)
        if rx.search(ex.sub('', n) if ex else n):
            out.add(c)
    return out


# 代替え案が、前後の日のメニュー名と同じ食材名で被らないようにするための、野菜以外の食材名（初期案・2026/11）。
# 担当者指摘：2/6夜の差し替え案「明太バターポテト」が、翌日夜の「竹の子の明太炒め」と名前が続く。
# 検出ルール（No.30のメニュー名連続）には使わない。代替え案の候補選びにだけ使う。足りない言葉はここに足す。
NAME_ING_EXTRA_PATTERNS = [
    ('明太', r'明太|めんたい'),
    ('しらす', r'しらす|シラス'),
    ('ツナ', r'ツナ'),
    ('高菜', r'高菜|たかな'),
    ('梅', r'梅'),
    ('チーズ', r'チーズ'),
    ('ベーコン', r'ベーコン'),
]
_NAME_ING_EXTRA_RE = [(c, re.compile(pt)) for c, pt in NAME_ING_EXTRA_PATTERNS]


def _name_conflict_set(name):
    """代替え案の候補選び用：メニュー名に含まれる野菜名＋NAME_ING_EXTRA_PATTERNSの食材名の集合。"""
    n = _nfkc(str(name))
    out = set(_name_veg_set(name))
    for c, rx in _NAME_ING_EXTRA_RE:
        ex = _NAME_ING_EXCL_RE.get(c)
        if rx.search(ex.sub('', n) if ex else n):
            out.add(c)
    return out


def _near_veg_name_set(data, date, removed=()):
    """date の前日・当日（昼夜とも）・翌日のメニュー名に含まれる野菜名の集合と、その元のレシピ名の対応。
    removed（差し替えで抜けるレシピ）は数えない。"""
    out = {}
    if date is None:
        return out
    base = pd.Timestamp(date)
    rem = {str(r) for r in removed} | {_nfkc(str(r)) for r in removed}
    for k in range(-VEG_NAME_CONFLICT_DAYS, VEG_NAME_CONFLICT_DAYS + 1):
        for nm in _day_recipe_names(data, base + pd.Timedelta(days=k)):
            if nm in rem:
                continue
            for v in _name_conflict_set(nm):
                out.setdefault(v, nm)
    return out


def _veg_name_conflict(data, date, cand, removed=()):
    """候補レシピ名が、前後の日のメニュー名と同じ野菜名で被るなら、その野菜名のリストを返す（無ければ空）。"""
    vs = _name_conflict_set(cand)
    if not vs:
        return []
    near = _near_veg_name_set(data, date, removed)
    return sorted(v for v in vs if v in near)


CURRY_KW = 'カレー'   # 同日（昼夜またぎ・全枠）でカレーが被る候補を代替え案に出さない（ユーザー確認済み・2026/10）


def _curry_blocked(data, date, cand, removed=()):
    """candを代替え案に出すと、同じ日（昼・夜どちらも・全枠）にカレー系（レシピ名に「カレー」）が
    2つになってしまうか。removed＝その差し替えで抜ける（差し替え対象の）レシピ名は数えない。
    ユーザー確認済み（2026/10）：被りの範囲は昼夜またぎ、対象はとりあえず「カレー」だけ、枠は全部、
    代替え案で避けるだけ（元のメニューの被りは違反にしない）。"""
    if CURRY_KW not in _nfkc(cand):
        return False
    rm = set()
    for r in removed:
        rm.add(str(r))
        rm.add(_nfkc(str(r)))
    return any(CURRY_KW in n and n not in rm for n in _day_recipe_names(data, date))


# 終売レシピ（代替え案の候補に出さない）。担当者から「終売商材」と指摘されたレシピ名のキーワードを
# 追加していく（ユーザー確認済み・2026/10）。レシピ名にこのキーワード（NFKC正規化後）が含まれると
# 代替え案の候補から外す。過去メニューCSV由来の候補に終売商品が残っている問題の対策。
DISCONTINUED_PRODUCT_IDS = set()     # 終売の商品ID（新商品・終売ブック／設定シート「終売」タブ）。その商品を使うレシピを代替え案から外す。メニューで使われていれば「マスタ・設定の確認」に警告を出す（担当者判断・2026/11：警告は残す）
DISCONTINUED_PRODUCT_NAMES = []      # 同・商品名（IDが空の行用）
DISCONTINUED_STOCK_ONLY_IDS = set()  # 「在庫がなくなり次第」と書かれた終売の商品ID（代替え案からは外すが、メニューで使われていても警告しない）
DISCONTINUED_RECIPE_KW = (
    'かぼちゃ天ぷら', 'かぼちゃの天ぷら', 'カボチャ天ぷら', '南瓜天ぷら',   # 担当者指摘（2026/10・終売商材）
)


# 代替え案の候補にしない枠タイトル（担当者判断・2026/10：代替品に「店主おすすめの1品」は入れてはいけない）。
# 枠タイトルのレシピは中身が店舗ごとに変わる枠なので、特定の1品として提案できない。
# 「お楽しみの1品」「お楽しみの揚げ物」も同様（担当者判断・2026/10：修正提案は、お楽しみ系以外のメニューにする）。
# 「おまかせの副菜」等のおまかせ系も候補から外す（担当者判断・2026/11。_is_discontinued で『おまかせ』を含む名前を除外）。
# 注：No.29（おまかせ月2回以上）の『追加例』はこの除外とは別に、お楽しみ系の名前をそのまま例示する。
NO_SUGGEST_FRAME_TITLES = ('店主おすすめの1品', 'お楽しみの1品', 'お楽しみの揚げ物')


# 混ぜご飯系のレシピ（担当者判断・2026/10：混ぜご飯はプレミアム日の1回のみ＝チラシ表紙のプレミアムメニュー。
# 通常の代替え案には絶対に出さない）。レシピ名（☆・※より前の本体名）にこれらを含む、または「〜ご飯」で終わるもの。
MIXED_RICE_KW = ('寿司', 'すし', 'ちらし', '混ぜご飯', 'まぜご飯', '炊き込み', 'ピラフ', 'チャーハン', 'おこわ')


def _is_mixed_rice(name):
    """混ぜご飯系のレシピ名か（例：鮭ちらし寿司／ツナとひじきの混ぜご飯／明太高菜ご飯）。"""
    n = _nfkc(name)
    base = re.split(r'[☆※（(]', n, maxsplit=1)[0].strip()
    return any(k in base for k in MIXED_RICE_KW) or base.endswith('ご飯')


# ---- 差し替え候補にデザートを出さない（担当者判断・2026/11）。昼夜とも：デザートはプレミアムと
#      平日昼の店主おすすめの1品以外には入れないため、代替え案には一切出さない ----
# デザート判定：商品ID（No.11の自然解凍例外リストのうちケーキ・大福等の分）＋メニュー名のキーワード。
DESSERT_PRODUCT_IDS = None  # 下で NATURAL_THAW_PRODUCT_IDS_NO11 定義後に設定する
DESSERT_NAME_RE = re.compile(
    r'(?<!カニ)(?<!かに)(?<!蟹)(?<!フィッシュ)(?<!クラブ)(?<!ポテト)(?<!チキン)ケーキ|ケーク|ロールケーキ|'
    r'大福|ゼリー|プリン|ようかん|羊羹|ババロア|ムース|わらび餅|きび団子|みたらし団子|蒸しパン|'
    r'まんじゅう|饅頭|どら焼|スイーツ|デザート|タルト|クレープ|ドーナツ|パフェ|白玉|おはぎ|ぷちもっちーな|'
    r'ブラウニー|カステラ|クッキー|ビスケット|マフィン|ワッフル|ラスク|ぜんざい|あんみつ|シフォン|ガトー|'
    r'パウンド|マドレーヌ|フィナンシェ|ホットケーキ|チョコ')
_DESSERT_CTX = {'data': None}   # 夜の候補からデザートを外す再計算の間だけ data が入る


def _is_dessert_recipe(data, name):
    """レシピ名がデザート（ケーキ・大福・ゼリー等）か。商品IDまたはメニュー名キーワードで判定。"""
    n = _nfkc(name)
    base = re.split(r'[☆※]', n, maxsplit=1)[0]
    if DESSERT_NAME_RE.search(base):
        return True
    if data is not None and DESSERT_PRODUCT_IDS:
        ids = set(_recipe_product_ids(data).get(str(name), ()))
        if getattr(data, 'history', None):
            ids |= set(data.history.get('recipe_ids', {}).get(str(name), ()))
        if ids & DESSERT_PRODUCT_IDS:
            return True
    return False


def _is_discontinued(name):
    """代替え案の候補から外すレシピか（終売レシピ＋提案してはいけない枠タイトル＋混ぜご飯系）"""
    n = _nfkc(name)
    return (any(k in n for k in DISCONTINUED_RECIPE_KW) or any(n.startswith(_nfkc(t)) for t in NO_SUGGEST_FRAME_TITLES)
            or 'おまかせ' in re.split(r'[☆※]', n, maxsplit=1)[0] or 'お任せ' in re.split(r'[☆※]', n, maxsplit=1)[0]
            or _is_mixed_rice(n)
            or '要試作' in n   # 試作中のメニューは差し替え候補に出さない（担当者指摘・2026/11）
            or _recipe_has_disc_product(_DESSERT_CTX['data'], name)   # 終売の商品を使うレシピ（設定シート「終売」タブ）
            or (_DESSERT_CTX['data'] is not None and _is_dessert_recipe(_DESSERT_CTX['data'], name)))


def _pick_least_recent(candidates, hist, before_date, exclude=(), spread=None, data=None):
    """candidates（商品名/レシピ名のiterable）の中から、before_date時点で最も長く
    使われていない（＝直近未使用の）ものを選んで返す。excludeに含まれるものは除外。
    spread に Counter を渡すと『今回の実行で既に提案した回数』が少ないものを優先し、
    同じ候補が何度も提案されるのを防ぐ（提案の分散）。選んだ候補は自動でカウントする。
    優先順位：提案済み回数の少なさ → 直近未使用の長さ。
    data を渡すと、before_date と同じ日（昼・夜どちらも）に既に使われているレシピは
    候補から必ず外す（ユーザー報告・2026/10：同日の別の食事に既に入っているレシピと
    同じものを代替え案に出してしまう問題の対策）。"""
    best, best_key = None, None
    today = _day_recipe_names(data, before_date) if data is not None else ()
    # 前後3日以内に同じレシピが既にあるもの／前後の日のメニュー名と野菜名が被るものは後回し
    # （担当者指摘・2026/10）。他に候補が無いときだけ許容する（その場合は提案文に注記が付く）。
    near = _near_day_recipe_names(data, before_date) if data is not None else ()
    candidates = list(candidates)
    veg_near = _near_veg_name_set(data, before_date, exclude) if data is not None else {}
    passes = ((False, False), (False, True), (True, True)) if (near or veg_near) else ((True, True),)
    for allow_near, allow_veg in passes:
        for c in candidates:
            if c in exclude or _is_discontinued(c):
                continue
            if today and (c in today or _nfkc(c) in today):
                continue
            if not allow_near and near and (c in near or _nfkc(c) in near):
                continue
            if not allow_veg and veg_near and any(v in veg_near for v in _name_conflict_set(c)):
                continue
            if data is not None and _curry_blocked(data, before_date, c, exclude):
                continue
            gap = _days_since_last_use(hist, c, before_date)
            key = ((spread.get(c, 0) if spread is not None else 0), -gap)
            if best_key is None or key < best_key:
                best, best_key = c, key
        if best is not None:
            _note_candidate_fallback(data, before_date, best, near, exclude)
            break
    if best is not None and spread is not None:
        spread[best] = spread.get(best, 0) + 1
    return best


def _group_products_map(data):
    """主原料グループ(cm.group_from_name、パッチ適用済み) -> {商品名, ...} のマップ（キャッシュ有）。
    No.1の代替商材候補選定に使う。"""
    if getattr(data, '_group_products', None) is not None:
        return data._group_products
    hist = _usage_history(data)
    out = {}
    for name in hist:
        g = cm.group_from_name(name)
        out.setdefault(g, set()).add(name)
    data._group_products = out
    return out


def _dish_usage_history(data):
    """レシピ名(dish名) -> 使用日リスト（キャッシュ有）。No.4/36の代替案候補選定に使う。"""
    if getattr(data, '_dish_hist', None) is not None:
        return data._dish_hist
    hist = {}
    for d in data.date_range:
        for n in raw_dish_names(data, d):
            hist.setdefault(n, set()).add(d)
    # 過去メニュー（履歴）があれば統合する。候補プールが広がり、
    # 「直近いつ使ったか」も実日付で比較できるようになる。
    if data.history:
        for n, dates in data.history['dish'].items():
            hist.setdefault(n, set()).update(dates)
    data._dish_hist = {k: sorted(v) for k, v in hist.items()}
    return data._dish_hist


def _dish_positions(data):
    """レシピ名 -> そのレシピが使われた枠（'メイン'/'サブ'/'副菜1'/'副菜2'/'サラダ'）の集合（キャッシュ有）。
    data.rows（(date, 曜日, slot, pos, name) のリスト。メニューワークブックの「N月昼夕」シート、
    または食材CSVのレシピ出現順から復元したもの）から作る。
    代替え案（修正提案）を出すときに、『メインの違反にはメインで使われていたメニューから、
    サブの違反にはサブで使われていたメニューから』候補を絞り込むために使う（ユーザー指定）。
    data.rowsに一度も出てこないレシピ（例：過去メニュー履歴だけにあるもの）は集合が空になる。"""
    if getattr(data, '_dish_pos', None) is not None:
        return data._dish_pos
    out = {}
    for (_d, _wd, _slot, pos, name) in data.rows:
        out.setdefault(name, set()).add(pos)
    data._dish_pos = out
    return out


def _pid_set(pid):
    """商品ID（整数、または同一商品の複数IDを並べたタプル/リスト/集合）を整数の集合にする。
    ユーザー報告・2026/10：ピーマン肉詰めフライは登録ID(3001677)と実際に使われているID(3000183)が
    異なり、使用回数が0回と誤判定されていたため、1商品に複数のIDを登録できるようにした。"""
    if isinstance(pid, (tuple, list, set, frozenset)):
        return set(pid)
    return {pid}


def _date_key(d):
    """日付比較用に datetime.date へ正規化する。
    data.rows内の日付は datetime.date（_parse_lunch_dinner_sheet/rows_from_day_csv参照）だが、
    各check_ruleNがループに使うdata.date_range（pd.date_range由来）はpandas.Timestampであり、
    datetime.date と pandas.Timestamp は見た目が同じ日付でも == が常にFalseになる
    （Pythonの日付比較の仕様。ハッシュも異なるため辞書キーとして一致しない）。
    これにより_pos_onの照合が常にNoneを返し、位置（枠）を絞った代替え案の指定が
    常にフォールバック（枠を問わない）に落ちてしまっていた（実データで確認済みの不具合）。
    呼び出し側の型に関わらずここで統一してから比較する。"""
    return d.date() if hasattr(d, 'date') else d


def _pos_on(data, d, slot, name):
    """指定した日付・時間帯（昼/夜）における、そのレシピ名の枠（メイン/サブ/副菜1/副菜2/サラダ）を返す。
    _dish_positions（全期間の集計）とは異なり、その日その回に実際に使われた枠だけをdata.rowsから
    厳密に特定する（No.7/No.9のように『違反した特定の料理と同じ枠の候補を出す』ために使う。
    ユーザー指定：違反した料理と違うジャンルの代替案が出るのを防ぐ）。見つからなければNone。
    data.rows内のレシピ名は_nfkcで正規化済み（rows_from_day_csv参照）だが、呼び出し側から
    渡されるnameは正規化前（生の文字列。例：全角スペースや全角カッコを含む）のことがあるため、
    ここで_nfkcしてから引き比べる。日付も_date_keyで型を揃えてから引き比べる（上記参照）。"""
    if name is None:
        return None
    if getattr(data, '_dish_pos_by_day', None) is None:
        m = {}
        for (dd, _wd, ss, pos, nm) in data.rows:
            m[(_date_key(dd), ss, nm)] = pos
        data._dish_pos_by_day = m
    return data._dish_pos_by_day.get((_date_key(d), slot, _nfkc(str(name))))


def _recipe_products(data):
    """レシピ名 -> そのレシピで使う {商品名, ...} のマップ（キャッシュ有）。
    代替え案を「商材」ではなく「レシピ（メニュー）」で出すために、
    『この食材/調味料を使っていないレシピ』を絞り込む用途で使う（ユーザー指定）。"""
    if getattr(data, '_recipe_prods', None) is not None:
        return data._recipe_prods
    out = {}
    sources = list(data.day_csv.values())
    if not sources:
        sources = [df for df in list(data.shoku.values()) + list(data.shoku_night.values())
                   if df is not None]
    for df in sources:
        if df is None or 'レシピ名' not in df.columns or '商品名' not in df.columns:
            continue
        for recipe, grp in df.groupby('レシピ名', sort=False):
            rn = str(recipe)
            if '備品' in rn:
                continue
            out.setdefault(rn, set()).update(grp['商品名'].astype(str).tolist())
    if data.history:
        for rn, prods in data.history['recipe_products'].items():
            out.setdefault(rn, set()).update(prods)
    data._recipe_prods = out
    return out


def _recipe_product_ids(data):
    """レシピ名 -> そのレシピで使う {商品ID(int), ...} のマップ（キャッシュ有）。No.30等のID判定用。"""
    if getattr(data, '_recipe_pids', None) is not None:
        return data._recipe_pids
    out = {}
    sources = list(data.day_csv.values())
    if not sources:
        sources = [df for df in list(data.shoku.values()) + list(data.shoku_night.values())
                   if df is not None]
    for df in sources:
        if df is None or 'レシピ名' not in df.columns or '商品ID' not in df.columns:
            continue
        for recipe, grp in df.groupby('レシピ名', sort=False):
            rn = str(recipe)
            if '備品' in rn:
                continue
            ids = pd.to_numeric(grp['商品ID'], errors='coerce').dropna().astype(int)
            out.setdefault(rn, set()).update(ids.tolist())
    data._recipe_pids = out
    return out


def _recipe_has(data, recipe, kw):
    """そのレシピが、商品名またはレシピ名に kw を含むか（NFKC正規化して判定）"""
    if kw in _nfkc(recipe):
        return True
    return any(kw in _nfkc(p) for p in _recipe_products(data).get(recipe, ()))


def _ng_recipe_names(data):
    """禁止食材・調味料を使っているレシピ名の集合（キャッシュ有）。
    代替え案の候補からは必ず除外する（ユーザー指定）。判定には影響しない。
    ・食材データ.xlsx「禁止食材・調味料該当」シートの商品IDを使っているレシピ
    ・レシピ名／商品名に NG_WORDS を含むレシピ（マスタが無い場合の保険）"""
    if getattr(data, '_ng_names', None) is not None:
        return data._ng_names
    out = set()
    if data.ng_product_ids:
        for rn, pids in _recipe_product_ids(data).items():
            if pids & data.ng_product_ids:
                out.add(rn)
    for rn, prods in _recipe_products(data).items():
        if any(w in rn for w in NG_WORDS) or any(
                any(w in _nfkc(p) for w in NG_WORDS) for p in prods):
            out.add(rn)
    for rn in _dish_usage_history(data):
        if any(w in rn for w in NG_WORDS):
            out.add(rn)
    data._ng_names = out
    return out


def _recipe_core_products(data, name):
    """レシピ名 -> 基礎調味料を除いた『実質的な』商品名の集合（キャッシュ有）。
    差し替え候補が既存の他レシピと食材で重複していないかの判定に使う（ユーザー報告：
    代替案候補が別のルール（No.6等）の新しい違反を作ってしまうケースがあった。2026/10）。
    注：No.6（同一食材の複数レシピ重複）の違反判定自体はis_base_veg（ねぎ・パプリカ等の
    下ごしらえ済みの基礎野菜）も除外するが、ユーザー報告の実例（赤パプリカの食材被り）は
    is_base_vegに含まれる食材での重複だったため、ここでは除外しない（is_base_seasoningのみ
    除外）。候補が見つからなければ重複を許容してフォールバックする仕組みのため、
    ねぎ等の頻出食材で候補が狭まりすぎても提案なしにはならない。"""
    cache = getattr(data, '_recipe_core_prods', None)
    if cache is None:
        cache = {}
        data._recipe_core_prods = cache
    if name not in cache:
        cache[name] = {p for p in _recipe_products(data).get(name, ())
                        if not is_base_seasoning(p)}
    return cache[name]


def _recipe_is_soy(data, name):
    """レシピ名（またはそのレシピで使う商品名のいずれか）がSOY_KW（大豆・豆腐系）に
    該当するか。レシピ名自体がSOY_KWに一致しなくても、使っている商品がSOY_KWに
    該当する場合（例：豆乳と野菜のふわふわ真丈 等）も大豆・豆腐系とみなす。"""
    if is_soy(name):
        return True
    return any(is_soy(p) for p in _recipe_products(data).get(name, ()))


def _conflicts_with_others(data, cand, others):
    """差し替え候補(cand)を、othersに含まれる他のレシピ（同じ食事内に既にある）と
    一緒に使うと、新しい違反を生まないかを判定する（ユーザー報告・2026/10）。
    ・No.6スタイル：実質的な食材（基礎調味料・基礎野菜を除く）が重複する
    ・大豆・豆腐系同士の重複（No.37。group_from_nameには豆腐系という分類が無いため、
      SOY_KWキーワードで判定する）
    いずれかに当たればTrue（＝この候補は使わない方がよい）。"""
    if not others:
        return False
    cand_core = _recipe_core_products(data, cand)
    cand_soy = _recipe_is_soy(data, cand)
    for other in others:
        # cand自身がothers（同じ食事の他レシピ）に含まれている＝その候補は既にこの食事で
        # 使われている、という意味なので、同一レシピの重複として明確にNG扱いにする
        # （自分自身との比較だからスキップ、ではない。見た目は同じ名前なので食材は確実に重複する）。
        if other == cand:
            return True
        if cand_core and cand_core & _recipe_core_products(data, other):
            return True
        if cand_soy and _recipe_is_soy(data, other):
            return True
    return False


SOLID_UNITS = {'個', '切', '枚'}   # No.16：先頭行のユニット名がこれなら『固形』（ユーザー確認済み・2026/10、「枚」は2026/11に追加：1/28夜 豚カツ・さば味噌煮）
SOLID_FRAME_POS = ('メイン', 'サブ', '副菜1')   # No.16の対象3枠（同じ食事内のみ。日またぎは見ない）
SOLID_MAX = 2


def _is_solid_unit(unit):
    return _nfkc(str(unit).strip()) in SOLID_UNITS


def _recipe_solid_map(data):
    """レシピ名 -> 固形か（キャッシュ有）。食材CSV上でそのレシピの一番上の行のユニット名が
    『個』『切』なら固形（No.16・ユーザー確認済み）。CSVに出てこないレシピ（過去メニュー履歴のみ）は含まれない
    （＝固形かどうか不明。候補選びでは不明なものを固形とはみなさない）。"""
    if getattr(data, '_solid_map', None) is not None:
        return data._solid_map
    out = {}
    for df in data.day_csv.values():
        if 'レシピ名' not in df.columns or 'ユニット名' not in df.columns:
            continue
        sub = df[~df['レシピ名'].astype(str).str.contains('備品', na=False)]
        firsts = sub.drop_duplicates(subset='レシピ名', keep='first')
        for rn, unit in zip(firsts['レシピ名'].astype(str), firsts['ユニット名']):
            out.setdefault(rn, _is_solid_unit(unit))
    data._solid_map = out
    return out


def _meal_solid_frame(data, d, slot):
    """その食事のメイン/サブ/副菜1の [(枠, レシピ名, 固形か), ...]（No.16用）。"""
    order = _day_recipe_order(data.day_csv, d.month, d.day, slot)
    smap = _recipe_solid_map(data)
    return [(pos, rn, smap.get(rn, False)) for pos, rn in zip(SOLID_FRAME_POS, order)]


def _would_exceed_solid(data, cand, d, slot, replaced):
    """replaced（その食事の中で差し替え対象になるレシピ）をcandに替えると、メイン/サブ/副菜1の
    固形が3種になってしまうか（No.16・ユーザー指定：代替案がこのルールに反しないようにする）。
    replacedが3枠の外（副菜2・サラダ等）なら、3枠の固形数は変わらないのでFalse。"""
    if not slot or replaced is None or not data.day_csv:
        return False
    smap = _recipe_solid_map(data)
    if not (smap.get(cand) or smap.get(str(cand))):
        return False
    frame = _meal_solid_frame(data, d, slot)
    rk = _nfkc(str(replaced))
    if not any(_nfkc(rn) == rk or _slot_key(rn) == _slot_key(replaced) for _p, rn, _s in frame):
        return False
    others_solid = sum(1 for _p, rn, sol in frame
                       if sol and not (_nfkc(rn) == rk or _slot_key(rn) == _slot_key(replaced)))
    return others_solid >= SOLID_MAX


def _recipe_replacement(data, date, ok=None, group=None, exclude=(), position=None, avoid_with=None, meal=None):
    """レシピ（メニュー）単位の代替え案を1つ返す。候補が無ければ None。
    ・ok    : そのレシピ名を候補にしてよいか判定する関数（Noneなら全て可）
    ・group : 同系統（cm.group_from_name）を優先したい場合に指定
    ・exclude: 除外するレシピ名
    ・position: 'メイン'/'サブ'/'副菜1'/'副菜2'/'サラダ' のいずれか1つ、または
      それらの複数（タプル/リスト/集合。例:('副菜1','副菜2','サラダ')）を指定すると、
      その枠（のいずれか）で実際に使われたことがあるレシピだけを候補にする（ユーザー指定：
      メインの違反にはメインの候補、サブの違反にはサブの候補を出す。違反した特定の料理が無く
      『不足分を補う/いずれかを差し替える』形のルールでは、メイン/サブではなく副菜1/副菜2/
      サラダ等の複数枠を許容範囲として渡す）。
      指定した枠の候補が見つからない場合は、枠を問わず候補を探す（提案なしより優先）。
    ・meal: (slot('昼'/'夜'), 差し替え対象のレシピ名) を渡すと、その差し替えで同じ食事のメイン/サブ/副菜1の
      固形（個・切）が3種になる候補を必ず除外する（No.16・ユーザー指定・2026/10）。
    ・avoid_with: 同じ食事（昼/夜）に既にある他のレシピ名の集合を渡すと、それらと食材が
      重複する候補・大豆豆腐系同士になる候補はまず避けて探す（_conflicts_with_others）。
      見つからなければ、重複を許容してでも候補を探す（提案なしより優先。フォールバック）。
    いずれも『その日時点で最も長く使われていないレシピ』を選ぶ。
    ユーザー指定により、代替え案は原則すべて商材名ではなくレシピ名で出す。"""
    return _recipe_replacement2(data, date, ok=ok, group=group, exclude=exclude,
                                 position=position, avoid_with=avoid_with, meal=meal)[0]


def _repl_memo_key(date, meal):
    return (_date_key(date), meal[0], _nfkc(str(meal[1])))


def _recipe_replacement2(data, date, ok=None, group=None, exclude=(), position=None, avoid_with=None, meal=None):
    """_recipe_replacement2_core のラッパー。同じ日・同じ時間帯・同じ料理を差し替える違反が複数のルールにまたがるとき、
    先に出した代替案が後のルールの条件も満たすなら、同じ代替案にそろえる（担当者判断・2026/11）。
    例：1/18夜「生姜入り豆腐ステーキ」→ No.1 と No.7 で同じ「◯◯」を提案する（片方の修正で両方解消するため）。"""
    res = _recipe_replacement2_core(data, date, ok=ok, group=group, exclude=exclude,
                                    position=position, avoid_with=avoid_with, meal=meal)
    if meal is not None and res and res[0] and date is not None:
        memo = getattr(data, '_repl_memo', None)
        if memo is None:
            memo = {}
            data._repl_memo = memo
        lst = memo.setdefault(_repl_memo_key(date, meal), [])
        if res[0] not in lst:
            lst.append(res[0])
    return res


def _recipe_replacement2_core(data, date, ok=None, group=None, exclude=(), position=None, avoid_with=None, meal=None):
    """_recipe_replacement の (レシピ名, 同系統で見つかったか) を返す版。
    「同系統（◯◯）の…」という文言を出してよいかを呼び出し側が判断できるようにするため。
    主原料グループ '他' は寄せ集めのため、同系統扱いにはしない。
    position指定時は、まずその枠（複数指定時はいずれか）で使われた実績があるレシピに絞って
    候補を探し、見つからなければ枠を問わず候補を探す（フォールバック）。
    avoid_with指定時は、その中でも「同じ食事の他レシピと食材/大豆豆腐系が重複しない」候補を
    優先し、見つからなければ重複を許容してでも候補を探す（フォールバック。ユーザー報告：
    代替案候補自体が別ルールの新しい違反を作ってしまうのを防ぐため。2026/10）。"""
    hist = _dish_usage_history(data)
    if not hist:
        return None, False
    # 土日祝の昼メインはチラシ掲載のため変更不可：差し替え候補は出さない（担当者判断・2026/11）。
    # 呼び出し側の文言（『〜に差し替え』等のフォールバック）に、後処理で変更不可の注記が付く。
    if meal is not None and meal[0] == '昼' and date is not None and not _is_workday(date):
        _pos_m = position if isinstance(position, str) else _pos_on(data, date, '昼', meal[1])
        if _pos_m == 'メイン':
            _note_flyer_hit(data, date, meal[1])
            return None, False
    # 禁止食材を使っているレシピは、どのルールの代替え案にも出さない
    # 同じ日（昼・夜どちらも）に既に使われているレシピも、どのルールの代替え案にも出さない
    # （ユーザー報告・2026/10：同日の別の食事に既に同じレシピが入っていた）
    today = _day_recipe_names(data, date)
    ex = set(exclude) | _ng_recipe_names(data) | today
    base_cands = [n for n in hist if n not in ex and _nfkc(n) not in today and not _is_discontinued(n)
                  and (ok is None or ok(n))]
    if meal is not None:
        _ms, _mr = meal
        base_cands = [n for n in base_cands if not _would_exceed_solid(data, n, date, _ms, _mr)]
    # 同じ日（昼夜またぎ）にカレーが被る候補は出さない（差し替えで抜けるレシピは数えない）
    _removed = {meal[1]} if meal is not None else set()
    base_cands = [n for n in base_cands if not _curry_blocked(data, date, n, _removed)]
    if not base_cands:
        return None, False
    # 前後3日以内に同じレシピが既に入っているものは外す（担当者指摘・2026/10）。全部外れてしまう場合のみ許容。
    _near = _near_day_recipe_names(data, date)
    _removed_names = set(exclude) | ({meal[1]} if meal is not None else set())
    _veg_near = _near_veg_name_set(data, date, _removed_names)
    if _near or _veg_near:
        def _is_near(n):
            return bool(_near) and (n in _near or _nfkc(n) in _near)

        def _is_vegc(n):
            return bool(_veg_near) and any(v in _veg_near for v in _name_conflict_set(n))
        _clean = [n for n in base_cands if not _is_near(n) and not _is_vegc(n)]
        _far = [n for n in base_cands if not _is_near(n)]
        if _clean:
            base_cands = _clean
        elif _far:
            base_cands = _far
    positions = _dish_positions(data) if position else {}
    allowed_pos = ({position} if isinstance(position, str) else set(position)) if position else set()
    # positions（_dish_positions）はdata.rows由来で_nfkc正規化済みのレシピ名がキーだが、
    # base_cands（hist/_recipe_products由来）は生の文字列（全角スペース等を含む）なので、
    # ここで_nfkcしてから引き比べないと、全角文字を含むレシピ名でほぼ一致しなくなる。
    cand_sets = [[n for n in base_cands if positions.get(_nfkc(n), set()) & allowed_pos]] if position else []
    cand_sets.append(base_cands)  # フォールバック：枠を問わない全候補
    # 差し替えで、その食事に1品しかない自然解凍メニューが無くなる場合（No.11違反になる）は、
    # 自然解凍メニュー（商品名に自然解凍／例外ID）の候補を優先する（担当者指摘・2026/11：1/27夜のサラダ）。
    # 該当候補が無ければ従来どおり（フォールバック）。
    if meal is not None and data.day_csv:
        def _thaw(n):
            return _recipe_has(data, n, '自然解凍') or _is_natural_thaw_recipe(data, n)
        _ms2, _mr2 = meal
        if _thaw(_mr2):
            _others2 = raw_dish_names_slot(data, date, _ms2) - {_mr2}
            if not any(_thaw(o) for o in _others2):
                _thaw_sets = [[n for n in cs if _thaw(n)] for cs in cand_sets]
                cand_sets = [cs for cs in _thaw_sets if cs] + cand_sets

    _memo = (getattr(data, '_repl_memo', None) or {}).get(_repl_memo_key(date, meal), []) if meal is not None else []

    def _try(cands):
        # 同じ料理の差し替えで既に別ルールが出した代替案が、この条件も満たすならそれを使う（そろえる）
        for m in _memo:
            if m in cands:
                _note_candidate_fallback(data, date, m, _near, _removed_names)
                return m, bool(group and group != '他' and cm.group_from_name(m) == group)
        if group and group != '他':
            same = [n for n in cands if cm.group_from_name(n) == group]
            pick = _pick_least_recent(same, hist, date, spread=data.suggested)
            if pick:
                _note_candidate_fallback(data, date, pick, _near, _removed_names)
                return pick, True
        pick = _pick_least_recent(cands, hist, date, spread=data.suggested)
        if pick:
            _note_candidate_fallback(data, date, pick, _near, _removed_names)
        return (pick, False) if pick else (None, False)

    for cands in cand_sets:
        if not cands:
            continue
        if avoid_with:
            safe = [n for n in cands if not _conflicts_with_others(data, n, avoid_with)]
            if safe:
                pick, same = _try(safe)
                if pick:
                    return pick, same
        pick, same = _try(cands)
        if pick:
            return pick, same
    return None, False


def _nonfried_dish_names(data):
    """当日揚げ（data.fried_recipe_ids）に該当しないレシピ名の集合（キャッシュ有）。
    No.12（揚げ物超過）の『非揚げ物への差し替え』代替案候補に使う。"""
    if getattr(data, '_nonfried_names', None) is not None:
        return data._nonfried_names
    fried_names = set()
    all_names = set()
    for df in data.day_csv.values():
        sub = df[~df['レシピ名'].astype(str).str.contains('備品', na=False)]
        for recipe, grp in sub.groupby('レシピ名', sort=False):
            all_names.add(str(recipe))
            ids = grp['レシピID'].dropna().astype(int)
            if ids.isin(data.fried_recipe_ids).any():
                fried_names.add(str(recipe))
    if data.history:
        for rn, ids in data.history['recipe_ids'].items():
            all_names.add(rn)
            if ids & data.fried_recipe_ids:
                fried_names.add(rn)
    data._nonfried_names = all_names - fried_names
    return data._nonfried_names


def _nutrition_candidates(data, column, ascending=False, top=3):
    """レシピ別栄養価マスタ(recipe_nutrition)から、指定栄養素の多い順（または少ない順）に
    レシピ名を返す。No.14の「具体的にどのメニューを足す/差し替えるか」の提案に使う。
    禁止食材を使っているレシピは候補から除外する。"""
    df = data.recipe_nutrition
    if df is None or not len(df) or column not in df.columns:
        return []
    ng = _ng_recipe_names(data)
    sub = df.dropna(subset=[column]).sort_values(column, ascending=ascending)
    names = []
    for nm in sub['名称'].astype(str):
        nm = nm.strip()
        if not nm or nm in names or nm in ng:
            continue
        if any(w in nm for w in NG_WORDS) or _is_mixed_rice(nm):
            continue
        names.append(nm)
        if len(names) >= top:
            break
    return names


def _vernal_equinox_day(y):
    """春分の日（1980〜2099年に有効な近似式）"""
    return int(20.8431 + 0.242194 * (y - 1980) - ((y - 1980) // 4))


def _autumnal_equinox_day(y):
    """秋分の日（1980〜2099年に有効な近似式）"""
    return int(23.2488 + 0.242194 * (y - 1980) - ((y - 1980) // 4))


def _nth_monday(y, m, n):
    d = datetime.date(y, m, 1)
    d += datetime.timedelta(days=(7 - d.weekday()) % 7)   # 最初の月曜
    return d + datetime.timedelta(weeks=n - 1)


_HOLIDAY_CACHE = {}


def _national_holidays(y):
    """その年の国民の祝日（振替休日・国民の休日を含む）の日付集合。
    外部ライブラリ（jpholiday等）を足さずに自前で計算する（2026/10・ユーザー確認済み）。"""
    if y in _HOLIDAY_CACHE:
        return _HOLIDAY_CACHE[y]
    D = datetime.date
    h = {D(y, 1, 1), _nth_monday(y, 1, 2), D(y, 2, 11), D(y, 2, 23),
         D(y, 3, _vernal_equinox_day(y)), D(y, 4, 29), D(y, 5, 3), D(y, 5, 4), D(y, 5, 5),
         _nth_monday(y, 7, 3), D(y, 8, 11), _nth_monday(y, 9, 3), D(y, 9, _autumnal_equinox_day(y)),
         _nth_monday(y, 10, 2), D(y, 11, 3), D(y, 11, 23)}
    # 国民の休日：前後を祝日にはさまれた平日（例：敬老の日と秋分の日の間）
    one = datetime.timedelta(days=1)
    for d in list(h):
        mid = d + one
        if mid not in h and (mid + one) in h and mid.weekday() < 6:
            h.add(mid)
    # 振替休日：祝日が日曜なら、その後の最初の祝日でない日
    for d in sorted(h):
        if d.weekday() == 6:
            sub = d + one
            while sub in h:
                sub += one
            h.add(sub)
    _HOLIDAY_CACHE[y] = h
    return h


def _is_holiday_like(d):
    """祝日扱い（＝平日ではない）かどうか。国民の祝日＋年末年始（12/29〜1/3・実質祝日ではないが
    祝日扱いにする。毎年。担当者判断・2026/10）。土日は含めない。"""
    d = pd.Timestamp(d).date()
    if (d.month == 12 and d.day >= 29) or (d.month == 1 and d.day <= 3):
        return True
    return d in _national_holidays(d.year)


def _is_workday(d):
    """平日（月〜金で、祝日扱いでもない日）かどうか。平日/休日を分けるルールはこれで判定する。"""
    return pd.Timestamp(d).weekday() < 5 and not _is_holiday_like(d)


def _is_wd_lunch(d, slot):
    """平日（祝日扱いを除く）の昼かどうか。"""
    return slot == '昼' and _is_workday(d)


def _wd_lunch_swap_slot(d_later, slots_later, d_earlier, slots_earlier):
    """『同じ商材/メニューの再使用が近い』系のルール共通の差し替え対象の選び方（担当者判断・2026/10）：
    平日昼と、土日祝・平日夜で同じものの使用が近い場合は、平日昼は変更せず土日祝（＋平日夜）の方を
    修正提案にする。後ろが平日昼だけで、前に平日昼以外（土日祝の昼夜・平日夜）の使用がある場合に、
    前側の（平日昼でない）時間帯 '昼'/'夜' を返す。それ以外は None（従来どおり後ろ側を提案）。"""
    if not slots_later or not all(_is_wd_lunch(d_later, s) for s in slots_later):
        return None
    for sl in slots_earlier or ():
        if not _is_wd_lunch(d_earlier, sl):
            return sl
    return None


def _rep_slot(d, slots):
    """その日の使用時間帯のうち、修正対象の代表を選ぶ（平日昼でないものを優先）。"""
    slots = list(slots or ())
    if not slots:
        return '夜'
    for sl in slots:
        if not _is_wd_lunch(d, sl):
            return sl
    return slots[0]


def _pair_target(data, d0, sl0, n0, d1, sl1, n1):
    """No.4/26など『同じ商材・メニューの再使用が近い』系：差し替え対象を決める。
    戻り値は (side, 前回の代表時間帯, 今回の代表時間帯)。side は 'prev'/'cur'/None（どちらも変更不可）。"""
    r0, r1 = _rep_slot(d0, sl0), _rep_slot(d1, sl1)
    p0, p1 = _pos_on(data, d0, r0, n0), _pos_on(data, d1, r1, n1)
    return _pick_change_target((d0, r0, p0), (d1, r1, p1)), r0, r1


def _is_flyer_main(d, slot, pos):
    """土日祝（祝日扱いを含む）の昼のメインか。チラシに載っているため変更不可（担当者判断・2026/11）。"""
    return slot == '昼' and pos == 'メイン' and not _is_workday(d)


FLYER_NOTE = '（※土日祝の昼メインはチラシ掲載のため変更不可です。担当者の判断が必要です）'


def _pick_change_target(prev, cur):
    """『同じものの再使用が近い』系のルール共通：どちらのメニューを修正提案の対象にするか。
    prev / cur は (日付, '昼'/'夜', 枠) 。戻り値は 'prev'（前回側）／'cur'（今回側）／None（どちらも変更不可）。
    ・平日昼は変更しない（担当者判断）：平日昼と、それ以外（土日祝・平日夜）で近い場合は、平日昼でない側。
    ・土日祝の昼メインはチラシ掲載のため変更不可：その側は対象にしない。
    ・平日昼と土日祝昼メインのように、変更できる側が無ければ None（『どちらも変更不可』と明記する）。
    ・平日昼同士／平日昼でない同士は、従来どおり今回側。今回側が変更不可なら前回側。"""
    (d0, s0, p0), (d1, s1, p1) = prev, cur
    wd0, wd1 = _is_wd_lunch(d0, s0), _is_wd_lunch(d1, s1)
    h0, h1 = _is_flyer_main(d0, s0, p0), _is_flyer_main(d1, s1, p1)
    if wd1 and not wd0:
        return None if h0 else 'prev'
    if wd0 and not wd1:
        return None if h1 else 'cur'
    if not h1:
        return 'cur'
    if not h0:
        return 'prev'
    return None


def _both_fixed_text(prev, cur):
    """どちらも変更できないときの修正提案文。prev/cur は (日付, 時間帯, レシピ名)。"""
    def lab(x):
        d, sl, rn = x
        return f'{d.strftime("%-m/%-d")}({WD_JP[d.weekday()]}){sl}の「{str(rn)[:14]}」'
    return (f'{lab(prev)}と{lab(cur)}はどちらも変更不可（平日昼／土日祝昼メインはチラシ掲載のため）。'
            '担当者の判断が必要です')


def _note_flyer_hit(data, date, recipe):
    """土日祝の昼メインを差し替える提案を出さなかった印（後処理で注記を付ける）。"""
    if data is None or date is None or not recipe:
        return
    store = getattr(data, '_flyer_hits', None)
    if store is None:
        store = {}
        data._flyer_hits = store
    ts = pd.Timestamp(date)
    store.setdefault((ts.month, ts.day), set()).add(str(recipe))


def _apply_flyer_note(combined, data):
    """土日祝の昼メインが違反箇所で、差し替え候補を出さなかった行に注記を付ける（担当者判断・2026/11）。"""
    store = getattr(data, '_flyer_hits', None)
    if not store or combined is None or not len(combined):
        return combined

    def _fix(row):
        sug = row.get('修正提案')
        if not isinstance(sug, str) or FLYER_NOTE in sug or '変更不可' in sug:
            return sug
        if str(row.get('No')) in ('39', '40'):   # No.39は、変更できる側を提案するので、チラシの注記は付けない
            return sug
        m = re.match(r'^(\d{1,2})/(\d{1,2})$', str(row.get('日付', '')))
        if not m:
            return sug
        rns = store.get((int(m.group(1)), int(m.group(2))))
        if not rns:
            return sug
        # 複数メニューを並べる提案（No.6等）：変更不可のメニューの『→（候補なし）』を直接書き換える
        done = False
        for rn in rns:
            key = re.escape(rn[:8])
            sug2 = re.sub(r'(「' + key + r'[^」]*」)→（候補なし）', r'\1→（変更不可：土日祝の昼メインはチラシ掲載のため）', sug)
            if sug2 != sug:
                sug, done = sug2, True
        if done:
            return sug
        where = str(row.get('該当箇所', ''))
        if any(rn[:10] in where for rn in rns):
            return sug + FLYER_NOTE
        return sug
    combined = combined.copy()
    combined['修正提案'] = combined.apply(_fix, axis=1)
    return combined


def _day_kind_label(d):
    """曜日表示用：祝日扱いの平日は「火・祝」のように表す"""
    t = pd.Timestamp(d)
    wd = WD_JP[t.weekday()]
    return f'{wd}・祝' if (t.weekday() < 5 and _is_holiday_like(t)) else wd


def _next_weekday(d, max_ahead=7):
    """dの翌日以降で最初の平日（月〜金・祝日扱いを除く）を返す。見つからなければNone。
    No.27/28の『いつの平日枠に振り替えるか』の具体案に使う。"""
    d0 = pd.Timestamp(d)
    for i in range(1, max_ahead + 1):
        nd = d0 + pd.Timedelta(days=i)
        if _is_workday(nd):
            return nd
    return None


def _flexible_veg_names(data):
    """VEG_FLEXIBLE_IDS（間隔制約がほぼ無い野菜）の実データ上の商品名一覧（キャッシュ有）。
    No.30違反時の『代わりに使える野菜』提案に使う。"""
    if getattr(data, '_flex_veg', None) is not None:
        return data._flex_veg
    names = set()
    ids = set(VEG_FLEXIBLE_IDS)
    for df in data.day_csv.values():
        hit = df[pd.to_numeric(df['商品ID'], errors='coerce').isin(ids)]
        names |= set(hit['商品名'].astype(str))
    data._flex_veg = sorted(n for n in names if '終売' not in n)
    return data._flex_veg


def _ng_replacement(data, prod_name, date, recipe_name=None, ng_words=(), position=None, avoid_with=None, meal=None):
    """No.21用：禁止食材・調味料に該当したメニューの代替え案を『レシピ（メニュー）名』で返す。
    ユーザー指定により、調味料（タレ/ソース/〜の素）が禁止対象の場合も、調味料の差し替えでは
    なくレシピごと差し替える案を出す。
    候補は「禁止対象（商品名・禁止ワード）を含まないレシピ」で、同系統(cm.group_from_name)を
    優先し、その日時点で最も長く使われていないものを選ぶ。
    position: 違反した当日・その枠（メイン/サブ/副菜1/副菜2/サラダ）を渡すと、同じ枠で
    使われた実績のあるレシピに候補を絞る（ユーザー指定：副菜の違反にサブ/メインの候補、
    あるいはその逆が出てしまうのを防ぐ。見つからなければ枠を問わずフォールバックする）。
    avoid_with: 同じ食事（昼/夜）に既にある他のレシピ名の集合を渡すと、それらと食材/
    大豆豆腐系が重複する候補をまず避けて探す（ユーザー報告：差し替え候補自体が同じ食事内の
    他レシピと食材被り・大豆系重複という新しい違反を作ってしまうケースがあった。2026/10）。"""
    words = [w for w in (list(ng_words) or NG_WORDS)]

    def _safe(n):
        if any(w in str(n) for w in words):
            return False
        if prod_name and prod_name in _recipe_products(data).get(n, ()):
            return False
        if any(_recipe_has(data, n, w) for w in words):
            return False
        return True

    base = recipe_name or prod_name or ''
    group = cm.group_from_name(base)
    cand, same_group = _recipe_replacement2(data, date, ok=_safe, group=group, exclude={base},
                                             position=position, avoid_with=avoid_with, meal=meal)
    if cand and same_group:
        return f'同系統（{group}）の「{cand[:26]}」に差し替え'
    if cand:
        return f'「{cand[:26]}」等、禁止食材を含まないメニューに差し替え'
    return '禁止食材を含まないメニューに差し替え'


def _filtered_dish_hist(data, match_fn):
    """_dish_usage_history() のうち、match_fn(name)がTrueのものだけに絞ったdict（キャッシュ無し・軽量）。
    「頻度/間隔系」ルール（No.15/22/25/26/29等）で、追加すべき具体的な代替候補を選ぶのに使う。
    禁止食材を使っているレシピは候補から除外する。"""
    ng = _ng_recipe_names(data)
    return {k: v for k, v in _dish_usage_history(data).items()
            if k not in ng and match_fn(k)}


def veg_names_for(name, veg_color_map):
    """商品名/レシピ名にマッチする野菜マスタの正規化名（複数ヒットしうる）を返す"""
    n = _nfkc(str(name))
    return [veg_name for veg_name, _c in veg_color_map if veg_name in n]


def _veg_usage_history(data):
    """野菜マスタの正規化名 -> 使用日リスト（キャッシュ有）。No.9/No.17の代替案候補選定に使う。"""
    if getattr(data, '_veg_hist', None) is not None:
        return data._veg_hist
    hist = {}
    prod_hist = _usage_history(data)
    for name, dates in prod_hist.items():
        for vn in veg_names_for(name, data.veg_color_map):
            hist.setdefault(vn, set()).update(dates)
    data._veg_hist = {k: sorted(v) for k, v in hist.items()}
    return data._veg_hist


def _day_recipe_order(day_csv, month, day, slot):
    """食材CSV上で、その日・その時間帯（昼/夜）に登場する枠（メイン/サブ/副菜1/副菜2/サラダ...）の
    最初に出現したレシピ名（生の文字列）を枠の並び順に返す。
    rows_from_day_csv と同じロジック（_slot_keyでの仕入先違い等の名寄せ、および副菜1/副菜2の
    優先入れ替えルール）を使うことで、data.rows（他の多くのルールが使う枠割り当て）との
    整合性を保つ（ユーザー確認済みの副菜1/副菜2ルールが両方に反映されるようにするため）。
    （メニュー一覧シートの並び=メイン→サブ→副菜1→副菜2→サラダ と、食材CSV内の
    レシピ出現順が一致することを実データで確認済み。備品行は除外）"""
    df = day_csv.get((month, slot))
    if df is None:
        return []
    sub = df[(df['md'] == (month, day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
    keys, first_name, first_row = [], {}, {}
    for _, r in sub.iterrows():
        rn = str(r['レシピ名'])
        k = _slot_key(rn)
        if k not in keys:
            keys.append(k)
            first_name[k] = rn
            first_row[k] = r
    if len(keys) > 3:
        k2, k3 = keys[2], keys[3]
        p2 = _is_fukusai_priority(first_row.get(k2))
        p3 = _is_fukusai_priority(first_row.get(k3))
        if p3 and not p2:
            keys[2], keys[3] = k3, k2
        # p2とp3が両方True/両方Falseの場合は従来通り（何もしない）
    return [first_name[k] for k in keys]


def _primary_product(day_csv, month, day, slot, recipe):
    """そのレシピの中で『個数カウント（個/枚/尾等）の単体商材』を1つ返す。
    g/cc計量の生食材・調味料を組み合わせただけの料理（単体商材が無い/複数ある）はNoneを返し、
    No.1の判定対象外とする（ユーザー確認済みの運用ルール）。"""
    df = day_csv.get((month, slot))
    sub = df[(df['md'] == (month, day)) & (df['レシピ名'] == recipe)]
    sub = sub[~sub['商品名'].astype(str).apply(cm.is_noise)]
    piece = sub[~sub['ユニット名'].isin(WEIGHT_UNITS)]
    ids = piece['商品ID'].dropna().unique()
    if len(ids) == 1:
        pname = piece[piece['商品ID'] == ids[0]]['商品名'].iloc[0]
        return ids[0], str(pname)
    return None, None


def check_rule1(data):
    """No.1: 同一商品ID（個数カウントの単体商材＝コロッケ/カツ/フライ等の冷凍加工品）を
    メイン・サブメインで1週間以内（8日未満）に再使用したらNG。
    料理名（レシピ名/メニュー名）が違っていても、中身の商品が同じなら検出する。
    g/cc計量の生食材を組み合わせた料理（単体商材が無いもの）は対象外。
    data.day_csv: {(month, '昼'/'夜'): DataFrame} 形式の食材CSV（'md'列で日付紐付け済み）が
    必要。未設定の場合は判定不能のため空のDataFrameを返す。"""
    day_csv = data.day_csv
    if not data.rows or not day_csv:
        return pd.DataFrame()
    seen_days = sorted(set((d, slot) for (d, wd, slot, pos, name) in data.rows))
    entries = []
    for (d, slot) in seen_days:
        order = _day_recipe_order(day_csv, d.month, d.day, slot)
        for i, pos_label in enumerate(('メイン', 'サブ')):
            if i >= len(order):
                break
            recipe = order[i]
            pid, pname = _primary_product(day_csv, d.month, d.day, slot, recipe)
            if pid is not None:
                entries.append((d, slot, pos_label, recipe, pid, pname))
    entries.sort(key=lambda x: x[0])
    last_seen = {}
    viol = []
    group_map = _group_products_map(data)
    hist = _usage_history(data)
    for d, slot, pos, recipe, pid, pname in entries:
        if pid in last_seen:
            prev_d, prev_slot, prev_pos, prev_recipe, prev_pname = last_seen[pid]
            gap = (d - prev_d).days
            if 0 < gap <= 7:
                group = cm.group_from_name(pname)
                # 担当者判断（2026/10）：平日昼と土日祝（＋平日夜）で同一商材の使用が近い場合、
                # 平日昼は変更せず、土日祝（＋平日夜）の方（＝前回側）を修正提案にする。
                side = _pick_change_target((prev_d, prev_slot, prev_pos), (d, slot, pos))
                if side is None:
                    suggestion = _both_fixed_text((prev_d, prev_slot, prev_recipe), (d, slot, recipe))
                elif side == 'prev':
                    cand, same_group = _recipe_replacement2(
                        data, prev_d, ok=lambda n: pname not in _recipe_products(data).get(n, ()),
                        group=group, exclude={recipe, prev_recipe}, position=prev_pos,
                        meal=(prev_slot, prev_recipe))
                    tgt = f'{prev_d.strftime("%-m/%-d")}({WD_JP[prev_d.weekday()]}){prev_slot}'
                    if cand and same_group:
                        suggestion = f'{tgt}の「{prev_recipe[:18]}」を同系統（{group}）の「{cand[:26]}」に変更を検討（平日昼は変更しない）'
                    elif cand:
                        suggestion = f'{tgt}の「{prev_recipe[:18]}」を「{cand[:26]}」等、{pname[:14]}を使わないメニューに変更（平日昼は変更しない）'
                    else:
                        suggestion = f'{tgt}の使用日をずらす（平日昼は変更しない）'
                else:
                    # 代替え案はレシピ（メニュー）名で出す：同系統・同じ枠（メイン/サブ）で、
                    # その商材を使っていないレシピ（ユーザー指定：メインの違反にはメインの候補を出す）
                    cand, same_group = _recipe_replacement2(
                        data, d, ok=lambda n: pname not in _recipe_products(data).get(n, ()),
                        group=group, exclude={recipe, prev_recipe}, position=pos, meal=(slot, recipe))
                    if cand and same_group:
                        suggestion = f'同系統（{group}）の「{cand[:26]}」に変更を検討'
                    elif cand:
                        suggestion = f'「{cand[:26]}」等、{pname[:14]}を使わないメニューに変更'
                    else:
                        suggestion = '該当日か次回使用日をずらす'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 1,
                    'ルール': '同一商品（単体商材）をメイン/サブで1週間空けず再使用',
                    '該当箇所': f'{slot}{pos}:{recipe[:20]}（商品:{pname[:22]}）← 前回 {prev_d.strftime("%-m/%-d")} {prev_slot}{prev_pos}:{prev_recipe[:18]}',
                    '理由': f'同一商品ID（{int(pid)}）を{gap}日しか空けず再使用（要8日以上）',
                    '修正提案': suggestion, '重要度': '高',
                })
        last_seen[pid] = (d, slot, pos, recipe, pname)
    return pd.DataFrame(viol)


def _visual_group(name):
    """LOOKALIKE_PAIRSに登録された「見た目が同じ」グループの代表名を返す。未登録ならNone。
    （No.2用。No.1のcanon_nameと違い、フレームタイトル処理はせず単純に部分一致で見る）"""
    n = str(name)
    for group, _gap in LOOKALIKE_PAIRS:
        for g in group:
            if g in n:
                return group[0]
    return None


def check_rule2(data, max_per_month=2, min_gap_days=8):
    """No.2: メイン/サブで『見た目が同じもの』は1週間以上空けて使用する（月2回まで）。
    例：海老カツ、海老タラカツ（LOOKALIKE_PAIRSに登録された組を「見た目グループ」とみなす）。
    No.1（同一商品ID）とは別軸で、実際の商品が違っても見た目の系統が同じなら対象になる。
    現状 LOOKALIKE_PAIRS は4組のみ登録（実データを確認して随時追加する運用）のため、
    ここに登録されていない『見た目が同じ』ケースは検出できない点に注意。"""
    entries = sorted(
        [(d, slot, pos, name) for (d, wd, slot, pos, name) in data.rows if pos in ('メイン', 'サブ')],
        key=lambda x: x[0],
    )
    viol = []
    last_seen = {}   # group -> (date, slot, pos, name)
    month_count = {}  # (group, year, month) -> count
    for d, slot, pos, name in entries:
        group = _visual_group(name)
        if not group:
            continue
        # 1) 1週間（8日）以上空いているか
        if group in last_seen:
            prev_d, prev_slot, prev_pos, prev_name = last_seen[group]
            gap = (d - prev_d).days
            if 0 < gap < min_gap_days:
                # 平日昼と土日祝（＋平日夜）で近い場合は、平日昼を動かさず前回側を提案する（担当者判断・2026/10）
                side2 = _pick_change_target((prev_d, prev_slot, prev_pos), (d, slot, pos))
                if side2 is None:
                    sug2 = _both_fixed_text((prev_d, prev_slot, prev_name), (d, slot, name))
                elif side2 == 'prev':
                    sug2 = (f'{prev_d.strftime("%-m/%-d")}({WD_JP[prev_d.weekday()]}){prev_slot}の'
                            f'「{prev_name[:18]}」の使用日をずらす（平日昼は変更しない）')
                else:
                    sug2 = '該当日か次回使用日をずらす'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 2,
                    'ルール': 'メイン/サブで見た目が同じ商材を1週間空けず再使用',
                    '該当箇所': f'{slot}{pos}:{name[:20]}（見た目グループ:{group}）← 前回 {prev_d.strftime("%-m/%-d")} {prev_slot}{prev_pos}:{prev_name[:16]}',
                    '理由': f'{gap}日しか空けず再使用（要{min_gap_days}日以上）',
                    '修正提案': sug2, '重要度': '高',
                })
        last_seen[group] = (d, slot, pos, name)
        # 2) 月2回まで
        key = (group, d.year, d.month)
        month_count[key] = month_count.get(key, 0) + 1
        if month_count[key] > max_per_month:
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 2,
                'ルール': 'メイン/サブで見た目が同じ商材が月2回を超過',
                '該当箇所': f'{slot}{pos}:{name[:20]}（見た目グループ:{group}）',
                '理由': f'{d.month}月内で{month_count[key]}回目（上限{max_per_month}回）',
                '修正提案': '翌月以降にずらす', '重要度': '中',
            })
    return pd.DataFrame(viol)


def check_rule3_5(data):
    """No.3(挽肉重複) / No.5(鶏豚牛重複、No.34のハンバーグ例外込み)（昼夜それぞれの食事単位で判定）"""
    if not data.rows:
        return pd.DataFrame(), pd.DataFrame()
    by_ds = {}
    for (d, wd, slot, pos, name) in data.rows:
        if pos in ('メイン', 'サブ'):
            by_ds.setdefault((d, slot), {})[pos] = name
    v3, v5 = [], []
    for (d, slot), posmap in sorted(by_ds.items()):
        nm_m, nm_s = posmap.get('メイン', ''), posmap.get('サブ', '')
        if not nm_m or not nm_s:
            continue
        gm, gs = cm.group_from_name(nm_m), cm.group_from_name(nm_s)
        if gm != gs:
            continue
        dish_hist = _dish_usage_history(data)
        ng_names = _ng_recipe_names(data)   # 禁止食材を使うレシピは提案しない
        dish_pos = _dish_positions(data)
        # 提案は「サブを変更」なので、まずサブの枠で使われた実績があるレシピから選び、
        # 見つからなければ枠を問わず探す（ユーザー指定：サブの違反にはサブの候補を出す）
        if gm == 'ひき肉系':
            is_exception = ('豆腐ハンバーグ' in nm_m and 'ハンバーグ' in nm_s and '豆腐ハンバーグ' not in nm_s) or \
                            ('豆腐ハンバーグ' in nm_s and 'ハンバーグ' in nm_m and '豆腐ハンバーグ' not in nm_m)
            if is_exception:
                continue
            pool = [n for n in dish_hist if cm.group_from_name(n) != gm and n not in ng_names]
            sub_pool = [n for n in pool if 'サブ' in dish_pos.get(n, ())]
            cand = _pick_least_recent(sub_pool or pool, dish_hist, d, exclude={nm_m, nm_s}, spread=data.suggested, data=data)
            suggestion = f'サブを「{cand[:18]}」等、別系統に変更' if cand else 'メインかサブの系統を変える'
            v3.append({
                '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 3,
                'ルール': '挽肉商材がメイン・サブメインで同日重複',
                '該当箇所': f'[{slot}] メイン:{nm_m[:16]} / サブ:{nm_s[:16]}', '理由': f'両方「{gm}」',
                '修正提案': suggestion, '重要度': '高',
            })
        if gm in ('鶏肉系', '豚肉系', '牛肉系'):
            pool = [n for n in dish_hist
                    if cm.group_from_name(n) not in ('鶏肉系', '豚肉系', '牛肉系') and n not in ng_names]
            sub_pool = [n for n in pool if 'サブ' in dish_pos.get(n, ())]
            cand = _pick_least_recent(sub_pool or pool, dish_hist, d, exclude={nm_m, nm_s}, spread=data.suggested, data=data)
            suggestion = f'サブを「{cand[:18]}」等、別系統に変更' if cand else 'メインかサブの系統を変える'
            v5.append({
                '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 5,
                'ルール': '鶏豚牛が同日でメイン・サブメインに重複（枠をずらす）',
                '該当箇所': f'[{slot}] メイン:{nm_m[:16]} / サブ:{nm_s[:16]}', '理由': f'両方「{gm}」',
                '修正提案': suggestion, '重要度': '高',
            })
    return pd.DataFrame(v3), pd.DataFrame(v5)


def check_rule4_36(data):
    """No.4(コロッケ1日空け) / No.36(通常⇔クリームは連日可、の例外込み)"""
    dr = data.date_range
    hits = []
    for d in dr:
        names = raw_dish_names(data, d)
        for n in names:
            if 'コロッケ' in n:
                cat = 'クリーム' if 'クリーム' in n else '通常'
                hits.append((d, n, cat))
    hits.sort(key=lambda x: x[0])
    viol = []
    last_seen = {}
    dish_hist = _dish_usage_history(data)
    for d, n, cat in hits:
        if cat in last_seen:
            pd0, pn0 = last_seen[cat]
            gap = (d - pd0).days
            # 同日内の複数サイズ登録（例：S用30g・M用50g）は重複とみなさない（ユーザー確認済み）。
            # gap==1（翌日）のみ「連日重複」としてNG。
            if gap == 1:
                ng_names = _ng_recipe_names(data)
                candidates = [n2 for n2 in dish_hist if 'コロッケ' in n2 and
                              n2 not in ng_names and
                              (('クリーム' in n2) == (cat == 'クリーム'))]
                # 平日昼と土日祝（＋平日夜）で近い場合は、平日昼を動かさず前回側を差し替える（担当者判断・2026/10）
                sl1 = [sl for sl in ('昼', '夜') if n in raw_dish_names_slot(data, d, sl)]
                sl0 = [sl for sl in ('昼', '夜') if pn0 in raw_dish_names_slot(data, pd0, sl)]
                side, _r0, _r1 = _pair_target(data, pd0, sl0, pn0, d, sl1, n)
                if side is None:
                    suggestion = _both_fixed_text((pd0, _r0, pn0), (d, _r1, n))
                elif side == 'prev':
                    cand = _pick_least_recent(candidates, dish_hist, pd0, exclude={n, pn0}, spread=data.suggested, data=data)
                    tgt = f'{pd0.strftime("%-m/%-d")}({WD_JP[pd0.weekday()]}){_r0}'
                    suggestion = (f'{tgt}の「{pn0[:16]}」を別のコロッケ「{cand[:20]}」に変更を検討（平日昼は変更しない）'
                                  if cand else f'{tgt}の使用日をずらす（平日昼は変更しない）')
                else:
                    cand = _pick_least_recent(candidates, dish_hist, d, exclude={n}, spread=data.suggested, data=data)
                    suggestion = f'別のコロッケ「{cand[:20]}」に変更を検討' if cand else '使用日をずらす'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 4,
                    'ルール': f'コロッケ({cat})が連日重複',
                    '該当箇所': f'{n[:16]}（前回 {pd0.strftime("%-m/%-d")} {pn0[:16]}）',
                    '理由': f'{gap}日しか空いていない', '修正提案': suggestion, '重要度': '中',
                })
        last_seen[cat] = (d, n)
    return pd.DataFrame(viol)


# No.8で「調味料の中身」として見る食材ワード。
# 調味料.csv の商品名に含まれる“素材名”のうち、同じ食材が生食材としても使われうるものだけを挙げる。
# 塩・こしょう・砂糖・醤油・酢・油のような、ほぼ全料理に入る基礎調味料の要素は
# 検出してもきりが無いため入れない（ユーザー確認済み）。
# 玉ねぎ(オニオン)・にんにく等の基礎野菜は、塩こしょうと同じくほぼ全料理で使われ
# 検出してもきりが無いため入れない（ユーザー確認済み。BASE_VEG_KWと同じ考え方）。
SEASONING_FOOD_KW = [
    '生姜', 'しょうが', 'ごま', '胡麻', '梅', '柚子', 'ゆず', '青じそ', '大葉', '昆布',
    'かつお', 'トマト', 'バジル', 'アンチョビ', '豆乳', 'ピーナッツ', '大根おろし',
    'レモン', 'マスタード', 'チーズ', 'バター', 'わさび', 'ゆかり', 'しそ',
]

# No.8: メニュー名にその素材名が出ているかの判定用（ひらがな/カタカナ/漢字の揺れ）。
SEASONING_NAME_ALIASES = {
    '生姜': ('生姜', 'しょうが', 'ショウガ', 'ジンジャー'),
    'しょうが': ('生姜', 'しょうが', 'ショウガ', 'ジンジャー'),
    'ごま': ('ごま', 'ゴマ', '胡麻'),
    '胡麻': ('ごま', 'ゴマ', '胡麻'),
    '梅': ('梅', 'うめ', 'ウメ'),
    '柚子': ('柚子', 'ゆず', 'ユズ'),
    'ゆず': ('柚子', 'ゆず', 'ユズ'),
    '青じそ': ('青じそ', '青しそ', '青シソ', '大葉', 'しそ', 'シソ', '紫蘇'),
    '大葉': ('青じそ', '青しそ', '青シソ', '大葉', 'しそ', 'シソ', '紫蘇'),
    'しそ': ('青じそ', '青しそ', '青シソ', '大葉', 'しそ', 'シソ', '紫蘇'),
    'かつお': ('かつお', 'カツオ', '鰹'),
    'トマト': ('トマト', 'とまと'),
    'わさび': ('わさび', 'ワサビ', '山葵'),
    'ピーナッツ': ('ピーナッツ', 'ピーナツ', '落花生'),
}


def _name_has_seasoning_kw(kw, recipe_name):
    """レシピ名（メニュー名）に素材名kwが出ているか（表記揺れも含める）。"""
    n = _nfkc(recipe_name)
    return any(a in n for a in SEASONING_NAME_ALIASES.get(kw, (kw,)))


FLAVOR_NAME_WORDS = ['醤油', '和風', '味噌', 'ポン酢', '甘酢', '中華', '洋風', 'バター']
# 同じ食事の中だけで見る味付けワード（翌日の食事までは見ない）。例：バター（2/8夜 チキンステーキ 塩レモンバターソース×うまい菜のバターソテー）。担当者判断・2026/11：翌日に続くバターは指摘しない
FLAVOR_SAME_MEAL_WORDS = []
# No.8（味付けワードの被り）：1食の中で、レシピ名に同じ味付けワードが2品以上に出ているとNG
# （担当者指摘・2026/11：2/1夜 副菜1「鶏さつまの出汁醤油」×副菜2「オクラと人参の和風醤油和え」で『醤油』、
#   副菜2×サラダ「水菜としば漬けの和風サラダ」で『和風』が被っている）。ワードは設定シート（キーワード）で編集できる。


def check_rule8_flavor(data):
    """No.8（味付けワードの被り）：1食（昼/夜は別々）の中で、メニュー名に同じ味付けワード
    （FLAVOR_NAME_WORDS：醤油・和風・味噌など）が2品以上に出ているとNG。
    素材の被り（check_rule8）とは別に、名前から分かる『味付けの被り』を見る。
    1食に被りが複数あるときは1行にまとめ、被りの数が最も多いレシピを差し替え対象にする。"""
    dr = data.date_range
    viol = []
    words = list(dict.fromkeys(_nfkc(w) for w in list(FLAVOR_NAME_WORDS) + list(FLAVOR_SAME_MEAL_WORDS) if str(w).strip()))
    if not words:
        return pd.DataFrame()
    for d in dr:
        for slot in ('昼', '夜'):
            names = [n for n in sorted(raw_dish_names_slot(data, d, slot)) if not _is_mixed_rice(n)]
            if len(names) < 2:
                continue
            by_word = {}
            for w in words:
                hit = [n for n in names if w in _nfkc(n)]
                if len(hit) >= 2:
                    by_word[w] = hit
            if not by_word:
                continue
            count = {}
            for hit in by_word.values():
                for n in hit:
                    count[n] = count.get(n, 0) + 1
            max_c = max(count.values())
            victim = [n for n in names if count.get(n, 0) == max_c][-1]
            dup_words = set(by_word)
            cand = _recipe_replacement(
                data, d, ok=lambda n: not any(w in _nfkc(n) for w in dup_words),
                position=_pos_on(data, d, slot, victim),
                avoid_with=set(names) - {victim}, meal=(slot, victim))
            suggestion = (f'「{victim[:18]}」を「{cand[:22]}」等、{"・".join(sorted(dup_words))}を含まないメニューに変更'
                          if cand else '被っている味付けワードを含まないメニューに変更')
            detail = '、'.join(f'「{w}」：' + ' / '.join(_nfkc(n).split('☆')[0][:18] for n in hit)
                              for w, hit in by_word.items())
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 8,
                'ルール': '1食内でメニュー名の味付けワードが被っている',
                '該当箇所': f'[{slot}] {detail}',
                '理由': '同じ味付けワード（' + '・'.join(by_word) + '）が複数のメニュー名に含まれる',
                '修正提案': suggestion, '重要度': '低',
            })
    return pd.DataFrame(viol)


FLAVOR_ADJ_DAYS = 1   # No.8：味付けワードを、何日先の食事まで続けない（1＝翌日の昼・夜まで／0＝連続は見ない）


def check_rule8_flavor_adjacent(data):
    """No.8（味付けワードの連続）：ある食事のメニュー名に入っている味付けワード（FLAVOR_NAME_WORDS）が、
    翌日（FLAVOR_ADJ_DAYS日先まで）の昼・夜のメニュー名にも入っているとNG（担当者指摘・2026/11：2日連続は無しにしたい）。
    同じ日の昼→夜は対象外（1食内の被りは check_rule8_flavor が見る）。
    違反は、日付の後ろ側の食事に1行（前日側の食事と、被っているワードを該当箇所に表示）。
    修正提案：平日昼・土日祝昼メイン（チラシ掲載）は変更せず、変更できる側を差し替える。"""
    n_days = int(FLAVOR_ADJ_DAYS or 0)
    words = [_nfkc(w) for w in FLAVOR_NAME_WORDS if str(w).strip()]
    if n_days <= 0 or not words:
        return pd.DataFrame()
    dr = list(data.date_range)
    meals = {}
    for d in dr:
        for slot in ('昼', '夜'):
            meals[(d, slot)] = [n for n in sorted(raw_dish_names_slot(data, d, slot)) if not _is_mixed_rice(n)]
    viol = []
    lab = lambda dd, sl: f'{dd.strftime("%-m/%-d")}({WD_JP[dd.weekday()]}){sl}'
    for d in dr:
        for slot in ('昼', '夜'):
            a = meals[(d, slot)]
            if not a:
                continue
            for k in range(1, n_days + 1):
                d2 = d + datetime.timedelta(days=k)
                for slot2 in ('昼', '夜'):
                    b = meals.get((d2, slot2))
                    if not b:
                        continue
                    by_word = {}
                    for w in words:
                        ha = [n for n in a if w in _nfkc(n)]
                        hb = [n for n in b if w in _nfkc(n)]
                        if ha and hb:
                            by_word[w] = (ha, hb)
                    if not by_word:
                        continue
                    dup = set(by_word)

                    def worst(names):
                        cnt = {n: sum(1 for w in dup if w in _nfkc(n)) for n in names}
                        m = max(cnt.values())
                        return [n for n in names if cnt[n] == m][-1]
                    pa, pb = worst(a), worst(b)
                    apos, bpos = _pos_on(data, d, slot, pa), _pos_on(data, d2, slot2, pb)
                    side = _pick_change_target((d, slot, apos), (d2, slot2, bpos))
                    if side is None:
                        suggestion = _both_fixed_text((d, slot, pa), (d2, slot2, pb))
                    else:
                        td, ts, tn, tp = ((d, slot, pa, apos) if side == 'prev' else (d2, slot2, pb, bpos))
                        cand = _recipe_replacement(
                            data, td, ok=lambda n: not any(w in _nfkc(n) for w in dup),
                            exclude={pa, pb}, position=tp,
                            avoid_with=set(meals[(td, ts)]) - {tn}, meal=(ts, tn))
                        suffix = '（平日昼は変更しない）' if side == 'prev' else ''
                        suggestion = (f'{lab(td, ts)}の「{tn[:18]}」を「{cand[:22]}」等、{"・".join(sorted(dup))}を含まないメニューに変更{suffix}'
                                      if cand else f'{lab(td, ts)}の「{tn[:18]}」の味付けを変更{suffix}')
                    def _short(n, w):
                        n = _nfkc(n)
                        head = n.split('☆')[0]
                        return head[:16] if w in head else n.replace('☆', '・')[:24]
                    detail = '、'.join(f'「{w}」：' + _short(ha[0], w) + ' → ' + _short(hb[0], w)
                                      for w, (ha, hb) in by_word.items())
                    viol.append({
                        '日付': d2.strftime('%-m/%-d'), '曜日': f'{slot2}/{WD_JP[d2.weekday()]}', 'No': 8,
                        'ルール': '味付けワードが翌日までに続いている',
                        '該当箇所': f'[{slot2}] {detail}（前回 {lab(d, slot)}）',
                        '理由': '同じ味付けワード（' + '・'.join(by_word) + f'）が{k}日後までの食事に続けて使われている',
                        '修正提案': suggestion, '重要度': '低',
                    })
    return pd.DataFrame(viol)


def check_rule8(data):
    """No.8: 1食のうち『食材と調味料での食材被り』はNG。
    例：生姜おろし（食材）と やどかり国産生姜焼きのタレ（調味料）を同じ食事内で使う。
    調味料かどうかは調味料.csv（商品ID）で判定し、その商品名に含まれる素材名
    （SEASONING_FOOD_KW）が、同じ食事の“調味料でない食材”にも含まれていればNGとする。
    塩・こしょう・醤油・砂糖などの基礎調味料要素は、ほぼ全料理で使われ検出してもきりが無いため
    SEASONING_FOOD_KWに含めない（ユーザー確認済み）。
    ただし担当者判断（2026/10）により、メニュー名から被りが分からないものは可とし、
    食材側・調味料側の両方のレシピ名にその素材名（表記揺れ込み）が出ている場合だけ違反にする
    （例：油淋鶏ソース[生姜おろし]×竹の子とピーマンの生姜炒め[生姜焼きのタレ]は、前者の名前に
    「生姜」が無いので可）。
    昼/夜は別々の「1食」として判定する。"""
    if not data.day_csv or not data.seasoning_ids:
        return pd.DataFrame()
    dr = data.date_range
    viol = []
    for d in dr:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub = df[(df['md'] == (d.month, d.day)) &
                     (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub):
                continue
            ids = pd.to_numeric(sub['商品ID'], errors='coerce')
            seasonings = sub[ids.isin(data.seasoning_ids)].drop_duplicates('商品ID')
            foods = sub[~ids.isin(data.seasoning_ids)]
            seen = set()
            for _, sr in seasonings.iterrows():
                sname = str(sr['商品名'])
                sname_n = _nfkc(sname)
                if cm.is_noise(sname):
                    continue
                for kw in SEASONING_FOOD_KW:
                    if kw not in sname_n:
                        continue
                    hit = foods[foods['商品名'].astype(str).apply(lambda x: kw in _nfkc(x))]
                    # 同一レシピ内での被り（例：豚肉生姜焼きに生姜おろし＋生姜焼きのタレ）は
                    # 料理として自然なため対象外。別レシピ間の被りのみをNGとする（ユーザー確認済み）。
                    hit = hit[hit['レシピ名'].astype(str) != str(sr['レシピ名'])]
                    if not len(hit):
                        continue
                    # 担当者判断（2026/10）：メニュー名から被りが分からないものは可。
                    # 食材側・調味料側の両方のレシピ名に素材名が出ている場合だけ違反にする。
                    if not _name_has_seasoning_kw(kw, sr['レシピ名']):
                        continue
                    hit = hit[hit['レシピ名'].astype(str).apply(lambda rn, _kw=kw: _name_has_seasoning_kw(_kw, rn))]
                    if not len(hit):
                        continue
                    fname = str(hit['商品名'].iloc[0])
                    key = (slot, kw)
                    if key in seen:
                        continue
                    seen.add(key)
                    frecipe = str(hit['レシピ名'].iloc[0])
                    srecipe = str(sr['レシピ名'])
                    # 代替え案はレシピ名で出す：その素材（kw）を含まない別メニュー
                    # 差し替え対象（調味料を使っている側のレシピ）と同じ枠で使われた実績があるメニューに
                    # 絞り、同じ食事の他レシピとの食材被り・固形3種も避ける（ユーザー指定・2026/10）
                    cand = _recipe_replacement(
                        data, d, ok=lambda n: not _recipe_has(data, n, kw),
                        exclude={frecipe, srecipe},
                        position=_pos_on(data, d, slot, srecipe),
                        avoid_with=raw_dish_names_slot(data, d, slot) - {srecipe},
                        meal=(slot, srecipe))
                    suggestion = f'「{srecipe[:16]}」を「{cand[:24]}」等、{kw}を含まないメニューに差し替え' if cand \
                        else f'どちらかを{kw}を含まないメニューに変更'
                    viol.append({
                        '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 8,
                        'ルール': '1食内で食材と調味料の中身が被っている',
                        '該当箇所': f'[{slot}] {kw}：{fname[:20]}（{frecipe[:14]}） × {sname[:22]}（{srecipe[:14]}）',
                        '理由': f'食材と調味料の両方に「{kw}」が含まれる',
                        '修正提案': suggestion, '重要度': '低',
                    })
                    break
    return pd.DataFrame(viol)


COMMON_VEG_COLORS = {'緑', '黄', '白'}  # ほぼ毎食使われる基礎色（No.6/8の基礎調味料・基礎野菜と同じ考え方で除外）
# 赤・茶に分類されるが、彩り確保のためほぼ毎日使われる想定の定番食材（ユーザー確認済み・除外）
COMMON_VEG_NAMES = ['人参', 'にんじん', 'しいたけ', '椎茸']


def check_rule9(data):
    """No.9: 昼夕それぞれ、見た目（色）が同じ野菜が2日連続で使われたらNG。
    野菜マスタ_テンプレート.xlsx の「色（彩り）」列（ユーザー指定）で判定する。
    昼は昼同士、夜は夜同士で前日と比較する（日をまたいだ昼→夜比較はしない）。
    マスタに登録の無い野菜（色が未入力/未登録）は判定対象外。
    緑・黄・白はほぼ毎日どこかに使われる基礎色のため対象外とし（No.6/8と同じ方針）、
    彩りとして目立つ赤・紫・茶などの重複のみを検出する。
    さらに、No.30のFDメニュールール（野菜）で『昼夜/夜昼使用可能・連続OK』と定義されている
    間隔制約のほぼ無い商品（VEG_FLEXIBLE_IDS）は、商品ID一致で判定対象から除外する
    （赤ピーマン/3色ピーマン等がFD野菜ルール上は連日使用OKなのにNo.9では色重複として
    引っかかってしまう食い違いを解消するため。ユーザー確認済み）。
    代替案は、その色を使っている当日のレシピと同じ枠（メイン/サブ/副菜1/副菜2/サラダ）から
    選ぶ（ユーザー指定：ジャンルが違う代替案が出ないようにするため）。"""
    if not data.veg_color_map:
        return pd.DataFrame()
    dr = data.date_range
    flexible_ids = set(VEG_FLEXIBLE_IDS)
    viol = []
    for slot, shoku_dict in [('昼', data.shoku), ('夜', data.shoku_night)]:
        prev_date = None
        prev_colors = {}  # 色 -> 商品名(代表1つ)
        for d in dr:
            month = d.month
            shoku = shoku_dict.get(month)
            if shoku is None:
                continue
            md = (d.month, d.day)
            sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
            today_colors = {}
            today_recipe = {}  # 色 -> その色を使った当日のレシピ名（代替案の枠を絞るため）
            for _, r in sub.iterrows():
                prod = str(r['商品名'])
                qty = r.get('食材数量')
                if pd.isna(qty) or qty == 0 or cm.is_noise(prod):
                    continue
                if any(k in _nfkc(prod) for k in COMMON_VEG_NAMES):
                    continue
                pid = pd.to_numeric(r.get('商品ID'), errors='coerce')
                if pd.notna(pid) and int(pid) in flexible_ids:
                    continue
                rn = str(r.get('レシピ名'))
                for c in veg_colors_for(prod, data.veg_color_map):
                    if c in COMMON_VEG_COLORS:
                        continue
                    today_colors.setdefault(c, prod)
                    today_recipe.setdefault(c, rn)
            if prev_date is not None and (d - prev_date).days == 1:
                overlap = set(today_colors) & set(prev_colors)
                for c in overlap:
                    # 代替え案はレシピ名で出す：その色の野菜を含まないメニュー
                    def _no_color(n, _c=c):
                        prods = _recipe_products(data).get(n, ())
                        cols = set()
                        for p in prods:
                            cols |= veg_colors_for(p, data.veg_color_map)
                        return bool(cols) and _c not in cols
                    pos9 = _pos_on(data, d, slot, today_recipe.get(c))
                    cand = _recipe_replacement(data, d, ok=_no_color, position=pos9,
                                               meal=(slot, today_recipe.get(c)))
                    suggestion = f'「{cand[:26]}」等、{c}以外の色の野菜メニューに変更を検討' if cand \
                        else f'{c}以外の色の野菜メニューに変更'
                    viol.append({
                        '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 9,
                        'ルール': '見た目（色）が同じ野菜が2日連続',
                        '該当箇所': f'[{slot}] {c}：{today_colors[c][:20]}（前日 {prev_date.strftime("%-m/%-d")}：{prev_colors[c][:20]}）',
                        '理由': f'同じ色（{c}）の野菜が前日と連続', '修正提案': suggestion, '重要度': '低',
                    })
            if today_colors:
                prev_date, prev_colors = d, today_colors
    return pd.DataFrame(viol)


# No.10の例外：ポテトサラダ・マカロニサラダは『8日空ける』ではなく、別ルールで判定する
# （ユーザー確認済み・2026/10。担当者回答：1週間で1セット（ポテサラ・マカサラ）はOK）。
#   ①同じ週（月〜日）の中で同じ方が2回出たら違反
#   ②月全体を日付順（同日は昼→夜）に並べて、ポテサラ→マカサラ→ポテサラ→…と交互になっていなければ違反
#     （交互かどうかは週をまたいで確認する。最初の1回はどちらからでもよい）
# 商品IDで判定する（商品名は変わることがあるため）。
PM_SALAD_IDS = {2001583: 'ポテトサラダ', 2001584: 'マカロニサラダ'}


def _check_potato_macaroni_alternation(pm_entries):
    """pm_entries: [(date, slot, pos, recipe, prod, kind), ...]（kindは'ポテトサラダ'/'マカロニサラダ'）。
    戻り値：違反行(dict)のリスト。"""
    pos_idx = {p: i for i, p in enumerate(POS_ORDER_5)}
    seq = sorted(pm_entries, key=lambda x: (x[0], x[1] != '昼', pos_idx.get(x[2], 9)))
    out = []
    week_seen = {}   # (週の月曜, kind) -> 直近のentry
    prev = None
    last_of_kind = {}
    for ent in seq:
        d, slot, pos, recipe, prod, kind = ent
        monday = d - datetime.timedelta(days=d.weekday())
        reasons = []
        if prev is not None and prev[5] == kind:
            reasons.append(f'前回（{prev[0].strftime("%-m/%-d")}{prev[1]}）も{kind}で、ポテサラ・マカサラが交互になっていない')
        wk = (monday, kind)
        if wk in week_seen:
            w = week_seen[wk]
            reasons.append(f'同じ週（{monday.strftime("%-m/%-d")}〜）の中で{kind}が2回目（前回{w[0].strftime("%-m/%-d")}{w[1]}）')
        if reasons:
            other = 'マカロニサラダ' if kind == 'ポテトサラダ' else 'ポテトサラダ'
            other_recipe = last_of_kind.get(other)
            # 平日昼と土日祝（＋平日夜）で近い場合は、平日昼を動かさず前回側を修正提案にする（担当者判断・2026/10）
            if prev is not None and prev[5] == kind:
                if _wd_lunch_swap_slot(d, [slot], prev[0], [prev[1]]):
                    tgt = f'{prev[0].strftime("%-m/%-d")}({WD_JP[prev[0].weekday()]}){prev[1]}'
                    sug = (f'{tgt}の「{prev[3][:18]}」を交互になるよう「{other_recipe[:18]}」に変更、または前後の並びを入れ替える（平日昼は変更しない）'
                           if other_recipe else
                           f'{tgt}の「{prev[3][:18]}」を交互になるよう{other}に変更、または前後の並びを入れ替える（平日昼は変更しない）')
                else:
                    sug = (f'交互になるよう「{other_recipe[:18]}」に変更、または前後の並びを入れ替える'
                           if other_recipe else f'交互になるよう{other}に変更、または前後の並びを入れ替える')
            elif wk in week_seen and _wd_lunch_swap_slot(d, [slot], week_seen[wk][0], [week_seen[wk][1]]):
                w = week_seen[wk]
                tgt = f'{w[0].strftime("%-m/%-d")}({WD_JP[w[0].weekday()]}){w[1]}'
                sug = f'同じ週の2回目のため、{tgt}の「{w[3][:18]}」を翌週に移す、または別のサラダに変更（平日昼は変更しない）'
            else:
                sug = '同じ週の2回目のため、翌週に移す、または別のサラダに変更'
            ref = prev if prev is not None else ent
            out.append({
                '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 10,
                'ルール': 'ポテトサラダ・マカロニサラダが交互になっていない／同じ週に同じ方が重複',
                '該当箇所': f'{slot}{pos}:{recipe[:18]}（食材:{prod[:16]}）← 前回 {ref[0].strftime("%-m/%-d")} {ref[1]}{ref[2]}:{ref[3][:16]}',
                '理由': '／'.join(reasons), '修正提案': sug, '重要度': '低',
            })
        week_seen[wk] = ent
        prev = ent
        last_of_kind[kind] = recipe
    return out


RULE10_MIN_GAP_DAYS = 8   # No.10：同じ食材を再び使うまでに空ける日数（設定シートで変更可）


def check_rule10(data, min_gap_days=None):
    """No.10: 同一食材のみで構成したメニュー（副菜・サラダ）は、味付けを変えても
    1週間以上空けて使用する。day_csv（商品ID紐付けCSV）が必要（No.1と同じ仕組みを流用）。
    副菜1/副菜2/サラダの各レシピについて、基礎調味料を除いた食材が1品だけのものを
    『単一食材メニュー』とみなし、その食材の使用間隔を見る（味付けが変わっていても対象）。
    代替え案は、まず違反した枠（副菜1/副菜2/サラダのいずれか）で使われた実績のある
    単一食材メニューに絞って探し、見つからなければ枠を問わずフォールバックする
    （ユーザー指定：サラダの違反に副菜の候補、またはその逆が出るのを防ぐため）。"""
    if min_gap_days is None:
        min_gap_days = RULE10_MIN_GAP_DAYS
    day_csv = data.day_csv
    if not day_csv or not data.rows:
        return pd.DataFrame()
    entries = []
    pm_entries = []   # ポテサラ・マカサラ（8日ルールの対象外・別ルールで判定）
    seen_days = sorted(set((d, slot) for (d, wd, slot, pos, name) in data.rows))
    for d, slot in seen_days:
        df = day_csv.get((d.month, slot))
        if df is None:
            continue
        order = _day_recipe_order(day_csv, d.month, d.day, slot)
        for i, pos_label in enumerate(POS_ORDER_5):
            if pos_label not in ('副菜1', '副菜2', 'サラダ') or i >= len(order):
                continue
            recipe = order[i]
            sub = df[(df['md'] == (d.month, d.day)) & (df['レシピ名'] == recipe)]
            prods = []
            for _, r in sub.iterrows():
                prod = str(r['商品名'])
                qty = r.get('食材数量')
                if pd.isna(qty) or qty == 0 or cm.is_noise(prod) or is_base_seasoning(prod):
                    continue
                prods.append(prod)
            uniq = list(dict.fromkeys(prods))
            if len(uniq) == 1:
                pid_s = pd.to_numeric(sub[sub['商品名'].astype(str) == uniq[0]]['商品ID'], errors='coerce').dropna()
                pm_kind = next((PM_SALAD_IDS[int(x)] for x in pid_s if int(x) in PM_SALAD_IDS), None)
                if pm_kind is not None:
                    pm_entries.append((d, slot, pos_label, recipe, uniq[0], pm_kind))
                    continue
                key = cm.norm_recipe(uniq[0]) or uniq[0]
                entries.append((d, slot, pos_label, recipe, key, uniq[0]))
    entries.sort(key=lambda x: x[0])
    # key(単一食材) -> [(date, recipe), ...]  代替案候補（他の単一食材メニュー）選定に使う
    key_dates = {}
    key_recipe = {}
    key_pos = {}  # key -> その単一食材メニューが使われた枠（副菜1/副菜2/サラダ）の集合
    for d, slot, pos, recipe, key, prod in entries:
        key_dates.setdefault(key, []).append(d)
        key_recipe.setdefault(key, recipe)
        key_pos.setdefault(key, set()).add(pos)
    last_seen = {}
    viol = []
    sug10 = []   # このルールで既に提案した (候補キー, 提案先の日付)。近い日に同じ候補を重ねて出さない
    for d, slot, pos, recipe, key, prod in entries:
        if key in last_seen:
            prev_d, prev_slot, prev_pos, prev_recipe, prev_prod = last_seen[key]
            gap = (d - prev_d).days
            if 0 < gap < min_gap_days:
                ng_names = _ng_recipe_names(data)
                # 平日昼と土日祝（＋平日夜）で近い場合は、平日昼を動かさず前回側を差し替える（担当者判断・2026/10）
                _side10 = _pick_change_target((prev_d, prev_slot, prev_pos), (d, slot, pos))
                _swap10 = (_side10 == 'prev')
                if _swap10:
                    t_d, t_slot, t_pos, t_recipe = prev_d, prev_slot, prev_pos, prev_recipe
                else:
                    t_d, t_slot, t_pos, t_recipe = d, slot, pos, recipe
                # 候補が、同じ食事（昼/夜）の他のレシピと食材被り・大豆豆腐系重複という
                # 新しい違反を作ってしまわないよう、他レシピの集合を渡す（ユーザー報告・2026/10）
                others = raw_dish_names_slot(data, t_d, t_slot) - {t_recipe}
                # 同じ日（昼・夜どちらも）に既に使われているレシピは候補から必ず外す（ユーザー報告・2026/10）
                today_names = _day_recipe_names(data, t_d)

                def _best_candidate(restrict_pos, restrict_dup, strict_name=False):
                    best_key, best_gap = None, -1
                    for k2, dates2 in key_dates.items():
                        kr = key_recipe.get(k2)
                        if k2 == key or kr in ng_names or kr in today_names or _nfkc(kr) in today_names:
                            continue
                        if _is_discontinued(kr):
                            continue  # 終売・お楽しみ枠・混ぜご飯は候補にしない（夜はデザートも外す：2026/11）
                        if restrict_pos and t_pos not in key_pos.get(k2, set()):
                            continue
                        if restrict_dup and _conflicts_with_others(data, key_recipe.get(k2), others):
                            continue
                        if _would_exceed_solid(data, kr, t_d, t_slot, t_recipe):
                            continue
                        if _curry_blocked(data, t_d, kr, {t_recipe}):
                            continue
                        # 候補の食材が、前後（同日の別の食事を含む）min_gap_days日未満に既に使われていると、
                        # 差し替えた先で再びNo.10違反になるため候補にしない（担当者指摘・2026/11：2/11昼）
                        if any(abs((dt - t_d).days) < min_gap_days for dt in dates2):
                            continue
                        # 前後の日（同日の別の食事を含む）のメニュー名と、野菜名・食材名（明太等）が被る候補は
                        # まず避ける（担当者指摘・2026/11：2/11昼 さつま芋のクリーミーマッシュ）。
                        if strict_name and _veg_name_conflict(data, t_d, kr, {t_recipe}):
                            continue
                        # 別の違反の提案で、近い日（min_gap_days未満）に既に同じ候補を出している場合は避ける
                        if any(k3 == k2 and abs((d3 - t_d).days) < min_gap_days for k3, d3 in sug10):
                            continue
                        past = [dt for dt in dates2 if dt < t_d]
                        g2 = (t_d - past[-1]).days if past else 10 ** 6
                        if g2 > best_gap:
                            best_key, best_gap = k2, g2
                    return best_key

                # まず違反した枠（例：サラダの違反ならサラダ）で使われた実績があり、かつ同じ食事の
                # 他レシピと食材被り・大豆豆腐系重複もしない候補に絞って探し、見つからなければ
                # 枠の制約→重複の制約の順に緩めてフォールバックする（ユーザー指定・2026/10）。
                best_key = (_best_candidate(True, True, True)
                            or _best_candidate(True, False, True)
                            or _best_candidate(False, True, True)
                            or _best_candidate(False, False, True)
                            or _best_candidate(restrict_pos=True, restrict_dup=True)
                            or _best_candidate(restrict_pos=True, restrict_dup=False)
                            or _best_candidate(restrict_pos=False, restrict_dup=True)
                            or _best_candidate(restrict_pos=False, restrict_dup=False))
                if best_key is not None and _side10 is not None:
                    sug10.append((best_key, t_d))
                if _side10 is None:
                    suggestion = _both_fixed_text((prev_d, prev_slot, prev_recipe), (d, slot, recipe))
                elif _swap10:
                    _tgt10 = f'{prev_d.strftime("%-m/%-d")}({WD_JP[prev_d.weekday()]}){prev_slot}'
                    suggestion = (f'{_tgt10}の「{prev_recipe[:16]}」を別の単一食材メニュー「{key_recipe[best_key][:18]}」に変更を検討（平日昼は変更しない）'
                                  if best_key else f'{_tgt10}の使用日をずらす（平日昼は変更しない）')
                else:
                    suggestion = f'別の単一食材メニュー「{key_recipe[best_key][:18]}」に変更を検討' if best_key else '該当日か次回使用日をずらす'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 10,
                    'ルール': '単一食材のみの副菜/サラダを1週間空けず再使用',
                    '該当箇所': f'{slot}{pos}:{recipe[:18]}（食材:{prod[:16]}）← 前回 {prev_d.strftime("%-m/%-d")} {prev_slot}{prev_pos}:{prev_recipe[:16]}',
                    '理由': f'{gap}日しか空けず再使用（要{min_gap_days}日以上）', '修正提案': suggestion, '重要度': '低',
                })
        last_seen[key] = (d, slot, pos, recipe, prod)
    viol.extend(_check_potato_macaroni_alternation(pm_entries))
    return pd.DataFrame(viol)


NATURAL_THAW_PRODUCT_IDS_NO11 = {
    2001583,  # ☆☆QP ポテトサラダ 1kg　【VR】【TB】
    2001584,  # ☆☆QP マカロニサラダ　1kg
    1001877,  # ☆☆きんぴら蓮根　(1kg 固形量750g 軽く水気を切り800g使用）
    3002200,  # ☆☆Mちくわの磯辺揚げ（中）小口包装20.5g×48個入　うどんランチボックス
    # ↓2026/9追加分：デザート・スイーツ系（依頼主が商品ID単位で確定回答）
    1000659,  # ｾｰﾙPSロールケーキ（巨峰）23カット　20％off　東北のみ
    3000003,  # ﾌﾘｰｶｯﾄｹｰｷ　ケーク・オ・ショコラクランベリー　370g(36ｶｯﾄ)
    3000081,  # カット済みロールケーキ　とちあいか　20カット(190g)
    3000091,  # まんなん大福（マスカット）20g×10個
    3000104,  # ぷちもっちーな（いちご）14g×50個
    3000106,  # カット済みロールケーキ　3種のベリー　20カット(185g)
    3000121,  # カット済みロールケーキ カフェラテ（北海道クリーム使用）20カット (190g)
    3000122,  # ＦＣ　ケーク・オ・バナーヌ　36カット
    3000141,  # ふわぷっち蒸しぱん (静岡茶) 　20g×20個
    3000145,  # きび団子　20個入り
    3000146,  # まんなん大福（すいか）20g×10個
    3000152,  # まんなん大福（マンゴー）20g×10個
    3001289,  # ☆☆【自然解凍】アップル&ピーチケーキ　520g(36切)（商品名にも「自然解凍」が
              # 含まれるため元々の判定でも対象になるが、依頼主回答に含まれていたため一緒に登録）
    3002100,  # ☆☆フリーカットケーキ　マロン(イタリア産マロン使用)　440g（36切）
    3002212,  # TM PSﾛｰﾙｹｰｷ(ﾏﾛﾝ)200g 23ｶｯﾄ
    3003023,  # ｶｯﾄ済みﾛｰﾙｹｰｷｱｰﾙｸﾞﾚｲ 　(20ｶｯﾄ)
    3003024,  # ☆☆9/17～発注可能　冷凍白まんじゅう(豆乳入り)　20g×20個
    3003049,  # ☆☆まんなん大福（桜あん）20g×10
    3003061,  # りんごプチケーキ　14g×50個
}  # No.11用の例外リスト（2026/9・依頼主が商品ID単位で確定回答）：商品名には
   # 「自然解凍」の表記が無いが、実際は自然解凍品と確認された商品。商品名（レシピ名）は
   # 変わることがあるため、商品IDで管理する（商品ID単位の管理方針はユーザー確認済み）。
   # 今後も随時このセットに追加していく想定。


# デザート系の商品ID（上のリストのうち、ポテト/マカロニサラダ・きんぴら・ちくわ磯辺揚げ以外）
DESSERT_PRODUCT_IDS = (NATURAL_THAW_PRODUCT_IDS_NO11 - {2001583, 2001584, 1001877, 3002200}) | {
    3000256,  # カット済ケーキ ブラウニー 300g 36カット（担当者指摘・2026/11：2/6夜の差し替え案に出てしまった）
}


def _is_natural_thaw_recipe(data, name):
    """レシピ名がNATURAL_THAW_PRODUCT_IDS_NO11（商品名に「自然解凍」の表記が無い例外）に
    当たる商品を使っているか（商品ID単位で判定。_recipe_product_idsで引く）。"""
    ids = _recipe_product_ids(data).get(str(name), set())
    return bool(ids & NATURAL_THAW_PRODUCT_IDS_NO11)


def check_rule11(data):
    """No.11: 1食1メニューは自然解凍品。
    基本は商品名に「自然解凍」を含む商材が1品でもあればOK（ユーザー指定：商品名の表記で判定）。
    ただし「☆☆QP ポテトサラダ 1kg」「☆☆QP マカロニサラダ 1kg」「☆☆きんぴら蓮根」
    「☆☆Mちくわの磯辺揚げ（中）」等、商品名には「自然解凍」と書かれていないのに実際は
    自然解凍品と依頼主が確定回答した商品があるため、NATURAL_THAW_PRODUCT_IDS_NO11
    （商品ID単位の例外リスト）に該当する商品が使われていれば、それもOKとみなす
    （ユーザー確認済み。今後も追加していく想定）。
    昼/夜どちらにも該当が1品も無ければNG。
    このルールは特定の1品を『違反した料理』として置き換えるものではなく、食事全体に
    自然解凍品を1品足りない状態のため、代替案は副菜1/副菜2/サラダの枠に限定する
    （メインやサブを丸ごと差し替える提案になってしまうのを避けるため。ユーザー指定）。"""
    dr = data.date_range
    viol = []
    for d in dr:
        month = d.month
        for meal, shoku in [('昼', data.shoku.get(month)), ('夜', data.shoku_night.get(month))]:
            if shoku is None:
                continue
            md = (d.month, d.day)
            sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
            if not len(sub):
                continue
            has_natural = sub['商品名'].astype(str).str.contains('自然解凍', na=False).any()
            if not has_natural and '商品ID' in sub.columns:
                ids_today = pd.to_numeric(sub['商品ID'], errors='coerce').dropna().astype(int)
                has_natural = bool(set(ids_today) & NATURAL_THAW_PRODUCT_IDS_NO11)
            if not has_natural:
                # 代替え案はレシピ名で出す：自然解凍品を使っているメニュー（副菜系の枠に限定）
                cand = _recipe_replacement(
                    data, d,
                    ok=lambda n: _recipe_has(data, n, '自然解凍') or _is_natural_thaw_recipe(data, n),
                    position=('副菜1', '副菜2', 'サラダ'))
                suggestion = f'副菜等を「{cand[:26]}」等、自然解凍品を使うメニューに変更' if cand \
                    else '副菜等を自然解凍品のメニューに変更'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': meal, 'No': 11,
                    'ルール': '1食1メニューは自然解凍品',
                    '該当箇所': f'[{meal}]',
                    '理由': '商品名に「自然解凍」の表記、および例外リスト該当のレシピが0品',
                    '修正提案': suggestion, '重要度': '中',
                })
    return pd.DataFrame(viol)


def check_rule6(data):
    """No.6: 1食内（昼/夜は別々）で同一食材が複数レシピに重複使用（基礎調味料は除外。基礎野菜を含む全ての野菜が対象・担当者回答2026/11）"""
    dr = data.date_range
    viol = []
    for d in dr:
        month = d.month
        for meal, shoku in [('昼', data.shoku.get(month)), ('夜', data.shoku_night.get(month))]:
            if shoku is None:
                continue
            md = (d.month, d.day)
            sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
            prod_recipes = {}
            raw_by_norm = {}   # 正規化したレシピ名 -> 実際のレシピ名（枠の判定・同じ食事の他レシピ除外に使う）
            for _, r in sub.iterrows():
                prod = str(r['商品名'])
                qty = r.get('食材数量')
                if pd.isna(qty) or qty == 0 or cm.is_noise(prod) or is_base_seasoning(prod):
                    continue
                recipe = cm.norm_recipe(r['レシピ名'])
                if not recipe or '備品' in recipe:
                    continue
                # 基礎野菜（ネギ・玉ねぎ・人参・ピーマン等）も除外しない：1食の中では全ての野菜で被りNG
                # （2品以上に同じ野菜を使えない。担当者回答・2026/11）。
                prod_recipes.setdefault(prod, set()).add(recipe)
                raw_by_norm.setdefault(recipe, str(r['レシピ名']))
            # 同じ野菜の別商品（例：七味もやし／もやし、要加熱／自然解凍の小松菜）は『同じ食材』として1つにまとめる
            # （担当者指摘・2026/12：2/23昼 副菜1『小松菜と豆もやしのナムル』の七味もやし × 副菜2『あさり入りピーマンのオイスター炒め』のもやし）。
            # 商品名から野菜が1つに決まる商品だけが対象。しょうが・大葉（調味料的に使う）は対象外。
            fam = {}
            for prod in prod_recipes:
                cv = _name_veg_set(prod) - set(NAME_VEG_ADJ_EXCLUDE)
                if len(cv) == 1:
                    fam.setdefault(next(iter(cv)), []).append(prod)
            fam_members = {}
            for cv, plist in fam.items():
                if len(plist) >= 2:
                    union = set().union(*[prod_recipes[x] for x in plist])
                    # すでにメニュー名の野菜名の被り（下のcheck_rule6_name_veg）で出る組み合わせ（2品以上のメニュー名に同じ野菜名）は二重に出さない
                    _in_names = [rn for rn in union if cv in _grouped_veg_set(raw_by_norm.get(rn, rn))]
                    if len(union) >= 2 and len(_in_names) < 2:
                        lab = f'{cv}系（' + '／'.join(re.sub(r'\s*\d[\d.\-]*\s*(?:kg|g|k|ｇ|㎏|個|枚|切|cm|mm).*$', '', _veg_tier_clean_name(x))[:10] for x in sorted(plist)) + '）'
                        for x in plist:
                            prod_recipes.pop(x)
                        prod_recipes[lab] = union
                        fam_members[lab] = set(plist)
            for prod, recipes in prod_recipes.items():
                if len(recipes) >= 2:
                    _members = fam_members.get(prod, {prod})
                    # 代替え案はレシピ名で出す：その食材を使っていない別レシピ。
                    # 重複している各レシピについて、そのレシピと同じ枠（メイン/サブ/副菜1/副菜2/サラダ）で
                    # 使われた実績があり、同じ食事の他レシピと食材被り・固形3種・カレー被りしない候補を
                    # それぞれ並べる（ユーザー指定・2026/10：副菜の料理にハムカツが出る不具合の修正）。
                    raws = [raw_by_norm.get(rc, rc) for rc in recipes]
                    meal_names = raw_dish_names_slot(data, d, meal)

                    def _pos_idx(rn):
                        ps = _pos_on(data, d, meal, rn)
                        return POS_ORDER_5.index(ps) if ps in POS_ORDER_5 else len(POS_ORDER_5)
                    parts = []
                    for rn in sorted(raws, key=_pos_idx):
                        cand = _recipe_replacement(
                            data, d, ok=lambda n, _m=_members, _rn=rn: (not (_m & set(_recipe_products(data).get(n, ())))
                                                           and not (_grouped_veg_set(n) & set().union(*[_grouped_veg_set(x) for x in (meal_names - {_rn})]))),
                            exclude=set(recipes) | set(raws),
                            position=_pos_on(data, d, meal, rn),
                            avoid_with=meal_names - {rn}, meal=(meal, rn))
                        parts.append(f'「{rn[:16]}」→「{cand[:22]}」' if cand else f'「{rn[:16]}」→（候補なし）')
                    suggestion = (f'いずれか一方を{prod[:14]}を使わない同じ枠のメニューに変更：' + ' / '.join(parts)) \
                        if any('（候補なし）' not in x for x in parts) else 'いずれかを別食材のメニューに変更'
                    viol.append({
                        '日付': d.strftime('%-m/%-d'), '曜日': meal, 'No': 6,
                        'ルール': '1食内で同一食材が複数レシピに重複使用',
                        '該当箇所': f'[{meal}] {prod[:26]} → ' + ' / '.join(sorted(recipes)[:4]),   # 順番は固定（実行のたびに入れ替わらないように）
                        '理由': f'{len(recipes)}レシピで使用',
                        '修正提案': suggestion, '重要度': '中',
                    })
    return pd.DataFrame(viol)


# 1食内のメニュー名の野菜名の被り（No.6）で『同じ仲間』として数える野菜名のグループ（担当者指摘・2026/11：2/11夜 副菜2
# 『麦味噌大根でいぶりがっこ風ポテト和え』×サラダ『さつま芋の塩レモンサラダ』は、芋系（じゃがいも・さつま芋）が被っている）。
# 各言葉は、野菜名（NAME_VEG_PATTERNSの名前）か、メニュー名にそのまま入る言葉。設定シート「言葉の一覧」で編集できる。
NAME_VEG_GROUPS = {
    'じゃがいも': ('じゃがいも', 'さつま芋', 'ポテト'),
    'さつま芋': ('じゃがいも', 'さつま芋', 'ポテト'),
    'ポテト': ('じゃがいも', 'さつま芋', 'ポテト'),
}


def _grouped_veg_set(name):
    """_name_veg_set に、NAME_VEG_GROUPS の仲間をまとめる処理を加えた集合（仲間の野菜は1つの名前にまとめる）。"""
    base = set(_name_veg_set(name)) - set(NAME_VEG_ADJ_EXCLUDE)
    head = _nfkc(str(name)).split('☆')[0]
    seen = []
    for grp in NAME_VEG_GROUPS.values():
        if tuple(grp) not in seen:
            seen.append(tuple(grp))
    out = set(base)
    for grp in seen:
        hit = [m for m in grp if m in base or _nfkc(m) in head]
        if hit:
            out -= set(hit)
            out.add('・'.join(grp))
    return out


def check_rule6_name_veg(data):
    """No.6（メニュー名の野菜名の被り）：1食（昼/夜は別々）の中で、メニュー名に同じ野菜名
    （NAME_VEG_PATTERNS：ピーマン・人参・なす・大根など）が2品以上に出ているとNG。
    No.6の商品単位の判定は、商品が違うと（例：加工品『ピーマン肉詰めフライ』と、副菜の
    『緑ピーマン』）検出できないため、メニュー名から分かる被りを別に見る
    （担当者指摘・2026/11：2/2夜 メイン『ピーマン肉詰めフライ』×副菜2『ピーマンのバター醤油炒め』）。
    同じ商品を使っていて、すでにNo.6（商品単位）で検出される組み合わせは、重複して出さない。
    しょうが・大葉（NAME_VEG_ADJ_EXCLUDE）は調味料的に使われるため見ない。"""
    dr = data.date_range
    viol = []
    for d in dr:
        for meal in ('昼', '夜'):
            shoku = data.shoku.get(d.month) if meal == '昼' else data.shoku_night.get(d.month)
            if shoku is None:
                continue
            names = [n for n in sorted(raw_dish_names_slot(data, d, meal)) if not _is_mixed_rice(n)]
            if len(names) < 2:
                continue
            by_veg = {}
            for n in names:
                for v in _grouped_veg_set(n):
                    by_veg.setdefault(v, []).append(n)
            by_veg = {v: h for v, h in by_veg.items() if len(h) >= 2}
            if not by_veg:
                continue
            # 同じ商品を使う組み合わせは、No.6（商品単位）が検出するので除く
            md = (d.month, d.day)
            sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
            prods = {}
            for _, r in sub.iterrows():
                prod = str(r['商品名'])
                qty = r.get('食材数量')
                if pd.isna(qty) or qty == 0 or cm.is_noise(prod) or is_base_seasoning(prod):
                    continue
                prods.setdefault(str(r['レシピ名']), set()).add(prod)
            hits = {}
            for v, h in by_veg.items():
                independent = any(not (prods.get(a, set()) & prods.get(b, set()))
                                  for i, a in enumerate(h) for b in h[i + 1:])
                if independent:
                    hits[v] = h
            if not hits:
                continue

            def _pos_idx(rn):
                ps = _pos_on(data, d, meal, rn)
                return POS_ORDER_5.index(ps) if ps in POS_ORDER_5 else len(POS_ORDER_5)
            count = {}
            for h in hits.values():
                for n in h:
                    count[n] = count.get(n, 0) + 1
            max_c = max(count.values())
            pool = [n for n in names if count.get(n, 0) == max_c]
            # 「店主おすすめの1品」などの枠は差し替え対象にしない（他に選べるときだけ）
            fixed = lambda n: any(_nfkc(n).startswith(_nfkc(t)) for t in NO_SUGGEST_FRAME_TITLES)
            free = [n for n in names if count.get(n, 0) > 0 and not fixed(n)]
            if all(fixed(n) for n in pool) and free:
                pool = [n for n in free if count.get(n, 0) == max(count[x] for x in free)]
            elif any(not fixed(n) for n in pool):
                pool = [n for n in pool if not fixed(n)]
            victim = sorted(pool, key=_pos_idx)[-1]
            dup_vegs = set(hits)
            cand = _recipe_replacement(
                data, d, ok=lambda n: not (_grouped_veg_set(n) & dup_vegs),
                position=_pos_on(data, d, meal, victim),
                avoid_with=set(names) - {victim}, meal=(meal, victim))
            suggestion = (f'「{victim[:18]}」を「{cand[:22]}」等、{"・".join(sorted(dup_vegs))}を含まないメニューに変更'
                          if cand else '被っている野菜を含まないメニューに変更')
            detail = '、'.join(f'「{v}」：' + ' / '.join(_nfkc(n).split('☆')[0][:18] for n in h)
                              for v, h in hits.items())
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': f'{meal}/{WD_JP[d.weekday()]}', 'No': 6,
                'ルール': '1食内でメニュー名の野菜名が被っている',
                '該当箇所': f'[{meal}] {detail}',
                '理由': '同じ野菜名（' + '・'.join(hits) + '）が複数のメニュー名に含まれる',
                '修正提案': suggestion, '重要度': '中',
            })
    return pd.DataFrame(viol)


LEAFY_BUTTER_MIN_GAP_DAYS = 5   # No.38：同じ型のメニューを、この日数未満で再び出すとNG（担当者指定・2026/11）
LEAFY_BUTTER_SAUCE_WORDS = ['バター']
LEAFY_BUTTER_LEAF_WORDS = ['小松菜', 'ほうれん草', 'うまい菜', 'チンゲン菜', '青菜', '水菜', '春菊', 'キャベツ', '白菜', 'ニラ']
LEAFY_BUTTER_COOK_WORDS = ['炒め', 'ソテー']


def _is_leafy_butter(name):
    """メニュー名に『バター（味付け）』『葉物』『炒め／ソテー』の3つが全て入っているか（No.38）。"""
    n = _nfkc(str(name))
    return (any(_nfkc(w) in n for w in LEAFY_BUTTER_SAUCE_WORDS if str(w).strip())
            and any(_nfkc(w) in n for w in LEAFY_BUTTER_LEAF_WORDS if str(w).strip())
            and any(_nfkc(w) in n for w in LEAFY_BUTTER_COOK_WORDS if str(w).strip()))


def check_rule38(data):
    """No.38：葉物を入れたバターソースの炒め物（メニュー名に『バター』『葉物』『炒め／ソテー』がある）は、
    LEAFY_BUTTER_MIN_GAP_DAYS（既定5日）未満の間隔で使わない。
    担当者指摘・2026/11：2/6夜 副菜2『ひじきと小松菜のバター醤油ソテー』と2/8夜 副菜2
    『うまい菜のバターソテー』が近い。食材が違うためNo.10にもNo.30にも当たらず、検出できなかった
    （No.10は単一食材の再使用だけを見る）。メニュー名の表記から判定する。
    昼夜を区別せず日付順に並べ、直前の同じ型のメニューとの間隔を見る（同じ日の昼→夜は0日）。
    修正提案：平日昼・土日祝昼メイン（チラシ掲載）は変更せず、変更できる側を差し替える。"""
    seen = {}
    for (d, wd, slot, pos, name) in data.rows:
        if _is_leafy_butter(name):
            seen[(d, slot, name)] = pos
    items = sorted(seen.items(), key=lambda x: (x[0][0], 0 if x[0][1] == '昼' else 1))
    viol = []
    prev = None
    for (d, slot, name), pos in items:
        if prev is not None:
            (pd_, pslot, pname), ppos = prev
            gap = (d - pd_).days
            if gap < LEAFY_BUTTER_MIN_GAP_DAYS:
                side = _pick_change_target((pd_, pslot, ppos), (d, slot, pos))
                lab = lambda dd, sl: f'{dd.strftime("%-m/%-d")}({WD_JP[dd.weekday()]}){sl}'
                if side is None:
                    suggestion = _both_fixed_text((pd_, pslot, pname), (d, slot, name))
                else:
                    td, ts, tn, tp = ((pd_, pslot, pname, ppos) if side == 'prev' else (d, slot, name, pos))
                    meal_names = raw_dish_names_slot(data, td, ts)
                    cand = _recipe_replacement(
                        data, td, ok=lambda n: not _is_leafy_butter(n),
                        exclude={pname, name}, position=tp,
                        avoid_with=meal_names - {tn}, meal=(ts, tn))
                    suffix = '（平日昼は変更しない）' if side == 'prev' else ''
                    suggestion = (f'{lab(td, ts)}の「{tn[:18]}」を「{cand[:22]}」等、バター×葉物の炒め物以外に変更{suffix}'
                                  if cand else f'{lab(td, ts)}の使用日をずらす{suffix}')
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 38,
                    'ルール': '葉物を入れたバターの炒め物の間隔が近い',
                    '該当箇所': f'{slot}{pos}:{name[:22]} ← 前回 {lab(pd_, pslot)}{ppos}:{pname[:22]}',
                    '理由': f'同じ型（バター×葉物の炒め物）を{gap}日しか空けず使用（要{LEAFY_BUTTER_MIN_GAP_DAYS}日以上）',
                    '修正提案': suggestion, '重要度': '低',
                })
        prev = ((d, slot, name), pos)
    return pd.DataFrame(viol)


def raw_dish_names_slot(data, date, slot):
    """raw_dish_namesの昼/夜を分けた版。指定slot（'昼' or '夜'）のレシピ名だけを返す。"""
    names = set()
    month = date.month
    shoku = data.shoku.get(month) if slot == '昼' else data.shoku_night.get(month)
    if shoku is None:
        return names
    md = (date.month, date.day)
    sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
    for _, r in sub.iterrows():
        prod = str(r['商品名'])
        qty = r.get('食材数量')
        if pd.isna(qty) or qty == 0 or cm.is_noise(prod):
            continue
        rn = str(r['レシピ名'])
        if rn and '備品' not in rn:
            names.add(rn)
    return names


def check_rule37(data):
    """No.37: 1食内（昼/夜は別々）で大豆・豆腐系（SOY_KW）のレシピが複数使用される。
    No.6は食材（商品名）単位の重複しか見ないため、商品は違うが系統が同じ大豆・豆腐系の
    レシピが同じ食事で重複しても検出できなかった（ユーザー報告：
    「豆乳と野菜の真丈」がある日に、差し替え候補として「花形豆腐の煮物」が出てしまった
    等。2026/10）。cm.group_from_nameには豆腐系という分類が無いため、SOY_KW
    （豆腐/がんも/おから/卯の花/豆乳/高野豆腐/厚揚げ/油揚げ/生揚げ/湯葉/大豆/納豆）を
    レシピ名・使用商品名のいずれかに含むレシピを大豆・豆腐系とみなす（_recipe_is_soy）。
    同じ食事に2品以上あれば違反とし、最後の1品を差し替え対象として提案する。
    代替え案は、違反レシピと同じ枠の実績があり、かつ他の大豆・豆腐系レシピとも
    重複しない候補に絞って探す（他ルールと同じフォールバック方針）。"""
    dr = data.date_range
    viol = []
    for d in dr:
        for slot in ('昼', '夜'):
            names = raw_dish_names_slot(data, d, slot)
            soy_names = sorted(n for n in names if _recipe_is_soy(data, n))
            if len(soy_names) < 2:
                continue
            victim = soy_names[-1]
            # avoid_withは大豆系の他レシピだけでなく、その日の食事に既にある全レシピを渡す
            # （候補として、既にその食事にある別の料理をそのまま出してしまわないようにするため）
            others = names - {victim}
            pos = _pos_on(data, d, slot, victim)
            cand = _recipe_replacement(
                data, d, ok=lambda n: not _recipe_is_soy(data, n),
                position=pos, avoid_with=others, meal=(slot, victim))
            suggestion = f'「{victim[:18]}」を「{cand[:22]}」等、大豆・豆腐系以外のメニューに変更' if cand \
                else 'いずれかを大豆・豆腐系以外のメニューに変更'
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 37,
                'ルール': '1食内で大豆・豆腐系のレシピが複数使用',
                '該当箇所': f'[{slot}] ' + ' / '.join(n[:20] for n in soy_names),
                '理由': f'大豆・豆腐系（SOY_KW）が{len(soy_names)}レシピで重複', '修正提案': suggestion, '重要度': '中',
            })
    return pd.DataFrame(viol)


def check_rule7(data):
    """No.7: 大豆系商材は半日空ける。
    昼（12時頃）→夜（18時頃）は約6時間しか空かず半日未満のため、
    同じ日の昼と夜の両方に大豆系があるとNG（夜側を違反として報告する）。
    ・同じ食事の中での複数使用は、このNo.7では見ない（昼と夜の間隔だけを見るルールのため）。
      ただし同じ食事に大豆・豆腐系が2品以上あるのはNG（ユーザー確認済み・2026/10）で、
      それはNo.37（check_rule37）が別途違反として検出する。
      例：7/1の昼に大豆系が2品 → No.7では対象外（No.37で違反）
    ・夜→翌日の昼は約18時間空くため対象外。
      例：7/1昼に大豆系、7/1夜にも大豆系 → 7/1夜がNG"""
    dr = data.date_range
    viol = []
    for d in dr:
        lunch = sorted(n for n in raw_dish_names_slot(data, d, '昼') if is_soy(n))
        dinner = sorted(n for n in raw_dish_names_slot(data, d, '夜') if is_soy(n))
        if not (lunch and dinner):
            continue
        # 代替え案はレシピ名で出す：大豆系を含まないメニュー
        # 違反している夜側の料理（dinner[0]）と同じ枠のレシピに絞る（ユーザー指定：
        # ジャンル（メイン/サブ/副菜1/副菜2/サラダ）が違う代替案が出ないようにするため）
        pos7 = _pos_on(data, d, '夜', dinner[0])
        cand = _recipe_replacement(data, d, ok=lambda n: not is_soy(n), exclude=set(dinner), position=pos7,
                                   meal=('夜', dinner[0]))
        suggestion = f'夜の「{dinner[0][:16]}」を「{cand[:24]}」等、非大豆系に変更' if cand \
            else '夜の大豆系を非大豆系のメニューに変更'
        viol.append({
            '日付': d.strftime('%-m/%-d'), '曜日': f'夜/{WD_JP[d.weekday()]}', 'No': 7,
            'ルール': '大豆系商材が同じ日の昼と夜で連続（半日未満）',
            '該当箇所': f'[夜] {" / ".join(dinner)} ← 同日[昼] {" / ".join(lunch)}',
            '理由': f'昼と夜の間隔は約6時間で半日未満（昼{len(lunch)}品・夜{len(dinner)}品）',
            '修正提案': suggestion, '重要度': '中',
        })
    return pd.DataFrame(viol)


def check_rule12(data):
    """No.12: 当日揚げ調理は3品まで。
    食材データ.xlsx「調理法（当日揚げ）」シート（レシピID基準）で判定する（ユーザー指定）。
    day_csvのレシピIDと突き合わせるため、調理法タグの有無に関わらず7月・8月どちらも判定できる。"""
    if not data.fried_recipe_ids or not data.day_csv:
        return pd.DataFrame()
    viol = []
    dr = data.date_range
    for d in dr:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            recipe_ids = sub.dropna(subset=['レシピID'])[['レシピID', 'レシピ名']].drop_duplicates()
            fried = recipe_ids[recipe_ids['レシピID'].astype(int).isin(data.fried_recipe_ids)]
            if len(fried) >= 4:
                names = '/'.join(fried['レシピ名'].astype(str).str[:12].tolist())
                nonfried_hist = _filtered_dish_hist(data, lambda n: n in _nonfried_dish_names(data))
                cand = _pick_least_recent(nonfried_hist.keys(), nonfried_hist, d, spread=data.suggested, data=data)
                suggestion = f'いずれか1品を「{cand[:18]}」等の非揚げ物に変更' if cand else '1品を煮/和え等に'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 12,
                    'ルール': '当日揚げ調理が3品を超過', '該当箇所': f'[{slot}] {names}',
                    '理由': f'当日揚げが{len(fried)}品（上限3品）',
                    '修正提案': suggestion, '重要度': '中',
                })
    return pd.DataFrame(viol)


def _monthly_avg_kcal_new(data):
    """No.14「エネルギー」用の月平均カロリー計算（2026/9・ユーザー指定の新方式）。
    旧方式（N月栄養価/N月使用食材シート優先、無ければ食材CSVから集計）は完全に廃止し、
    エネルギーはこの方式のみで計算する（ユーザー確認済み）。
    ・対象は食材CSV（day_csv）。昼夜は分けず、月内の全レシピ行（昼＋夜）をまとめて扱う
      （ユーザー確認済み：昼夜を分けず1つの月平均として扱う。NUTRI_BOUNDSの昼夜の基準値が
      同一のため、この扱いで問題ない）。
    ・名称欄（B列）に「【M】」を含む行だけを対象にする。
    ・その中の「カロリー」列（S列）の合計を、「お弁当ID」列（A列）のユニーク数で割ったものを
      その月の平均エネルギー(kcal)とする（＝合計カロリー ÷ お弁当の件数）。
    戻り値: {month: avg_kcal}。必要な列が無い/対象行が無い月は結果に含めない。"""
    by_month = {}
    for (month, _slot), df in data.day_csv.items():
        by_month.setdefault(month, []).append(df)
    out = {}
    for month, dfs in by_month.items():
        df = pd.concat(dfs, ignore_index=True, sort=False)
        if not all(c in df.columns for c in ('名称', 'カロリー', 'お弁当ID')):
            continue
        sub = df[df['名称'].astype(str).str.contains('【M】', na=False)]
        if not len(sub):
            continue
        s_sum = pd.to_numeric(sub['カロリー'], errors='coerce').sum()
        id_count = sub['お弁当ID'].nunique()
        if id_count:
            out[month] = s_sum / id_count
    return out


def check_rule14(data):
    """No.14: 75歳以上向け栄養素基準（月平均・75歳基準）。
    ・エネルギー(kcal)：_monthly_avg_kcal_new（2026/9・ユーザー指定の新方式）で判定する。
      昼夜を分けず月1つの平均値のため、NUTRI_BOUNDSの昼夜共通の基準値と比較する。
    ・たんぱく質／食塩相当量：従来通り。優先的に nutrition_daily（「N月栄養価」シート・
      1日1行で集計済み。ユーザー指定）を使い、無い月のみ nutrition_shoku（「N月使用食材」
      シート・食材単位で合算）にフォールバックする（昼のみ。夜はデータが無くスキップ）。"""
    viol = []
    slot_label = '昼'
    bounds = NUTRI_BOUNDS[slot_label]  # 昼夜共通の基準値のため代表して使う
    # 具体的な代替メニュー候補（食材データ.xlsxのレシピ別栄養価から高カロリー/高たんぱく/低塩を抽出）
    hi_kcal = _nutrition_candidates(data, 'カロリー', ascending=False)
    lo_kcal = _nutrition_candidates(data, 'カロリー', ascending=True)
    hi_prot = _nutrition_candidates(data, 'たんぱく質', ascending=False)
    lo_salt = _nutrition_candidates(data, '食塩相当量', ascending=True)

    def _sug(names, verb):
        return f'{verb}（候補: {" / ".join(n[:16] for n in names)}）' if names else verb

    # ① エネルギー（新方式：B列に「【M】」を含む行のカロリー合計 ÷ お弁当ID数。昼夜合算・ユーザー確認済み）
    for month, avg_kcal in _monthly_avg_kcal_new(data).items():
        label = f'{month}月(月次)'
        if avg_kcal < bounds['kcal'][0] or avg_kcal > bounds['kcal'][1]:
            low = avg_kcal < bounds['kcal'][0]
            pos = '下限未達' if low else '上限超過'
            sug = _sug(hi_kcal, '高カロリーのメニューに差し替え/追加') if low \
                else _sug(lo_kcal, '低カロリーのメニューに差し替え')
            viol.append({'日付': label, '曜日': '昼夜', 'No': 14, 'ルール': f'エネルギー月平均が{pos}',
                         '該当箇所': f'{label}・月平均（新方式：名称に【M】を含む行のカロリー合計÷お弁当ID数）',
                         '理由': f'{avg_kcal:.0f}kcal（基準{bounds["kcal"][0]}-{bounds["kcal"][1]}kcal）',
                         '修正提案': sug, '重要度': '高'})

    # ② たんぱく質・食塩相当量（従来通り。昼のみ）
    for month, df in data.nutrition_daily.items():
        avg = df[['protein', 'salt']].mean()
        label = f'{month}月(月次)'
        if avg['salt'] > bounds['salt_max']:
            viol.append({'日付': label, '曜日': slot_label, 'No': 14, 'ルール': '食塩相当量の月平均が上限超過',
                         '該当箇所': f'{label}{slot_label}・月平均', '理由': f'{avg["salt"]:.2f}g（上限{bounds["salt_max"]}g）',
                         '修正提案': _sug(lo_salt, '低塩分のメニューに差し替え'), '重要度': '中'})
        if avg['protein'] < bounds['protein_min']:
            viol.append({'日付': label, '曜日': slot_label, 'No': 14, 'ルール': 'たんぱく質の月平均が下限未達',
                         '該当箇所': f'{label}{slot_label}・月平均', '理由': f'{avg["protein"]:.1f}g（下限{bounds["protein_min"]}g）',
                         '修正提案': _sug(hi_prot, '高たんぱくのメニューに差し替え/追加'), '重要度': '中'})
    for month, shoku in data.nutrition_shoku.items():
        if month in data.nutrition_daily:
            continue  # 栄養価シートが優先。使用食材シートは無い月のみのフォールバック
        if not all(c in shoku.columns for c in ['たんぱく質', '食塩相当量']):
            continue
        sub = shoku[shoku['isDX']]
        daily = sub.groupby('md')[['たんぱく質', '食塩相当量']].sum().reset_index()
        if not len(daily):
            continue
        avg = daily[['たんぱく質', '食塩相当量']].mean()
        label = f'{month}月(月次)'
        if avg['食塩相当量'] > bounds['salt_max']:
            viol.append({'日付': label, '曜日': slot_label, 'No': 14, 'ルール': '食塩相当量の月平均が上限超過',
                         '該当箇所': f'{label}{slot_label}・月平均', '理由': f'{avg["食塩相当量"]:.2f}g（上限{bounds["salt_max"]}g）',
                         '修正提案': _sug(lo_salt, '低塩分のメニューに差し替え'), '重要度': '中'})
        if avg['たんぱく質'] < bounds['protein_min']:
            viol.append({'日付': label, '曜日': slot_label, 'No': 14, 'ルール': 'たんぱく質の月平均が下限未達',
                         '該当箇所': f'{label}{slot_label}・月平均', '理由': f'{avg["たんぱく質"]:.1f}g（下限{bounds["protein_min"]}g）',
                         '修正提案': _sug(hi_prot, '高たんぱくのメニューに差し替え/追加'), '重要度': '中'})
    return pd.DataFrame(viol)


def check_rule15(data):
    """No.15: 週に1回、健康食材を使用する"""
    return _max_gap_check(data, is_health, 7, 15, '健康食材の使用間隔が週1回を下回る')


# No.16：平日昼で、この名前を含むメニュー（おまかせメニュー）が メイン/サブ/副菜1 に入っている時は、
# そちらの中身で調整する修正提案にする（担当者判断・2026/10）
OMAKASE_MENU_KW_NO16 = ('お楽しみの1品', 'お楽しみの揚げ物', 'おまかせ', '店主おすすめの1品')


def check_rule16(data):
    """No.16: メイン・サブメイン・副菜1のうち、固形は2種まで（同じ食事内のみ。昼/夜は別々）。
    固形の定義（ユーザー確認済み・2026/10）：食材CSVで、その枠のレシピ（レシピID）の一番上の行の
    ユニット名が「個」「切」「枚」のもの（SOLID_UNITS）。メイン/サブ/副菜1の3枠すべてが固形（3種）の
    食事を違反とする。日をまたいだ連続は見ない。
    代替え案は、副菜1を『固形でない（ユニット名が個/切でない）メニュー』に差し替える提案にする
    （ユーザー指定：メイン/サブは主菜のため動かさず、副菜1を替える）。
    食材CSV（day_csv）が必要。"""
    if not data.day_csv:
        return pd.DataFrame()
    smap = _recipe_solid_map(data)
    viol = []
    for d in data.date_range:
        for slot in ('昼', '夜'):
            if data.day_csv.get((d.month, slot)) is None:
                continue
            frame = _meal_solid_frame(data, d, slot)
            if len(frame) < len(SOLID_FRAME_POS):
                continue
            solid_n = sum(1 for _p, _r, sol in frame if sol)
            if solid_n <= SOLID_MAX:
                continue
            fukusai1 = next(rn for p, rn, _s in frame if p == '副菜1')
            # 平日昼で、メイン/サブ/副菜1におまかせメニュー（お楽しみの1品・おまかせの副菜・店主おすすめの1品）が
            # 入っている場合は、そのおまかせメニューの中身で調整する提案にする（担当者判断・2026/10）
            omakase = None
            if _is_wd_lunch(d, slot):
                omakase = next(((p, rn) for p, rn, _s in frame
                                if any(k in rn for k in OMAKASE_MENU_KW_NO16)), None)
            if omakase:
                suggestion = (f'{omakase[0]}「{omakase[1][:20]}」の中身を固形でない（個/切/枚でない）ものに変更'
                              '（平日昼はおまかせメニューで調整）')
            else:
                others = {rn for _p, rn, _s in frame if rn != fukusai1} | raw_dish_names_slot(data, d, slot)
                others.discard(fukusai1)
                cand = _recipe_replacement(
                    data, d, ok=lambda n: n in smap and not smap[n],
                    exclude={fukusai1}, position='副菜1', avoid_with=others, meal=(slot, fukusai1))
                suggestion = f'副菜1「{fukusai1[:16]}」を「{cand[:22]}」等、固形でない（個/切/枚でない）メニューに変更' if cand \
                    else '副菜1を固形でない（個/切/枚でない）メニューに変更'
            detail = ' / '.join(f'{p}:{rn[:14]}' for p, rn, _s in frame)
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 16,
                'ルール': '固形（個・切・枚）はメイン・サブメイン・副菜1で2種まで',
                '該当箇所': f'[{slot}] {detail}',
                '理由': f'メイン・サブメイン・副菜1の{solid_n}枠すべてが固形（上限{SOLID_MAX}種）',
                '修正提案': suggestion, '重要度': '中',
            })
    return pd.DataFrame(viol)


# No.17用：黄（卵焼き）は、メニュー名や食材データ上に一切現れない日でも毎食必ず入っている
# 前提のため、判定対象の3色（赤・黄・緑）はそのまま維持しつつ、黄だけは常に「クリア済み」
# として扱う（ユーザー確認済み）。赤・緑は通常どおり野菜マスタで判定する。
# 加えて、以下の商品名は野菜マスタに「赤」として登録されていない場合でも、
# 見た目上赤を補っているため「赤」を満たすものとみなす（ユーザー確認済み）。
RED_SUPPLEMENT_KW_NO17 = ['赤パプリカ', 'かに風味蒲鉾ほぐし', '花がんも']
# 商品IDで赤とみなす商品（担当者指摘・2026/10）。
#   2000007=七味もやし1.2k(固形850g)。人参入りのため。
#   3001449=☆☆【自然解凍】かにのふわふわ豆腐 25g×20個。やや薄めの赤の色味がついているため。
# 名前ではなくIDで判定するのは、別の同名・類似商品に同じ色味があるとは限らないため。
RED_SUPPLEMENT_IDS_NO17 = {2000007, 3001449}


def check_rule17(data):
    """No.17: 1食につき赤・黄・緑の食材を必ず使用する。
    野菜マスタ_テンプレート.xlsx の「色（彩り）」列（ユーザー指定・No.9と同じマスタ）で
    赤・黄・緑を判定するが、黄（卵焼き）は毎食必ず入っている前提のため、
    野菜マスタに黄として登録されていなくても常にクリア済みとして扱う。
    そのため実際に「不足」として引っかかるのは実質赤・緑のみになる。
    また、赤パプリカ・かに風味蒲鉾ほぐし・花がんもは野菜マスタ未登録でも「赤」を満たすものとみなす
    七味もやし（商品ID 2000007・人参入り）、かにのふわふわ豆腐（商品ID 3001449・やや薄めの赤）も同様に赤とみなす（RED_SUPPLEMENT_IDS_NO17。名前ではなくIDで判定。ユーザー確認済み）。
    「1食」＝昼は昼、夜は夜で別々に判定する（No.9と同じ考え方）。
    マスタに登録の無い野菜は検出できない点に注意（見つかり次第マスタに追記する運用）。
    No.11と同様、特定の1品を置き換えるルールではなく『不足色を補う1品を追加/差し替え』の
    ため、代替案は副菜1/副菜2/サラダの枠に限定する（ユーザー指定）。"""
    if not data.veg_color_map:
        return pd.DataFrame()
    dr = data.date_range
    viol = []
    for d in dr:
        month = d.month
        for slot, shoku in [('昼', data.shoku.get(month)), ('夜', data.shoku_night.get(month))]:
            if shoku is None:
                continue
            md = (d.month, d.day)
            sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
            if not len(sub):
                continue
            colors = set()
            for prod in sub['商品名'].astype(str):
                colors |= veg_colors_for(prod, data.veg_color_map)
                # 赤パプリカ・かに風味蒲鉾ほぐし・花がんもは野菜マスタ未登録でも「赤」を満たす扱いにする
                if any(kw in _nfkc(prod) for kw in RED_SUPPLEMENT_KW_NO17):
                    colors.add('赤')
            if pd.to_numeric(sub['商品ID'], errors='coerce').isin(RED_SUPPLEMENT_IDS_NO17).any():
                colors.add('赤')
            # 黄（卵焼き）は食材データ・野菜マスタに一切現れない日でも毎食入っている前提のため、
            # 問答無用で常にクリア済みとして扱う（不足判定に引っかからないようにする）
            colors.add('黄')
            missing = [c for c in ('赤', '黄', '緑') if c not in colors]
            if missing:
                # 代替え案はレシピ名で出す：不足している色の野菜を含むメニュー
                sugs = []
                for c in missing:
                    def _has_color(n, _c=c):
                        cols = set()
                        for p in _recipe_products(data).get(n, ()):
                            cols |= veg_colors_for(p, data.veg_color_map)
                        return _c in cols
                    cand = _recipe_replacement(data, d, ok=_has_color,
                                                position=('副菜1', '副菜2', 'サラダ'))
                    if cand:
                        sugs.append(f'{c}:「{cand[:22]}」')
                suggestion = ('不足色を補うメニュー候補 ' + ' / '.join(sugs)) if sugs \
                    else f'{"".join(missing)}系の食材を含むメニューを1品追加'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 17,
                    'ルール': '1食につき赤・黄・緑の食材を必ず使用（黄は卵焼き前提で常にクリア）',
                    '該当箇所': f'[{slot}]',
                    '理由': f'{"".join(missing)}系の食材が0品（野菜マスタ照合。赤は赤パプリカ/かに風味蒲鉾ほぐし/花がんも/七味もやし(ID2000007)/かにのふわふわ豆腐(ID3001449)も加味）',
                    '修正提案': suggestion, '重要度': '中',
                })
    return pd.DataFrame(viol)


WEIGHT_GRAM_UNITS = {'g', 'ｇ'}
_GRAM_RE = re.compile(r'(\d+(?:\.\d+)?)\s*[gｇ]')


_TOTAL_KG_RE = re.compile(r'(\d+(?:\.\d+)?)\s*(?:kg|k)(?![a-zA-Z])')
_COUNT_REGISTERED_RE = re.compile(r'登録は\s*(\d+)\s*(?:個|切|枚|本|尾)')
_COUNT_RE = re.compile(r'(\d+)(?:\s*[-~〜]\s*(\d+))?\s*(?:個|切|枚|本|尾|カット)')


def _piece_weight_g(name):
    """個数商材の商品名から『1個（1切）あたりのグラム数』を求める。分からなければ None。
    ① 1個あたりのグラム数が書かれている（例：「20g×50個」「30g*34個」「約30g ×32個以上」）→ その値。
       複数のg表記があるときは、200g未満で最初のものを1個あたりとする（「50g×20個 1kg」「800g 約16g」対応）。
    ② 1個あたりが書かれておらず、総重量と個数だけがある（例：「1kg(32個以上)」「500g(20切)」
       「930g（50個以上）」「1k(43-58個※登録は46個)」「220g…23カット」）→ 総重量÷個数。
       個数が範囲のときは「登録は○個」があればそれ、無ければ範囲の中間値を使う。
    （担当者確認・2026/10：総重量÷個数の商品名が読めず、メインの唐揚げ等が0gになり誤検出になっていた）"""
    n = _nfkc(str(name))
    gs = [float(x) for x in _GRAM_RE.findall(n)]
    small = [g for g in gs if g < 200]
    if small:
        return small[0]
    total = None
    rest = n
    kg = _TOTAL_KG_RE.search(n)
    if kg:
        total = float(kg.group(1)) * 1000
        rest = n[kg.end():]
    elif gs:
        total = gs[0]
        gm = _GRAM_RE.search(n)
        rest = n[gm.end():] if gm else n
    if not total:
        return None
    # 個数は総重量の表記より後ろから探す（例：「高野豆腐1/4カット 500g(120個以上)」の「4カット」を拾わない）
    m = _COUNT_REGISTERED_RE.search(rest)
    if m:
        cnt = float(m.group(1))
    else:
        m = _COUNT_RE.search(rest)
        if not m:
            return None
        lo = float(m.group(1))
        cnt = (lo + float(m.group(2))) / 2 if m.group(2) else lo
    return total / cnt if cnt else None


def _recipe_weight_g(sub):
    """1レシピ分の行（sub）から重量(g)を推定する（ユーザー指定アルゴリズム、混在パターン確認済み）。
    ・全行がg/ｇ単位（個数商材が無い＝おかず全体がg計量のレシピ）→ レシピ総量をそのまま採用
      （同一レシピ内で重複する定数のため1行分のみ。例：豚肉生姜焼き☆添えなし→70g）。
    ・個数単位（個/切/尾/枚等）の行が1つでもある場合（＝主菜が単体商材のレシピ、g行の付け合わせ野菜等が
      混在することもある）→ 個数行は「食材数量×商品名に含まれるグラム数」、g行は「食材数量(g)」をそのまま、
      それぞれ合算する（ユーザー確認済み：例 サクッとチキン アンチョビ野菜添え）。
    どの手がかりも無ければ None（重量不明として計算対象から除外）。"""
    # 【計量不要】吸油計算用などの行は、実際に食べる重量ではないので除く（担当者確認・2026/10）
    sub = sub[~sub['商品名'].astype(str).str.contains('計量不要|吸油計算', na=False)]
    piece_rows = sub[~sub['ユニット名'].astype(str).isin(WEIGHT_UNITS)]
    g_rows = sub[sub['ユニット名'].astype(str).isin(WEIGHT_GRAM_UNITS)]
    if not len(piece_rows):
        # 個数商材が無い＝全体がg計量のレシピ：レシピ総量を採用
        if len(g_rows):
            vals = pd.to_numeric(g_rows['レシピ総量'], errors='coerce').dropna()
            if len(vals):
                return float(vals.iloc[0])
        return None
    total = 0.0
    found = False
    for _, r in piece_rows.iterrows():
        per = _piece_weight_g(str(r['商品名']))
        if per is None:
            continue
        qty = pd.to_numeric(r.get('食材数量'), errors='coerce')
        if pd.isna(qty):
            continue
        total += float(qty) * per
        found = True
    for _, r in g_rows.iterrows():
        qty = pd.to_numeric(r.get('食材数量'), errors='coerce')
        if pd.isna(qty):
            continue
        total += float(qty)
        found = True
    return total if found else None


# No.18用：弁当サイズ別の「総重量の下限」と「容器重量」（ユーザー確認済み）。
#   ・min_total_g は容器込みの総重量の下限。判定は 食材重量 + 容器重量 >= min_total_g で行う。
#   ・フードカップ（仕切りカップ）の重量は考慮しない（ユーザー指定）。
#   ・Sサイズは容器重量のみ判明。総重量の下限が未確定のため、判定は行わない
#     （min_total_g に数値を入れれば、そのまま判定対象になる）。
BENTO_SIZE_SPEC = {
    'M': {'min_total_g': 212, 'container_g': 18.0},
    'S': {'min_total_g': None, 'container_g': 17.5},
}
BENTO_SIZE = 'M'   # 実データがどのサイズのものかを指定する

# 「備品」レシピの中に入っているが、実際には食べる食材（ユーザー確認済み・重量に加算する）。
# 値は1個あたりのグラム数。None は「食材数量がそのままg」の意味。
# 容器・蓋・フードカップ等の非食材は、ここに載っていないので加算されない。
BIHIN_FOOD_ITEMS = {
    '厚焼玉子': 15.0,   # 「450g 30カット」＝1切あたり15g
    'つぼ漬': None,     # g単位で登録されているため数量をそのまま使う
}


def _bihin_food_g(sub_all):
    """1食分の全行（備品レシピを含む）から、備品レシピ内の『食べる食材』の重量(g)を返す。
    戻り値: (合計g, 内訳の文字列リスト)"""
    b = sub_all[sub_all['レシピ名'].astype(str).str.contains('備品', na=False)]
    total, detail, seen = 0.0, [], set()
    for _, r in b.iterrows():
        name = _nfkc(str(r['商品名']))
        qty = pd.to_numeric(r.get('食材数量'), errors='coerce')
        if pd.isna(qty) or float(qty) <= 0:
            continue
        for kw, per in BIHIN_FOOD_ITEMS.items():
            if kw not in name:
                continue
            if kw in seen:
                break
            seen.add(kw)
            w = float(qty) * per if per is not None else float(qty)
            total += w
            detail.append(f'{kw}{w:.0f}g')
            break
    return total, detail


def check_rule18(data, size=None):
    """No.18: 1食あたりの重量下限。
    下限（Mサイズ=212g）は容器重量を含んだ総重量なので、
        総重量 = 食材重量（_recipe_weight_g の合計）
                 + 備品レシピ内の食材（厚焼玉子・つぼ漬け等：BIHIN_FOOD_ITEMS）
                 + 容器重量（M=18.0g）
    として比較する（ユーザー確認済み）。フードカップの重量は考慮しない。
    レシピごとに _recipe_weight_g() で重量を推定し、1食（昼/夜別）の合計を使う。
    サイズ別の値は BENTO_SIZE_SPEC を参照。下限が未設定のサイズ（現状S）は判定しない。
    平日（祝日扱いを除く）の昼は総重量のチェックなし（担当者判断・2026/11）。夜と土日祝の昼は判定する。
    増量候補は副菜1/副菜2/サラダで、かつ固形（一番上の行のユニット名が個/切）でない料理に限る。"""
    if not data.day_csv:
        return pd.DataFrame()
    size = size or BENTO_SIZE
    spec = BENTO_SIZE_SPEC.get(size, {})
    min_total_g = spec.get('min_total_g')
    container_g = spec.get('container_g', 0.0)
    if min_total_g is None:
        data.warnings.append(
            f'{size}サイズは総重量の下限が未設定のため、No.18（1食の重量下限）を'
            'スキップしました（BENTO_SIZE_SPECに下限値を設定すると判定できます）')
        return pd.DataFrame()
    viol = []
    dr = data.date_range
    for d in dr:
        for slot in ('昼', '夜'):
            # 平日昼は総重量のチェックなし（担当者判断・2026/11）。夜・土日祝（祝日扱い含む）の昼は判定する
            if _is_wd_lunch(d, slot):
                continue
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub_all = df[df['md'] == (d.month, d.day)]
            sub_day = sub_all[~sub_all['レシピ名'].astype(str).str.contains('備品', na=False)]
            if not len(sub_day):
                continue
            food = 0.0
            unknown = []
            weights = []
            for recipe, grp in sub_day.groupby('レシピ名', sort=False):
                w = _recipe_weight_g(grp)
                if w is None:
                    unknown.append(str(recipe))
                    continue
                food += w
                # 増量候補はメイン/サブ（唐揚げ・ハンバーグ等の固形メニュー）を避け、
                # 副菜1/副菜2/サラダの枠で使われた実績があるレシピに限定する
                # （ユーザー指定：重量調整はメイン/サブの差し替えではなく副菜・サラダ側で行いたい）。
                pos = _pos_on(data, d, slot, recipe)
                # 固形（一番上の行のユニット名が「個」「切」）の料理は増量しにくいため候補にしない
                # （担当者判断・2026/10：固形のため、それ以外のメニューで増量する）
                is_solid = _is_solid_unit(grp['ユニット名'].iloc[0])
                if pos in ('副菜1', '副菜2', 'サラダ') and not is_solid:
                    weights.append((w, str(recipe)))
            # 備品レシピ内の食材（厚焼玉子・つぼ漬け等）も1食の重量に含める（ユーザー確認済み）
            bihin_g, bihin_detail = _bihin_food_g(sub_all)
            food += bihin_g
            if unknown:
                # 重量不明レシピがあれば合計は過小評価の可能性が高いため、参考情報として理由に残す
                unknown_note = f'（重量不明レシピ{len(unknown)}件を除く: ' + '/'.join(u[:10] for u in unknown[:3]) + '）'
            else:
                unknown_note = ''
            bihin_note = f'＋備品内の食材{bihin_g:.0f}g（{"・".join(bihin_detail)}）' if bihin_g else ''
            total = food + container_g
            if total < min_total_g:
                short = min_total_g - total
                if weights:
                    w_min, r_min = min(weights)
                    sug = f'最も軽い「{r_min[:18]}」（約{w_min:.0f}g）を中心に、計{short:.0f}g分を増量'
                else:
                    sug = f'副菜等で計{short:.0f}g分を増量'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 18,
                    'ルール': f'1食の重量が下限（{size}={min_total_g}g）未達',
                    '該当箇所': f'[{slot}] 総重量約{total:.0f}g',
                    '理由': f'下限{min_total_g}g（容器{container_g:g}g込み）に対し約{total:.0f}g'
                            f'＝料理{food - bihin_g:.0f}g{bihin_note}＋容器{container_g:g}g{unknown_note}'
                            '※フードカップの重量は含まず',
                    '修正提案': sug, '重要度': '中',
                })
    return pd.DataFrame(viol)


def check_rule19(data):
    """No.19: 1食につき同じ調味料のみでの味付けはしない。
    調味料.csv（商品ID基準・No.8と同じマスタ）でその食事（昼/夜別）内に登場する調味料商品IDを集計し、
    使用されている調味料が実質1種類だけ（＝全レシピが同じ調味料でしか味付けされていない）の場合にNGとする。
    調味料が全く使われていない食事（0種類）は対象外（別問題のため）。"""
    if not data.seasoning_ids or not data.day_csv:
        return pd.DataFrame()
    viol = []
    dr = data.date_range
    for d in dr:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub_day = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub_day):
                continue
            ids_num = pd.to_numeric(sub_day['商品ID'], errors='coerce')
            season_rows = sub_day[ids_num.isin(data.seasoning_ids)]
            if not len(season_rows):
                continue
            uniq = season_rows[['商品ID', '商品名']].drop_duplicates(subset='商品ID')
            if len(uniq) == 1:
                name = str(uniq['商品名'].iloc[0])
                used_id = int(uniq['商品ID'].iloc[0])
                # 代替え案はレシピ名で出す：その調味料を使わず、別の調味料で味付けしているメニュー
                today_recipes = set(sub_day['レシピ名'].astype(str))

                def _other_seasoning(n, _uid=used_id):
                    pids = _recipe_product_ids(data).get(n, set())
                    seas = pids & data.seasoning_ids
                    return bool(seas) and _uid not in seas
                cand = _recipe_replacement(data, d, ok=_other_seasoning, exclude=today_recipes)
                suggestion = f'一部を「{cand[:26]}」等、別の調味料で味付けしたメニューに差し替え' if cand \
                    else '一部の料理を別の調味料で味付けしたメニューに差し替え'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 19,
                    'ルール': '1食につき同じ調味料のみでの味付け',
                    '該当箇所': f'[{slot}] {name[:24]}',
                    '理由': f'食事内で使われている調味料が「{name[:20]}」のみ（{len(season_rows)}レシピ行で使用）',
                    '修正提案': suggestion, '重要度': '中',
                })
    return pd.DataFrame(viol)


def is_dashi(name):
    """商品名に「だし/出汁」を含むか（NFKC正規化して判定）。
    実データ上、該当する調味料商品は「☆☆やどかり弁当　和風だし　10kg」（商品ID 1001499）の1種類のみ。"""
    n = _nfkc(name)
    return 'だし' in n or '出汁' in n


# レシピ名に含まれていれば「だしで味付けしたメニュー」とみなす名前（商品名にだしが無くても可）。
# 担当者判断（2026/10）：卯の花煮はだしで味付けしたメニューに入れてよい。
DASHI_RECIPE_NAME_KW = ('卯の花煮',)


def is_dashi_recipe_name(recipe_name):
    n = _nfkc(recipe_name)
    return any(k in n for k in DASHI_RECIPE_NAME_KW)


def check_rule20(data):
    """No.20: 1食につきだしの味付けを1品以上。
    調味料マスタ・実データ上「だし」を含む調味料は「☆☆やどかり弁当　和風だし」のみ確認できたため、
    商品名に「だし/出汁」を含む商材が食事（昼/夜別）内に1品も無ければNGとする
    （ただしレシピ名に「卯の花煮」を含むメニューも、だしで味付けしたメニューとして数える。
    DASHI_RECIPE_NAME_KW・担当者判断2026/10。代替案の候補にも使う）（キーワード判定・マスタに専用フラグ列は無い）。
    No.11/No.17と同様、特定の1品を置き換えるルールではなく『いずれか1品をだし味に差し替え』
    のため、代替案は副菜1/副菜2/サラダの枠に限定する（ユーザー指定）。"""
    if not data.day_csv:
        return pd.DataFrame()
    viol = []
    dr = data.date_range
    for d in dr:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub_day = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub_day):
                continue
            has_dashi = (sub_day['商品名'].astype(str).apply(is_dashi).any()
                         or sub_day['レシピ名'].astype(str).apply(is_dashi_recipe_name).any())
            if not has_dashi:
                # 代替え案はレシピ名で出す：だしで味付けしているメニュー
                today_recipes = set(sub_day['レシピ名'].astype(str))
                cand = _recipe_replacement(
                    data, d,
                    ok=lambda n: (is_dashi_recipe_name(n)
                                  or any(is_dashi(p) for p in _recipe_products(data).get(n, ()))),
                    exclude=today_recipes, position=('副菜1', '副菜2', 'サラダ'))
                sug = f'いずれかを「{cand[:26]}」等、だしで味付けしたメニューに差し替え' if cand \
                    else 'いずれかの料理をだし（和風だし）で味付けしたメニューに差し替え'
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 20,
                    'ルール': '1食につきだしの味付けが0品',
                    '該当箇所': f'[{slot}]', '理由': '商品名に「だし/出汁」を含む商材が0品',
                    '修正提案': sug, '重要度': '中',
                })
    return pd.DataFrame(viol)


# No.21で昼だけ免除する商品ID（1000697=☆☆うま辛醤タレ（コチジャン）200g。昼はレシピのコメントどおり
# 調味ダレの量で調整するため、エラー対象外。夜は従来どおり判定する）
NG_EXEMPT_LUNCH_PRODUCT_IDS = {1000697}
# 平日昼だけ使用可の商品ID（3001801=カットヤングコーン 500g。使用不可商材から外れ、使用ルールは
# 平日昼=可／平日夜=不可／土日祝終日=不可。担当者判断・2026/10）。枠（メイン〜サラダ・贅沢）は問わない。
# 禁止食材マスタのシートには残したまま、ここで曜日・昼夜条件を判定する。
NG_EXEMPT_WEEKDAY_LUNCH_MAIN_IDS = {3001801}


def check_rule21(data):
    """No.21: 禁止食材・調味料の使用禁止。
    食材データ.xlsx「禁止食材・調味料該当」シート（商品ID基準・ユーザー指定）を優先して判定する。
    day_csv/ng_product_idsが無い場合のみ、従来のキーワード判定(NG_WORDS)にフォールバックする。
    ただし昼は、コチジャン（商品ID 1000697）と、食材行に「調味ダレ」メモ（コメント.1列）が付いた商品
    （麻婆豆腐の素など）を、調味ダレの量で調整する運用のため対象外にする。夜は従来どおり判定する。
    さらにヤングコーン（商品ID 3001801）は平日（月〜金・祝日扱いを除く）の昼のみ使用可（全枠）。
    平日夜・土日祝（終日）は従来どおり違反として判定する。"""
    if data.day_csv and data.ng_product_ids:
        viol = []
        dr = data.date_range
        for d in dr:
            for slot in ('昼', '夜'):
                df = data.day_csv.get((d.month, slot))
                if df is None:
                    continue
                sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
                if not len(sub):
                    continue
                ids_num = pd.to_numeric(sub['商品ID'], errors='coerce')
                ng_mask = ids_num.isin(data.ng_product_ids)
                if slot == '昼':
                    # 昼のコチジャン（うま辛醤タレ）はタレ量で調整する運用で確定（担当者判断・2026/10）
                    ng_mask &= ~ids_num.isin(NG_EXEMPT_LUNCH_PRODUCT_IDS)
                    # 昼の「調味ダレ」メモ付き商品（コチジャン・麻婆豆腐の素など）は、レシピのコメントどおり
                    # タレ量で調整する運用のため対象外（担当者判断・2026/10）。夜は従来どおり判定する。
                    if 'コメント.1' in sub.columns:
                        ng_mask &= ~sub['コメント.1'].astype(str).str.contains('調味ダレ', na=False)
                hit = sub[ng_mask]
                if slot == '昼' and _is_workday(d) and len(hit):
                    # ヤングコーンは使用不可商材から外れ、平日昼のみ使用可（全枠）。平日夜・土日祝は不可のまま
                    # （担当者判断・2026/10）
                    hit = hit[~pd.to_numeric(hit['商品ID'], errors='coerce').isin(NG_EXEMPT_WEEKDAY_LUNCH_MAIN_IDS)]
                for recipe, grp in hit.groupby('レシピ名', sort=False):
                    prods = list(dict.fromkeys(grp['商品名'].astype(str).tolist()))[:3]
                    # 差し替え候補が、同じ食事（昼/夜）の他のレシピと食材被り・大豆豆腐系重複という
                    # 新しい違反を作ってしまわないよう、他レシピの集合を渡す（ユーザー報告・2026/10）
                    others = raw_dish_names_slot(data, d, slot) - {str(recipe)}
                    viol.append({
                        '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 21,
                        'ルール': '禁止食材・調味料の使用（禁止食材マスタ照合）',
                        '該当箇所': f'[{slot}] {str(recipe)[:22]} → {"/".join(prods)[:30]}',
                        '理由': '「禁止食材・調味料該当」シート登録商品を使用',
                        '修正提案': _ng_replacement(data, prods[0] if prods else None, d,
                                                    recipe_name=str(recipe),
                                                    position=_pos_on(data, d, slot, recipe),
                                                    avoid_with=others, meal=(slot, str(recipe))),
                        '重要度': '高',
                    })
        return pd.DataFrame(viol)
    # フォールバック：禁止食材マスタが無い場合は従来のキーワード判定
    pattern = '|'.join(NG_WORDS)
    viol = []
    md2date = {(ts.month, ts.day): ts for ts in (data.date_range if data.date_range is not None else [])}
    base_year = data.date_range[0].year if data.date_range is not None and len(data.date_range) else 2025
    for month in data.months:
        for label, shoku in [('昼', data.shoku.get(month)), ('夜', data.shoku_night.get(month))]:
            if shoku is None:
                continue
            hit = shoku[shoku['商品名'].astype(str).str.contains(pattern, na=False) |
                        shoku['レシピ名'].astype(str).str.contains(pattern, na=False)].copy()
            for (md, recipe), grp in hit.groupby(['md', 'レシピ名'], sort=False):
                if pd.isna(md):
                    continue
                m, d = md
                matched_words = set()
                matched_prods = []
                for _, r in grp.iterrows():
                    for w in NG_WORDS:
                        if w in str(r['商品名']) or w in str(recipe):
                            matched_words.add(w)
                            if w in str(r['商品名']):
                                matched_prods.append(str(r['商品名']))
                matched_prods = list(dict.fromkeys(matched_prods))[:3]
                # 違反日を実日付に解決してから代替え案を出す（履歴の「直近使用日」比較に必要）
                vdate = md2date.get((m, d))
                if vdate is None:
                    try:
                        vdate = pd.Timestamp(year=base_year, month=int(m), day=int(d))
                    except ValueError:
                        vdate = None
                others = (raw_dish_names_slot(data, vdate, label) - {str(recipe)}) if vdate is not None else set()
                sug = _ng_replacement(data, matched_prods[0] if matched_prods else None, vdate,
                                       recipe_name=str(recipe), ng_words=matched_words,
                                       position=_pos_on(data, vdate, label, recipe),
                                       avoid_with=others, meal=(label, str(recipe))) \
                    if vdate is not None else '代替食材/調味料に変更'
                viol.append({
                    '日付': f'{m}/{d}', '曜日': label, 'No': 21, 'ルール': '禁止食材・調味料の使用（キーワード判定・参考）',
                    '該当箇所': f'{str(recipe)[:22]}' + (f' → {"/".join(matched_prods)[:30]}' if matched_prods else ''),
                    '理由': f'禁止ワード「{"/".join(sorted(matched_words))}」に該当',
                    '修正提案': sug, '重要度': '高',
                })
    return pd.DataFrame(viol)


def check_rule22(data):
    """No.22: 魚メニューは3日に1回（昼夕併せて）"""
    return _max_gap_check(data, is_fish, 3, 22, '魚メニューの間隔が3日を超過')


def check_rule23(data):
    """No.23: 食べにくさチェックリスト該当（参考実装）"""
    dr = data.date_range
    viol = []
    seen = set()
    for d in dr:
        names = raw_dish_names(data, d)
        for n in names:
            for kw, reason in EAT_NG.items():
                if kw == 'イカ':
                    hit = bool(re.search(r'(?<!ス)イカ', n))
                else:
                    hit = kw in n
                if hit:
                    key = (d.strftime('%-m/%-d'), n, kw)
                    if key in seen:
                        continue
                    seen.add(key)
                    safe_hist = _filtered_dish_hist(
                        data, lambda nm: not any(k in nm for k in EAT_NG))
                    cand = _pick_least_recent(safe_hist.keys(), safe_hist, d, spread=data.suggested, data=data)
                    sug = f'「{cand[:20]}」等、食べにくさ該当の無いメニューに差し替え（最終判断は商品開発部）' \
                        if cand else '商品開発部のたべやすさ基準で再確認'
                    viol.append({
                        '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 23,
                        'ルール': '食べにくさチェックリスト該当（要確認）',
                        '該当箇所': f'{n[:20]}（{kw}）', '理由': f'NG例「{kw}」に該当＝{reason}',
                        '修正提案': sug, '重要度': '低（参考実装・人による最終判断が必要）',
                    })
    return pd.DataFrame(viol)


def check_rule25(data):
    """No.25: かぼちゃは週1回以上使う。
    以前は「同一曜日は4週間空ける」も判定していたが、担当者判断（2026/10：かぼちゃ商材が多いため
    中2日で使用可能・間隔は野菜ルールを参照）により廃止した。使用間隔はNo.30（かぼちゃ2日）で見る。"""
    dr = data.date_range
    kabocha_dates = []
    for d in dr:
        names = raw_dish_names(data, d)
        hit = [n for n in names if 'かぼちゃ' in n]
        if hit:
            kabocha_dates.append((d, hit[0]))
    kabocha_hist = _filtered_dish_hist(data, lambda n: 'かぼちゃ' in n)
    viol = []
    for i in range(1, len(kabocha_dates)):
        d0, _ = kabocha_dates[i - 1]
        d1, n1 = kabocha_dates[i]
        gap = (d1 - d0).days
        if gap > 7:
            cand = _pick_least_recent(kabocha_hist.keys(), kabocha_hist, d1, spread=data.suggested)
            suggestion = f'間の週に「{cand[:18]}」等を追加' if cand else '間の週にかぼちゃメニューを追加'
            viol.append({
                '日付': d1.strftime('%-m/%-d'), '曜日': WD_JP[d1.weekday()], 'No': 25,
                'ルール': 'かぼちゃの使用間隔が週1回を下回る',
                '該当箇所': f'前回{d0.strftime("%-m/%-d")} → 今回{d1.strftime("%-m/%-d")}:{n1[:16]}',
                '理由': f'{gap}日間かぼちゃなし', '修正提案': suggestion, '重要度': '中',
            })
    return pd.DataFrame(viol)


def check_rule26(data):
    """No.26: かにのふわふわは5日以上空けて使用"""
    return _min_gap_check(data, lambda n: 'かに' in n and 'ふわふわ' in n, 5, 26,
                           'かにのふわふわが5日以内に再使用', severity='低')


def _veg_rows_slot(data, date, slot):
    """指定日・指定時間帯（昼/夜）の食材行（商品ID/商品名/レシピ名）を返す（No.30専用）"""
    month = date.month
    shoku = data.shoku.get(month) if slot == '昼' else data.shoku_night.get(month)
    if shoku is None:
        return pd.DataFrame(columns=['商品ID', '商品名', 'レシピ名'])
    md = (date.month, date.day)
    sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
    sub = sub[sub['食材数量'].fillna(0) != 0]
    return sub[['商品ID', '商品名', 'レシピ名']]


def _menu_display_name(recipe_name):
    """レシピ名から、お客様に見えるメニュー名部分を返す。☆・※以降の社内用の注記（例：「黒酢の酢鶏☆れんこん」
    の「☆れんこん」、「…☆高齢者」）は除く。ただし枠タイトル（お楽しみの1品・本日の魚料理など）で始まる
    名前は、☆以降が実際の料理名のためそのまま返す。"""
    n = str(recipe_name)
    if any(n.startswith(t) for t in FRAME_TITLES):
        return n
    return re.split(r'[☆※]', n, maxsplit=1)[0]


def check_rule30(data):
    """No.30: 野菜使用の間隔（FDメニュールール（野菜）シート基準）。
    https://docs.google.com/spreadsheets/d/1w6ck7gAUbJIOOlDODM58QKj6nkBc2WSX5T0_Cpv7QBY (gid=1671677088)
    の内容をVEG_TIER_MASTERに反映し、商品ID単位で判定する（ユーザー確認済み）。
    ・メニュー名（レシピ名）にその食材名が明記されている場合は、必要日数を通常の2倍（doubled_days）にする。
    ・same_day_exempt=Trueの芋類/かぼちゃは、同日の昼→夜連続使用は例外的にOK（シート注記）。
    ・修正提案：違反の後ろ側が平日昼で前側が平日昼でない場合は、平日昼を変えず前側（平日夜/土日）を
      差し替える提案にする（担当者判断・2026/10）。"""
    dr = data.date_range
    viol = []
    for _ent in VEG_TIER_MASTER:
        match_type, key, name_kw, base_days, doubled_days, same_day_exempt, label = _ent[:7]
        cond = _ent[7] if len(_ent) > 7 else None   # None / 'named'(メニュー名記載) / 'sozoe'(添え)
        name_kws = name_kw if isinstance(name_kw, tuple) else (name_kw,)
        occurrences = []  # (slot_datetime, date, slot, is_named, matched_product_name, recipe_name)
        for d in dr:
            for slot in ('昼', '夜'):
                rows = _veg_rows_slot(data, d, slot)
                if not len(rows):
                    continue
                if match_type == 'id':
                    hit = rows[pd.to_numeric(rows['商品ID'], errors='coerce').isin(_pid_set(key))]
                elif match_type == 'veg':
                    # シート由来：商品IDの一致、または商品名に同じ野菜名（里芋＝さといも等の表記ゆれ込み）が入る
                    _canon, _ids = key
                    _idset = set(_ids)
                    hit = rows[pd.to_numeric(rows['商品ID'], errors='coerce').isin(_idset) |
                               rows['商品名'].astype(str).apply(lambda x: bool(set(_canon) & _name_veg_set(x)))]
                else:
                    # 商品名（実際の食材）のみで判定する。レシピ名も含めると、同じレシピ内の
                    # 無関係な食材（例：かぼちゃ系メニューに入っているさつまいも等）まで
                    # 誤って対象商材として拾ってしまうため。
                    keys = key if isinstance(key, tuple) else (key,)
                    hit = rows[rows['商品名'].astype(str).apply(
                        lambda x, _k=keys: any(k in _nfkc(x) for k in _k))]
                if not len(hit):
                    continue
                # 「メニュー名に食材名が記載されている」判定は、☆・※以降の社内用の注記（例：黒酢の酢鶏☆れんこん）を
                # 除いた表示用のメニュー名で見る（担当者判断・2026/10）。枠タイトル（お楽しみの1品☆…等）は
                # ☆以降が実際の料理名のため、そのまま全体で見る。
                if cond == 'sozoe':
                    is_named = hit['レシピ名'].astype(str).apply(lambda rn: _veg_is_sozoe(rn, name_kws)).any()
                else:
                    is_named = hit['レシピ名'].astype(str).apply(
                        lambda rn: any(k in _menu_display_name(rn) for k in name_kws)
                        or bool(set(name_kws) & _name_veg_set(_menu_display_name(rn)))).any()
                slot_dt = pd.Timestamp(d) + pd.Timedelta(days=(0 if slot == '昼' else 0.5))
                occurrences.append((slot_dt, d, slot, is_named, str(hit['商品名'].iloc[0]),
                                    str(hit['レシピ名'].iloc[0])))
        for i in range(1, len(occurrences)):
            dt0, d0, slot0, named0, n0, r0 = occurrences[i - 1]
            dt1, d1, slot1, named1, n1, r1 = occurrences[i]
            gap = (dt1 - dt0) / pd.Timedelta(days=1)
            if same_day_exempt and abs(gap - 0.5) < 1e-9:
                continue
            # 担当者判断（2026/11）：間隔が倍になるのは、前回・今回の『どちらもメニュー名に記載』のとき。
            # どちらか一方だけの記載では適用しない（基本の日数でよい）。
            # 添え（cond='sozoe'）は、前回・今回のどちらかが添えなら延長。メニュー名記載は、どちらもそうなら延長
            named_both = bool(named0 or named1) if cond == 'sozoe' else bool(named0 and named1)
            required = doubled_days if named_both else base_days
            if gap < required:
                # 代替え案はレシピ名で出す：当該野菜を使わず、間隔制約の緩い野菜を使うメニュー
                flex = set(VEG_FREE_IDS)

                def _flex_recipe(n, _pid=(_pid_set(key) if match_type == 'id' else None), _kws=name_kws):
                    if _pid is not None:
                        if _pid & _recipe_product_ids(data).get(n, set()):
                            return False
                    elif any(_recipe_has(data, n, k) for k in _kws):
                        return False
                    return bool(_recipe_product_ids(data).get(n, set()) & flex)
                # 担当者判断（2026/10）：平日昼のメニューは変えず、平日夜か土日の方を差し替える。
                # 違反の2回のうち後ろが平日昼で、前が平日昼でない場合は、前（平日夜/土日）を差し替え対象にする。
                side30 = _pick_change_target((d0, slot0, _pos_on(data, d0, slot0, r0)),
                                             (d1, slot1, _pos_on(data, d1, slot1, r1)))
                if side30 is None:
                    sug = _both_fixed_text((d0, slot0, r0), (d1, slot1, r1))
                elif side30 == 'prev':
                    cand = _recipe_replacement(
                        data, pd.Timestamp(d0), ok=_flex_recipe, exclude={r0},
                        position=_pos_on(data, d0, slot0, r0),
                        avoid_with=raw_dish_names_slot(data, d0, slot0) - {r0},
                        meal=(slot0, r0))
                    tgt = f'{d0.strftime("%-m/%-d")}({WD_JP[d0.weekday()]}){slot0}'
                    sug = (f'{tgt}の「{r0[:16]}」を「{cand[:26]}」等、間隔制約の緩い野菜を使うメニューに差し替え'
                           '（平日昼は変更しない）') if cand \
                        else f'{tgt}の使用日をずらす（平日昼は変更しない）'
                else:
                    cand = _recipe_replacement(
                        data, pd.Timestamp(d1), ok=_flex_recipe, exclude={r1},
                        position=_pos_on(data, d1, slot1, r1),
                        avoid_with=raw_dish_names_slot(data, d1, slot1) - {r1},
                        meal=(slot1, r1))
                    sug = f'「{r1[:16]}」を「{cand[:26]}」等、間隔制約の緩い野菜を使うメニューに差し替え' if cand \
                        else '使用日をずらす'
                viol.append({
                    '日付': d1.strftime('%-m/%-d'), '曜日': f'{slot1}/{WD_JP[d1.weekday()]}', 'No': 30,
                    'ルール': f'野菜(FDメニュールール)の使用間隔違反：{label}',
                    '該当箇所': f'{n1[:24]}（前回{d0.strftime("%-m/%-d")}{slot0}）',
                    # 「メニュー名記載のため延長」は、実際に必要日数が伸びた階層でのみ注記する
                    '理由': f'{gap:g}日しか空いていない（要{required:g}日以上'
                            f'{("・前回か今回が添えのため延長適用" if cond == "sozoe" else "・前回・今回ともメニュー名記載のため延長適用") if named_both and doubled_days != base_days else ""}）',
                    '修正提案': sug, '重要度': '低（参考実装）',
                })
    return pd.DataFrame(viol)


def _note_frame_missing(data, month, what):
    """その月の商品枠シートが無い／読めなかったため、商品枠に基づく判定をスキップしたことを記録する（1月1回だけ）。"""
    seen = getattr(data, '_frame_missing_seen', None)
    if seen is None:
        seen = data._frame_missing_seen = set()
    if (month, what) in seen:
        return
    seen.add((month, what))
    by = getattr(data, 'base_year', None)
    tab = f'「{by % 100}年{month}月商品枠」' if by else f'「{month}月商品枠」'
    data.master_checks.append(('警告', f'{month}月の商品枠シート（タブ{tab}）が読み込めなかったため、'
                                       f'{what}を判定しませんでした'))


def check_rule27(data):
    """No.27: FD専用商材（魚弁当のみ、確定5商材）は平日に入れる（参考実装）＋
    「FDメニュールール」シート（★マーク商品の備考「平日夜に◯回は入れる」・ユーザー確認済みスコープ）に
    基づく、月内の平日夜 最低使用回数チェック（FD_WEEKDAY_NIGHT_QUOTA）。"""
    dr = data.date_range
    viol = []
    for d in dr:
        names = raw_dish_names(data, d)
        for n in names:
            for kw in FISH_FD_ONLY:
                if kw in n:
                    wd = d.weekday()
                    if not _is_workday(d):
                        nxt = _next_weekday(d)
                        sug = f'{nxt.strftime("%-m/%-d")}({WD_JP[nxt.weekday()]})等の平日枠に振り替える' \
                            if nxt is not None else '平日の枠に振り替える'
                        viol.append({
                            '日付': d.strftime('%-m/%-d'), '曜日': _day_kind_label(d), 'No': 27,
                            'ルール': 'FD専用商材（魚弁当）は平日に入れる',
                            '該当箇所': n[:30],
                            '理由': f'FD専用魚商材「{kw}」が休日（{_day_kind_label(d)}）に使用されている',
                            '修正提案': sug, '重要度': '中（参考実装・魚弁当のみ）',
                        })
    # ★マーク商品の「平日夜に◯回は入れる」月内最低回数チェック（月単位の集計）。
    # 夜の食材データが無い月は、使用回数が常に0となり全★商材が誤検出になるためスキップする。
    # 昼・夜どちらも対象（ユーザー確認済み・2026/10：平日/土日祝、昼/夜を問わず月内の使用を
    # すべて数える。同じ日に昼と夜の両方で使えば2回と数える）。
    # 昼夜どちらのデータも無い月は使用回数が常に0となり誤検出になるためスキップする。
    # 片方だけ無い月は、ある方だけで数えるため判定はするが、その旨を注記する。
    quota_months = []
    for mth in data.months:
        sl = data.shoku.get(mth)
        sn = data.shoku_night.get(mth)
        has_l = sl is not None and len(sl) > 0
        has_n = sn is not None and len(sn) > 0
        if not has_l and not has_n:
            data.warnings.append(
                f'{mth}月：昼夜どちらの食材データも無いため、No.27の★商材クオータ判定をスキップしました')
            continue
        quota_months.append(mth)
        if has_l != has_n:
            data.warnings.append(
                f'{mth}月：{"夜" if has_l else "昼"}の食材データが無いため、No.27の★商材クオータは'
                f'{"昼" if has_l else "夜"}のみの使用回数で判定しています（不足分は誤検出の可能性があります）')
    for month in quota_months:
        fr = product_frame_for_month(data, month)
        if fr is None:
            _note_frame_missing(data, month, 'No.27（★商材の月内回数）')
            continue
        # シートの商品のうち、★があり備考に「平日夜に◯回は入れる」とあるものだけが対象。
        # 「ここからは◯月商品枠外」より下の行は判定しない。
        entries = [(e['pids'], e['name'], e['weekday_night_min'], e['cat']) for e in fr
                   if e['weekday_night_min'] and e['pids'] and not e['out_of_frame']]
        entries += list(FD_QUOTA_EXTRA)
        for pid, kw, min_count, waku in entries:
            used_set = set()
            skipped_set = set()   # 平日だけ数える商材で、数えなかった土日祝の使用
            wk_only = pid is not None and bool(_pid_set(pid) & set(FD_QUOTA_WEEKDAY_ONLY_IDS))
            for d in dr:
                if d.month != month:
                    continue
                md = (d.month, d.day)
                for slot_label, shoku in (('昼', data.shoku.get(month)), ('夜', data.shoku_night.get(month))):
                    if shoku is None:
                        continue
                    sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
                    if not len(sub):
                        continue
                    if pid is not None:
                        hit = pd.to_numeric(sub['商品ID'], errors='coerce').isin(_pid_set(pid)).any()
                    else:
                        hit = sub['商品名'].astype(str).str.contains(kw, na=False).any() or \
                            sub['レシピ名'].astype(str).str.contains(kw, na=False).any()
                    if hit:
                        # 同じ日の昼と夜は別々に1回ずつ数える（(日付, 昼夜)を1回分とする）
                        if wk_only and not _is_workday(d):
                            skipped_set.add((d, slot_label))
                        else:
                            used_set.add((d, slot_label))
            used = sorted(used_set, key=lambda x: (x[0], x[1] != '昼'))
            cnt = len(used)
            if cnt < min_count:
                used_txt = '／'.join(f'{u.strftime("%-m/%-d")}({WD_JP[u.weekday()]}){sl}' for u, sl in used) or 'なし'
                if wk_only:
                    skipped = sorted(skipped_set, key=lambda x: (x[0], x[1] != '昼'))
                    sk_txt = '／'.join(f'{u.strftime("%-m/%-d")}({WD_JP[u.weekday()]}){sl}' for u, sl in skipped)
                    viol.append({
                        '日付': f'{month}月(月次)', '曜日': '昼夜', 'No': 27,
                        'ルール': f'★商材の月内使用回数クオータ未達（平日のみ数える）：{waku}「{kw}」',
                        '該当箇所': f'{month}月 全体（平日の昼・夜だけ対象。平日の使用: {used_txt}）'
                                    + (f'／数えない土日祝の使用: {sk_txt}' if sk_txt else ''),
                        '理由': f'平日の使用が{cnt}回のみ（平日に月{min_count}回以上必要。昼と夜は別々に数え、土日祝は数えない）'
                                '※日単位ではなく月単位の集計',
                        '修正提案': (f'{sk_txt}の「{kw}」を平日に移動する、または' if sk_txt else '')
                                    + f'平日の昼または夜に「{kw}」をあと{min_count - cnt}回追加する',
                        '重要度': '中（FDメニュールール準拠）',
                    })
                    continue
                viol.append({
                    '日付': f'{month}月(月次)', '曜日': '昼夜', 'No': 27,
                    'ルール': f'★商材の月内使用回数クオータ未達：{waku}「{kw}」',
                    '該当箇所': f'{month}月 全体（平日・土日祝、昼・夜すべて対象。使用: {used_txt}）',
                    '理由': f'月内の使用が{cnt}回のみ（月{min_count}回以上必要。昼と夜は別々に数える）※日単位ではなく月単位の集計',
                    '修正提案': f'月内のいずれかの昼または夜の枠に「{kw}」をあと{min_count - cnt}回追加する', '重要度': '中（FDメニュールール準拠）',
                })
    return pd.DataFrame(viol)


# 本日の魚料理：月内の夜の使用を『平日換算』で数え、FISH_DAY_UNITS_MIN 以上あればOK（担当者回答・2026/11）。
# 平日の夜1回＝1、土日祝の夜は2回で1（平日1回分＝土日祝2回）。
# 例：平日2回／平日1回＋土日祝2回／土日祝4回 はOK。平日1回＋土日祝1回（1.5）や平日1回のみは不足。
FISH_DAY_UNITS_MIN = 2
FISH_DAY_WEEKEND_PER_UNIT = 2   # 土日祝の夜が何回で平日1回分か（祝日扱いは_is_holiday_like参照）


def check_rule28(data):
    """No.28: 本日の魚料理は夜に採用する。月内の夜の使用を『平日換算』で数え、2回以上あればOK。
    平日の夜1回＝1、土日祝の夜2回＝1（平日1回分＝土日祝2回。担当者回答・2026/11）。
    例：平日2回／平日1回＋土日祝2回／土日祝4回 はOK。平日1回のみ、平日1回＋土日祝1回は不足。
    （以前は「平日1回以上かつ土日祝2回以上」だった。2月は平日2回・土日祝0回で誤って指摘されたため変更）
    ・夜だけを数える（昼の使用は回数に数えず、従来どおり「昼に使用（要:夜）」と判定する）。
    ・同じ日に複数あっても1回と数える。"""
    viol = []
    fish_rows = [(d, wd, slot, pos, name) for (d, wd, slot, pos, name) in data.rows
                 if '本日の魚料理' in name]
    for (d, wd, slot, pos, name) in fish_rows:
        if slot != '夜':
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': wd, 'No': 28,
                'ルール': '本日の魚料理は夜に採用する',
                '該当箇所': name[:30],
                '理由': f'{slot}に使用（要:夜）',
                '修正提案': '同日の夜枠に移す', '重要度': '中',
            })
    months = sorted({d.month for (d, wd, slot, pos, name) in data.rows})
    for month in months:
        night_days = {d for (d, wd, slot, pos, name) in fish_rows if d.month == month and slot == '夜'}
        used_days = {d for (d, wd, slot, pos, name) in fish_rows if d.month == month}
        wk_cnt = sum(1 for d in night_days if _is_workday(d))
        we_cnt = sum(1 for d in night_days if not _is_workday(d))
        units = wk_cnt + we_cnt / FISH_DAY_WEEKEND_PER_UNIT
        if units >= FISH_DAY_UNITS_MIN:
            continue
        month_dates = sorted({d for (d, wd, slot, pos, name) in data.rows if d.month == month})
        short = FISH_DAY_UNITS_MIN - units
        free_wk = [d for d in month_dates if _is_workday(d) and d not in used_days]
        ex = '・'.join(f'{d.strftime("%-m/%-d")}({WD_JP[d.weekday()]})' for d in free_wk[:2])
        need_wk = int(-(-short // 1))   # 不足分を平日夜だけで補う場合の回数（切り上げ）
        viol.append({
            '日付': f'{month}月(月次)', '曜日': '-', 'No': 28,
            'ルール': '本日の魚料理は夜に採用する',
            '該当箇所': f'{month}月夜（平日{wk_cnt}回・土日祝{we_cnt}回）',
            '理由': (f'平日換算{units:g}回（必要{FISH_DAY_UNITS_MIN}回）。'
                     f'土日祝の夜{FISH_DAY_WEEKEND_PER_UNIT}回＝平日1回分'),
            '修正提案': (f'平日の夜枠に本日の魚料理をあと{need_wk}回追加する' + (f'（例: {ex}）' if ex else '')
                       + f'（土日祝の夜{FISH_DAY_WEEKEND_PER_UNIT}回で平日1回分に数えます）'),
            '重要度': '中',
        })
    return pd.DataFrame(viol)


NIGHT_OMAKASE_FRAMES = ('お楽しみの1品', 'お楽しみの揚げ物')


def _is_omakase_for_slot(slot, pos, name):
    """昼: 名前に「おまかせ」を含むもの。
    夜: サブメイン枠の『お楽しみの1品』『お楽しみの揚げ物』（夜のおまかせ＝サブメイン枠）。"""
    if slot == '夜':
        return pos == 'サブ' and any(k in name for k in NIGHT_OMAKASE_FRAMES)
    return 'おまかせ' in name


def check_rule29(data):
    """No.29: おまかせメニューを昼・夜月2回以上採用
    昼=名前に「おまかせ」を含むもの / 夜=サブメイン枠の『お楽しみの1品』『お楽しみの揚げ物』"""
    omakase_count = Counter()
    seen_months = set()
    for (d, wd, slot, pos, name) in data.rows:
        seen_months.add(d.month)
        if _is_omakase_for_slot(slot, pos, name):
            omakase_count[(d.month, slot)] += 1
    names_by_slot = {
        s: sorted({name for (d, wd, slot, pos, name) in data.rows
                   if slot == s and _is_omakase_for_slot(slot, pos, name)},
                  key=lambda n: -len(n))
        for s in ('昼', '夜')}
    # 夜に実績が無い月でも例を出せるよう、全スロットのお楽しみ系名を予備にする
    night_fallback = sorted({name for (d, wd, slot, pos, name) in data.rows
                             if any(k in name for k in NIGHT_OMAKASE_FRAMES)},
                            key=lambda n: -len(n))
    all_omakase = sorted({name for (d, wd, slot, pos, name) in data.rows if 'おまかせ' in name},
                         key=lambda n: -len(n))
    viol = []
    for month in sorted(seen_months):
        for slot in ['昼', '夜']:
            cnt = omakase_count.get((month, slot), 0)
            if cnt < 2:
                if slot == '夜':
                    ex = (names_by_slot['夜'] or night_fallback or [None])[0]
                    where = '夜のサブメイン枠に「お楽しみの1品」または「お楽しみの揚げ物」を追加する'
                    why = (f'夜のおまかせ（サブメイン枠の「お楽しみの1品」「お楽しみの揚げ物」）が'
                           f'{cnt}回のみ（月2回以上必要）')
                else:
                    ex = (names_by_slot['昼'] or all_omakase or [None])[0]
                    where = f'{slot}のおまかせ枠を追加する'
                    why = f'おまかせメニューが{cnt}回のみ（月2回以上必要）'
                example = f'（例:「{ex[:18]}」等）' if ex else ''
                viol.append({
                    '日付': f'{month}月(月次)', '曜日': '-', 'No': 29,
                    'ルール': 'おまかせメニューを昼・夜月2回以上採用',
                    '該当箇所': f'{month}月{slot}',
                    '理由': why,
                    '修正提案': f'{where}{example}', '重要度': '中',
                })
    return pd.DataFrame(viol)


def check_rule24(data):
    """No.24: 白和えは副菜に分類し、サラダ使用時は酢を混ぜる"""
    viol = []
    for (d, wd, slot, pos, name) in data.rows:
        if '白和え' in name:
            if pos == 'サラダ' and '酢' not in name:
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': wd, 'No': 24,
                    'ルール': '白和えは副菜に分類し、サラダ使用時は酢を混ぜる',
                    '該当箇所': f'{slot}:{pos}:{name[:20]}',
                    '理由': 'サラダ枠での白和え使用だが「酢」の明記がない',
                    '修正提案': '酢を加える、または副菜枠に変更する', '重要度': '低',
                })
            elif pos not in ('副菜1', '副菜2', 'サラダ'):
                viol.append({
                    '日付': d.strftime('%-m/%-d'), '曜日': wd, 'No': 24,
                    'ルール': '白和えは副菜に分類し、サラダ使用時は酢を混ぜる',
                    '該当箇所': f'{slot}:{pos}:{name[:20]}',
                    '理由': f'白和えが副菜以外（{pos}）で使用されている',
                    '修正提案': '副菜枠に変更する', '重要度': '低',
                })
    return pd.DataFrame(viol)


# ---- No.30（追加）：メニュー名に同じ野菜名が入った料理は、隣り合う食事で連続使用しない（担当者指摘・2026/11） ----
# 例：1/22夜「キャベツの和風和え」→1/23昼「キャベツと人参のコールスローサラダ」（夜→翌日昼で連続）。
# 判定は表示用のメニュー名（☆・※以降の社内注記は除く）に含まれる野菜名（NAME_VEG_PATTERNS の正規名）で行う。
# 『連続』は隣り合う食事のみ（同じ日の昼→夜、夜→翌日の昼）。担当者確認済み。
# 生姜・大葉は調味料に近く、メニュー名に出ても『野菜の連続使用』とは言いにくいため対象にしない。
NAME_VEG_ADJ_EXCLUDE = {'しょうが', '大葉'}


def check_rule30_name_adjacent(data):
    meals = {}
    for (d, _wd, slot, pos, name) in data.rows:
        if '備品' in str(name):
            continue
        meals.setdefault((_date_key(d), 0 if slot == '昼' else 1), []).append((pos, str(name)))
    order = sorted(meals)
    pos_rank = {p: i for i, p in enumerate(POS_ORDER_5)}
    viol = []
    for i in range(1, len(order)):
        a, b = order[i - 1], order[i]
        # 隣り合う食事のみ：同じ日の昼→夜、または夜→翌日の昼
        if not ((a[0] == b[0] and a[1] == 0 and b[1] == 1) or
                ((b[0] - a[0]).days == 1 and a[1] == 1 and b[1] == 0)):
            continue
        slot_a, slot_b = ('昼', '夜')[a[1]], ('昼', '夜')[b[1]]
        va, vb = {}, {}
        for pos, nm in sorted(meals[a], key=lambda x: pos_rank.get(x[0], 9)):
            for v in _name_veg_set(_menu_display_name(nm)) - NAME_VEG_ADJ_EXCLUDE:
                va.setdefault(v, (pos, nm))
        for pos, nm in sorted(meals[b], key=lambda x: pos_rank.get(x[0], 9)):
            for v in _name_veg_set(_menu_display_name(nm)) - NAME_VEG_ADJ_EXCLUDE:
                vb.setdefault(v, (pos, nm))
        for veg in sorted(set(va) & set(vb)):
            (pos0, nm0), (pos1, nm1) = va[veg], vb[veg]
            d0, d1 = pd.Timestamp(a[0]), pd.Timestamp(b[0])
            side = _pick_change_target((a[0], slot_a, pos0), (b[0], slot_b, pos1))
            if side is None:
                suggestion = _both_fixed_text((a[0], slot_a, nm0), (b[0], slot_b, nm1))
            else:
                t_d, t_slot, t_pos, t_nm = ((a[0], slot_a, pos0, nm0) if side == 'prev' else (b[0], slot_b, pos1, nm1))
                cand = _recipe_replacement(
                    data, pd.Timestamp(t_d),
                    ok=lambda n, _v=veg, _ts=t_slot: (_v not in _name_veg_set(_menu_display_name(n))
                                                      and not (_ts == '夜' and _is_dessert_recipe(data, n))),
                    exclude={nm0, nm1}, position=t_pos,
                    avoid_with=raw_dish_names_slot(data, pd.Timestamp(t_d), t_slot) - {t_nm},
                    meal=(t_slot, t_nm))
                tgt = f'{pd.Timestamp(t_d).strftime("%-m/%-d")}({WD_JP[pd.Timestamp(t_d).weekday()]}){t_slot}'
                tail = '（平日昼は変更しない）' if side == 'prev' else ''
                suggestion = (f'{tgt}の「{t_nm[:16]}」を「{cand[:22]}」等、メニュー名に「{veg}」が入らないメニューに差し替え{tail}'
                              if cand else f'{tgt}の「{t_nm[:16]}」を、メニュー名に「{veg}」が入らないメニューに差し替え{tail}')
            viol.append({
                '日付': d1.strftime('%-m/%-d'), '曜日': f'{slot_b}/{WD_JP[d1.weekday()]}', 'No': 30,
                'ルール': 'メニュー名に同じ野菜名が入った料理が隣り合う食事で連続',
                '該当箇所': f'{slot_b}{pos1}:{nm1[:20]}（前回 {d0.strftime("%-m/%-d")} {slot_a}{pos0}:{nm0[:16]}）',
                '理由': f'メニュー名に「{veg}」が入った料理が{slot_a}→{slot_b}で連続（メニュー名表記ありの場合は連続使用不可）',
                '修正提案': suggestion, '重要度': '中',
            })
    return pd.DataFrame(viol)


def check_rule31(data):
    """No.31: マッシュ系調理、メニュー名に明記があれば同日2品以上NG"""
    dr = data.date_range
    viol = []
    for d in dr:
        names = raw_dish_names(data, d)
        mash = sorted(n for n in names if 'マッシュ' in n)
        if len(mash) >= 2:
            nomash_hist = _filtered_dish_hist(data, lambda nm: 'マッシュ' not in nm)
            cand = _pick_least_recent(nomash_hist.keys(), nomash_hist, d, spread=data.suggested, data=data)
            sug = f'一方を「{cand[:20]}」等に差し替え、またはメニュー名から「マッシュ」を外す' \
                if cand else '一方を別の調理法名に'
            viol.append({
                '日付': d.strftime('%-m/%-d'), '曜日': WD_JP[d.weekday()], 'No': 31,
                'ルール': 'メニュー名に「マッシュ」と明記された商材が同日2品以上',
                '該当箇所': ' / '.join(mash), '理由': f'マッシュ系が{len(mash)}品',
                '修正提案': sug, '重要度': '低',
            })
    return pd.DataFrame(viol)


def check_rule32(data):
    """No.32: 月ごとの「商品枠」シート（タブ「YY年M月商品枠」）に基づく、商品ID単位の使用回数・周期チェック。
    ①月内使用回数チェック（使用頻度(D列)・最大使用回数(E列)）：
      ・D列「毎月◯回以上」の商品：月内の使用回数がそれ未満なら下限未達
      ・E列に「◯回」がある商品：月内の使用回数がそれを超えたら上限超過
      昼夜どちらの使用も区別せず、月内の使用（昼/夜・商品ID一致）の延べ回数で判定する。
      ただし平日昼（月〜金で祝日扱いでない日の昼）は商品枠のカウント対象外（担当者判断・2026/10。
      上限・下限の両方に適用）。
    ②周期チェック（D列「隔月1回」「3カ月1回」）：
      商品ID単位の過去メニュー履歴（_usage_history_by_id・history_csv_pathsで渡した場合のみ）
      と比較し、前回使用からの間隔が指定月数未満なら参考情報として検出する（低重要度）。
      履歴が無い商品は判定不能として何も出さない。備考の「YD使用翌月に使用可」等の在庫持ち越し
      例外は在庫データが無いと判定できないため誤検出の可能性がある（ユーザー確認済み・参考実装）。
    「ここからは◯月商品枠外」より下の行は判定しない。その月の商品枠シートが読み込めなかった月は
    判定せず、『マスタ・設定の確認』に出す。"""
    dr = data.date_range
    viol = []
    hist_id = None
    for month in sorted({d.month for d in dr}):
        fr = product_frame_for_month(data, month)
        if fr is None:
            _note_frame_missing(data, month, 'No.32（商品枠クオータ・周期）')
            continue
        days = [d for d in dr if d.month == month]
        label = f'{days[0].year}年{month}月'
        for e in fr:
            if e['out_of_frame'] or not e['pids']:
                continue
            name, pids = e['name'], e['pids']
            if e['min_count'] is not None or e['max_count'] is not None:
                used = set()
                for d in days:
                    for slot, shoku_dict in (('昼', data.shoku), ('夜', data.shoku_night)):
                        shoku = shoku_dict.get(month)
                        if shoku is None:
                            continue
                        md = (d.month, d.day)
                        sub = shoku[(shoku['md'] == md) & (shoku['isDX'])]
                        if not len(sub):
                            continue
                        # 担当者判断（2026/10）：平日昼は商品枠のカウント無し（祝日扱いの日は平日に含めない）
                        if slot == '昼' and _is_workday(d):
                            continue
                        if pd.to_numeric(sub['商品ID'], errors='coerce').isin(_pid_set(pids)).any():
                            used.add((d, slot))
                used_sorted = sorted(used)
                cnt = len(used_sorted)
                used_txt = '／'.join(f'{u.strftime("%-m/%-d")}({WD_JP[u.weekday()]}{s})' for u, s in used_sorted) or 'なし'
                if e['min_count'] is not None and cnt < e['min_count']:
                    viol.append({
                        '日付': f'{label}(月次)', '曜日': '-', 'No': 32,
                        'ルール': f'商品枠クオータ未達：{name}',
                        '該当箇所': f'{label} 全体（使用: {used_txt}。平日昼は除く）',
                        '理由': f'月内使用が{cnt}回のみ（下限{e["min_count"]}回）',
                        '修正提案': f'「{name}」をあと{e["min_count"] - cnt}回追加する', '重要度': '中（商品枠シート準拠）',
                    })
                if e['max_count'] is not None and cnt > e['max_count']:
                    viol.append({
                        '日付': f'{label}(月次)', '曜日': '-', 'No': 32,
                        'ルール': f'商品枠クオータ超過：{name}',
                        '該当箇所': f'{label} 全体（使用: {used_txt}。平日昼は除く）',
                        '理由': f'月内使用が{cnt}回（上限{e["max_count"]}回）',
                        '修正提案': f'「{name}」の使用を{cnt - e["max_count"]}回減らす', '重要度': '中（商品枠シート準拠）',
                    })
            if e['period_months']:
                if hist_id is None:
                    hist_id = _usage_history_by_id(data)
                uses = []
                for pid in pids:
                    uses += list(hist_id.get(pid, []))
                year = days[0].year
                m_uses = sorted(u for u in uses if u.year == year and u.month == month)
                if not m_uses:
                    continue  # その月に使用が無ければ周期チェック対象外
                first_use = m_uses[0]
                prior = [u for u in uses if u < pd.Timestamp(year, month, 1)]
                if not prior:
                    continue  # 前月以前の使用履歴が無い（＝過去メニューCSV未提供等）ため判定不能
                last_prior = max(prior)
                month_gap = (year - last_prior.year) * 12 + (month - last_prior.month)
                if month_gap < e['period_months']:
                    viol.append({
                        '日付': f'{label}(月次)', '曜日': '-', 'No': 32,
                        'ルール': f'商品枠クオータ：周期未達（{name}）',
                        '該当箇所': f'{label}{first_use.strftime("%-d")}日 使用（前回使用: {last_prior.strftime("%Y/%-m")}月）',
                        '理由': f'「{e["period_months"]}ヶ月に1回」に対して前回使用から{month_gap}ヶ月しか空いていない'
                                '（在庫(YD)持ち越し例外は判定不可のため参考情報）',
                        '修正提案': '在庫状況を確認し、YD持ち越しでなければ使用日をずらす',
                        '重要度': '低（参考実装・過去メニュー履歴が必要）',
                    })
    return pd.DataFrame(viol)


# ---------------------------------------------------------------------------
# 調味料・メニュー名の重複は「違反」ではなく「確認アラート」（マスタ・設定の確認欄の黄色い警告）として出す
# （担当者判断・2026/11：使用量などの制限は設けず、調味料は『1食内』、メニュー名は『3日空ける』の重複だけをシンプルに見る）。
# 対象：①同じ調味料が1食で2品以上のメニューに使われている ②メニュー名の味付けワード（醤油・和風など）が3日未満で重複
#       ③食材と調味料の素材名被り（旧No.8） ④葉物×バターの炒め物の間隔（旧No.38）
# ---------------------------------------------------------------------------
# 「同じ調味料が1食で2品以上」のアラートで数えない調味料（商品名にこの言葉があれば数えない）。担当者確認の上で決めた案（2026/11）。
# 広い一覧（BASE_SEASONING_KW）はソース・タレ・味噌・ポン酢まで除外してしまうため、このアラートでは使わない
SEASONING_DUP_EXCLUDE_KW = ['食塩', '塩こしょう', 'こしょう', '胡椒', '砂糖', '上白糖', '三温糖', 'みりん', '料理酒',
                            'サラダ油', 'ごま油', '片栗粉', '小麦粉', 'だし', 'ダシ', '出汁', 'コンソメ', '味覇', 'シャンタン', '醤油',
                            'マヨネーズ', 'ウスターソース', '酢', 'ケチャップ', '味噌']
FLAVOR_GAP_DAYS = 3.0   # メニュー名の味付けワードを、この日数（昼=0日・夜=0.5日で計算）未満で再び出したらアラート（0＝同じ食事内だけ見る）
_SETTINGS_RETIRED_LABELS = {'No.8 味付けワードを続けない日数', 'No.8 味付けの語尾（自動で拾う）',
                            '調味料名の語尾（味付けの言葉を取り出すとき外す）', '調味料名から外す言葉（メーカー名・産地など）'}   # 旧項目名：設定シートに残っていても注意を出さず無視する


def _short_dish(n, w=None, limit=16):
    n = _nfkc(str(n))
    head = n.split('☆')[0]
    if w and w in head:
        return head[:limit]
    return (head or n)[:limit]


def _meal_lab(d, slot):
    return f'{d.month}/{d.day}{slot}'


def _alerts_seasoning_same_meal(data):
    """同じ調味料（商品ID）が、1食（昼/夜は別）の中で2品以上のメニューに使われていたら確認アラート。
    使用量は見ない。毎食使う調味料（SEASONING_DUP_EXCLUDE_KW：塩・砂糖・だし・醤油など）は数えない。"""
    out = []
    if not data.seasoning_ids or not data.day_csv:
        return out
    for d in data.date_range:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub):
                continue
            ids = pd.to_numeric(sub['商品ID'], errors='coerce')
            seas = sub[ids.isin(data.seasoning_ids)]
            by_id = {}
            for _, r in seas.iterrows():
                nm = str(r['商品名'])
                if cm.is_noise(nm) or any(_nfkc(k) in _nfkc(nm) for k in SEASONING_DUP_EXCLUDE_KW if str(k).strip()):
                    continue
                by_id.setdefault((int(pd.to_numeric(r['商品ID'], errors='coerce')), nm), set()).add(str(r['レシピ名']))
            for (pid, nm), recipes in sorted(by_id.items(), key=lambda x: x[0][1]):
                if len(recipes) >= 2:
                    rs = '・'.join(_short_dish(x) for x in sorted(recipes)[:4])
                    out.append(f'【調味料の重複】{_meal_lab(d, slot)}：「{_nfkc(nm)[:22]}」が{len(recipes)}品のメニューで使われています（{rs}）')
    return out


# メニュー名の重複で見ない言葉（料理名・食材・調理法など。味付けではない言葉）。設定シート「キーワード」で編集できる。
# 担当者指定（2026/11）：味付けの言葉は8種に限定せず、メニュー名（食材CSVのレシピ名）に同じ単語が3日未満で出たらアラートにする。
# 言葉の一覧は作らず、メニュー名を単語に区切って比べる。野菜名はNo.6・No.30が見るので、ここでは見ない。
NAME_DUP_IGNORE_WORDS = ['サラダ', 'ハンバーグ', '煮物', '野菜', 'フライ', 'カツ', 'コロッケ', '豆腐', '真丈', '唐揚', '天ぷら', 'メンチ',
                         'ステーキ', 'シチュー', '煮込', '炒め', '和え', '焼き', '揚げ', 'ビーフ', '豚肉', '鶏肉', '牛肉', '白身魚', '海老',
                         'カニ', 'ソーセージ', 'ポテト', '春雨', 'パスタ', 'おまかせ', '本日', '店主', '名店', '監修', '名物', '要試作',
                         'サクサク', 'ごろごろ', 'たっぷり', 'ひとくち', 'ごろっと', 'コク旨', '彩り', '入り', '仕立て', 'ミート', 'チキン', 'ボール',
                         '中津', '粗挽', '肉屋', '国産', '北海道', '九州', '仙台', '広島', '博多', '銚子', '三元豚', '黒毛和牛',
                         'ソース', 'ダレ', 'タレ']   # ソース・ダレ・タレは単独のときだけ見ない（オニオンソースなど名前つきは見る）


_NAME_DUP_EXACT_ONLY = {'ソース', 'ダレ', 'タレ', 'たれ', 'だれ'}   # 「見ない言葉」のうち、この言葉は単語がそれと完全に同じときだけ見ない


def _name_dup_tokens(name, listed):
    """メニュー名（☆より前）を単語（カタカナ・漢字の連なり）に区切る。FLAVOR_NAME_WORDS の言葉は、漢字の連なりの中にあっても必ず取り出す（和風醤油和え→和風・醤油）。"""
    head = _nfkc(str(name)).split('☆')[0]
    out = set()
    for seg in re.split(r'[\s・/／、,，()（）「」『』!！*＊のとや]+', head):
        for w in re.findall(r'[ァ-ヶー]{2,}|[一-龥々]{2,}', seg):
            out.add(w)
    for w in listed:
        if w in head:
            out.add(w)
    ign = [_nfkc(x) for x in NAME_DUP_IGNORE_WORDS if str(x).strip()]
    res = set()
    for w in out:
        if w in listed:
            res.add(w)
            continue
        if any(any(w == x or w in x or x in w for x in listed) for _ in [0]):   # 一覧の言葉を含む長い言葉は、一覧の言葉に任せる
            continue
        if any((w == i) if i in _NAME_DUP_EXACT_ONLY else (i in w) for i in ign) or _name_veg_set(w):
            continue
        res.add(w)
    return res


def _alerts_flavor_gap(data):
    """メニュー名（食材CSVのレシピ名）に同じ単語が、FLAVOR_GAP_DAYS日（既定3日）未満の間隔で別の食事にも出ていたら確認アラート（担当者指定・2026/11）。
    味付けの言葉は8種に限定せず、メニュー名を単語に区切って比べる（FLAVOR_NAME_WORDS＝醤油・和風・味噌などは、必ず単語として見る）。
    料理名・食材などの言葉は NAME_DUP_IGNORE_WORDS で除く。同じ食事内の重複は見ない（調味料の商品で見る「調味料の重複」が担当）。
    メニュー名は「☆」より前だけを見る。隣り合う食事の組ごとに1件（昼=0日・夜=0.5日で間隔を計算）。"""
    gap = float(FLAVOR_GAP_DAYS or 0)
    listed = list(dict.fromkeys(_nfkc(w) for w in list(FLAVOR_NAME_WORDS) + list(FLAVOR_SAME_MEAL_WORDS) if str(w).strip()))
    out = []
    if gap <= 0:
        return out
    meals = {}
    for d in data.date_range:
        for slot in ('昼', '夜'):
            meals[(d, slot)] = [n for n in sorted(raw_dish_names_slot(data, d, slot)) if not _is_mixed_rice(n)]
    keys = sorted(meals, key=lambda k: (k[0], 0 if k[1] == '昼' else 1))
    tm = lambda k: k[0].toordinal() + (0.5 if k[1] == '夜' else 0)
    occ = {}
    for k in keys:
        by_word = {}
        for n in meals[k]:
            for w in _name_dup_tokens(n, listed):
                by_word.setdefault(w, []).append(n)
        for w, hits in by_word.items():
            occ.setdefault(w, []).append((k, hits))
    for w in sorted(occ):
        seq = occ[w]
        for (k1, h1), (k2, h2) in zip(seq, seq[1:]):
            if tm(k2) - tm(k1) < gap:
                out.append(f'【メニュー名の重複】「{w}」が{gap:g}日未満の間隔で重複しています：'
                           f'{_meal_lab(*k1)}（{"・".join(_short_dish(n, w) for n in h1[:2])}） → '
                           f'{_meal_lab(*k2)}（{"・".join(_short_dish(n, w) for n in h2[:2])}）')
    return out


def _alerts_flavor_same_meal(data):
    """メニュー名（食材CSVのレシピ名の☆より前）に同じ単語が、同じ食事（昼/夜は別）の2品以上に出ていたら確認アラート
    （担当者指摘・2026/12：2/1夜 副菜1「鶏さつまの出汁醤油」×副菜2「オクラと人参の和風醤油和え」で『醤油』、副菜2×サラダ「水菜としば漬けの和風サラダ」で『和風』）。
    単語の拾い方は、別の食事との重複を見る【メニュー名の重複】と同じ（FLAVOR_NAME_WORDS・NAME_DUP_IGNORE_WORDS）。"""
    out = []
    if float(FLAVOR_GAP_DAYS or 0) <= 0:
        return out
    listed = list(dict.fromkeys(_nfkc(w) for w in list(FLAVOR_NAME_WORDS) + list(FLAVOR_SAME_MEAL_WORDS) if str(w).strip()))
    for d in data.date_range:
        for slot in ('昼', '夜'):
            names = [n for n in sorted(raw_dish_names_slot(data, d, slot)) if not _is_mixed_rice(n)]
            if len(names) < 2:
                continue
            by_word = {}
            for n in names:
                for w in _name_dup_tokens(n, listed):
                    by_word.setdefault(w, []).append(n)
            parts = [f'「{w}」：' + '・'.join(_short_dish(n, w) for n in hits[:3]) for w, hits in sorted(by_word.items()) if len(hits) >= 2]
            if parts:
                out.append(f'【メニュー名の重複（同じ食事）】{_meal_lab(d, slot)}：同じ言葉が2品以上のメニュー名に入っています（' + '、'.join(parts) + '）')
    return out


def _alerts_from_rule(data, fn, tag):
    """従来の違反チェック（DataFrameを返す関数）の結果を、確認アラートの文章にして返す。"""
    out = []
    df = fn(data)
    if df is None or not len(df):
        return out
    for _, r in df.iterrows():
        wd = str(r.get('曜日', '')).split('/')[0]
        out.append(f'【{tag}】{r["日付"]}{wd}：{r["ルール"]}（{r["該当箇所"]}）')
    return list(dict.fromkeys(out))


# ---------------------------------------------------------------------------
# 同じ仲間の食材（赤しそ系など）が1食の中で別々の料理に使われている確認アラート
#   担当者指摘（2026/12）：2/12夜 副菜2「瀬戸むらさきときゅうりの和風和え」×サラダ「ブロッコリーの梅おかかサラダ」。
#   瀬戸むらさき・梅ダレはどちらも赤しそ系なので、被らない方が良い（違反ではなく、アラートで報告する）。
#   商品名にこの言葉を含む食材を、グループごとに見る。同じ商品が2品に使われている場合はNo.6が出すので、ここでは
#   『別の商品（別の言葉）』どうしが同じ食事の別の料理に入っているときだけ出す。
#   グループの先頭の言葉が「系」で終わる場合は、グループの名前として使う（例：赤しそ系=瀬戸むらさき=梅ダレ=梅だれ）。
# ---------------------------------------------------------------------------
FAMILY_ALERT_GROUPS = {
    '赤しそ系': ('赤しそ系', '瀬戸むらさき', '梅ダレ', '梅だれ'),
    '瀬戸むらさき': ('赤しそ系', '瀬戸むらさき', '梅ダレ', '梅だれ'),
    '梅ダレ': ('赤しそ系', '瀬戸むらさき', '梅ダレ', '梅だれ'),
    '梅だれ': ('赤しそ系', '瀬戸むらさき', '梅ダレ', '梅だれ'),
}


def _alerts_family_same_meal(data):
    """同じ仲間の食材（FAMILY_ALERT_GROUPS）の別商品が、1食（昼/夜は別）の別々の料理に使われていたら確認アラート。"""
    out = []
    if not data.day_csv:
        return out
    groups = []
    for grp in FAMILY_ALERT_GROUPS.values():
        if tuple(grp) not in groups:
            groups.append(tuple(grp))
    for d in data.date_range:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub):
                continue
            for grp in groups:
                label = grp[0] if str(grp[0]).endswith('系') else '・'.join(grp[:2])
                words = list(grp[1:]) if str(grp[0]).endswith('系') else list(grp)
                words = [w for w in dict.fromkeys(_nfkc(str(x)).strip() for x in words) if w]
                found = {}   # 言葉 -> {レシピ名}
                for _, r in sub.iterrows():
                    nm = _nfkc(str(r['商品名']))
                    qty = r.get('食材数量')
                    if pd.isna(qty) or qty == 0 or cm.is_noise(nm):
                        continue
                    for w in words:
                        if w in nm:
                            found.setdefault(w, set()).add(str(r['レシピ名']))
                            break
                recipes = set().union(*found.values()) if found else set()
                if len(found) >= 2 and len(recipes) >= 2:
                    # 別の言葉（別の商品）が、別の料理に入っているときだけ（同じ料理の中だけなら被りではない）
                    items = sorted(found.items(), key=lambda kv: kv[0])
                    if not any(a != b for wa, ra in items for wb, rb in items if wa != wb for a in ra for b in rb):
                        continue
                    detail = '、'.join(f'{w}（{"・".join(_short_dish(x) for x in sorted(rs)[:2])}）' for w, rs in items)
                    out.append(f'【食材の仲間の被り】{_meal_lab(d, slot)}：{label}の食材が別々の料理に使われています：{detail}')
    return out


# ---------------------------------------------------------------------------
# 1食の中で、和風だしを調味に使う料理が多すぎるときの確認アラート
#   担当者指摘（2026/12）：2/11(木･祝)昼 サブメイン・副菜1・副菜2・サラダの5メニュー中4メニューで、調味ダレに和風だしを使っている。
#   『調味料の重複』のアラートは、だしを毎食使う調味料として数えないため、ここで別に見る（件数が多いときだけ出す）。
#   商品名にDASHI_ALERT_WORDSの言葉がある食材を使った料理が、1食（昼/夜は別）でDASHI_ALERT_MIN_DISHES品以上なら出す。
# ---------------------------------------------------------------------------
DASHI_ALERT_WORDS = ['和風だし']
DASHI_ALERT_MIN_DISHES = 4
DASHI_ALERT_SIDES_ALL = 1   # 1＝副菜1・副菜2・サラダの3枠すべてに使っているときもアラート（0で見ない）


def _alerts_dashi_same_meal(data):
    out = []
    if not data.day_csv or not DASHI_ALERT_MIN_DISHES or int(DASHI_ALERT_MIN_DISHES) <= 0:
        return out
    words = [_nfkc(str(w)).strip() for w in DASHI_ALERT_WORDS if str(w).strip()]
    for d in data.date_range:
        for slot in ('昼', '夜'):
            df = data.day_csv.get((d.month, slot))
            if df is None:
                continue
            sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
            if not len(sub):
                continue
            hit = {}
            for _, r in sub.iterrows():
                nm = _nfkc(str(r['商品名']))
                qty = r.get('食材数量')
                if pd.isna(qty) or qty == 0 or cm.is_noise(nm):
                    continue
                for w in words:
                    if w in nm:
                        hit.setdefault(w, set()).add(str(r['レシピ名']))
                        break
            side_recipes = {}   # 副菜1・副菜2・サラダの枠 -> レシピ名
            for rn in {str(x) for x in sub['レシピ名']}:
                ps = _pos_on(data, d, slot, rn)
                if ps in ('副菜1', '副菜2', 'サラダ'):
                    side_recipes[ps] = rn
            for w, recipes in hit.items():
                many = len(recipes) >= int(DASHI_ALERT_MIN_DISHES)
                # 副菜1・副菜2・サラダの3枠がそろっていて、そのすべてに使っているときも出す（担当者指摘・2/1夜）
                sides_all = bool(DASHI_ALERT_SIDES_ALL) and len(side_recipes) == 3 and all(rn in recipes for rn in side_recipes.values())
                if many or sides_all:
                    rs = '・'.join(_short_dish(x) for x in sorted(recipes)[:6])
                    why = (f'{DASHI_ALERT_MIN_DISHES}品以上' if many else '副菜1・副菜2・サラダのすべて')
                    out.append(f'【だしの使いすぎ】{_meal_lab(d, slot)}：「{w}」を使う料理が{len(recipes)}品あります'
                               f'（{why}でアラート。{rs}）')
    return out


def _seasoning_alerts(data):
    """調味料・メニュー名の重複を確認アラート（警告）として data.master_checks に追加する。"""
    jobs = [
        ('調味料の重複（1食内）', lambda: _alerts_seasoning_same_meal(data)),
        ('メニュー名の味付けワード', lambda: _alerts_flavor_gap(data)),
        ('メニュー名の味付けワード（同じ食事）', lambda: _alerts_flavor_same_meal(data)),
        ('食材と調味料の素材被り', lambda: _alerts_from_rule(data, check_rule8, '素材の重複')),
        ('葉物×バターの炒め物', lambda: _alerts_from_rule(data, check_rule38, 'バター×葉物の間隔')),
        ('同じ仲間の食材（赤しそ系など）', lambda: _alerts_family_same_meal(data)),
        ('和風だしの使いすぎ（1食）', lambda: _alerts_dashi_same_meal(data)),
    ]
    for label, job in jobs:
        try:
            for msg in job():
                data.master_checks.append(('警告', msg))
        except Exception as ex:  # noqa: BLE001
            data.master_checks.append(('注意', f'{label}の確認アラートの途中でエラーが出ました（{ex}）'))


# ---------------------------------------------------------------------------
# No.39 主菜の同じ商材（ハンバーグなど）を昼夜で続けない
#   担当者指摘（2026/12）：2/14 昼メイン「牛タン入りハンバーグ」・夜メイン「仙台牛入りハンバーグ」。
#   昼がハンバーグ商材のため、夜はハンバーグ以外の商材（自然解凍メニュー）に変更が必要。
#   見る範囲：メイン・サブメインの料理名（☆より前）に言葉があるもの。
#   見る期間：同じ日の昼→夜、夜→翌日の昼。
# ---------------------------------------------------------------------------
MAIN_REPEAT_WORDS = ['ハンバーグ']
MAIN_REPEAT_EXCLUDE = ['豆腐ハンバーグ']


def _main_repeat_hits(name):
    """料理名（☆より前）に MAIN_REPEAT_WORDS の言葉があれば、その言葉の一覧を返す。
    MAIN_REPEAT_EXCLUDE の言葉（豆腐ハンバーグなど、別の商材として扱うもの）は、先に取り除いてから見る。"""
    head = _nfkc(str(name)).split('\u2606')[0]
    for ex in MAIN_REPEAT_EXCLUDE:
        ex = _nfkc(str(ex)).strip()
        if ex:
            head = head.replace(ex, '')
    return [w for w in dict.fromkeys(_nfkc(str(x)).strip() for x in MAIN_REPEAT_WORDS) if w and w in head]


def check_rule39(data):
    """No.39: メイン・サブメインに同じ商材の言葉（ハンバーグなど）が、昼→夜（同じ日）、夜→翌日昼で続く。
    修正提案は、変更できる側（_pick_change_target）の料理を、その言葉を使わない自然解凍のメニューに変える案。"""
    if not data.rows or not MAIN_REPEAT_WORDS:
        return pd.DataFrame()
    meals = {}
    for (d, wd, slot, pos, name) in data.rows:
        if pos not in ('メイン', 'サブ') or slot not in ('昼', '夜'):
            continue
        for w in _main_repeat_hits(name):
            meals.setdefault((d, slot), {}).setdefault(w, []).append((pos, name))
    out = []
    dates = sorted({k[0] for k in meals})
    for d in dates:
        pairs = [((d, '昼'), (d, '夜'))]
        nxt = d + datetime.timedelta(days=1)
        pairs.append(((d, '夜'), (nxt, '昼')))
        for k0, k1 in pairs:
            m0, m1 = meals.get(k0), meals.get(k1)
            if not m0 or not m1:
                continue
            for w in m0:
                if w not in m1:
                    continue
                (p0, n0), (p1, n1) = m0[w][0], m1[w][0]
                (d0, s0), (d1, s1) = k0, k1
                side = _pick_change_target((d0, s0, p0), (d1, s1, p1))
                if side is None:
                    suggestion = _both_fixed_text((d0, s0, n0), (d1, s1, n1))
                else:
                    td, ts, tp, tn, on = (d0, s0, p0, n0, n1) if side == 'prev' else (d1, s1, p1, n1, n0)
                    tgt = f'{td.strftime("%-m/%-d")}({WD_JP[td.weekday()]}){ts}'

                    def _thaw_ok(n):
                        return (not _main_repeat_hits(n)) and (_recipe_has(data, n, '自然解凍') or _is_natural_thaw_recipe(data, n))

                    def _plain_ok(n):
                        return not _main_repeat_hits(n)
                    cand, _same = _recipe_replacement2(data, td, ok=_thaw_ok, exclude={tn, on},
                                                       position=tp, meal=(ts, tn))
                    if cand:
                        suggestion = f'{tgt}の{tp}「{tn[:18]}」を、{w}以外の商材の自然解凍メニュー「{cand[:26]}」に変更'
                    else:
                        cand, _same = _recipe_replacement2(data, td, ok=_plain_ok, exclude={tn, on},
                                                           position=tp, meal=(ts, tn))
                        if cand:
                            suggestion = f'{tgt}の{tp}「{tn[:18]}」を、{w}以外の商材のメニュー「{cand[:26]}」（自然解凍のメニューが望ましい）に変更'
                        else:
                            suggestion = f'{tgt}の{tp}を、{w}以外の商材の自然解凍メニューに変更'
                out.append({
                    '日付': d1.strftime('%-m/%-d'), '曜日': WD_JP[d1.weekday()], 'No': 39,
                    'ルール': '同じ主菜の商材（ハンバーグなど）が昼夜で続く',
                    '該当箇所': f'[{s1}] {p1}:{n1[:20]} ← 前の食事 {d0.strftime("%-m/%-d")} {s0} {p0}:{n0[:18]}',
                    '理由': f'「{w}」の商材が、{d0.strftime("%-m/%-d")}{s0}と{d1.strftime("%-m/%-d")}{s1}で続いている',
                    '修正提案': suggestion, '重要度': '高',
                })
    return pd.DataFrame(out)


# ---------------------------------------------------------------------------
# No.40 片栗粉でとろみをつけた煮物を、1食に2品以上入れない
#   担当者指摘（2026/12）：2/27昼 副菜1「カレーボール ☆高齢者」×副菜2「かぶとチンゲン菜のコンソメ煮」。
#   どちらも理研コンソメ＋片栗粉の煮物（調味が被る。副菜1が『カレーボール煮☆和風』で調味が違っても、
#   片栗粉でとろみの付いた煮物が2品になるので、どちらか変更が必要）。
#   とろみの煮物＝①食材に片栗粉（THICKENER_WORDS）を使い、かつ ②メニュー名に煮物・あんの言葉（SIMMER_NAME_WORDS）が入る、
#   または食材に水（水溶きの汁気）を使う。見る枠＝副菜1・副菜2・サブ・サラダ（メインは見ない・担当者回答2026/12）。
# ---------------------------------------------------------------------------
THICKENER_WORDS = ['片栗粉']
SIMMER_NAME_WORDS = ['煮', 'あん', 'とろみ']
THICKENED_POSITIONS = ('サブ', '副菜1', '副菜2', 'サラダ')


def _is_water_item(nm):
    return _nfkc(str(nm)).strip() in ('水', 'お湯', '湯')


def _thickened_simmer_recipes(data, d, slot):
    """その食事（昼/夜）の、片栗粉でとろみの付いた煮物のレシピ名（生の名前）→枠 の辞書。"""
    df = data.day_csv.get((d.month, slot)) if data.day_csv else None
    if df is None:
        return {}
    sub = df[(df['md'] == (d.month, d.day)) & (~df['レシピ名'].astype(str).str.contains('備品', na=False))]
    if not len(sub):
        return {}
    th = [_nfkc(w) for w in THICKENER_WORDS if str(w).strip()]
    sw = [_nfkc(w) for w in SIMMER_NAME_WORDS if str(w).strip()]
    out = {}
    for rn, g in sub.groupby('レシピ名'):
        names = [str(x) for x in g['商品名']]
        if not any(any(t in _nfkc(n) for t in th) for n in names):
            continue
        head = _nfkc(str(rn)).split('\u2606')[0]
        pos = _pos_on(data, d, slot, rn)
        if pos not in THICKENED_POSITIONS:
            continue
        # 名前に煮・あんなどが無くても、副菜（副菜1・副菜2・サラダ）で食材に水を使う片栗粉の料理は、汁気のあるとろみの煮物とみなす
        # （例：カレーボール ☆高齢者）。サブは、肉・魚のソース（豆腐ステーキの味噌だれなど）にも水と片栗粉を使うため、名前で見る
        if not (any(w in head for w in sw) or (pos != 'サブ' and any(_is_water_item(n) for n in names))):
            continue
        out[str(rn)] = pos
    return out


def check_rule40(data):
    """No.40: 同じ食事（昼/夜は別）に、片栗粉でとろみの付いた煮物が2品以上。"""
    if not data.day_csv:
        return pd.DataFrame()
    out = []
    for d in data.date_range:
        for slot in ('昼', '夜'):
            hit = _thickened_simmer_recipes(data, d, slot)
            if len(hit) < 2:
                continue
            ordered = sorted(hit.items(), key=lambda kv: POS_ORDER_5.index(kv[1]) if kv[1] in POS_ORDER_5 else 9)
            meal_names = raw_dish_names_slot(data, d, slot)
            parts = []
            for rn, pos in ordered:
                cand = _recipe_replacement(
                    data, d, ok=lambda n: not _recipe_has(data, n, '片栗粉'),
                    exclude=set(hit) | {rn}, position=pos, avoid_with=meal_names - {rn}, meal=(slot, rn))
                parts.append(f'{pos}「{_nfkc(rn).split(chr(0x2606))[0][:16]}」→「{cand[:22]}」' if cand
                             else f'{pos}「{_nfkc(rn).split(chr(0x2606))[0][:16]}」→（候補なし）')
            out.append({
                '日付': d.strftime('%-m/%-d'), '曜日': f'{slot}/{WD_JP[d.weekday()]}', 'No': 40,
                'ルール': '片栗粉でとろみの付いた煮物が1食に2品以上',
                '該当箇所': f'[{slot}] ' + ' / '.join(f'{pos}:{_nfkc(rn).split(chr(0x2606))[0][:20]}' for rn, pos in ordered),
                '理由': f'片栗粉を使った煮物（とろみ）が{len(hit)}品（調味が違っても、とろみの煮物は1食に1品まで）',
                '修正提案': 'いずれか一方を、片栗粉を使わないメニューに変更：' + ' / '.join(parts),
                '重要度': '中',
            })
    return pd.DataFrame(out)


ALL_RULES = [
    ('No.1 メイン/サブ商材1週間ルール（酷似商材含む）', check_rule1),
    # ('No.2 メイン/サブ見た目酷似1週間+月2回ルール', check_rule2),  # ユーザー指示によりいったん無効化（商品IDが異なる場合は検出しない方針）
    ('No.3/5 挽肉・鶏豚牛のメイン/サブ重複', check_rule3_5),
    ('No.4/36 コロッケ間隔', check_rule4_36),
    ('No.6 同一食材の複数レシピ重複（1食内）', check_rule6),
    ('No.6 メニュー名の野菜名の被り（1食内）', check_rule6_name_veg),
    ('No.9 見た目（色）が同じ野菜の2日連続', check_rule9),
    ('No.10 単一食材メニューの1週間ルール', check_rule10),
    ('No.11 自然解凍1品ルール', check_rule11),
    ('No.7 大豆系は半日空ける（同日の昼と夜）', check_rule7),
    ('No.12 揚げ物3品まで', check_rule12),
    ('No.14 栄養素基準（月平均）', check_rule14),
    ('No.15 健康食材 週1回以上', check_rule15),
    ('No.16 固形（個・切・枚）はメイン・サブメイン・副菜1で2種まで', check_rule16),
    ('No.17 1食で赤・黄・緑を使用（黄は常にクリア扱い）', check_rule17),
    ('No.18 1食の重量下限（M=212g・平日昼は除く）', check_rule18),
    ('No.20 だし味付け1品以上', check_rule20),
    ('No.21 禁止食材・調味料', check_rule21),
    ('No.22 魚メニュー3日に1回', check_rule22),
    # ('No.23 食べにくさチェックリスト', check_rule23),  # ユーザー指示によりチェック対象外
    ('No.24 白和えの分類', check_rule24),
    ('No.25 かぼちゃ週1回', check_rule25),
    ('No.26 かにのふわふわ5日以上空ける', check_rule26),
    ('No.27 FD専用商材（魚弁当）は平日', check_rule27),
    ('No.28 本日の魚料理は夜（平日換算2回以上）', check_rule28),
    ('No.29 おまかせメニュー月2回以上', check_rule29),
    ('No.30 野菜使用間隔（FDメニュールール）', check_rule30),
    ('No.30 メニュー名の野菜名が隣り合う食事で連続', check_rule30_name_adjacent),
    ('No.31 マッシュ系同日重複', check_rule31),
    ('No.32 商品枠クオータ（月ごとの商品枠シート）', check_rule32),
    ('No.37 1食内で大豆・豆腐系レシピが複数使用', check_rule37),
    ('No.39 主菜の同じ商材（ハンバーグなど）を昼夜で続けない', check_rule39),
    ('No.40 片栗粉のとろみ煮物は1食に1品まで', check_rule40),
]


# 昼プレミアム日は、もち系デザート以外は差し替え無し（担当者判断・2026/10）。
# 違反行は残したまま、修正提案を「差し替えなし」の一言にする（もち系デザートが対象の行だけは通常どおり）。
PREMIUM_LUNCH_NOTE = '昼プレミアム日のため差し替えなし（もち系デザート以外）'
MOCHI_DESSERT_KW = ('もち', '餅', '大福', '団子', 'だんご')


def _apply_premium_lunch_note(combined, data):
    prem = getattr(data, 'premium_meals', None)
    if not prem or not len(combined):
        return combined

    def _fix(row):
        sug = row['修正提案']
        if row.get('昼夜') != '昼':
            return sug
        m = re.match(r'^(\d{1,2})/(\d{1,2})$', str(row['日付']))
        if not m or (int(m.group(1)), int(m.group(2)), '昼') not in prem:
            return sug
        # 別の日の料理を差し替える提案（No.30「12/20(日)夜の『…』を…」）は、その日の話なのでそのまま
        if re.match(r'^\d{1,2}/\d{1,2}\([月火水木金土日]\)[昼夜]の', str(sug)):
            return sug
        # もち系デザートが対象の違反は通常どおり提案する
        if any(k in str(row['該当箇所']) for k in MOCHI_DESSERT_KW):
            return sug
        return PREMIUM_LUNCH_NOTE
    out = combined.copy()
    out['修正提案'] = out.apply(_fix, axis=1)
    return out


_QUOTED_RE = re.compile(r'「([^」]+)」')


def _night_dessert_rows(data, df):
    """違反行（昼夜とも）のうち、修正提案に『デザートの候補』が入っている行の index を返す。"""
    idx = []
    if df is None or not len(df) or '修正提案' not in df.columns:
        return idx
    for i, row in df.iterrows():
        sug = row.get('修正提案')
        if not isinstance(sug, str):
            continue
        r2 = {'曜日': row.get('曜日', ''), '該当箇所': row.get('該当箇所', ''), '理由': row.get('理由', ''),
              '日付': row.get('日付', '')}
        if any(_is_dessert_recipe(data, q) for q in _QUOTED_RE.findall(sug)):
            idx.append(i)
    return idx


def _redo_without_dessert_at_night(fn, data, result):
    """差し替え候補にデザートが入ってしまった行（昼夜とも）だけ、デザートを候補から外して提案を作り直す。
    （各ルールは候補選びに時間帯を渡していないため、ルールを一度だけデザート除外で再実行し、
     同じ違反行の修正提案を差し替える。担当者判断・2026/11）"""
    frames = list(result) if isinstance(result, tuple) else [result]
    targets = [(k, _night_dessert_rows(data, f)) for k, f in enumerate(frames)]
    if not any(ix for _k, ix in targets):
        return result
    _DESSERT_CTX['data'] = data
    try:
        redo = fn(data)
    finally:
        _DESSERT_CTX['data'] = None
    redo_frames = list(redo) if isinstance(redo, tuple) else [redo]
    out = []
    for k, f in enumerate(frames):
        ix = targets[k][1]
        if not ix or k >= len(redo_frames) or redo_frames[k] is None or not len(redo_frames[k]):
            out.append(f)
            continue
        rf = redo_frames[k]
        key = ['日付', 'No', '該当箇所', '理由']
        lut = {tuple(str(r[c]) for c in key): r['修正提案'] for _i, r in rf.iterrows()}
        f = f.copy()
        for i in ix:
            new = lut.get(tuple(str(f.at[i, c]) for c in key))
            if isinstance(new, str) and new:
                f.at[i, '修正提案'] = new
        out.append(f)
    return tuple(out) if isinstance(result, tuple) else out[0]


# ============================================================================
# 設定シート（スプレッドシート「メニューチェッカー設定」）
#   コードに書いてある数値・商品ID・キーワードの既定値を、シートの内容で上書きする。
#   ・シートは3タブ（数値／商品ID例外／キーワード）。各タブは「項目｜値｜備考」の3列（1行目が見出し）。
#   ・リスト項目（商品IDやキーワード）は、1行に1つずつ書く（カンマ区切りで複数書いてもよい）。
#     その項目の行が1つでもあれば「シートの内容が全て」となり、無ければコードの既定値を使う。
#   ・数値項目は、行があればその値を使い、無ければ既定値を使う。
#   ・シートが読めない場合も、既定値でそのまま動く。
# ============================================================================
SETTINGS_TABS = ('数値', '商品ID例外', 'キーワード', '言葉の一覧', '野菜名')

# (項目名, タブ, コード上の変数名, 種類, 説明)
#   種類: int/float=数値1つ, str=文字1つ, ids=商品IDのリスト, words=文字のリスト, alias=ID別名, nutri=栄養基準, dessert_extra=デザート語の追加,
#         pairs=「言葉=理由」, wordgroups=「言葉=言い換え=…」, idnames=「商品ID=名前」, lookalike=「メニュー名=メニュー名」, namepat=「名前=言葉,言葉／除外=言葉」
SETTINGS_SPEC = [
    ('代替え案で避ける前後の日数', '数値', 'NEAR_DAYS_WINDOW', 'int',
     '代替え案に、前後◯日以内に既に入っているメニューを出さない日数'),
    ('野菜の連日の範囲（日）', '数値', 'VEG_NAME_CONFLICT_DAYS', 'int',
     'メニュー名の野菜が「連日」で被ると見る範囲（当日のもう一方の食事＋前後◯日）'),
    ('No.10 同じ食材を再使用するまでの間隔（日）', '数値', 'RULE10_MIN_GAP_DAYS', 'int',
     '単品食材をこの日数より短い間隔で使うと違反'),
    ('No.16 固形の上限（これを超えたら違反）', '数値', 'SOLID_MAX', 'int',
     'メイン・サブメイン・副菜1のうち固形が何種までならOKか（2なら3枠すべて固形で違反）'),
    ('No.38 葉物＋バターの炒め物を空ける日数', '数値', 'LEAFY_BUTTER_MIN_GAP_DAYS', 'int',
     'メニュー名にバター・葉物・炒め/ソテーが入るメニューを、この日数未満で再び出すとNG'),
    ('No.28 本日の魚料理の必要回数（平日換算）', '数値', 'FISH_DAY_UNITS_MIN', 'int',
     '1カ月に必要な「本日の魚料理」の回数（平日の夜＝1回）'),
    ('No.28 土日祝の夜は何回で平日1回分か', '数値', 'FISH_DAY_WEEKEND_PER_UNIT', 'int',
     '土日祝の夜が何回で平日の夜1回分になるか'),
    ('No.14 エネルギー下限（kcal）', '数値', 'NUTRI_KCAL_MIN', 'nutri', '1食の平均エネルギーの下限'),
    ('No.14 エネルギー上限（kcal）', '数値', 'NUTRI_KCAL_MAX', 'nutri', '1食の平均エネルギーの上限'),
    ('No.14 食塩相当量の上限（g）', '数値', 'NUTRI_SALT_MAX', 'nutri', '1食の平均食塩相当量の上限'),
    ('No.14 たんぱく質の下限（g）', '数値', 'NUTRI_PROTEIN_MIN', 'nutri', '1食の平均たんぱく質の下限'),
    ('デザート扱いの商品ID', '商品ID例外', 'DESSERT_PRODUCT_IDS', 'ids',
     'デザート扱いにする商品ID（夜に出ていても、代替え案の対象から除くなどの扱い）'),
    ('自然解凍扱いの商品ID（No.11）', '商品ID例外', 'NATURAL_THAW_PRODUCT_IDS_NO11', 'ids',
     'No.11で自然解凍の商品として扱う商品ID'),
    ('禁止食材の例外：昼のみ使用可の商品ID', '商品ID例外', 'NG_EXEMPT_LUNCH_PRODUCT_IDS', 'ids',
     '使用不可食材のうち、昼なら使ってよい商品ID'),
    ('禁止食材の例外：平日昼のメインのみ使用可の商品ID', '商品ID例外', 'NG_EXEMPT_WEEKDAY_LUNCH_MAIN_IDS', 'ids',
     '使用不可食材のうち、平日の昼なら使ってよい商品ID'),
    ('赤とみなす商品ID（No.17）', '商品ID例外', 'RED_SUPPLEMENT_IDS_NO17', 'ids',
     'No.17の「赤」の色として数える商品ID（人参入りなど）'),
    ('間隔の制約がほぼ無い野菜の商品ID', '商品ID例外', 'VEG_FLEXIBLE_IDS', 'ids',
     '昼夜連続でも使える野菜の商品ID（No.30の判定対象から外す）'),
    ('No.27 平日だけ数える★商材の商品ID', '商品ID例外', 'FD_QUOTA_WEEKDAY_ONLY_IDS', 'ids',
     '「平日に◯回は入れる」を、平日（祝日扱いを除く月〜金）の昼・夜だけで数える★商材の商品ID（初期値：八幡巻 3001155）。ここに無い★商材は、土日祝・昼夜すべて数える'),
    ('IDの別名（同じ商品の別ID）', '商品ID例外', 'PRODUCT_ID_ALIASES', 'alias',
     '商品枠のIDと実際に使われているIDが違う商品。「商品枠のID=実際のID」の形で書く'),
    ('No.16 固形とみなすユニット名', 'キーワード', 'SOLID_UNITS', 'words',
     'レシピの先頭行のユニット名がこれなら固形'),
    ('No.16 固形チェックの対象枠', 'キーワード', 'SOLID_FRAME_POS', 'words',
     '固形が続いていないか見る枠'),
    ('おまかせ枠の名称（No.16など）', 'キーワード', 'OMAKASE_MENU_KW_NO16', 'words',
     '「お楽しみの1品」のように、中身が日替わりで決まる枠の名称'),
    ('代替え案を出さない枠の名称', 'キーワード', 'NO_SUGGEST_FRAME_TITLES', 'words',
     '代替え案の提示を行わない枠の名称'),
    ('夜のおまかせ枠の名称', 'キーワード', 'NIGHT_OMAKASE_FRAMES', 'words',
     '夜の「お楽しみ」系の枠の名称'),
    ('混ぜご飯系のキーワード', 'キーワード', 'MIXED_RICE_KW', 'words', '混ぜご飯系として扱うメニュー名のキーワード'),
    ('餅・デザート系のキーワード', 'キーワード', 'MOCHI_DESSERT_KW', 'words', '餅・デザート系として扱うメニュー名のキーワード'),
    ('だし系レシピのキーワード', 'キーワード', 'DASHI_RECIPE_NAME_KW', 'words', 'だしを使うレシピとして扱うメニュー名のキーワード'),
    ('FD限定の魚メニュー', 'キーワード', 'FISH_FD_ONLY', 'words', 'FDの「本日の魚料理」として扱う魚メニュー名'),
    ('メニュー名の野菜の隣り合い判定から除く野菜', 'キーワード', 'NAME_VEG_ADJ_EXCLUDE', 'words',
     'メニュー名に入っていても、隣り合いのNo.30で見ない野菜'),
    ('No.8 味付けワードを空ける日数', '数値', 'FLAVOR_GAP_DAYS', 'float',
     'メニュー名の味付けワードが、この日数未満の間隔で別の食事にも出たら確認アラート（昼=0日・夜=0.5日で計算。3＝3日。0にすると見ない）'),
    ('だしの使いすぎアラート：副菜1・副菜2・サラダのすべてに使う', '数値', 'DASHI_ALERT_SIDES_ALL', 'int',
     '1＝副菜1・副菜2・サラダの3枠のすべてに和風だしを使っているときも確認アラート（品数に関わらず）。0にすると、品数だけで見る'),
    ('だしの使いすぎアラートの品数', '数値', 'DASHI_ALERT_MIN_DISHES', 'int',
     '1食（昼/夜は別）で、和風だしを使う料理がこの品数以上あると確認アラート（4＝5品中4品以上。0にすると見ない）'),
    ('No.8 味付けワード（メニュー名が被るとNG）', 'キーワード', 'FLAVOR_NAME_WORDS', 'words',
     'メニュー名の単語は、この一覧に限らず全て見る。ここに書いた言葉（醤油・和風・味噌など）は、漢字の連なりの中にあっても必ず単語として取り出す（取りこぼし防止用）'),
    ('No.8 メニュー名の重複で見ない言葉（料理名・食材など）', 'キーワード', 'NAME_DUP_IGNORE_WORDS', 'words',
     'メニュー名に同じ単語が3日未満で出たらアラートにするとき、見ない言葉（サラダ・ハンバーグなど味付けではない言葉）。足すと、その言葉を含む単語は見ない'),
    ('No.8 味付けワード（同じ食事内だけ）', 'キーワード', 'FLAVOR_SAME_MEAL_WORDS', 'words',
     '上の「味付けワード（メニュー名が被るとNG）」と同じ扱い（以前の項目の名残。ここに書いた言葉も、上と同じに見る）'),
    ('No.38 味付けワード（バターなど）', 'キーワード', 'LEAFY_BUTTER_SAUCE_WORDS', 'words',
     'この言葉をメニュー名に含み、かつ葉物・炒め/ソテーを含むメニューが対象'),
    ('No.38 葉物のワード', 'キーワード', 'LEAFY_BUTTER_LEAF_WORDS', 'words', '葉物として扱う野菜名'),
    ('No.38 調理法のワード（炒め・ソテー）', 'キーワード', 'LEAFY_BUTTER_COOK_WORDS', 'words', '炒め物として扱う調理法の言葉'),
    ('カレーのキーワード', 'キーワード', 'CURRY_KW', 'str', '同じ日のカレー被りを避けるためのキーワード'),
    ('デザート扱いの名称キーワード（追加）', 'キーワード', 'DESSERT_NAME_EXTRA', 'dessert_extra',
     'メニュー名にこの言葉を含むものもデザートとして扱う（コードの既定の語に追加される）'),
    # ---- 以下は「言葉の一覧」タブ（これまでコードの中にあった言葉の一覧）----
    ('基礎調味料の言葉（調味料の被りに数えない）', '言葉の一覧', 'BASE_SEASONING_KW', 'words',
     'ほぼ全ての料理に入る基礎調味料。商品名にこの言葉があれば、No.6・素材の重複（旧No.8）で調味料の被りに数えない'),
    ('調味料の重複アラートで数えない言葉', '言葉の一覧', 'SEASONING_DUP_EXCLUDE_KW', 'words',
     '「同じ調味料が1食で2品以上」のアラートで、数えない調味料。商品名にこの言葉があれば数えない（塩・砂糖・だしなど毎食使うもの）。上の「基礎調味料の言葉」とは別の、もっと狭い一覧'),
    ('基礎野菜の言葉', '言葉の一覧', 'BASE_VEG_KW', 'words',
     '下ごしらえ済みの定番野菜（白ネギ・玉ねぎ・人参など）の言葉'),
    ('No.40 とろみに数える食材の言葉', '言葉の一覧', 'THICKENER_WORDS', 'words',
     '食材（商品名）にこの言葉（片栗粉）を使った料理を、とろみの料理として数える。同じ食事に煮物のとろみ料理が2品以上でNG（No.40）'),
    ('No.40 煮物・あんとして数えるメニュー名の言葉', '言葉の一覧', 'SIMMER_NAME_WORDS', 'words',
     'メニュー名（☆より前）にこの言葉（煮・あん・とろみ）がある、片栗粉を使った料理を、とろみの煮物として数える。名前に無くても、副菜1・副菜2・サラダで食材に水を使う片栗粉の料理は数える'),
    ('1食で被らない方がよい食材の仲間（確認アラート）', '言葉の一覧', 'FAMILY_ALERT_GROUPS', 'wordgroups',
     '1行に1グループ。「赤しそ系=瀬戸むらさき=梅ダレ=梅だれ」の形（先頭の「◯◯系」はグループの名前）。商品名にこれらの言葉がある別々の食材が、同じ食事の別の料理に使われていたら、違反ではなく確認アラート（【食材の仲間の被り】）に出す'),
    ('だしの使いすぎアラートで数える食材の言葉', '言葉の一覧', 'DASHI_ALERT_WORDS', 'words',
     '商品名にこの言葉（和風だし）がある食材を使った料理を、1食の中で数える。上の数値（品数）以上で確認アラート【だしの使いすぎ】'),
    ('No.39 昼夜で続けない主菜の商材の言葉', '言葉の一覧', 'MAIN_REPEAT_WORDS', 'words',
     'メイン・サブメインの料理名にこの言葉（ハンバーグなど）があり、同じ日の昼→夜、夜→翌日昼で続くと違反にする。唐揚げ・カツなどを足せば、同じ見方になる'),
    ('No.39 上の言葉から除く言葉（別の商材として扱う）', '言葉の一覧', 'MAIN_REPEAT_EXCLUDE', 'words',
     '上の言葉を含んでいても、別の商材として扱う言葉（豆腐ハンバーグなど）。料理名からこの言葉を取り除いてから見る'),
    ('大豆・豆腐系の言葉', '言葉の一覧', 'SOY_KW', 'words',
     'No.7（昼夜で半日空ける）・No.37（1食に複数使わない）で大豆・豆腐系として扱う言葉'),
    ('魚メニューの言葉', '言葉の一覧', 'FISH_KW', 'words',
     'No.22（魚メニューを3日に1回）などで、魚のメニューとして扱う言葉'),
    ('健康食材の言葉', '言葉の一覧', 'HEALTH_KW', 'words',
     'No.15（週に1回以上）で、健康食材として扱う言葉'),
    ('禁止食材のキーワード（マスタが無いときの保険）', '言葉の一覧', 'NG_WORDS', 'words',
     'No.21で、食材データの禁止マスタが読めないときに使う言葉'),
    ('食べにくい食材と理由（No.23）', '言葉の一覧', 'EAT_NG', 'pairs',
     '「食材の言葉=理由」の形で、1行に1つ（例：こんにゃく=弾力が強すぎる）'),
    ('見た目が同じメニューの組（No.2）', '言葉の一覧', 'LOOKALIKE_PAIRS', 'lookalike',
     '「メニュー名=メニュー名」の形で、1行に1組（3つ以上を=でつなげてもよい）'),
    ('枠タイトル（☆の前の枠名）', '言葉の一覧', 'FRAME_TITLES', 'words',
     '「枠タイトル＋☆＋実際の料理名」の形のメニューの、枠タイトル'),
    ('No.17 赤とみなす言葉', '言葉の一覧', 'RED_KW', 'words', '1食に赤・黄・緑を使うか見るときの、赤の言葉'),
    ('No.17 黄とみなす言葉', '言葉の一覧', 'YELLOW_KW', 'words', '同、黄の言葉'),
    ('No.17 緑とみなす言葉', '言葉の一覧', 'GREEN_KW', 'words', '同、緑の言葉'),
    ('No.17 赤を補うとみなす商品名の言葉', '言葉の一覧', 'RED_SUPPLEMENT_KW_NO17', 'words',
     '野菜マスタに赤と登録されていなくても、見た目に赤を補う商品名の言葉'),
    ('No.6 同じ仲間として数える野菜名（芋系など）', '言葉の一覧', 'NAME_VEG_GROUPS', 'wordgroups',
     '「言葉=言葉=言葉」の形で、1行に1グループ（例：じゃがいも=さつま芋=ポテト）。1食の中のメニュー名に、同じグループの野菜が2品以上あるとNG（芋系の被りなど）。各言葉は野菜名か、メニュー名に入る言葉'),
    ('No.8 調味料の素材名の言葉', '言葉の一覧', 'SEASONING_FOOD_KW', 'words',
     '調味料に含まれる素材が、同じ食事の食材にもあるか見るときの素材名（ごま・梅・柚子など）'),
    ('No.8 素材名の言い換え', '言葉の一覧', 'SEASONING_NAME_ALIASES', 'wordgroups',
     '「言葉=言い換え=言い換え」の形で、1行に1グループ（例：ごま=ゴマ=胡麻）'),
    ('No.9 彩りの判定から外す色', '言葉の一覧', 'COMMON_VEG_COLORS', 'words',
     'ほぼ毎食使われる基礎色。この色の野菜は、同じ色が2日連続でも指摘しない'),
    ('No.9 彩りの判定から外す野菜名', '言葉の一覧', 'COMMON_VEG_NAMES', 'words',
     '赤・茶に分類されるが、ほぼ毎日使われる定番野菜（人参・しいたけなど）'),
    ('ポテト・マカロニサラダの商品ID', '言葉の一覧', 'PM_SALAD_IDS', 'idnames',
     '「商品ID=名前」の形。ポテトサラダとマカロニサラダを交互に使うルールで見る商品'),
    # ---- 「野菜名」タブ ----
    ('野菜名', '野菜名', 'NAME_VEG_PATTERNS', 'namepat',
     'メニュー名から野菜を見分ける表（No.6・No.30・No.38など）。「名前=言い換え,言い換え」の形で1行に1つ。'
     '「／除外=言葉」を付けると、その言葉を取り除いてから見る（例：大根／除外=大根葉）。'
     '言葉の前に「単独:」「カタカナ単独:」「前がカタカナでない:」「ひらがな単独:」を付けると、前後の文字で判定を変えられる（かぶ・なす・ニラの行を参照）。'
     '特別な場合は「re:」で始めて正規表現も書ける'),
    ('野菜以外の食材名（代替え案用）', '野菜名', 'NAME_ING_EXTRA_PATTERNS', 'namepat',
     '代替え案が前後の日のメニューと食材名で被らないようにするための、野菜以外の食材名。書き方は「野菜名」と同じ'),
]
_SETTINGS_DEFAULTS = {}
_NUTRI_KEYS = {'NUTRI_KCAL_MIN': ('kcal', 0), 'NUTRI_KCAL_MAX': ('kcal', 1),
               'NUTRI_SALT_MAX': ('salt_max', None), 'NUTRI_PROTEIN_MIN': ('protein_min', None)}


def _settings_capture_defaults():
    import copy
    if _SETTINGS_DEFAULTS:
        return
    g = globals()
    for _lab, _tab, var, kind, _d in SETTINGS_SPEC:
        if kind in ('nutri', 'dessert_extra'):
            continue
        _SETTINGS_DEFAULTS[var] = copy.deepcopy(g[var])
    _SETTINGS_DEFAULTS['NUTRI_BOUNDS'] = copy.deepcopy(g['NUTRI_BOUNDS'])
    _SETTINGS_DEFAULTS['NAME_VEG_EXCLUDES'] = {}
    _SETTINGS_DEFAULTS['NAME_ING_EXCLUDES'] = {}
    _SETTINGS_DEFAULTS['DISCONTINUED_RECIPE_KW'] = copy.deepcopy(g['DISCONTINUED_RECIPE_KW'])
    _SETTINGS_DEFAULTS['DISCONTINUED_PRODUCT_IDS'] = set()
    _SETTINGS_DEFAULTS['DISCONTINUED_PRODUCT_NAMES'] = []
    _SETTINGS_DEFAULTS['DISCONTINUED_STOCK_ONLY_IDS'] = set()
    _SETTINGS_DEFAULTS['_DESSERT_PATTERN'] = g['DESSERT_NAME_RE'].pattern


def reset_settings():
    """設定シートで上書きした値を、コードの既定値に戻す（実行のたびに最初に呼ぶ）。"""
    _settings_capture_defaults()
    import copy
    g = globals()
    for var, val in _SETTINGS_DEFAULTS.items():
        if var == '_DESSERT_PATTERN':
            g['DESSERT_NAME_RE'] = re.compile(val)
        else:
            g[var] = copy.deepcopy(val)
    _rebuild_name_regex()


def _split_cells(v):
    return [x for x in re.split(r'[,、，\n]+', str(v)) if x.strip()]


_NAMEPAT_EXCL_VAR = {'NAME_VEG_PATTERNS': 'NAME_VEG_EXCLUDES', 'NAME_ING_EXTRA_PATTERNS': 'NAME_ING_EXCLUDES'}

# コード内の正規表現のうち、シートでは「言葉＋除外」の形に直して書くもの（動作は同じ）
_NAMEPAT_SHEET_FORM = {
    'コーン': 'コーン,とうもろこし／除外=スコーン',
    '大根': '大根,だいこん／除外=大根葉,だいこん葉',
    'かぶ': '蕪,単独:かぶ,単独:カブ',
    'なす': '茄子,カタカナ単独:ナス,ひらがな単独:なす',
    'ねぎ': 'ねぎ,ネギ,長ねぎ,白ねぎ／除外=玉ねぎ,玉ネギ',
    'ニラ': '前がカタカナでない:ニラ,ひらがな単独:にら',
}
# 表の備考欄に添える説明
_NAMEPAT_NOTES = {
    'かぶ': '「単独:かぶ」＝前後がひらがな・カタカナでないときだけ「かぶ」とみなす（別の言葉の一部を拾わないため）',
    'なす': '「カタカナ単独:ナス」＝前後がカタカナでないときだけ。「ひらがな単独:なす」＝前がひらがなでなく、後ろが の・と・や・を・が・・・、・空白・語末のときだけ',
    'ニラ': '「前がカタカナでない:ニラ」＝前がカタカナでないときだけ。「ひらがな単独:にら」＝なすと同じ',
    'ねぎ': '「／除外=玉ねぎ」＝玉ねぎは取り除いてから見る（玉ねぎをねぎと数えない）',
    '大根': '「／除外=大根葉」＝大根葉は取り除いてから見る（大根葉は大根と別の食材）',
    'コーン': '「／除外=スコーン」＝スコーンは取り除いてから見る',
}
# 言葉の前に付けて、前後の文字で判定を変える書き方（シート用）
_NAMEPAT_PREFIX = {
    '単独:': r'(?<![ぁ-んァ-ン])%s(?![ぁ-んァ-ン])',
    'カタカナ単独:': r'(?<![ァ-ン])%s(?![ァ-ン])',
    '前がカタカナでない:': r'(?<![ァ-ン])%s',
    'ひらがな単独:': r'(?<![ぁ-ん])%s(?=[のとやをが・\u3001 ]|$)',
}


def _namepat_tokens(text):
    return [t.strip() for t in re.split(r'[,，、\n]+', str(text)) if t.strip()]


def _namepat_regex(tokens):
    parts = []
    for t in tokens:
        for pre, tmpl in _NAMEPAT_PREFIX.items():
            if t.startswith(pre):
                parts.append(tmpl % re.escape(_nfkc(t[len(pre):])))
                break
        else:
            parts.append(t[3:] if t.startswith('re:') else re.escape(_nfkc(t)))
    return '|'.join(parts)


def _parse_namepat_cell(cell):
    """『名前=言葉,言葉／除外=言葉』を (名前, 判定の正規表現, 除外の正規表現) にする。読めなければ None。"""
    main, _, excl = str(cell).partition('／')
    if '=' not in main:
        return None
    name, _, words = main.partition('=')
    name = name.strip()
    toks = _namepat_tokens(words)
    if not name or not toks:
        return None
    ex = ''
    if excl.strip():
        ex = _namepat_regex(_namepat_tokens(excl.split('=', 1)[1] if '=' in excl else excl))
    return name, _namepat_regex(toks), ex


def _namepat_default_cell(canon, pat):
    if canon in _NAMEPAT_SHEET_FORM:
        return f'{canon}=' + _NAMEPAT_SHEET_FORM[canon]
    return f'{canon}=' + ','.join(pat.split('|'))


def _lines(v):
    return [x.strip() for x in str(v).split('\n') if x.strip()]


def _settings_default_text(var, kind):
    d = _SETTINGS_DEFAULTS.get(var)
    if kind == 'nutri':
        k, idx = _NUTRI_KEYS[var]
        v = _SETTINGS_DEFAULTS['NUTRI_BOUNDS']['昼'][k]
        return v[idx] if idx is not None else v
    return d


def settings_template_rows():
    """現在の既定値から、設定シートの初期内容 {タブ名: [[項目, 値, 備考], ...]} を作る。"""
    reset_settings()
    # 商品IDの横に添える名称（コードのコメントから拾う）
    import re as _re
    comments = {}
    try:
        for line in open(__file__, encoding='utf-8'):
            m = _re.match(r'^\s+(\d{6,8}),?\s*#\s*(.+?)\s*$', line)
            if m:
                comments.setdefault(int(m.group(1)), m.group(2))
    except Exception:
        pass
    out = {t: [['項目', '値', '備考']] for t in SETTINGS_TABS}
    for lab, tab, var, kind, desc in SETTINGS_SPEC:
        if kind in ('int', 'float', 'str', 'nutri'):
            out[tab].append([lab, _settings_default_text(var, kind), desc])
        elif kind == 'ids':
            vals = _SETTINGS_DEFAULTS[var]
            vals = sorted(vals) if isinstance(vals, (set, frozenset)) else list(vals)
            for i, v in enumerate(vals):
                out[tab].append([lab, v, comments.get(int(v), desc if i == 0 else '')])
        elif kind == 'alias':
            for a, b in _SETTINGS_DEFAULTS[var].items():
                out[tab].append([lab, f'{a}=' + '='.join(str(x) for x in b if x != a), comments.get(a, desc)])
        elif kind == 'words':
            vals = _SETTINGS_DEFAULTS[var]
            vals = sorted(vals) if isinstance(vals, (set, frozenset)) else list(vals)
            for i, v in enumerate(vals):
                out[tab].append([lab, v, desc if i == 0 else ''])
        elif kind == 'dessert_extra':
            out[tab].append([lab, '', desc + '（現在は追加なし。必要になったら、この行の値に書くか、行を足す）'])
        elif kind == 'pairs':
            for i, (k, v) in enumerate(_SETTINGS_DEFAULTS[var].items()):
                out[tab].append([lab, f'{k}={v}', desc if i == 0 else ''])
        elif kind == 'wordgroups':
            seen_g = []
            for k, grp in _SETTINGS_DEFAULTS[var].items():
                if tuple(grp) not in seen_g:
                    seen_g.append(tuple(grp))
            for i, grp in enumerate(seen_g):
                out[tab].append([lab, '='.join(grp), desc if i == 0 else ''])
        elif kind == 'idnames':
            for i, (k, v) in enumerate(_SETTINGS_DEFAULTS[var].items()):
                out[tab].append([lab, f'{k}={v}', desc if i == 0 else ''])
        elif kind == 'lookalike':
            for i, (names, _gap) in enumerate(_SETTINGS_DEFAULTS[var]):
                out[tab].append([lab, '='.join(names), desc if i == 0 else ''])
        elif kind == 'namepat':
            for i, (canon, pat) in enumerate(_SETTINGS_DEFAULTS[var]):
                out[tab].append([lab, _namepat_default_cell(canon, pat),
                                 _NAMEPAT_NOTES.get(canon, desc if i == 0 else '')])
    return out


def load_settings_csv(path):
    """設定シート1タブのCSVを [(項目, 値, 備考)] にする。見出し行（A列が『項目』）より下だけを読む。"""
    import csv
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    start = None
    for i, r in enumerate(rows[:10]):
        if r and str(r[0]).strip() == '項目':
            start = i + 1
            break
    if start is None:
        raise ValueError('見出し行（A列が「項目」）が見つかりません。別のタブを読み込んだ可能性があります')
    out = []
    for r in rows[start:]:
        r = [str(c).strip() for c in r] + ['', '', '']
        if r[0]:
            out.append((r[0], r[1], r[2]))
    return out


def apply_settings(tab_rows):
    """tab_rows: {タブ名: [(項目, 値, 備考)]}。既定値を上書きし、[(レベル, 内容)] を返す。"""
    reset_settings()
    g = globals()
    msgs = []
    by_label = {lab: (tab, var, kind) for lab, tab, var, kind, _d in SETTINGS_SPEC}
    grouped = {}
    for tab, rows in (tab_rows or {}).items():
        for lab, val, _note in rows:
            if lab in _SETTINGS_RETIRED_LABELS:
                continue
            if lab not in by_label:
                msgs.append(('注意', f'設定シート「{tab}」：項目名「{lab}」は未対応のため無視しました（項目名を書き換えていませんか）'))
                continue
            if by_label[lab][0] != tab:
                msgs.append(('注意', f'設定シート「{tab}」：項目「{lab}」は「{by_label[lab][0]}」タブの項目です。無視しました'))
                continue
            grouped.setdefault(lab, []).append(str(val).strip())
    changed = []
    for lab, vals in grouped.items():
        tab, var, kind = by_label[lab]
        vals = [v for v in vals]
        try:
            if kind in ('int', 'float', 'nutri', 'str'):
                vs = [v for v in vals if v != '']
                if not vs:
                    continue
                if len(vs) > 1:
                    msgs.append(('注意', f'設定シート「{lab}」が複数行あります。最後の値「{vs[-1]}」を使います'))
                v = vs[-1]
                if kind == 'str':
                    new = v
                else:
                    new = float(v) if (kind == 'float' or kind == 'nutri' and ('.' in v)) else int(float(v))
                    if kind == 'nutri' and var in ('NUTRI_KCAL_MIN', 'NUTRI_KCAL_MAX'):
                        new = int(new)
                if kind == 'nutri':
                    k, idx = _NUTRI_KEYS[var]
                    nb = {sl: dict(b) for sl, b in g['NUTRI_BOUNDS'].items()}
                    for sl in nb:
                        if idx is None:
                            nb[sl][k] = new
                        else:
                            lo, hi = nb[sl][k]
                            nb[sl][k] = (new, hi) if idx == 0 else (lo, new)
                    g['NUTRI_BOUNDS'] = nb
                    old = _settings_default_text(var, kind)
                else:
                    old = g[var]
                    g[var] = new
                if new != old:
                    changed.append(f'{lab}：{old} → {new}')
            elif kind == 'ids':
                items = [x for v in vals for x in _split_cells(v)]
                if not items:
                    continue
                ids = []
                for x in items:
                    ids.append(int(re.sub(r'\D', '', x)))
                d = _SETTINGS_DEFAULTS[var]
                new = type(d)(ids) if not isinstance(d, (set, frozenset)) else set(ids)
                if set(new) != set(d):
                    add, rem = sorted(set(new) - set(d)), sorted(set(d) - set(new))
                    changed.append(f'{lab}：' + (f'追加 {add} ' if add else '') + (f'削除 {rem}' if rem else ''))
                g[var] = new
            elif kind == 'alias':
                items = [x for v in vals for x in _split_cells(v)]
                if not items:
                    continue
                new = {}
                for x in items:
                    ids = [int(re.sub(r'\D', '', y)) for y in re.split(r'[=＝]', x) if re.sub(r'\D', '', y)]
                    if len(ids) >= 2:
                        new[ids[0]] = tuple(dict.fromkeys(ids))
                if new != g[var]:
                    changed.append(f'{lab}：{len(new)}件（既定は{len(g[var])}件）')
                g[var] = new
            elif kind == 'words':
                items = [x.strip() for v in vals for x in _split_cells(v)]
                if not items:
                    continue
                d = _SETTINGS_DEFAULTS[var]
                new = set(items) if isinstance(d, (set, frozenset)) else (
                    list(items) if isinstance(d, list) else tuple(items))
                if set(new) != set(d):
                    add, rem = sorted(set(new) - set(d)), sorted(set(d) - set(new))
                    changed.append(f'{lab}：' + (f'追加 {add} ' if add else '') + (f'削除 {rem}' if rem else ''))
                g[var] = new
            elif kind == 'pairs':
                new = {}
                for x in [y for v in vals for y in _lines(v)]:
                    k, _, r = x.partition('=')
                    if k.strip() and r.strip():
                        new[k.strip()] = r.strip()
                if new:
                    g[var] = new
                    changed.append(f'{lab}：{len(new)}件')
            elif kind == 'wordgroups':
                new = {}
                for x in [y for v in vals for y in _lines(v)]:
                    grp = tuple(dict.fromkeys(w.strip() for w in re.split(r'[=＝]', x) if w.strip()))
                    if len(grp) >= 1:
                        for w in grp:
                            new[w] = grp
                if new:
                    g[var] = new
                    changed.append(f'{lab}：{len(new)}語')
            elif kind == 'idnames':
                new = {}
                for x in [y for v in vals for y in _lines(v)]:
                    k, _, r = x.partition('=')
                    kd = re.sub(r'\D', '', k)
                    if kd:
                        new[int(kd)] = r.strip()
                if new:
                    g[var] = new
                    changed.append(f'{lab}：{len(new)}件')
            elif kind == 'lookalike':
                new = []
                for x in [y for v in vals for y in _lines(v)]:
                    names = [w.strip() for w in re.split(r'[=＝]', x) if w.strip()]
                    if len(names) >= 2:
                        new.append((names, 8))
                if new:
                    g[var] = new
                    changed.append(f'{lab}：{len(new)}組')
            elif kind == 'namepat':
                new, excl, bad = [], {}, []
                for x in [y for v in vals for y in _lines(v)]:
                    r = _parse_namepat_cell(x)
                    if r is None:
                        bad.append(x[:20])
                        continue
                    new.append((r[0], r[1]))
                    if r[2]:
                        excl[r[0]] = r[2]
                for b in bad:
                    msgs.append(('注意', f'設定シート「{lab}」：「{b}」は「名前=言葉,言葉」の形で読めないため無視しました'))
                if new:
                    g[var] = new
                    g[_NAMEPAT_EXCL_VAR[var]] = excl
                    _rebuild_name_regex()
                    changed.append(f'{lab}：{len(new)}件')
            elif kind == 'dessert_extra':
                items = [x.strip() for v in vals for x in _split_cells(v)]
                if items:
                    g['DESSERT_NAME_RE'] = re.compile(
                        _SETTINGS_DEFAULTS['_DESSERT_PATTERN'] + '|' + '|'.join(re.escape(x) for x in items))
                    changed.append(f'{lab}：追加 {items}')
        except Exception as e:  # noqa: BLE001
            msgs.append(('注意', f'設定シート「{lab}」の値が読めませんでした（{e}）。既定値を使います'))
    # 「既定値から変更している項目」のお知らせは画面に出さない（担当者判断・2026/11）。changed は残してある
    return msgs


def load_discontinued_csv(path):
    """設定シートのタブ「終売」のCSVを読み、{'products': [(商品ID, 商品名, 備考)], 'kw': [(名称キーワード, 備考)]} を返す。
    見出し行のA列が『商品ID』なら商品の一覧、『名称キーワード』ならレシピ名の一覧（旧形式）として読む。"""
    import csv
    with open(path, encoding='utf-8-sig', newline='') as f:
        rows = list(csv.reader(f))
    out = {'products': [], 'kw': []}
    for i, r in enumerate(rows[:10]):
        head = str(r[0]).strip() if r else ''
        if head not in ('商品ID', '名称キーワード'):
            continue
        for rr in rows[i + 1:]:
            rr = [str(c).strip() for c in rr] + ['', '', '']
            if head == '商品ID':
                if rr[0] or rr[1]:
                    out['products'].append((rr[0], rr[1], rr[2]))
            elif rr[0]:
                out['kw'].append((rr[0], rr[1]))
        return out
    raise ValueError('見出し行（A列が「商品ID」）が見つかりません。別のタブを読み込んだ可能性があります')


def apply_discontinued(parsed):
    """終売の一覧（シート）を反映する。
    ・商品の行：その商品を使うレシピ全体を代替え案から外す（商品IDまたは商品名で照合）。
    ・レシピ名の行（旧形式）：1行でもあれば、コードの既定の終売キーワードをシートの内容で置き換える。"""
    g = globals()
    msgs = []
    ids, names = set(), []
    stock_ids, plain_ids = set(), set()
    for pid, nm, _note in parsed.get('products', []):
        digits = re.sub(r'\D', '', str(pid))
        if digits:
            ids.add(int(digits))
            (stock_ids if '在庫次第' in str(_note) else plain_ids).add(int(digits))
        elif str(nm).strip():
            names.append(str(nm).strip())
    if ids or names:
        g['DISCONTINUED_PRODUCT_IDS'] = ids
        g['DISCONTINUED_PRODUCT_NAMES'] = names
        # 「在庫がなくなり次第」の行（他のタブに普通の終売としても載っているIDは除く）は、メニューで使われていても警告しない
        g['DISCONTINUED_STOCK_ONLY_IDS'] = stock_ids - plain_ids
    kws = [str(k).strip() for k, _n in parsed.get('kw', []) if str(k).strip()]
    if kws:
        old = set(_SETTINGS_DEFAULTS.get('DISCONTINUED_RECIPE_KW', ()))
        g['DISCONTINUED_RECIPE_KW'] = tuple(dict.fromkeys(kws))
        msg = f'終売の一覧（シート・レシピ名）：{len(kws)}件を、代替え案から外します'
        if old and set(kws) != old:
            add, rem = sorted(set(kws) - old), sorted(old - set(kws))
            msg += '（コードの既定値との差：' + (f'追加 {add} ' if add else '') + (f'削除 {rem}' if rem else '') + '）'
        msgs.append(('情報', msg))
    return msgs


def parse_discontinued_book_rows(rows, tab=''):
    """月ごとの『新商品・切替・値上げ・終売』シート（タブ「27年2月」など）の行から、終売の商品を拾う。
    ・B列などに「■終売」と書かれた見出しから、次の「■…」の見出しまでが終売の欄（見出しは複数あってよい）。見出しと同じ行に商品IDがあってもよい。
    ・商品ID（C列）がある行だけを終売とする。商品名だけの行（「…：見つかり次第」）は拾わない（担当者確認・2026/11）。
    ・B列に「YDのみ終売」「→ML継続」のように、MLでは使える旨があれば終売にしない（MLのチェックのため）。
    戻り値：[(商品ID, 商品名, 備考)]"""
    out, sec = [], None
    for r in rows:
        r = [_nfkc(str(c)).strip() for c in list(r)] + [''] * 6
        head = next((c for c in r[:3] if c.startswith('■')), None)
        if head is not None:
            sec = head.replace('■', '').strip()
            # 見出しと同じ行に商品が書かれていることがある（「■終売｜メーカー｜商品ID｜商品名」）ので、continueしない
        if sec != '終売':
            continue
        pid = r[2]
        if not re.fullmatch(r'\d{5,8}', pid):
            continue
        mark = r[1]
        if re.search(r'YD.*のみ|継続', mark):
            continue
        tag = '【在庫次第】' if re.search(r'在庫.*次第', ''.join(r)) else ''
        out.append((pid, r[4], (tag + mark + ' ' + tab).strip()))
    return out


def _disc_name_match(sheet_name, prod_name):
    a, b = _nfkc(re.sub(r'[☆★\s]', '', str(sheet_name))), _nfkc(re.sub(r'[☆★\s]', '', str(prod_name)))
    if len(a) < 4 or len(b) < 4:
        return a == b
    return a in b or b in a


_DISC_RECIPE_CACHE = {}


def _recipe_has_disc_product(data, name):
    """レシピ（過去メニューの履歴にあるもの）が、終売の商品を使っているか。"""
    if not (DISCONTINUED_PRODUCT_IDS or DISCONTINUED_PRODUCT_NAMES) or data is None:
        return False
    hist = getattr(data, 'history', None)
    if not hist:
        return False
    key = (id(hist), name, tuple(sorted(DISCONTINUED_PRODUCT_IDS)), tuple(DISCONTINUED_PRODUCT_NAMES))
    if key in _DISC_RECIPE_CACHE:
        return _DISC_RECIPE_CACHE[key]
    hit = False
    ids = (hist.get('recipe_prod_ids') or {}).get(name, set())
    if ids & DISCONTINUED_PRODUCT_IDS:
        hit = True
    elif DISCONTINUED_PRODUCT_NAMES:
        for pn in (hist.get('recipe_products') or {}).get(name, ()):
            if any(_disc_name_match(sn, pn) for sn in DISCONTINUED_PRODUCT_NAMES):
                hit = True
                break
    if len(_DISC_RECIPE_CACHE) > 20000:
        _DISC_RECIPE_CACHE.clear()
    _DISC_RECIPE_CACHE[key] = hit
    return hit


def _disc_usage_checks(data):
    """切替リスト（新商品・終売ブック）の「■終売」欄にある商品が、今月のメニューに使われていないか。使われていれば警告に出す。
    メニューの商品名に「※終売後、◯◯にてお届けいたします」とあるものは、終売扱いしない。"""
    if not (DISCONTINUED_PRODUCT_IDS or DISCONTINUED_PRODUCT_NAMES):
        return
    try:
        found = {}
        for shoku_dict in (data.shoku, data.shoku_night):
            for month, shoku in shoku_dict.items():
                if shoku is None or not len(shoku):
                    continue
                pids = pd.to_numeric(shoku['商品ID'], errors='coerce')
                for pid, nm, md in zip(pids, shoku['商品名'].astype(str), shoku['md']):
                    if re.search(r'終売後|在庫.*次第', _nfkc(nm)):   # 商品名に「※終売後、◯◯にてお届けいたします」「※在庫がなくなり次第、◯◯に切り替えとなります」とあるもの＝後継品が届くので終売扱いしない（担当者判断・2026/11）
                        continue
                    if not pd.isna(pid) and int(pid) in DISCONTINUED_STOCK_ONLY_IDS:
                        continue
                    hit = (not pd.isna(pid) and int(pid) in DISCONTINUED_PRODUCT_IDS) or any(
                        _disc_name_match(sn, nm) for sn in DISCONTINUED_PRODUCT_NAMES)
                    if hit and isinstance(md, tuple):
                        found.setdefault((nm, md[0]), set()).add(md[1])
        for (nm, month), days in sorted(found.items(), key=lambda x: (x[0][1], x[0][0])):
            ds = '・'.join(f'{month}/{d}' for d in sorted(days))
            data.master_checks.append(('警告', f'終売の商品「{nm}」が、メニューで使われています（{ds}）'))
    except Exception as ex:  # noqa: BLE001
        data.master_checks.append(('注意', f'終売の商品の使用確認の途中でエラーが出ました（{ex}）'))


def _master_gap_checks(data):
    """マスタ・設定の不備を data.master_checks に追加する（違反としては数えず、画面の先頭に出す）。
    ①商品枠で「商品枠外」とされた商品がその月のメニューで使われている
    ②商品枠に載っている商品のIDがメニューに1度も出ないのに、商品名が似た別IDの商品が使われている
      （ピーマン肉詰めフライのような『IDの登録違い』を見つけるため）"""
    try:
        for month in sorted(data.product_frames or {}):
            fr = data.product_frames.get(month) or []
            frames_ids = set()
            for e in fr:
                frames_ids |= _pid_set(e['pids']) if e['pids'] else set()
            used_ids, names_by_id = {}, {}
            for shoku_dict in (data.shoku, data.shoku_night):
                shoku = shoku_dict.get(month)
                if shoku is None or not len(shoku):
                    continue
                sub = shoku[shoku['isDX']]
                for pid, nm, md in zip(pd.to_numeric(sub['商品ID'], errors='coerce'), sub['商品名'].astype(str), sub['md']):
                    if pd.isna(pid):
                        continue
                    pid = int(pid)
                    used_ids.setdefault(pid, set()).add(md)
                    names_by_id[pid] = nm
            for e in fr:
                pids = _pid_set(e['pids']) if e['pids'] else set()
                if not pids:
                    continue
                name = e['name']
                hit = [i for i in pids if i in used_ids]
                if e['out_of_frame']:
                    if hit:
                        n = sum(len(used_ids[i]) for i in hit)
                        data.master_checks.append(('注意', f'{month}月の商品枠で「商品枠外」とされている「{name}」が、'
                                                           f'メニューで{n}日使われています'))
                    continue
                if hit:
                    continue
                core = re.sub(r'[☆★【】\[\]()（）0-9０-９.,gGkKｇ×xX個枚切本パック入り袋kg]+', '', str(name))
                core = core.replace('自然解凍', '').replace('要加熱', '')
                if len(core) < 4:
                    continue
                cands = sorted({nm for i, nm in names_by_id.items() if i not in frames_ids and core in nm})
                if cands:
                    data.master_checks.append(('注意', f'{month}月の商品枠「{name}」（ID {e["pid"]}）はメニューに出ていませんが、'
                                                       f'同じ名前の別IDの商品が使われています：{"／".join(cands[:2])}。'
                                                       f'商品IDの登録違いの可能性があります'))
    except Exception as ex:  # noqa: BLE001
        data.master_checks.append(('注意', f'マスタ確認の途中でエラーが出ました（{ex}）'))


def run_all_checks(xlsx_path, night_csv_paths=None, day_csv_paths=None, veg_master_path=None,
                    seasoning_csv_path=None, fried_master_path=None, ai_client=None,
                    history_csv_paths=None, size='M', product_frame_paths=None, settings_paths=None,
                    veg_tier_path=None, discontinued_book=None):
    data = load_workbook_data(xlsx_path, night_csv_paths, day_csv_paths, veg_master_path,
                               seasoning_csv_path, fried_master_path, history_csv_paths, size,
                               product_frame_paths=product_frame_paths, settings_paths=settings_paths,
                               veg_tier_path=veg_tier_path, discontinued_book=discontinued_book)
    data.ai_client = ai_client
    frames = []
    # デザートは差し替え候補に一切出さない（昼夜とも。担当者判断・2026/11）：全ルールの実行中ずっと除外を有効にする。
    # （以前は夜の行だけ、デザートが出た行を後から作り直していたため、ルール内の提案の重複回避とずれることがあった）
    _DESSERT_CTX['data'] = data
    for label, fn in ALL_RULES:
        try:
            result = fn(data)
        except Exception as e:
            data.warnings.append(f'{label} の判定中にエラーが発生しスキップしました（{e}）')
            continue
        if isinstance(result, tuple):
            for r in result:
                if len(r):
                    frames.append(r.reindex(columns=cols_std))
        else:
            if len(result):
                frames.append(result.reindex(columns=cols_std))
    _DESSERT_CTX['data'] = None
    _master_gap_checks(data)
    _disc_usage_checks(data)
    _seasoning_alerts(data)
    if frames:
        combined = pd.concat(frames, ignore_index=True)
        combined['No'] = combined['No'].astype(int)
        # 「曜日」を「昼夜」に置き換え、日付順（同日内は No 順）に並べる（ユーザー指定）
        combined['昼夜'] = combined.apply(_derive_slot, axis=1)
        combined = _apply_premium_lunch_note(combined, data)
        combined = _apply_near_fallback_note(combined, data)
        combined = _apply_flyer_note(combined, data)
        combined['_k'] = combined['日付'].map(_date_sort_key)
        slot_order = {'昼': 0, '昼夜': 1, '夜': 2, '-': 3}
        combined['_s'] = combined['昼夜'].map(lambda x: slot_order.get(x, 9))
        # 並びは日付 → 昼夜 → No のみ（重要度は使わない・列も出さない：ユーザー指定）
        combined = (combined.sort_values(['_k', '_s', 'No'])
                            .drop(columns=['_k', '_s', '曜日'])
                            .reindex(columns=OUT_COLS)
                            .reset_index(drop=True))
    else:
        combined = pd.DataFrame(columns=OUT_COLS)
    n_days = len(set(r[0] for r in data.rows)) if data.rows else 0
    summary = {
        'months': data.months,
        'n_days': n_days,
        'total': len(combined),
        'by_rule': combined['No'].value_counts().sort_index().to_dict() if len(combined) else {},
        'warnings': data.warnings,
        'master_checks': list(data.master_checks),
    }
    return combined, summary


RULE_NAME_JP = {
    1: 'メイン/サブ商材1週間', 2: '見た目酷似1週間+月2回', 3: '挽肉のメイン/サブ重複',
    4: 'コロッケ間隔', 5: '鶏豚牛のメイン/サブ重複', 6: '同一食材の複数レシピ重複／メニュー名の野菜名被り',
    7: '大豆系は半日空ける', 8: '食材と調味料の中身被り／メニュー名の味付けワード被り', 9: '同じ色の野菜が2日連続',
    10: '単一食材メニュー1週間', 11: '自然解凍1品', 12: '当日揚げ3品まで',
    13: '盛付工数3工程まで', 14: '栄養素基準（月平均）', 15: '健康食材 週1回以上',
    16: '固形は2種まで（メイン・サブメイン・副菜1）', 17: '赤・黄・緑を使用（黄は常にクリア）', 18: '1食の重量下限（平日昼は除く）',
    19: '同じ調味料のみの味付け禁止', 20: 'だし味付け1品以上', 21: '禁止食材・調味料',
    22: '魚メニュー3日に1回', 23: '食べにくさチェック', 24: '白和えの分類',
    25: 'かぼちゃ週1回', 26: 'かにのふわふわ5日以上', 27: 'FD専用商材・★月内使用回数クオータ',
    28: '本日の魚料理は夜（平日換算2回以上）', 29: 'おまかせ月2回以上', 30: '野菜の使用間隔',
    31: 'マッシュ系同日重複', 32: '商品枠クオータ（月ごとの商品枠シート）', 36: 'コロッケとクリームコロッケ',
    37: '1食内で大豆・豆腐系レシピが複数使用', 38: '葉物＋バターの炒め物の間隔',
    39: '主菜の同じ商材（ハンバーグなど）を昼夜で続けない',
    40: '片栗粉でとろみの付いた煮物は1食に1品まで',
}


def write_report(combined, n_days, out_path):
    """違反候補リスト／サマリー／チェックフローの3シートで出力する。
    ・「曜日」ではなく「昼夜」列を出す（ユーザー指定）。
    ・重要度は使わない（列も色分けも無し）。並びは日付順のみ（ユーザー指定）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    out = combined.copy() if len(combined) else pd.DataFrame(columns=OUT_COLS)
    if '重要度' in out.columns:
        out = out.drop(columns=['重要度'])
    out = out.reindex(columns=OUT_COLS)
    if len(out):
        # 日付順 → 同日内は 昼 → 昼夜 → 夜 → No順
        slot_order = {'昼': 0, '昼夜': 1, '夜': 2, '-': 3}
        out['_k'] = out['日付'].map(_date_sort_key)
        out['_s'] = out['昼夜'].map(lambda x: slot_order.get(x, 9)) if '昼夜' in out.columns else 0
        out = out.sort_values(['_k', '_s', 'No']).drop(columns=['_k', '_s']).reset_index(drop=True)
    wb = Workbook()
    H = Font(name='Meiryo', bold=True, color='FFFFFF', size=10)
    HF = PatternFill('solid', fgColor='C0703B')
    SUB = Font(name='Meiryo', bold=True, size=11, color='C0703B')
    BODY = Font(name='Meiryo', size=10)
    # 月替わりが分かるよう、月ごとに薄い縞をつける（重要度の色分けは廃止）
    MONTHFILL = PatternFill('solid', fgColor='FBF6F0')
    thin = Side(style='thin', color='D9C9B5')
    BORD = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr(ws, n, row=1):
        for c in range(1, n + 1):
            cc = ws.cell(row, c)
            cc.font = H
            cc.fill = HF
            cc.border = BORD
            cc.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws = wb.active
    ws.title = '違反候補リスト'
    ws.merge_cells('A1:G1')
    ws['A1'] = '■ お弁当メニュー違反チェック結果（食材チェックAI）'
    ws['A1'].font = Font(name='Meiryo', bold=True, size=13, color='C0703B')
    ws.append([])
    ws.append(OUT_COLS)
    hdr(ws, len(OUT_COLS), row=3)
    months_seen = []
    for _, r in out.iterrows():
        ws.append([r.get(c) for c in OUT_COLS])
        mth = _date_sort_key(r.get('日付'))[0]
        if mth not in months_seen:
            months_seen.append(mth)
    for i, row in enumerate(ws.iter_rows(min_row=4, max_row=ws.max_row)):
        mth = _date_sort_key(row[0].value)[0]
        striped = months_seen.index(mth) % 2 == 1 if mth in months_seen else False
        for cell in row:
            cell.font = BODY
            cell.border = BORD
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            cell.fill = MONTHFILL if striped else PatternFill()
    if ws.max_row < 4:
        ws.append(['(違反候補なし)'])
    ws.freeze_panes = 'A4'
    for col, w in zip('ABCDEFG', [8, 6, 5, 24, 44, 30, 38]):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet('サマリー')
    ws2['A1'] = '検出サマリー'
    ws2['A1'].font = SUB
    ws2.append([])
    ws2.append(['ルール', '検出件数', '内訳（月別）'])
    hdr(ws2, 3, row=3)
    if len(out):
        for no in sorted(out['No'].unique()):
            s = out[out['No'] == no]
            by_m = {}
            for v in s['日付']:
                by_m[_date_sort_key(v)[0]] = by_m.get(_date_sort_key(v)[0], 0) + 1
            sv = ' / '.join(f'{m}月 {c}件' for m, c in sorted(by_m.items()))
            ws2.append([f'No.{no} {RULE_NAME_JP.get(no, "")}', len(s), sv])
    for row in ws2.iter_rows(min_row=4, max_row=ws2.max_row):
        for cell in row:
            cell.font = BODY
            cell.border = BORD
            cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws2.append([])
    ws2.append(['合計', len(out), f'検査日数 {n_days}日'])
    ws2.cell(ws2.max_row, 1).font = Font(name='Meiryo', bold=True, size=10)
    for col, w in zip('ABC', [30, 12, 28]):
        ws2.column_dimensions[col].width = w
    ws3 = wb.create_sheet('チェックフロー')
    ws3['A1'] = '食材チェックAI 処理フロー'
    ws3['A1'].font = Font(name='Meiryo', bold=True, size=13, color='C0703B')
    ws3.append([])
    flow = [('① ルール・マスタ内蔵', '構成ルールと、野菜マスタ(色)/調味料マスタ/当日揚げ・禁止食材マスタ/FDメニュールールを保持'),
            ('② 入力', 'メニューワークブック＋食材CSV（昼/夜）＋各マスタファイル'),
            ('③ 展開・紐づけ', '日×昼夜×5ポジションに分解→商品ID単位で食材を紐づけ→マスタで色/系統/調理法に変換'),
            ('④ ルール適用', '基礎調味料は除外（基礎野菜は対象）、枠タイトル付きメニュー名は名寄せ、備品/水は除外'),
            ('⑤ 出力', '違反候補のみを日付順に抽出（日付・昼夜・No・ルール・該当箇所・理由・代替え案）'
                       '※重要度は付けず、代替え案はレシピ（メニュー）名で提示')]
    for a, b in flow:
        ws3.append([a, b])
        for c in (1, 2):
            ws3.cell(ws3.max_row, c).font = BODY
            ws3.cell(ws3.max_row, c).alignment = Alignment(vertical='top', wrap_text=True)
    ws3.column_dimensions['A'].width = 22
    ws3.column_dimensions['B'].width = 78
    wb.save(out_path)
