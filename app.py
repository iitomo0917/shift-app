"""
眼鏡店7店舗向け シフト作成・最適化Webアプリ
Streamlit + Google OR-Tools (CP-SAT)

起動: streamlit run app.py
"""

from __future__ import annotations

import time

import pandas as pd
import streamlit as st

import utils
from optimizer import SolveResult, solve_shift

st.set_page_config(page_title="眼鏡店シフト最適化", layout="wide")


# ---------------------------------------------------------------------------
# セッション初期化
# ---------------------------------------------------------------------------
def init_state():
    if "staff_df" not in st.session_state:
        # Googleスプレッドシートに保存済みのスタッフ名簿があればそれを使う。
        # (2026/12修正: 読み込みが例外で失敗した場合はデフォルト名簿を「表示」
        # だけに使い、staff_roster_load_ok=False を立てて、Tab2の自動保存が
        # このデフォルト名簿を誤ってシートへ書き戻さないようにする。保存データが
        # 本当に0件だった場合(初回利用時など)は正常系としてデフォルト名簿を使う。)
        try:
            loaded_staff_df = utils.load_staff_roster()
            st.session_state.staff_roster_load_ok = True
        except Exception:
            loaded_staff_df = None
            st.session_state.staff_roster_load_ok = False
        st.session_state.staff_df = (
            loaded_staff_df if loaded_staff_df is not None and not loaded_staff_df.empty else utils.default_staff_df()
        )
    if "requests_df" not in st.session_state:
        # 実際の読み込みは対象月度が確定した後(サイドバー処理内)に月度別ファイルから
        # 行う。ここでは空の雛形とし、requests_df_period を None にしておくことで
        # 「まだこの期間用のデータを読み込んでいない」ことを示す。
        st.session_state.requests_df = utils.default_requests_df()
        st.session_state.requests_df_period = None
    if "solve_result" not in st.session_state:
        st.session_state.solve_result = None
        st.session_state.solve_result_period = None
        # ローカル保存済みの最適化結果があれば、後続のdates_df確定後に復元を試みる
        # (この時点ではまだ対象期間が確定していないため、読み込みだけ行っておく)。
        loaded_shift_df, loaded_meta = utils.load_shift_result_from_disk()
        st.session_state._pending_shift_restore = (
            (loaded_shift_df, loaded_meta) if loaded_shift_df is not None else None
        )
    if "manual_shift_wide" not in st.session_state:
        st.session_state.manual_shift_wide = None
    if "manual_shift_wide_initial" not in st.session_state:
        st.session_state.manual_shift_wide_initial = None
    if "period" not in st.session_state:
        pending = st.session_state.get("_pending_shift_restore")
        if pending and pending[1].get("year") and pending[1].get("month"):
            st.session_state.period = (int(pending[1]["year"]), int(pending[1]["month"]))
        else:
            st.session_state.period = (2026, 9)
    if "special_closure_labels" not in st.session_state:
        st.session_state.special_closure_labels = []
    if "special_closure_reasons" not in st.session_state:
        # 特別休業日ごとの理由(例: 「年末年始」「計画年休」「希望休」)。
        # {日付ラベル(例: "12/29(火)"): 理由文字列} の形で保持する。
        # 未設定の日は utils.DEFAULT_SPECIAL_CLOSURE_LABEL(汎用理由)を使う。
        st.session_state.special_closure_reasons = {}
    if "forced_open_labels" not in st.session_state:
        # 本来は定休日(毎週水曜・最終火曜以外の火曜)だが、今回は臨時で
        # 営業する日(例: 年末年始明けの1/5・1/6)。
        st.session_state.forced_open_labels = []
    if "forced_open_reasons" not in st.session_state:
        st.session_state.forced_open_reasons = {}
    if "special_days_period" not in st.session_state:
        # 特別休業日・臨時営業日の設定を、最後にどの月度分をセッションへ
        # 読み込んだか(=ディスクとの同期状態)を追跡する。None は未読み込み。
        st.session_state.special_days_period = None
    if "priority_periods" not in st.session_state:
        # 重点配置期間(特定期間・特定店舗で正社員/嘱託(/店長)を極力休ませない設定)。
        # 月度に紐付かず全期間共通のため、セッション開始時に一度だけ読み込む。
        #
        # (2026/11修正: 以前は読み込み失敗時に空リストをそのままセットしていたため、
        # 起動直後の読み込みがAPIの一時的なエラー等で失敗した場合、その空リストを
        # 基準に「＋追加」「削除」操作が全件置換保存を行い、既存の重点配置期間が
        # すべて消えてしまう不具合があった。読み込みの成否を
        # priority_periods_load_ok に記録し、失敗時はTab1側で追加・削除の保存操作
        # 自体を無効化する。)
        try:
            st.session_state.priority_periods = utils.load_priority_periods()
            st.session_state.priority_periods_load_ok = True
        except Exception:
            st.session_state.priority_periods = []
            st.session_state.priority_periods_load_ok = False


init_state()


def recompute_allowed_stores(staff_df: pd.DataFrame) -> pd.DataFrame:
    """emp_type・部署固定ルール・他店舗ヘルプ許可フラグから allowed_stores を再計算する。

    店長は「他店舗ヘルプ許可」チェックボックスの値に関わらず、常に can_help=False・
    home_store 1店舗のみに強制する（ハード制約の二重保証）。パート、および
    custom_allowed_stores(若松・竹内など個別に勤務可能店舗が限定されたスタッフ)は、
    主所属店舗がそれぞれの勤務可能店舗と矛盾しないよう補正する。
    """
    df = staff_df.copy()

    df.loc[df["emp_type"] == "店長", "can_help"] = False

    def _fix_home_store(row):
        if row["emp_type"] == "パート" and row.get("part_role"):
            allowed = utils.PART_ROLE_ALLOWED_STORES.get(row["part_role"], [])
            if allowed and row["home_store"] not in allowed:
                return allowed[0]
        custom = row.get("custom_allowed_stores")
        if isinstance(custom, list) and len(custom) > 0 and row["home_store"] not in custom:
            return custom[0]
        return row["home_store"]

    df["home_store"] = df.apply(_fix_home_store, axis=1)
    df["allowed_stores"] = df.apply(utils.derive_allowed_stores, axis=1)
    return df


# ---------------------------------------------------------------------------
# サイドバー
# ---------------------------------------------------------------------------
st.sidebar.title("設定")

# 年・月の各ウィジェットは明示的な key で Streamlit にネイティブに状態管理させる。
# 以前は index=/value= に st.session_state.period (=ウィジェット自身の出力から
# 都度再計算される値) を渡していたため、非keyウィジェットの自動生成IDが
# 再実行のたびに変化し、2回目以降の月度切り替えが正しく反映されない不安定な
# フィードバックループが発生していた(test_shift_integrity.pyで検出)。
if "sidebar_year" not in st.session_state:
    st.session_state.sidebar_year = st.session_state.period[0]
if "sidebar_month" not in st.session_state:
    st.session_state.sidebar_month = st.session_state.period[1]

year = st.sidebar.number_input("対象年", min_value=2020, max_value=2100, key="sidebar_year")
month = st.sidebar.selectbox(
    "対象月",
    options=list(range(1, 13)),
    format_func=lambda m: f"{m}月度",
    key="sidebar_month",
)
st.session_state.period = (year, month)

period_dates = utils.get_period_dates(year, month)
period_label = f"{year}年{month}月度 ({period_dates[0].month}/{period_dates[0].day}〜{period_dates[-1].month}/{period_dates[-1].day})"

# 特別休業日(お盆・年末年始等)・臨時営業日の選択は Tab1 のウィジェットで行うが、
# dates_df の計算(このすぐ下)より前に値を読む必要があるため、ここでは
# 前回までにセッションへ保存された選択値を読み出すだけにする(Streamlitの
# ウィジェットは key を通じて session_state と自動同期されるため、この
# パターンで安全に「後で描画するウィジェットの値を先に使う」ことができる)。
special_closure_labels_all = [
    f"{d.month}/{d.day}({wd})" for d, wd in zip(period_dates, [utils.WEEKDAY_JP[d.weekday()] for d in period_dates])
]
special_closure_label_to_date = dict(zip(special_closure_labels_all, period_dates))
date_to_special_closure_label = {d: l for l, d in special_closure_label_to_date.items()}

# 対象月を切り替えた場合は、セッション上に残っている(別の月度の)選択値を
# そのまま使わず、この月度分の保存済み設定をディスクから読み込み直す。
# これにより、月をまたいで先行入力した特別休業日・臨時営業日の設定が、
# プルダウンを元の月に戻しても失われないようにしている
# (kyuka_requests_*.csvと同様、月度ごとに専用のファイルへ保存する方式)。
#
# (2026/11修正: 以前はutils.load_special_daysが接続エラーを握りつぶして空の
# 設定を返していたため、この読み込みが一時的なAPIエラーで失敗したタイミングで
# 月度を切り替えると、下の自動保存ブロックが「空の設定」を正しい内容として
# そのままGoogleスプレッドシートへ上書きしてしまい、既存の設定が消える不具合が
# あった。読み込みを例外処理で囲み、失敗時は _special_days_load_failed を立てて
# 下の自動保存ブロックを必ずスキップするようにした。また special_days_period を
# 更新しないため、次回の再実行時に自動的に読み込みを再試行する。)
_special_days_load_failed = False
if st.session_state.special_days_period != (year, month):
    try:
        _loaded_special_closure_map, _loaded_forced_open_map = utils.load_special_days(year, month)
    except Exception as e:
        _special_days_load_failed = True
        st.sidebar.warning(
            "特別休業日・臨時営業日の設定の読み込みに失敗しました。表示内容が実際の"
            "保存内容と異なっている可能性があるため、今回はこの画面での自動保存を"
            f"行っていません。少し操作し直すか、画面を再読み込みしてください。(詳細: {e})"
        )
    else:
        st.session_state.special_closure_labels = [
            date_to_special_closure_label[d]
            for d in _loaded_special_closure_map
            if d in date_to_special_closure_label
        ]
        st.session_state.special_closure_reasons = {
            date_to_special_closure_label[d]: r
            for d, r in _loaded_special_closure_map.items()
            if d in date_to_special_closure_label
        }
        st.session_state.forced_open_labels = [
            date_to_special_closure_label[d] for d in _loaded_forced_open_map if d in date_to_special_closure_label
        ]
        st.session_state.forced_open_reasons = {
            date_to_special_closure_label[d]: r
            for d, r in _loaded_forced_open_map.items()
            if d in date_to_special_closure_label
        }
        st.session_state.special_days_period = (year, month)

special_closure_map: dict = {
    special_closure_label_to_date[l]: st.session_state.special_closure_reasons.get(
        l, utils.DEFAULT_SPECIAL_CLOSURE_LABEL
    )
    for l in st.session_state.special_closure_labels
    if l in special_closure_label_to_date
}
forced_open_map: dict = {
    special_closure_label_to_date[l]: st.session_state.forced_open_reasons.get(l, utils.DEFAULT_FORCED_OPEN_LABEL)
    for l in st.session_state.forced_open_labels
    if l in special_closure_label_to_date
}

# Tab1のウィジェット操作(選択の追加・削除、理由の変更)を、保存ボタン不要で
# その場でGoogleスプレッドシートへ反映する(自動保存。kyuka_requestsの管理者編集と
# 同じ方針)。ただし、このブロックは対象月度が変わっていない限りスクリプトの
# 再実行のたびに(=他のフォーム操作やボタン押下のたびに)毎回通過するため、
# 実際に値が変化した場合のみ保存するようガードする(無条件に保存すると、
# Googleスプレッドシートへの書き込みAPIが短時間に大量に呼ばれ、利用制限
# エラー(APIError)を引き起こしてしまうため)。
#
# このブロックは(対象月度を変えない限り)アプリ操作のたびに必ず通過するため、
# 以前は保存呼び出しを例外処理なしで直接行っていた。Googleスプレッドシート側の
# 一時的なAPIエラー・レート制限・Secrets未設定などで保存が1回でも失敗すると、
# 例外がそのまま画面全体のクラッシュとなり、かつ_special_days_last_savedが
# 更新されないまま(=保存未完了のまま)フリーズするため、ページを再読み込みすると
# 「設定した特別休業日・臨時営業日が消えてしまった(記憶されていない)」ように
# 見える不具合があった。保存を try/except で囲み、失敗時は画面をクラッシュさせず
# 警告表示のみにとどめ、_special_days_last_savedも更新しない(次回の再実行時に
# 自動的に再試行される)よう修正した。
#
# (2026/11修正: _special_days_load_failed が立っている回(=上のブロックで月度
# 切り替えに伴う読み込みが失敗した回)は、special_closure_map/forced_open_mapが
# 「読み込み失敗前のセッション内容」のままで信頼できないため、自動保存を必ず
# スキップする。special_days_periodを更新していないため、次回の再実行時に
# 読み込みから自動的にやり直され、読み込みが成功した回にのみ改めて保存される。)
_special_days_snapshot = (year, month, special_closure_map, forced_open_map)
if not _special_days_load_failed and st.session_state.get("_special_days_last_saved") != _special_days_snapshot:
    try:
        utils.save_special_days(year, month, special_closure_map, forced_open_map)
        st.session_state._special_days_last_saved = _special_days_snapshot
    except Exception as e:
        st.sidebar.warning(
            "特別休業日・臨時営業日の設定をGoogleスプレッドシートへ保存できませんでした。"
            f"画面を閉じると設定が失われる可能性があります。(詳細: {e})"
        )

dates_df = utils.classify_days(
    period_dates, special_closure_dates=special_closure_map, forced_open_dates=forced_open_map
)
st.sidebar.markdown(f"**シフト期間:** {period_label}")

# 対象期間(月度)を切り替えた場合、直前まで保持していた最適化結果は別の月度の
# ものであり、この期間にはそのまま使えない(店舗別日別シフト表の日付列と
# 噛み合わなくなり、シフト結果タブでクラッシュする原因になっていた)。
# 期間が一致しない場合は「未計算」の状態に戻す(=タブ3は「最適化を実行してください」
# の案内表示になる)。
if st.session_state.solve_result is not None and st.session_state.get("solve_result_period") != (year, month):
    st.session_state.solve_result = None
    st.session_state.solve_result_period = None
    st.session_state.manual_shift_wide = None
    st.session_state.manual_shift_wide_initial = None

# ローカル保存済みの最適化結果を、対象期間確定後に一度だけ復元する
# (別ブラウザ・別端末からのアクセス時や再起動時でも、保存内容がこの期間と
# 一致していれば「最適化を実行」を押さずにシフト結果タブが表示される)。
if st.session_state.solve_result is None and st.session_state.get("_pending_shift_restore"):
    _loaded_shift_df, _loaded_meta = st.session_state._pending_shift_restore
    if _loaded_meta.get("year") == year and _loaded_meta.get("month") == month and not _loaded_shift_df.empty:
        _restored_staff_df = recompute_allowed_stores(st.session_state.staff_df)
        _restored_summary = utils.build_simple_staff_summary(_loaded_shift_df, _restored_staff_df, dates_df)
        st.session_state.solve_result = SolveResult(
            status_name=_loaded_meta.get("status_name", "RESTORED"),
            is_feasible=True,
            shift_df=_loaded_shift_df,
            shortages=[],
            staff_summary_df=_restored_summary,
            objective_value=float(_loaded_meta.get("objective_value", 0.0)),
            solver_wall_time=float(_loaded_meta.get("solver_wall_time", 0.0)),
            quota_overflow_alerts=[],
        )
        st.session_state.solve_result_period = (year, month)
        _wide = utils.build_manual_shift_wide(_loaded_shift_df, dates_df)
        st.session_state.manual_shift_wide = _wide.copy()
        st.session_state.manual_shift_wide_initial = _wide.copy()
    st.session_state._pending_shift_restore = None

# 希望休・有休データは月度ごとに完全に独立した「追記型ログ」で管理する(タブ2参照)。
# 全スタッフ分のテーブルをまるごと1ファイルへ上書き保存していた旧方式は、
# 別ブラウザ/別端末からの同時申請と衝突すると互いのデータを消してしまう恐れが
# あったため廃止した。ここでは画面の再実行のたびに必ずログから最新状態を
# 再構築するため、他のスタッフが直前に送信した申請も常に反映される。
#
# この呼び出しは(対象月度が変わっていなくても)画面操作のたびに必ず実行される
# ため、Googleスプレッドシート側の一時的なAPIエラー・レート制限(例: 短時間に
# 操作が集中した場合の「Quota exceeded」)が起きると、例外処理なしでは画面全体が
# クラッシュしてしまっていた。try/exceptで囲み、失敗時は直前に読み込めていた
# requests_dfをそのまま保持して画面を継続表示し、警告のみ表示するよう修正した
# (特別休業日・臨時営業日の自動保存で行った修正と同じ方針)。
try:
    st.session_state.requests_df = utils.load_current_requests(year, month, st.session_state.staff_df)
    st.session_state.requests_df_period = (year, month)
except Exception as e:
    st.sidebar.warning(
        "希望休・有給データの最新状態をGoogleスプレッドシートから取得できませんでした。"
        f"前回表示できていた内容のまま続行します。(詳細: {e})"
    )

closed_days_count_sidebar = int((~dates_df["is_business_day"]).sum())
special_closure_count_sidebar = int(dates_df["is_special_closure"].sum())
forced_open_count_sidebar = int(dates_df["is_forced_open"].sum())
# 個別公休枠＝シフト期間内の営業日のうち、火曜日・水曜日にあたる日数。
# (2026/11: 経営者との確認により、「個別公休1日＋臨時営業日の振替」という
# 旧計算式を廃止し、この定義に統一した。定休日は基本的に火・水に設定されて
# いるため、この枠は「その月の最終火曜日(短縮営業)」や「臨時営業日の設定で
# 定休日から営業日に変わった火・水」の日数と自動的に一致し、臨時営業日の
# 振替休日も自動的にこの枠に含まれる。optimizer.py側でも全く同じ定義で
# 真のハード制約として計算しており、ここは画面表示用に同じ値を再現している。)
individual_off_quota_sidebar = utils.individual_off_quota(dates_df)
base_workdays_sidebar = len(period_dates) - closed_days_count_sidebar - individual_off_quota_sidebar
st.sidebar.metric(
    "店長・正社員 個別公休枠(自動計算)",
    f"{individual_off_quota_sidebar}日",
    help=(
        f"総定休日数({closed_days_count_sidebar}日 ※特別休業日{special_closure_count_sidebar}日・"
        f"臨時営業日{forced_open_count_sidebar}日を反映済み) に加えて、"
        f"営業日のうち火・水にあたる日数({individual_off_quota_sidebar}日、臨時営業日の振替分を含む)を"
        "個別公休としてハード制約で確保します。"
        f"基準出勤日数は {len(period_dates)}日 − {closed_days_count_sidebar}日 − "
        f"{individual_off_quota_sidebar}日 = {base_workdays_sidebar}日です"
        "(絶対休・有給申請を使った分はさらにここから減ります)。"
    ),
)
time_limit_sec = st.sidebar.slider("最適化 計算時間上限(秒)", min_value=10, max_value=180, value=60, step=10)

st.sidebar.markdown("---")
run_clicked = st.sidebar.button("🚀 最適化を実行", type="primary", width="stretch")

st.sidebar.markdown("---")
st.sidebar.caption(
    "社長は現場出勤ゼロが絶対要件のため、スタッフマスタ・シフト変数の"
    "いずれにも一切登場しません（そもそもデータとして保持していません）。"
)

if run_clicked:
    staff_df = recompute_allowed_stores(st.session_state.staff_df)
    with st.spinner("シフトを最適化しています…"):
        result = solve_shift(
            dates_df=dates_df,
            staff_df=staff_df,
            requests_df=st.session_state.requests_df,
            time_limit_sec=time_limit_sec,
            priority_periods=st.session_state.get("priority_periods", []),
        )
    st.session_state.solve_result = result
    st.session_state.solve_result_period = (int(year), int(month))
    if result.is_feasible:
        st.sidebar.success(
            f"完了: {result.status_name} (不足アラート {len(result.shortages)}件、"
            f"個別公休枠超過アラート {len(result.quota_overflow_alerts)}件)"
        )
        # 新しい最適化結果が出るたびに、手動編集用のワイド表を初期化する
        # (=以前の手動調整はリセットされる。個別にリセットしたい場合は
        # タブ3の「手動変更をリセット」ボタンで初期状態に戻せる)。
        manual_wide = utils.build_manual_shift_wide(result.shift_df, dates_df)
        st.session_state.manual_shift_wide = manual_wide.copy()
        st.session_state.manual_shift_wide_initial = manual_wide.copy()
    else:
        st.sidebar.error(f"求解失敗: {result.status_name}")
        st.session_state.manual_shift_wide = None
        st.session_state.manual_shift_wide_initial = None


# ---------------------------------------------------------------------------
# タブ
# ---------------------------------------------------------------------------
tab1, tab2, tab3, tab4 = st.tabs(
    ["📅 カレンダー・有給可能日設定", "👥 スタッフ・希望休設定", "📋 シフト結果・警告", "📤 エクスポート"]
)

# --- Tab1: カレンダー・有給可能日設定 ---------------------------------------
with tab1:
    st.subheader("特別休業日（臨時定休日）の設定")
    st.caption(
        "お盆・年末年始など、全店一斉で臨時休業とする日を指定できます。指定した日は"
        "強制的に全スタッフ公休となり、店舗の営業枠(必要人数)も0名になります。"
        "定休日数にカウントされ、正社員・店長の基準公休日数・基準出勤日数に"
        "自動的に反映されます。"
    )
    st.multiselect(
        "特別休業日（全店一斉休業 / お盆・年末年始等）",
        options=special_closure_labels_all,
        key="special_closure_labels",
    )

    if st.session_state.special_closure_labels:
        st.caption(
            "選択した日ごとに理由を設定できます（例: 年末年始・計画年休・希望休扱い等）。"
            "理由はシフト表・Excel出力の「備考」欄にそのまま反映されます"
            "（ソルバー上の扱い＝全スタッフ公休・営業枠0名、はどの理由でも共通です）。"
        )
        reason_presets = ["年末年始", "計画年休", "希望休", utils.DEFAULT_SPECIAL_CLOSURE_LABEL, "その他(自由入力)"]
        for label in st.session_state.special_closure_labels:
            current = st.session_state.special_closure_reasons.get(label, utils.DEFAULT_SPECIAL_CLOSURE_LABEL)
            preset_options = reason_presets if current in reason_presets else [current] + reason_presets
            col_a, col_b = st.columns([1, 2])
            with col_a:
                st.markdown(f"**{label}**")
            with col_b:
                choice = st.selectbox(
                    f"{label} の理由",
                    options=preset_options,
                    index=preset_options.index(current),
                    key=f"special_closure_reason_choice_{label}",
                    label_visibility="collapsed",
                )
                if choice == "その他(自由入力)":
                    choice = st.text_input(
                        f"{label} の理由(自由入力)",
                        value="" if current in reason_presets else current,
                        key=f"special_closure_reason_text_{label}",
                        label_visibility="collapsed",
                    ) or utils.DEFAULT_SPECIAL_CLOSURE_LABEL
                st.session_state.special_closure_reasons[label] = choice

    st.markdown("---")
    st.subheader("臨時営業日（本来は定休日だが今回だけ営業する日）の設定")
    st.caption(
        "毎週水曜・最終火曜以外の火曜など、本来は定休日となる日を、今回だけ臨時で"
        "通常営業(10:00〜19:00)にしたい場合に指定できます(例: 年末年始明けの"
        "変則営業)。指定した日は通常の営業日と同様に扱われ、店舗の必要人員体制も"
        "通常通り適用されます。特別休業日と同じ日を指定した場合は、こちらの"
        "「営業する」が優先されます。"
    )
    st.multiselect(
        "臨時営業日（通常は定休日だが今回のみ営業）",
        options=special_closure_labels_all,
        key="forced_open_labels",
    )

    if st.session_state.forced_open_labels:
        st.caption("選択した日ごとに理由を設定できます（省略時は「臨時営業」）。")
        forced_open_reason_presets = [utils.DEFAULT_FORCED_OPEN_LABEL, "年末年始明けの通常営業", "その他(自由入力)"]
        for label in st.session_state.forced_open_labels:
            current = st.session_state.forced_open_reasons.get(label, utils.DEFAULT_FORCED_OPEN_LABEL)
            preset_options = (
                forced_open_reason_presets if current in forced_open_reason_presets else [current] + forced_open_reason_presets
            )
            col_a, col_b = st.columns([1, 2])
            with col_a:
                st.markdown(f"**{label}**")
            with col_b:
                choice = st.selectbox(
                    f"{label} の理由",
                    options=preset_options,
                    index=preset_options.index(current),
                    key=f"forced_open_reason_choice_{label}",
                    label_visibility="collapsed",
                )
                if choice == "その他(自由入力)":
                    choice = st.text_input(
                        f"{label} の理由(自由入力)",
                        value="" if current in forced_open_reason_presets else current,
                        key=f"forced_open_reason_text_{label}",
                        label_visibility="collapsed",
                    ) or utils.DEFAULT_FORCED_OPEN_LABEL
                st.session_state.forced_open_reasons[label] = choice

    st.markdown("---")
    st.subheader("🛡️ 重点配置期間（特定期間は正社員・嘱託等を極力休ませない）の設定")
    st.caption(
        "初売りなどの繁忙期に、指定した期間・店舗・区分(店長/正社員/嘱託)のスタッフの"
        "個別公休をできるだけ避ける設定です。月度に関係なく繰り返し使え、一度登録すれば"
        "対象期間を含むどの月度でも自動的に適用されます。本人が既に希望休・絶対休・"
        "有給申請を出している日は、そちらが優先されます(ソフトな優先ルールのため"
        "100%の保証ではありません)。"
    )
    # (2026/11追加: 起動時の読み込みが失敗したまま追加・削除を行うと、空リストを
    # 基準に全件置換保存されて既存の設定が消えてしまうため、読み込みが成功するまで
    # 追加・削除の保存操作自体を無効化する。)
    if not st.session_state.get("priority_periods_load_ok", True):
        st.warning(
            "重点配置期間の読み込みに失敗しているため、既存の設定を誤って消さない"
            "よう、追加・削除の保存操作を一時的に無効にしています。下のボタンで"
            "再読み込みを試してください。"
        )
        if st.button("🔄 重点配置期間の再読み込みを試す", key="pp_retry_load"):
            try:
                st.session_state.priority_periods = utils.load_priority_periods()
                st.session_state.priority_periods_load_ok = True
                st.toast("重点配置期間の読み込みに成功しました。", icon="✅")
            except Exception as e:
                st.warning(f"再読み込みにも失敗しました。(詳細: {e})")
            st.rerun()

    # 「全店を対象にする」はフォームの外に置く(フォーム内のウィジェットは送信まで
    # 再実行されず、対象店舗欄の有効/無効がチェック操作に追従しないため)。
    pp_all_stores = st.checkbox("全店を対象にする", value=True, key="pp_all_stores")
    with st.form("priority_period_add_form", clear_on_submit=True):
        pp_col1, pp_col2 = st.columns(2)
        with pp_col1:
            pp_start = st.date_input("開始日", key="pp_start_date")
        with pp_col2:
            pp_end = st.date_input("終了日", key="pp_end_date")
        pp_stores = st.multiselect(
            "対象店舗（「全店を対象にする」のチェックを外すと選べます）",
            options=utils.STORES,
            key="pp_stores",
            disabled=pp_all_stores,
        )
        pp_emp_types = st.multiselect(
            "対象区分",
            options=utils.PRIORITY_PERIOD_EMP_TYPE_OPTIONS,
            default=["正社員", "嘱託"],
            key="pp_emp_types",
        )
        pp_label = st.text_input("メモ(任意、例: 年始の初売り)", key="pp_label")
        pp_submitted = st.form_submit_button("＋ 追加")
        if pp_submitted:
            if not st.session_state.get("priority_periods_load_ok", True):
                st.warning(
                    "重点配置期間の読み込みが完了していないため追加できません。"
                    "上の「再読み込みを試す」ボタンをお試しください。"
                )
            elif pp_end < pp_start:
                st.warning("終了日は開始日以降の日付にしてください。")
            elif not pp_emp_types:
                st.warning("対象区分を1つ以上選択してください。")
            else:
                new_entry = {
                    "id": f"{int(time.time() * 1000)}",
                    "start_date": pp_start,
                    "end_date": pp_end,
                    "stores": "ALL" if pp_all_stores else pp_stores,
                    "emp_types": pp_emp_types,
                    "label": pp_label,
                }
                updated = st.session_state.priority_periods + [new_entry]
                try:
                    utils.save_priority_periods(updated)
                    st.session_state.priority_periods = updated
                    st.toast("重点配置期間を追加しました。", icon="✅")
                except Exception as e:
                    st.warning(f"重点配置期間の保存に失敗しました。(詳細: {e})")
                st.rerun()

    if st.session_state.priority_periods:
        st.caption("現在登録されている重点配置期間:")
        for entry in st.session_state.priority_periods:
            stores_label = "全店" if entry.get("stores") == "ALL" else "・".join(entry.get("stores") or [])
            emp_label = "・".join(entry.get("emp_types") or [])
            period_label_pp = f"{entry['start_date'].strftime('%Y/%m/%d')} 〜 {entry['end_date'].strftime('%Y/%m/%d')}"
            note = f"（{entry['label']}）" if entry.get("label") else ""
            pp_row1, pp_row2 = st.columns([5, 1])
            with pp_row1:
                st.markdown(f"- **{period_label_pp}**{note}　対象店舗: {stores_label}　対象区分: {emp_label}")
            with pp_row2:
                if st.button("削除", key=f"pp_delete_{entry['id']}"):
                    if not st.session_state.get("priority_periods_load_ok", True):
                        st.warning(
                            "重点配置期間の読み込みが完了していないため削除できません。"
                            "上の「再読み込みを試す」ボタンをお試しください。"
                        )
                    else:
                        updated = [e for e in st.session_state.priority_periods if e["id"] != entry["id"]]
                        try:
                            utils.save_priority_periods(updated)
                            st.session_state.priority_periods = updated
                            st.toast("重点配置期間を削除しました。", icon="🗑️")
                        except Exception as e:
                            st.warning(f"重点配置期間の削除(保存)に失敗しました。(詳細: {e})")
                        st.rerun()
    else:
        st.caption("現在、登録されている重点配置期間はありません。")

    st.markdown("---")
    st.subheader(f"営業日一覧 — {period_label}")
    show_df = dates_df.copy()
    show_df["date"] = show_df["date"].apply(lambda d: f"{d.month}/{d.day}")
    st.dataframe(
        show_df[["date", "weekday_jp", "day_type", "hours", "note"]].rename(
            columns={"date": "日付", "weekday_jp": "曜日", "day_type": "区分", "hours": "営業時間", "note": "備考"}
        ),
        width="stretch",
        height=320,
        hide_index=True,
    )

    n_closed = int((~dates_df["is_business_day"]).sum())
    n_business = int(dates_df["is_business_day"].sum())
    n_short = int((dates_df["day_type"] == "特別営業(短縮)").sum())
    n_special = int(dates_df["is_special_closure"].sum())
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("通常営業日数", n_business - n_short)
    c2.metric("特別営業(短縮)日数", n_short)
    c3.metric("定休日数(曜日定休)", n_closed - n_special)
    c4.metric("特別休業日数", n_special)

    st.markdown("---")
    st.subheader("有給休暇 取得可能日・人数枠の自動算出")
    st.caption(
        "各営業日について、全7店舗の最低運営人員(社員のみ換算)を確保した上での"
        "「社員・嘱託の余力人数」を自動算出します。既に絶対休/有給申請が入っている"
        "スタッフは差し引いて計算されます。"
    )

    staff_df_current = recompute_allowed_stores(st.session_state.staff_df)
    availability_df = utils.compute_paid_leave_availability(
        dates_df, staff_df_current, st.session_state.requests_df
    )

    disp = availability_df.copy()
    disp["date"] = disp["date"].apply(lambda d: f"{d.month}/{d.day}")
    disp = disp.rename(
        columns={
            "date": "日付",
            "weekday_jp": "曜日",
            "day_type": "区分",
            "employee_headcount": "社員+嘱託 総数",
            "already_confirmed_off": "既存の絶対休/有給申請",
            "min_required_employees": "最低必要人員",
            "paid_leave_slots": "有休取得可能枠",
        }
    )

    def _highlight_slots(row):
        color = "background-color: #d4edda" if row["有休取得可能枠"] > 0 else ""
        return [color] * len(row)

    st.dataframe(
        disp.style.apply(_highlight_slots, axis=1),
        width="stretch",
        height=320,
        hide_index=True,
    )

    if st.button("📝 スタッフ向け案内文を生成"):
        text = utils.generate_paid_leave_announcement(availability_df, period_label)
        st.session_state["announcement_text"] = text

    if "announcement_text" in st.session_state:
        st.text_area("案内文（コピーしてご利用ください）", st.session_state["announcement_text"], height=280)

    st.markdown("---")
    st.subheader("有給申請をシフトに反映（希望休一覧へ追加）")
    slot_days = availability_df[availability_df["paid_leave_slots"] > 0]["date"].tolist()
    if slot_days:
        colA, colB, colC = st.columns([2, 2, 1])
        with colA:
            target_name = st.selectbox(
                "対象スタッフ",
                options=staff_df_current[staff_df_current["emp_type"].isin(utils.EMPLOYEE_TYPES)]["name"].tolist(),
                key="leave_target_name",
            )
        with colB:
            target_date = st.selectbox(
                "有休取得可能日", options=slot_days, format_func=lambda d: f"{d.month}/{d.day}", key="leave_target_date"
            )
        with colC:
            st.write("")
            st.write("")
            if st.button("追加"):
                utils.append_kyuka_request(target_name, target_date, "有給申請")
                st.success(f"{target_name} / {target_date.month}/{target_date.day} を有給申請として追加しました。")
                st.rerun()
    else:
        st.info("現在、有休取得可能枠のある日はありません。")


# --- Tab2: スタッフ・希望休設定 ---------------------------------------------
# 業務フロー順(1.個別申請 → 2.管理者マトリクス確認 → 3.CSV一括入出力 →
# 4.スタッフマスター)に上から並べる。各セクションは st.session_state / 画面
# 冒頭で確定済みの dates_df・year・month・period_dates・period_label
# のみを参照する自己完結構成のため、順序を入れ替えても
# 未定義変数の参照(NameError等)は発生しない。
# 希望休・有休ログはGoogleスプレッドシート上の全期間共通の1シートに保存される
# ため、月度別のログパスという概念はもはや存在しない。
with tab2:
    # =========================================================================
    # 1. 希望休・有休 個別申請フォーム(最上部)
    # =========================================================================
    st.subheader("📝 希望休・有休 個別申請フォーム")
    st.caption(
        "スタッフご本人がスマホ・店舗PCから入力してください。1件ごとに即時追記保存されるため、"
        "他のスタッフが同時刻に別の申請を送信していても、互いの入力内容が消えることはありません。"
    )

    name_options_form = st.session_state.staff_df["name"].tolist()

    form_c1, form_c2, form_c3, form_c4 = st.columns([2, 2, 2, 1.3])
    with form_c1:
        form_name = st.selectbox("スタッフ名", options=name_options_form, key="kyuka_form_name")
    with form_c2:
        form_date = st.selectbox(
            "対象日付",
            options=period_dates,
            format_func=lambda d: f"{d.month}/{d.day}({utils.WEEKDAY_JP[d.weekday()]})",
            key="kyuka_form_date",
        )
    with form_c3:
        form_kind = st.selectbox("区分", options=utils.REQUEST_KINDS, key="kyuka_form_kind")
    with form_c4:
        st.write("")
        st.write("")
        if st.button("💾 申請を保存", key="kyuka_form_submit", width="stretch"):
            utils.append_kyuka_request(form_name, form_date, form_kind)
            st.success(f"{form_name} / {form_date.month}/{form_date.day} を「{form_kind}」として保存しました。")
            st.rerun()

    st.markdown(f"##### {form_name} さんの現在の申請中リスト")
    my_requests = (
        st.session_state.requests_df[st.session_state.requests_df["name"] == form_name]
        .sort_values("date")
        .reset_index(drop=True)
    )
    if my_requests.empty:
        st.info("現在申請中のデータはありません。")
    else:
        for _, r in my_requests.iterrows():
            lc1, lc2, lc3 = st.columns([2, 3, 1.3])
            lc1.write(f"{r['date'].month}/{r['date'].day}({utils.WEEKDAY_JP[r['date'].weekday()]})")
            lc2.write(r["kind"])
            cancel_key = f"kyuka_cancel_{r['staff_id']}_{r['date'].isoformat()}"
            if lc3.button("取消", key=cancel_key):
                utils.append_kyuka_request(r["name"], r["date"], utils.CANCELLED_REQUEST_TYPE)
                st.rerun()

    st.divider()

    # =========================================================================
    # 2. 管理者用 全体休暇マトリックス表(日別×スタッフ別)
    # =========================================================================
    st.subheader("📋 管理者用 全体休暇マトリックス表（日別×スタッフ別）")
    st.caption(
        "種別: 希望休(ソフト・希望として考慮) / 絶対休・有給申請(いずれもハード=100%遵守、"
        "出勤枠を完全に禁止)"
        "　※ 個別申請フォーム・CSV取込の内容は、Googleスプレッドシート上の追記型ログへ"
        "即時保存され、再起動や別ブラウザでのアクセス時にも復元されます。2〜3ヶ月先の"
        "月度に切り替えて先行入力しても、他の月度のデータとは混ざりません。"
    )
    st.caption(
        "この表は個別申請フォームからの入力を自動集計したものです。"
        "「管理者モードで編集する」をONにすると、セルを直接書き換えられます。"
    )

    current_requests_df = st.session_state.requests_df
    wide_matrix = utils.build_kyuka_requests_wide(current_requests_df, st.session_state.staff_df, dates_df)
    date_cols = [c for c in wide_matrix.columns if c != "スタッフ名"]

    admin_mode = st.checkbox("管理者モードで編集する", key="kyuka_admin_mode")
    if not admin_mode:
        styled_matrix = utils.style_kyuka_wide_matrix(wide_matrix)
        st.dataframe(
            styled_matrix,
            width="stretch",
            height=400,
            hide_index=True,
            column_config={
                "スタッフ名": st.column_config.Column("スタッフ名", pinned=True),
            },
        )
    else:
        st.caption(
            "🔵希望休 / 🟠絶対休 / 🩷有給申請 　※文字色は変更できないため、"
            "色付き絵文字で区別しています(保存される内容は従来通りです)。"
        )
        emoji_options = [utils.BLANK_LABEL] + list(utils.KYUKA_KIND_EMOJI_LABELS.values())
        emoji_wide_matrix = utils.to_emoji_labeled_kyuka_wide(wide_matrix)
        edited_matrix = st.data_editor(
            emoji_wide_matrix,
            column_config={
                "スタッフ名": st.column_config.TextColumn("スタッフ名", disabled=True, pinned=True),
                **{
                    col: st.column_config.SelectboxColumn(col, options=emoji_options)
                    for col in date_cols
                },
            },
            hide_index=True,
            width="stretch",
            height=400,
            key="kyuka_admin_matrix_editor",
        )

        # セルを書き換えた時点で即座にディスクへ保存する(自動保存)。
        # 以前は「💾 保存」ボタンを押すまで確定しない仕様だったため、保存ボタンを
        # 押す前に対象月のプルダウンを切り替えると、その未保存の編集内容が
        # 失われてしまう問題があった。個別申請フォームと同様、セル変更を
        # その場で確定保存することで、月を切り替えても編集内容が失われないよう
        # にしている。
        has_pending_edit = not edited_matrix[date_cols].equals(emoji_wide_matrix[date_cols])
        if has_pending_edit:
            edited_long_current = utils.kyuka_requests_wide_to_long(edited_matrix, st.session_state.staff_df, dates_df)
            # 差分の基準は、このマトリクス表を描画した時点のスナップショット
            # (wide_matrixの元になったcurrent_requests_df)にする。ここで改めて
            # ディスクを読み直すと、管理者が編集していた間に他のスタッフが送信
            # した個別申請が「管理者が消した差分」と誤認識され、巻き込んで
            # 消えてしまうため、あえて読み直さない。実際に値が変化したセルの
            # 分だけが差分追記される。
            utils.sync_admin_requests_edit(current_requests_df, edited_long_current)
            st.toast("マトリクス表の変更を自動保存しました。", icon="💾")
            st.rerun()
        else:
            st.caption("✅ 表の内容はすべて保存済みです(セルを変更すると自動的に保存されます)。")

        st.markdown("---")
        if st.button("🗑️ 休暇データをリセット（この月度のみ・管理者操作）", key="reset_requests_button"):
            utils.clear_kyuka_log(current_requests_df)
            st.success(f"{period_label}の希望休・有休データをリセットしました。")
            st.rerun()

    st.divider()

    # =========================================================================
    # 3. 希望休・有休 CSV一括インポート / エクスポート
    # =========================================================================
    st.subheader("📁 希望休・有休 CSV一括インポート / エクスポート")
    st.caption(
        "「スタッフ名, 日付, 種別」の縦持ち3列形式、または「スタッフ名×日付」の"
        "マトリクス形式のいずれのCSVも読み込めます。値は 希望休(または休)/有休/絶対休 "
        "のいずれかを記入してください（空欄・0・-は指定なし扱いです）。"
    )
    template_bytes = utils.generate_requests_csv_template(st.session_state.staff_df, dates_df)
    col_up1, col_up2 = st.columns([2, 1])
    with col_up1:
        uploaded_csv = st.file_uploader("希望休・有休CSVをアップロード", type=["csv"], key="requests_csv_uploader")
    with col_up2:
        st.write("")
        st.download_button(
            "⬇️ 入力用テンプレートCSVをダウンロード",
            data=template_bytes,
            file_name=f"kyuka_template_{year}{month:02d}.csv",
            mime="text/csv",
        )

    if uploaded_csv is not None:
        clear_first = st.checkbox(
            "取り込み前に既存の希望休・有休データをすべてクリアする"
            "（チェックなしの場合は同一スタッフ・同一日付のみ上書きしてマージします）",
            value=False,
            key="csv_clear_first",
        )
        if st.button("📥 この内容を取り込む", key="csv_import_button"):
            try:
                new_rows_df, csv_warnings = utils.parse_requests_csv(
                    uploaded_csv.getvalue(), st.session_state.staff_df, dates_df
                )
            except Exception as e:
                st.error(f"CSVの解析中にエラーが発生しました: {e}")
                new_rows_df, csv_warnings = pd.DataFrame(), []

            for w in csv_warnings:
                st.warning(w)

            if new_rows_df.empty:
                st.error("有効な希望休・有休データを1件も読み取れませんでした。CSVの内容をご確認ください。")
            else:
                # 差分の基準は、この画面描画の冒頭で読み込んだ最新状態
                # (=このスクリプト実行の中で改めて読み直したものではない)。
                # ここで再度ディスクを読み直すと、この処理の実行中に他の
                # スタッフが送信した個別申請まで「取り込みで消えた差分」と
                # 誤認識され、巻き込んで消してしまうため、あえて読み直さない。
                fresh_current = st.session_state.requests_df
                if clear_first:
                    target_df = new_rows_df
                else:
                    existing = fresh_current
                    if not existing.empty:
                        new_keys = set(zip(new_rows_df["name"], new_rows_df["date"]))
                        keep_mask = ~existing.apply(lambda r: (r["name"], r["date"]) in new_keys, axis=1)
                        existing = existing[keep_mask]
                    target_df = pd.concat([existing, new_rows_df], ignore_index=True)
                utils.sync_admin_requests_edit(fresh_current, target_df)
                st.success(f"{len(new_rows_df)} 件の希望休・有休データを取り込みました。")
                st.rerun()

    st.divider()

    # =========================================================================
    # 4. スタッフマスター設定(属性・勤務日数レンジ)
    # =========================================================================
    st.subheader("👥 スタッフマスター設定（属性・勤務日数レンジ）")

    if not st.session_state.get("staff_roster_load_ok", True):
        st.warning(
            "⚠️ スタッフ名簿の読み込みに失敗しました。保存済みの内容を正しく確認できて"
            "いないため、事故防止のためこの名簿の自動保存を一時停止しています"
            "（下に表示されているのは暫定のデフォルト名簿で、実際の保存内容とは"
            "異なる可能性があります）。下のボタンで再読み込みしてから編集してください。"
        )
        if st.button("🔄 スタッフ名簿の再読み込みを試す", key="staff_roster_retry"):
            try:
                _reloaded_staff_df = utils.load_staff_roster()
                st.session_state.staff_roster_load_ok = True
                if _reloaded_staff_df is not None and not _reloaded_staff_df.empty:
                    st.session_state.staff_df = _reloaded_staff_df
                st.rerun()
            except Exception:
                st.session_state.staff_roster_load_ok = False
                st.warning("再読み込みにも失敗しました。しばらく時間をおいて再度お試しください。")

    st.caption(
        "社員区分・主所属店舗・測定/加工スキル保有・嘱託の最低勤務日数を編集できます。"
        "勤務可能店舗はパートの役割(A〜E)に応じて自動制限されます。"
    )

    st.caption(
        "「他店舗ヘルプ許可」は店長では常にOFF（自店舗完全固定・ハード制約）です。"
        "チェックを入れても店長行は保存時に自動的にOFFへ戻ります。"
    )
    st.caption(
        "若松・若林・中村は勤務可能店舗が個別に限定されており（若松: 新蟹江店/"
        "大治店/稲沢店/名古屋中川店、若林: 極楽店/徳重店/天白植田店、中村: 稲沢店以外の"
        "6店舗）、「他店舗ヘルプ許可」チェックのON/OFFに関わらずこの限定リストが"
        "ハード制約として優先されます（竹内は全7店舗ヘルプ可能）。"
    )
    st.caption(
        "稲沢店については、若松・竹内が同日出勤する場合に竹内が稲沢店へ配置され"
        "かつ若松が稲沢店以外へ配置される組み合わせをハード制約で禁止しており、"
        "実質的に若松が稲沢店へ優先配置されます。"
    )
    st.caption(
        "「個別公休希望日」は店長・正社員11名のみに適用されます（定休日を除いた"
        "基準公休の残り1日分）。日付を指定するとその日は確定公休(出勤なし)として"
        "扱われ、他店舗ヘルプで店舗体制を維持します。「未指定」のままにすると、"
        "全社体制のバランスを考慮してAIが最も無理のない1日を自動で割り当てます。"
    )

    def _range_label(row):
        if row["emp_type"] == "嘱託":
            if pd.notna(row["min_workdays"]) and pd.notna(row.get("max_workdays")):
                return f"{int(row['min_workdays'])}〜{int(row['max_workdays'])}日"
            return f"{int(row['min_workdays'])}日以上" if pd.notna(row["min_workdays"]) else "-"
        if row["emp_type"] == "パート":
            lo, hi = utils.PART_ROLE_WORKDAY_RANGE.get(row["part_role"], (None, None))
            return f"{lo}〜{hi}日" if lo is not None else "-"
        return "-"

    # 個別公休希望日は「日付一覧 or なし」のドロップダウンで選択させる
    # (カレンダー入力ではなく、定休日を誤って選べない選択式にするため)。
    business_day_rows = dates_df[dates_df["is_business_day"]]
    off_date_labels = [
        f"{d.month}/{d.day}({wd})" for d, wd in zip(business_day_rows["date"], business_day_rows["weekday_jp"])
    ]
    label_to_date = dict(zip(off_date_labels, business_day_rows["date"]))
    date_to_label = {v: k for k, v in label_to_date.items()}
    UNSPECIFIED = "未指定（なし）"
    off_date_options = [UNSPECIFIED] + off_date_labels

    edit_df = st.session_state.staff_df.copy()
    edit_df["勤務可能店舗"] = edit_df["allowed_stores"].apply(lambda lst: "、".join(lst))
    edit_df["稼働日数ルール(自動)"] = edit_df.apply(_range_label, axis=1)
    edit_df["個別公休希望日"] = edit_df["preferred_off_date"].apply(lambda d: date_to_label.get(d, UNSPECIFIED))

    edited = st.data_editor(
        edit_df[
            [
                "staff_id",
                "name",
                "emp_type",
                "home_store",
                "part_role",
                "has_skill",
                "can_help",
                "min_workdays",
                "max_workdays",
                "個別公休希望日",
                "勤務可能店舗",
                "稼働日数ルール(自動)",
            ]
        ],
        column_config={
            "staff_id": st.column_config.TextColumn("ID", disabled=True),
            "name": st.column_config.TextColumn("氏名"),
            "emp_type": st.column_config.SelectboxColumn(
                "役職", options=["店長", "正社員", "嘱託", "パート"], disabled=True
            ),
            "home_store": st.column_config.SelectboxColumn("主所属店舗", options=utils.STORES),
            "part_role": st.column_config.TextColumn("パート役割", disabled=True),
            "has_skill": st.column_config.CheckboxColumn("測定・加工スキル"),
            "can_help": st.column_config.CheckboxColumn("他店舗ヘルプ許可"),
            "稼働日数ルール(自動)": st.column_config.TextColumn("稼働日数ルール(自動)", disabled=True),
            "min_workdays": st.column_config.NumberColumn("嘱託:最低勤務日数", min_value=0, max_value=31),
            "max_workdays": st.column_config.NumberColumn("嘱託:最高勤務日数", min_value=0, max_value=31),
            "個別公休希望日": st.column_config.SelectboxColumn(
                "個別公休希望日(店長/正社員)", options=off_date_options
            ),
            "勤務可能店舗": st.column_config.TextColumn("勤務可能店舗(自動)", disabled=True),
        },
        hide_index=True,
        width="stretch",
        num_rows="fixed",
        key="staff_editor",
    )

    merged = st.session_state.staff_df.copy()
    for col in ["name", "home_store", "has_skill", "can_help", "min_workdays", "max_workdays"]:
        merged[col] = edited[col].values
    merged["preferred_off_date"] = edited["個別公休希望日"].map(lambda lbl: label_to_date.get(lbl))
    st.session_state.staff_df = recompute_allowed_stores(merged)
    st.caption("↑ このテーブルの編集内容は選択のたびに自動反映されます（別途保存ボタンは不要です）。")

    # 変更があった場合のみGoogleスプレッドシートへ保存する(毎回の再実行での
    # 無駄な書き込みを避けるため、直前に保存した内容とのスナップショット比較で判定)。
    # (2026/12修正: 名簿の初回読み込みが失敗している間(staff_roster_load_ok=False)は、
    # 画面に出ているのが暫定のデフォルト名簿である可能性があるため、保存を完全に
    # スキップする。再読み込みが成功するまで、この画面を開いただけで実際の保存内容が
    # デフォルト名簿で上書きされる事故を防ぐ。)
    if st.session_state.get("staff_roster_load_ok", True):
        _staff_df_for_save = st.session_state.staff_df
        _prev_saved_staff_df = st.session_state.get("_staff_roster_last_saved")
        if _prev_saved_staff_df is None or not _prev_saved_staff_df.equals(_staff_df_for_save):
            utils.save_staff_roster(_staff_df_for_save)
            st.session_state._staff_roster_last_saved = _staff_df_for_save.copy()


# --- Tab3: シフト結果・警告 ---------------------------------------------------
with tab3:
    result = st.session_state.solve_result
    if result is None:
        st.info("サイドバーの「🚀 最適化を実行」を押すとここに結果が表示されます。")
    elif not result.is_feasible:
        st.error(f"求解できませんでした（ステータス: {result.status_name}）。制約設定を見直してください。")
    else:
        # 現在の「実効シフト」(手動編集があればその最新内容、なければAI結果)を
        # まず確定させる。手動編集用ウィジェットの値はStreamlitがユーザー操作の
        # 直後・スクリプト再実行の前に session_state へ反映するため、ここで読む
        # 時点で既に最新の編集内容になっている(=アラートがリアルタイムに追従する)。
        if st.session_state.manual_shift_wide is not None:
            effective_shift_df = utils.manual_shift_wide_to_long(
                st.session_state.manual_shift_wide, dates_df, st.session_state.staff_df
            )
        else:
            effective_shift_df = result.shift_df
        st.session_state.effective_shift_df = effective_shift_df

        if result.quota_overflow_alerts:
            st.warning(
                f"⚠️ 個別公休枠(火水の営業日数)を超える絶対休が申請されているスタッフが"
                f" {len(result.quota_overflow_alerts)} 名います(出勤日数はその分さらに減っています)。"
            )
            for a in result.quota_overflow_alerts:
                st.markdown(
                    f"- {a['name']}（{a['区分']}）: 絶対休{a['絶対休日数']}日 / "
                    f"個別公休枠{a['個別公休枠']}日 → 超過{a['超過日数']}日分"
                )

        st.subheader("不足アラート・警告（現在のシフト状態をリアルタイム反映）")
        st.caption(
            "画面下の「シフト表の手動編集」での調整結果を常に最新反映します。"
            "空欄が埋まって充足すれば該当アラートは自動的に消え、新たに不足・重複・"
            "スキル不在が生じた場合はここに表示されます。"
        )
        weekday_by_date = dict(zip(dates_df["date"], dates_df["weekday_jp"]))
        live_alerts = utils.check_manual_shift_alerts(effective_shift_df, st.session_state.staff_df, dates_df)
        total_live_alerts = (
            len(live_alerts["duplicates"]) + len(live_alerts["shortages"]) + len(live_alerts["skill_issues"])
        )
        if total_live_alerts:
            st.warning(f"{total_live_alerts} 件のアラートがあります。")
            for dup in live_alerts["duplicates"]:
                d = dup["date"]
                wd = weekday_by_date.get(d, "")
                st.markdown(
                    f"<span style='color:#FF0000;font-weight:bold'>⚠️ {d.month}/{d.day}({wd}): "
                    f"{dup['name']} が複数店舗（{'、'.join(dup['stores'])}）に重複配置されています</span>",
                    unsafe_allow_html=True,
                )
            for s in live_alerts["shortages"]:
                d = s["date"]
                wd = weekday_by_date.get(d, "")
                st.warning(f"⚠️ {d.month}月{d.day}日({wd}) {s['store']}：人員不足（現在: {s['詳細']}）")
            for s in live_alerts["skill_issues"]:
                d = s["date"]
                wd = weekday_by_date.get(d, "")
                st.warning(f"⚠️ {d.month}月{d.day}日({wd}) {s['store']}：測定・加工スキル保有者が不在です")
        else:
            st.success("人員不足・重複配置・スキル不在のいずれも検出されませんでした。")

        with st.expander("AI最適化直後の不足アラート（参考・当時のスナップショット）を表示"):
            if result.status_name == "RESTORED":
                st.caption(
                    "このセッションはローカル保存データから復元されたため、"
                    "最適化実行時点の詳細アラートは表示されません。上記の"
                    "リアルタイムアラートをご確認ください。"
                )
            elif result.shortages:
                shortage_disp = pd.DataFrame(result.shortages).copy()
                shortage_disp["date"] = shortage_disp["date"].apply(lambda d: f"{d.month}/{d.day}")
                shortage_disp = shortage_disp.rename(
                    columns={"date": "日付", "store": "店舗", "不足数": "不足数", "原因候補": "原因候補(休み希望)"}
                )
                st.dataframe(shortage_disp, width="stretch", hide_index=True)
            else:
                st.caption("最適化実行時点では不足はありませんでした。")

        st.markdown("---")
        st.subheader("シフト表の手動編集（プルダウンで玉突き調整）")
        st.caption(
            "セルをクリックしてプルダウンからスタッフ名（または「（空白）」）を選択すると、"
            "店舗間の玉突き調整ができます。編集内容は保持され、他のタブへ移動しても"
            "失われません。編集後は下のアラートが自動的に再判定されます。"
        )

        if st.session_state.manual_shift_wide is None:
            st.info("最適化結果がありません。")
        else:
            if st.button("↩️ 手動変更をリセット（最適化直後の状態に戻す）", key="reset_manual_shift_button"):
                st.session_state.manual_shift_wide = st.session_state.manual_shift_wide_initial.copy()
                st.rerun()

            date_labels_manual = utils.manual_shift_date_labels(dates_df)
            name_options_manual = [utils.BLANK_LABEL] + st.session_state.staff_df["name"].tolist()

            # 列の並び順は常に日付の昇順(12/16始まり)に強制する。st.data_editorの
            # key固定ウィジェットは画面上で列をドラッグして並び替えた場合、その順序を
            # 保持してしまうことがあるため、表示直前・保存直前の両方で必ず
            # 「店舗」「枠」+ 日付昇順 の並びに矯正する(2026/11修正: 12/18始まりに
            # なってしまう不具合の対策)。
            canonical_columns_manual = ["店舗", "枠"] + date_labels_manual
            display_wide = st.session_state.manual_shift_wide.copy()
            display_wide = display_wide[canonical_columns_manual]
            for label in date_labels_manual:
                display_wide[label] = display_wide[label].replace("", utils.BLANK_LABEL)

            column_config_manual = {
                "店舗": st.column_config.TextColumn("店舗", disabled=True, pinned=True),
                "枠": st.column_config.NumberColumn("枠", disabled=True, pinned=True),
            }
            for label in date_labels_manual:
                column_config_manual[label] = st.column_config.SelectboxColumn(label, options=name_options_manual)

            # 縦スクロールなしで全店舗(稲沢・大治・新蟹江・名古屋中川・徳重・極楽・
            # 天白植田)の全枠を一度に表示できるよう、行数に応じた高さを明示的に
            # 指定する(2026/11: 高さ未指定時はStreamlitの既定の小さい枠内で
            # 縦スクロールになってしまっていたため修正)。「店舗」「枠」列は
            # pinned=True により、左右スクロール時も常に左端に固定表示される。
            manual_editor_height = 38 + 35 * len(display_wide)
            edited_wide = st.data_editor(
                display_wide,
                column_config=column_config_manual,
                hide_index=True,
                width="stretch",
                height=manual_editor_height,
                num_rows="fixed",
                key="manual_shift_editor",
            )

            stored_wide = edited_wide.copy()
            stored_wide = stored_wide[canonical_columns_manual]
            for label in date_labels_manual:
                stored_wide[label] = stored_wide[label].replace(utils.BLANK_LABEL, "")
            st.session_state.manual_shift_wide = stored_wide

            manual_shift_long = utils.manual_shift_wide_to_long(stored_wide, dates_df, st.session_state.staff_df)
            st.session_state.effective_shift_df = manual_shift_long
            # ↑ このセルの編集結果は次回スクリプト実行時、画面上部の
            #   「不足アラート・警告」セクションへ即座に反映される。

        # 最適化直後・手動編集後・リセット後のいずれの状態も、ここで必ずローカルへ
        # 保存する(=別ブラウザ・別端末・再起動後も直前の状態が復元される)。
        _save_meta = {
            "year": int(year),
            "month": int(month),
            "status_name": result.status_name,
            "objective_value": float(result.objective_value),
            "solver_wall_time": float(result.solver_wall_time),
        }
        utils.save_shift_result_to_disk(st.session_state.effective_shift_df, _save_meta)

        st.markdown("---")
        st.subheader("店舗別シフト表（AI最適化結果・参考表示）")
        shift_df = result.shift_df
        if shift_df.empty:
            st.info("出勤データがありません。")
        else:
            store_sel = st.selectbox("店舗を選択", options=utils.STORES, key="store_view")
            sub = shift_df[shift_df["store"] == store_sel].copy()
            sub["date"] = sub["date"].apply(lambda d: f"{d.month}/{d.day}")
            pivot = sub.groupby("date")["name"].apply(lambda s: "、".join(s)).reset_index()
            pivot.columns = ["日付", "出勤スタッフ"]
            st.dataframe(pivot, width="stretch", hide_index=True, height=400)

            st.markdown("---")
            st.subheader("スタッフ別カレンダー")
            staff_sel = st.selectbox("スタッフを選択", options=st.session_state.staff_df["name"].tolist(), key="staff_view")
            sid_sel = st.session_state.staff_df.loc[st.session_state.staff_df["name"] == staff_sel, "staff_id"].iloc[0]
            cal_rows = []
            work_map = {r["date"]: r["store"] for _, r in shift_df[shift_df["staff_id"] == sid_sel].iterrows()}
            for _, day in dates_df.iterrows():
                d = day["date"]
                if not day["is_business_day"]:
                    status = "定休日"
                elif d in work_map:
                    status = work_map[d]
                else:
                    status = "休み"
                cal_rows.append({"日付": f"{d.month}/{d.day}", "曜日": day["weekday_jp"], "状態": status})
            st.dataframe(pd.DataFrame(cal_rows), width="stretch", hide_index=True, height=400)

        st.markdown("---")
        st.subheader("スタッフ別サマリー")
        st.dataframe(result.staff_summary_df, width="stretch", hide_index=True)

        st.markdown("---")
        st.subheader("有休取得可能枠（最適化結果ベース）")
        st.caption(
            "確定したシフト配置をもとに、各店舗の成立条件(平日/土日祝別の必要人数・"
            "名古屋中川店/天白植田店/徳重店の土日祝は社員2名以上必須・"
            "測定加工スキル保有者1名以上)を崩さずに、追加で休暇へ回せる人数を"
            "営業日ごとに算出しています。"
        )
        post_availability_df = utils.compute_post_solve_leave_availability(
            st.session_state.effective_shift_df, st.session_state.staff_df, dates_df, st.session_state.requests_df
        )
        st.session_state["post_availability_df"] = post_availability_df

        badge_cols = st.columns(4)
        for i, (_, row) in enumerate(post_availability_df.iterrows()):
            d = row["date"]
            n = int(row["extra_leave_slots"])
            label = f"{d.month}/{d.day}({row['weekday_jp']})"
            badge = utils.leave_slot_badge(n)
            with badge_cols[i % 4]:
                if n > 0:
                    st.success(f"{label}: {badge}")
                else:
                    st.caption(f"{label}: {badge}")

        with st.expander("詳細（間引き候補の内訳）を表示"):
            detail_disp = post_availability_df.copy()
            detail_disp["date"] = detail_disp["date"].apply(lambda d: f"{d.month}/{d.day}")
            detail_disp = detail_disp.rename(
                columns={
                    "date": "日付",
                    "weekday_jp": "曜日",
                    "day_type": "区分",
                    "extra_leave_slots": "追加取得可能枠",
                    "detail": "内訳(店舗:候補者)",
                }
            )
            st.dataframe(detail_disp, width="stretch", hide_index=True, height=320)

        if st.button("📝 社内案内文を生成（有休 追加取得可能日）"):
            post_text = utils.generate_post_solve_leave_announcement(post_availability_df, period_label)
            st.session_state["post_announcement_text"] = post_text

        if "post_announcement_text" in st.session_state:
            st.caption("下記をコピーしてLINE・社内掲示にご利用ください（右上のコピーアイコンからコピーできます）。")
            st.code(st.session_state["post_announcement_text"], language=None)


# --- Tab4: エクスポート -------------------------------------------------------
with tab4:
    result = st.session_state.solve_result
    if result is None or not result.is_feasible or result.shift_df.empty:
        st.info("先にサイドバーで最適化を実行してください。")
    else:
        st.subheader("Excel(.xlsx) エクスポート")
        st.caption(
            "シート1: 店舗別日別シフト表 / シート2: スタッフ別出勤一覧表　"
            "※タブ3で手動調整した内容がある場合は、その内容がそのまま反映されます。"
        )
        export_shift_df = st.session_state.get("effective_shift_df", result.shift_df)
        workbook_bytes = utils.build_export_workbook(
            export_shift_df, dates_df, st.session_state.staff_df, st.session_state.requests_df
        )
        st.download_button(
            label="⬇️ シフト表をダウンロード (.xlsx)",
            data=workbook_bytes,
            file_name=f"shift_{year}{month:02d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
