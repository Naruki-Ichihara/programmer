"""Streamlit UI for the conference program builder."""

from __future__ import annotations

import io
import json
import string
import uuid
from collections import Counter
from dataclasses import dataclass
from datetime import date, time, timedelta
from html import escape

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from conference_program.core import (
    SEMANTIC_FIELDS,
    ColumnMapping,
    ScheduleConfig,
    Session,
    Submission,
    Talk,
    generate_time_slots,
    load_submissions_from_dataframe,
    read_excel_sheet_names,
)

JP_WEEKDAYS: tuple[str, ...] = ("月", "火", "水", "木", "金", "土", "日")

PX_PER_MINUTE: int = 2
TIME_COL_WIDTH_PX: int = 56

FIELD_LABELS: dict[str, str] = {
    "id": "ID（識別子）",
    "title": "講演タイトル",
    "authors": "著者（複数可）",
    "affiliations": "所属（複数可）",
    "abstract": "要旨",
    "keywords": "キーワード（複数可）",
    "category": "分野／希望セッション",
    "presentation_type": "発表形式",
}

COLUMN_HEURISTICS: dict[str, tuple[str, ...]] = {
    "id": ("id", "番号", "受付番号", "no"),
    "title": ("title", "タイトル", "題目", "演題"),
    "authors": ("author", "著者", "発表者", "氏名"),
    "affiliations": ("affiliation", "所属"),
    "abstract": ("abstract", "要旨", "概要"),
    "keywords": ("keyword", "キーワード"),
    "category": ("category", "分野", "セッション", "カテゴリ"),
    "presentation_type": ("type", "形式", "形態", "口頭", "ポスター"),
}

SIDEBAR_CSS = """
<style>
.app-title {
    font-size: 1rem;
    font-weight: 600;
    color: #2b2f36;
    margin: 0.2rem 0 0.6rem 0;
    letter-spacing: 0.01em;
}
section[data-testid="stSidebar"] div[data-testid="stButton"] > button {
    width: 100%;
    border-radius: 4px;
    padding: 0.5rem 0.8rem;
    text-align: center;
    justify-content: center;
}
.sched-wrap {
    border: 1px solid #d9dce2;
    border-radius: 6px;
    overflow: hidden;
    background: #ffffff;
    font-size: 0.8rem;
}
.sched-header, .sched-body { display: grid; }
.sched-header {
    background: #eceef3;
}
.sched-header > div {
    padding: 6px 8px;
    border-right: 1px solid #d9dce2;
    border-bottom: 1px solid #d9dce2;
    text-align: center;
    font-weight: 600;
    color: #2b2f36;
}
.sched-header > div:last-child { border-right: none; }
.sched-body { position: relative; }
.sched-body .time-axis {
    position: relative;
    background: #f7f7fa;
    border-right: 1px solid #d9dce2;
}
.sched-body .time-label {
    position: absolute;
    right: 6px;
    color: #6b6f76;
    font-size: 0.72rem;
    font-variant-numeric: tabular-nums;
    line-height: 1;
    padding-top: 1px;
}
.sched-body .room-col {
    position: relative;
    border-right: 1px solid #eceef3;
    background-image: linear-gradient(#eceef3 1px, transparent 1px);
    background-repeat: repeat-y;
}
.sched-body .room-col:last-child { border-right: none; }
.session-block {
    position: absolute;
    left: 3px;
    right: 3px;
    background: #e3f2fd;
    border: 1px solid #90caf9;
    border-radius: 4px;
    overflow: hidden;
    font-size: 0.72rem;
    line-height: 1.2;
    display: flex;
    flex-direction: column;
}
.session-header {
    padding: 3px 6px;
    background: rgba(255, 255, 255, 0.55);
    border-bottom: 1px solid #90caf9;
    flex: 0 0 auto;
}
.session-header .session-time {
    color: #1565c0;
    font-weight: 600;
    font-variant-numeric: tabular-nums;
    font-size: 0.68rem;
}
.session-header .session-title {
    font-weight: 600;
    color: #0d3b6b;
    margin-top: 1px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.session-header .session-chair {
    color: #5f6368;
    font-size: 0.66rem;
    margin-top: 1px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.session-talks-row {
    flex: 1 1 auto;
    display: flex;
    flex-direction: row;
    min-height: 0;
}
.session-empty {
    flex: 1 1 auto;
    padding: 4px 6px;
    color: #8a8d91;
    font-size: 0.66rem;
    font-style: italic;
}
.talk-tile {
    flex: 1 1 0;
    min-width: 0;
    padding: 2px 5px;
    background: #fff8e1;
    border-right: 1px solid #ffca28;
    overflow: hidden;
}
.talk-tile:last-child { border-right: none; }
.talk-tile .talk-time {
    color: #a47300;
    font-weight: 600;
    font-variant-numeric: tabular-nums;
    font-size: 0.62rem;
}
.talk-tile .talk-title {
    font-weight: 600;
    color: #3e2723;
    margin-top: 1px;
    overflow: hidden;
}
.talk-tile .talk-authors {
    color: #5f6368;
    font-size: 0.62rem;
    margin-top: 1px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
</style>
"""


@st.dialog("応募データのインポート", width="large")
def _import_dialog() -> None:
    """Modal dialog: upload an Excel file, map columns, and load submissions."""
    uploaded = st.file_uploader("Excelファイル (.xlsx / .xls)", type=["xlsx", "xls"])
    if uploaded is None:
        st.info("Excelファイルをアップロードしてください。")
        return

    data = uploaded.getvalue()
    try:
        sheets = read_excel_sheet_names(io.BytesIO(data))
    except Exception as exc:
        st.error(f"Excelファイルを読み込めませんでした: {exc}")
        return

    sheet = st.selectbox("シート", sheets, key="import_sheet")
    try:
        df = pd.read_excel(io.BytesIO(data), sheet_name=sheet)
    except Exception as exc:
        st.error(f"シートの読み込みに失敗しました: {exc}")
        return

    st.caption(f"{len(df)} 件 / {len(df.columns)} カラム（先頭10行をプレビュー）")
    st.dataframe(df.head(10), use_container_width=True)

    st.markdown("##### カラム割り当て")
    st.caption(
        "複数値フィールド（著者・所属・キーワード）は `, ， ; ； 、 / | 改行 タブ` "
        "のいずれでも自動判別します（空白は区切りとして扱いません）。"
    )
    source_options: list[str | None] = [None, *[str(c) for c in df.columns]]
    mapping_kwargs: dict[str, object] = {}
    col_left, col_right = st.columns(2)
    for i, semantic in enumerate(SEMANTIC_FIELDS):
        target = col_left if i % 2 == 0 else col_right
        with target:
            choice = st.selectbox(
                FIELD_LABELS[semantic],
                options=source_options,
                index=_guess_index(semantic, source_options),
                format_func=lambda x: "（未割当）" if x is None else str(x),
                key=f"map_{semantic}",
            )
            mapping_kwargs[semantic] = choice

    st.markdown("##### オプション")
    mapping_kwargs["authors_include_affiliations"] = st.checkbox(
        "著者カラムを「氏名（所属）」形式で解析する",
        key="opt_authors_include_aff",
        help=(
            "例: `田中太郎（日本大学）, 佐藤花子（東京大学）` を氏名と所属に自動分離します。"
            " 有効化時は「所属」割り当ては無視されます。"
        ),
    )

    st.markdown("##### カスタムフィールド")
    st.caption("デフォルトのフィールドに加え、任意の項目を追加で取り込めます。")
    _custom_fields_fragment(source_options)

    st.divider()
    if st.button("読み込む", type="primary", use_container_width=True):
        if mapping_kwargs.get("title") is None:
            st.error("「講演タイトル」は必須です。")
            return
        mapping_kwargs["extras"] = _compute_extras()
        mapping = ColumnMapping(**mapping_kwargs)
        submissions = load_submissions_from_dataframe(df, mapping)
        st.session_state["submissions"] = submissions
        st.rerun()


def main() -> None:
    """Render the Streamlit application."""
    st.set_page_config(
        page_title="学術講演会プログラム作成アプリ",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(SIDEBAR_CSS, unsafe_allow_html=True)
    _apply_pending_restore()
    _init_schedule_defaults()

    with st.sidebar:
        st.markdown(
            '<div class="app-title">学術講演会プログラム作成アプリ</div>',
            unsafe_allow_html=True,
        )
        st.divider()
        if st.button("ファイルを読み込む", key="btn_import", width="stretch"):
            _import_dialog()
        if st.button(
            "Excel出力",
            key="btn_export",
            width="stretch",
            disabled=not st.session_state.get("sessions"),
        ):
            _export_dialog()
        if st.button(
            "Web (HTML) 出力",
            key="btn_html_export",
            width="stretch",
            disabled=not st.session_state.get("sessions"),
        ):
            _html_export_dialog()

        with st.expander("スケジュール設定", expanded=False):
            st.date_input("会期初日", key="cfg_start_date")
            st.number_input(
                "会期日数", min_value=1, max_value=14, step=1, key="cfg_num_days"
            )

            start_date = st.session_state["cfg_start_date"]
            num_days = int(st.session_state["cfg_num_days"])
            for i in range(num_days):
                day = start_date + timedelta(days=i)
                rooms_key = f"cfg_rooms_text_{i}"
                if rooms_key not in st.session_state:
                    st.session_state[rooms_key] = st.session_state.get(
                        "cfg_rooms_text_0", DEFAULT_ROOMS_TEXT
                    )
                st.text_area(
                    f"{_format_day(day)} の会場（1行に1会場）",
                    key=rooms_key,
                    height=90,
                )

            tc1, tc2 = st.columns(2)
            with tc1:
                st.time_input("開始時刻", key="cfg_start_time", step=timedelta(minutes=15))
            with tc2:
                st.time_input("終了時刻", key="cfg_end_time", step=timedelta(minutes=15))
            st.selectbox(
                "グリッド刻み（分）",
                options=[5, 10, 15, 20, 30, 60],
                key="cfg_slot_minutes",
                help="表示上のガイド線の間隔です。各講演の時間はセッション単位で任意に設定できます。",
            )

        with st.expander("セッション自動割り当て", expanded=False):
            st.number_input(
                "基本セッション時間（分）",
                min_value=15,
                max_value=240,
                value=90,
                step=15,
                key="auto_base_minutes",
                help="この長さのセッションを、会期×会場に隙間なく並べます。",
            )
            st.checkbox(
                "既存セッションを削除してから作成",
                value=False,
                key="auto_replace",
            )
            st.checkbox(
                "すでにセッションのある会場はスキップ",
                value=True,
                key="auto_skip_filled",
                help="「削除してから作成」がOFFのとき、既存セッションのある会場はそのまま残します。",
            )
            if st.button(
                "自動割り当てを実行",
                width="stretch",
                key="btn_auto_allocate",
                type="primary",
            ):
                created, skipped = _auto_generate_sessions(
                    _current_schedule_config(),
                    int(st.session_state["auto_base_minutes"]),
                    replace=bool(st.session_state["auto_replace"]),
                    skip_filled=bool(st.session_state["auto_skip_filled"]),
                )
                msg_parts = [f"{created} 件作成"]
                if skipped:
                    msg_parts.append(f"{skipped} 会場スキップ")
                st.success(" / ".join(msg_parts) + " しました。")
                st.rerun()

        with st.expander("講演自動割り当て", expanded=False):
            _render_talk_auto_allocator()

        with st.expander("プロジェクト（保存/読込）", expanded=False):
            _render_project_persistence()

        submissions_sb: list[Submission] | None = st.session_state.get("submissions")
        sessions_sb: list[Session] = st.session_state.get("sessions", [])
        if submissions_sb or sessions_sb:
            st.divider()
        if submissions_sb:
            st.caption(f"応募: {len(submissions_sb)} 件")
        if sessions_sb:
            st.caption(f"セッション: {len(sessions_sb)} 件")

    submissions: list[Submission] | None = st.session_state.get("submissions")
    tab_submissions, tab_schedule = st.tabs(["応募一覧", "スケジュール"])

    with tab_submissions:
        if submissions:
            st.dataframe(_submissions_preview(submissions), use_container_width=True)
            _render_submissions_summary(submissions)
        else:
            st.info("サイドバーの「ファイルを読み込む」ボタンから応募データのExcelを読み込んでください。")

    with tab_schedule:
        _render_schedule_view(
            _current_schedule_config(), st.session_state.get("sessions", [])
        )


def _guess_index(semantic: str, options: list[str | None]) -> int:
    """Return the index of the best-guess source column for a semantic field."""
    keywords = COLUMN_HEURISTICS.get(semantic, ())
    for idx, opt in enumerate(options):
        if opt is None:
            continue
        lowered = opt.lower()
        if any(kw.lower() in lowered for kw in keywords):
            return idx
    return 0


def _index_of(options: list[str | None], value: str | None) -> int:
    """Return the index of `value` in `options`, or 0 (None) when missing."""
    try:
        return options.index(value)
    except ValueError:
        return 0


def _custom_fields_state() -> list[dict]:
    """Return the session-state list of user-defined custom field entries."""
    if "custom_fields" not in st.session_state:
        st.session_state["custom_fields"] = []
    return st.session_state["custom_fields"]


@st.fragment
def _custom_fields_fragment(source_options: list[str | None]) -> None:
    """Render custom-field rows and an add button within a fragment.

    Using a fragment lets `st.rerun(scope="fragment")` refresh only this
    section after add/remove actions, so the enclosing dialog stays open.
    """
    custom_fields = _custom_fields_state()
    for entry in list(custom_fields):
        cid = entry["id"]
        name_col, col_col, rm_col = st.columns([3, 3, 1])
        with name_col:
            name = st.text_input(
                "フィールド名",
                value=entry.get("name", ""),
                key=f"cf_name_{cid}",
                placeholder="例: 連絡先メール",
            )
        with col_col:
            column = st.selectbox(
                "Excelカラム",
                options=source_options,
                index=_index_of(source_options, entry.get("column")),
                format_func=lambda x: "（未割当）" if x is None else str(x),
                key=f"cf_col_{cid}",
            )
        with rm_col:
            st.markdown("<div style='height:1.75rem'></div>", unsafe_allow_html=True)
            if st.button("削除", key=f"cf_rm_{cid}"):
                st.session_state["custom_fields"] = [
                    e for e in custom_fields if e["id"] != cid
                ]
                st.rerun(scope="fragment")
        entry["name"] = name
        entry["column"] = column

    if st.button("＋ カスタムフィールドを追加", key="cf_add"):
        custom_fields.append({"id": uuid.uuid4().hex[:8], "name": "", "column": None})
        st.rerun(scope="fragment")


def _compute_extras() -> dict[str, str]:
    """Build the extras mapping {custom_name: source_column} from session state."""
    extras: dict[str, str] = {}
    for entry in _custom_fields_state():
        name = (entry.get("name") or "").strip()
        column = entry.get("column")
        if name and column:
            extras[name] = column
    return extras


DEFAULT_ROOMS_TEXT: str = "第1会場\n第2会場\n第3会場"


def _init_schedule_defaults() -> None:
    """Seed default schedule settings and empty session list on first run."""
    defaults = {
        "cfg_start_date": date.today(),
        "cfg_num_days": 1,
        "cfg_start_time": time(9, 0),
        "cfg_end_time": time(18, 0),
        "cfg_slot_minutes": 15,
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value
    if "cfg_rooms_text_0" not in st.session_state:
        # Migrate from a legacy single-text key if present
        legacy = st.session_state.pop("cfg_rooms_text", None)
        st.session_state["cfg_rooms_text_0"] = legacy or DEFAULT_ROOMS_TEXT
    if "sessions" not in st.session_state:
        st.session_state["sessions"] = []


def _parse_rooms_text(text: str) -> list[str]:
    """Split a multi-line rooms text into a clean list."""
    return [line.strip() for line in (text or "").splitlines() if line.strip()]


def _current_schedule_config() -> ScheduleConfig:
    """Build a ScheduleConfig from the current sidebar session state."""
    start_date: date = st.session_state["cfg_start_date"]
    num_days: int = int(st.session_state["cfg_num_days"])
    days = [start_date + timedelta(days=i) for i in range(num_days)]
    rooms_by_day: dict[date, list[str]] = {}
    for i, d in enumerate(days):
        rooms_by_day[d] = _parse_rooms_text(
            st.session_state.get(f"cfg_rooms_text_{i}", "")
        )
    return ScheduleConfig(
        days=days,
        rooms_by_day=rooms_by_day,
        start_time=st.session_state["cfg_start_time"],
        end_time=st.session_state["cfg_end_time"],
        slot_minutes=int(st.session_state["cfg_slot_minutes"]),
    )


def _format_day(d: date) -> str:
    """Format a date as 'M/D (曜)' using Japanese weekday abbreviations."""
    return f"{d.month}/{d.day} ({JP_WEEKDAYS[d.weekday()]})"


def _render_schedule_view(cfg: ScheduleConfig, sessions: list[Session]) -> None:
    """Render the schedule grid, one tab per conference day."""
    if cfg.end_time <= cfg.start_time:
        st.error("終了時刻は開始時刻より後に設定してください。")
        return
    if not cfg.days:
        st.info("サイドバーの「スケジュール設定」で会期日数を指定してください。")
        return
    if not cfg.all_rooms:
        st.info("サイドバーの「スケジュール設定」で各日の会場を入力してください。")
        return

    day_tabs = st.tabs([_format_day(d) for d in cfg.days])
    for idx, day in enumerate(cfg.days):
        with day_tabs[idx]:
            day_rooms = cfg.rooms_for_day(day)
            day_sessions = [s for s in sessions if s.day == day]
            btn_col, _spacer = st.columns([2, 8])
            with btn_col:
                if st.button(
                    "＋ セッション追加",
                    key=f"btn_add_day_{day.isoformat()}",
                    width="stretch",
                ):
                    _open_add_session_dialog_for_day(day, cfg)
            if not day_rooms:
                st.info(f"{_format_day(day)} の会場が未設定です。")
                continue
            _render_day_session_table(day_sessions)
            st.markdown(
                _render_schedule_grid_html(cfg, day, day_sessions),
                unsafe_allow_html=True,
            )


def _minutes_from_midnight(t: time) -> int:
    """Return minutes since 00:00 for a naive time value."""
    return t.hour * 60 + t.minute


def _render_schedule_grid_html(
    cfg: ScheduleConfig, day: date, sessions: list[Session]
) -> str:
    """Render the timetable grid for a given day using that day's configured rooms."""
    rooms = cfg.rooms_for_day(day)
    slots = generate_time_slots(cfg.start_time, cfg.end_time, cfg.slot_minutes)
    start_min = _minutes_from_midnight(cfg.start_time)
    total_min = _minutes_from_midnight(cfg.end_time) - start_min
    body_height = total_min * PX_PER_MINUTE
    slot_px = cfg.slot_minutes * PX_PER_MINUTE
    cols_template = f"{TIME_COL_WIDTH_PX}px repeat({len(rooms)}, 1fr)"

    parts: list[str] = ['<div class="sched-wrap">']
    parts.append(f'<div class="sched-header" style="grid-template-columns:{cols_template}">')
    parts.append("<div></div>")
    for room in rooms:
        parts.append(f"<div>{escape(room)}</div>")
    parts.append("</div>")

    parts.append(
        f'<div class="sched-body" '
        f'style="grid-template-columns:{cols_template};height:{body_height}px">'
    )
    parts.append('<div class="time-axis">')
    for slot in slots:
        top = (_minutes_from_midnight(slot) - start_min) * PX_PER_MINUTE
        parts.append(
            f'<span class="time-label" style="top:{top}px">'
            f'{slot.strftime("%H:%M")}</span>'
        )
    parts.append("</div>")
    for room in rooms:
        parts.append(
            f'<div class="room-col" style="background-size:100% {slot_px}px">'
        )
        for s in (x for x in sessions if x.room == room):
            parts.append(_render_session_block_html(s, start_min))
        parts.append("</div>")
    parts.append("</div></div>")
    return "".join(parts)


def _render_session_block_html(s: Session, grid_start_min: int) -> str:
    """Render a session block with a header and talks arranged horizontally."""
    s_start = _minutes_from_midnight(s.start_time)
    s_end = _minutes_from_midnight(s.end_time)
    top = max(0, (s_start - grid_start_min) * PX_PER_MINUTE)
    height = max(24, (s_end - s_start) * PX_PER_MINUTE)
    header_html = (
        '<div class="session-header">'
        f'<div class="session-time">'
        f'{s.start_time.strftime("%H:%M")} – {s.end_time.strftime("%H:%M")}'
        f"</div>"
        f'<div class="session-title">{escape(s.title or "(無題)")}</div>'
        + (
            f'<div class="session-chair">座長: {escape(s.chair)}</div>' if s.chair else ""
        )
        + "</div>"
    )
    if s.talks:
        submissions = st.session_state.get("submissions") or []
        sub_by_id = {sub.id: sub for sub in submissions}
        ordered = sorted(s.talks, key=lambda t: t.start_time)
        tiles = "".join(_render_talk_tile_html(t, sub_by_id) for t in ordered)
        body_html = f'<div class="session-talks-row">{tiles}</div>'
    else:
        body_html = '<div class="session-empty">（講演未割当）</div>'
    return (
        f'<div class="session-block" style="top:{top}px;height:{height}px">'
        f"{header_html}{body_html}"
        f"</div>"
    )


def _render_talk_tile_html(talk: Talk, sub_by_id: dict[str, Submission]) -> str:
    """Render one talk as a flex tile within the session's horizontal row."""
    sub = sub_by_id.get(talk.submission_id)
    display_title = talk.title_override or (sub.title if sub else "(不明)")
    authors_line = ", ".join(sub.authors) if sub else ""
    time_html = (
        f'<div class="talk-time">'
        f'{talk.start_time.strftime("%H:%M")}–{talk.end_time.strftime("%H:%M")}'
        f"</div>"
    )
    title_html = f'<div class="talk-title">{escape(display_title)}</div>'
    authors_html = (
        f'<div class="talk-authors">{escape(authors_line)}</div>' if authors_line else ""
    )
    return (
        '<div class="talk-tile">'
        f"{time_html}{title_html}{authors_html}"
        f"</div>"
    )


@st.dialog("セッションを追加", width="medium")
def _add_session_dialog(cfg: ScheduleConfig) -> None:
    """Modal dialog to create a new session at a specific day/room/time range."""
    if not cfg.days:
        st.warning(
            "先にサイドバーの「スケジュール設定」で会期日を設定してください。"
        )
        return

    pending_day = st.session_state.get("_pending_new_day")
    day = pending_day if pending_day in cfg.days else cfg.days[0]
    st.caption(f"日付: **{_format_day(day)}**")

    day_rooms = cfg.rooms_for_day(day)
    if not day_rooms:
        st.warning(
            f"{_format_day(day)} の会場が未設定です。"
            " サイドバーの「スケジュール設定」から設定してください。"
        )
        return

    room = st.selectbox("会場", options=day_rooms, key="new_ss_room")

    default_end_min = min(
        _minutes_from_midnight(cfg.start_time) + 60,
        _minutes_from_midnight(cfg.end_time),
    )
    default_end = time(default_end_min // 60, default_end_min % 60)

    c3, c4 = st.columns(2)
    with c3:
        start = st.time_input(
            "開始時刻",
            value=cfg.start_time,
            step=timedelta(minutes=5),
            key="new_ss_start",
        )
    with c4:
        end = st.time_input(
            "終了時刻",
            value=default_end,
            step=timedelta(minutes=5),
            key="new_ss_end",
        )

    title = st.text_input("セッション名", placeholder="例: シンポジウム1", key="new_ss_title")
    chair = st.text_input("座長", placeholder="例: 田中太郎", key="new_ss_chair")
    talk_min = st.number_input(
        "1講演の長さ（分）",
        min_value=1,
        max_value=180,
        value=15,
        step=5,
        key="new_ss_talk_min",
        help="このセッション内で1講演あたりに割り当てる既定の時間です。",
    )
    auto_alloc = st.checkbox(
        "自動割り当ての対象",
        value=True,
        key="new_ss_auto",
        help="OFFにすると、講演自動割り当ての対象外となります。",
    )

    if st.button("作成", type="primary", use_container_width=True, key="new_ss_submit"):
        if end <= start:
            st.error("終了時刻は開始時刻より後にしてください。")
            return
        if start < cfg.start_time or end > cfg.end_time:
            st.error(
                f"セッションはグリッド時間範囲 "
                f"{cfg.start_time.strftime('%H:%M')}–{cfg.end_time.strftime('%H:%M')} "
                "内に収めてください。"
            )
            return
        new_session = Session(
            id=uuid.uuid4().hex[:8],
            day=day,
            room=room,
            start_time=start,
            end_time=end,
            title=title.strip(),
            chair=chair.strip(),
            talk_minutes=int(talk_min),
            auto_allocate=bool(auto_alloc),
        )
        st.session_state["sessions"].append(new_session)
        st.rerun()


SESSION_TABLE_RATIOS: tuple[float, ...] = (2.0, 2.5, 5.0, 3.0, 0.8, 0.8)
SESSION_TABLE_HEADERS: tuple[str, ...] = ("会場", "時刻", "タイトル", "座長", "", "")
_DIALOG_KEYS: tuple[str, ...] = (
    "new_ss_room",
    "new_ss_start",
    "new_ss_end",
    "new_ss_title",
    "new_ss_chair",
    "new_ss_talk_min",
    "new_ss_auto",
)
_EDIT_DIALOG_KEYS: tuple[str, ...] = (
    "edit_ss_room",
    "edit_ss_start",
    "edit_ss_end",
    "edit_ss_title",
    "edit_ss_chair",
    "edit_ss_talk_min",
    "edit_ss_auto",
)


def _open_add_session_dialog_for_day(day: date, cfg: ScheduleConfig) -> None:
    """Reset dialog widget state and open the add-session dialog for `day`."""
    for key in _DIALOG_KEYS:
        st.session_state.pop(key, None)
    st.session_state["_pending_new_day"] = day
    _add_session_dialog(cfg)


SESSION_TABLE_MAX_VISIBLE_ROWS: int = 5
SESSION_TABLE_ROW_PX: int = 55


def _render_day_session_table(day_sessions: list[Session]) -> None:
    """Render a standalone session table with a fixed-height scrollable body."""
    if not day_sessions:
        return
    cfg = _current_schedule_config()
    header_cols = st.columns(SESSION_TABLE_RATIOS)
    for col, label in zip(header_cols, SESSION_TABLE_HEADERS):
        col.markdown(f"**{label}**")

    if len(day_sessions) > SESSION_TABLE_MAX_VISIBLE_ROWS:
        body = st.container(
            height=SESSION_TABLE_MAX_VISIBLE_ROWS * SESSION_TABLE_ROW_PX + 20
        )
    else:
        body = st.container()

    with body:
        for s in sorted(day_sessions, key=lambda x: (x.start_time, x.room)):
            row_cols = st.columns(SESSION_TABLE_RATIOS)
            row_cols[0].text(s.room)
            row_cols[1].text(
                f"{s.start_time.strftime('%H:%M')}–{s.end_time.strftime('%H:%M')}"
            )
            title_text = s.title or "(無題)"
            if s.talks:
                title_text += f"  ({len(s.talks)}件)"
            row_cols[2].text(title_text)
            row_cols[3].text(s.chair or "—")
            with row_cols[4]:
                if st.button("✎", key=f"edit_row_{s.id}", help="編集"):
                    _open_edit_session_dialog(s.id, cfg)
            with row_cols[5]:
                if st.button("×", key=f"del_row_{s.id}", help="セッションを削除"):
                    st.session_state["sessions"] = [
                        x for x in st.session_state["sessions"] if x.id != s.id
                    ]
                    st.rerun()


PROJECT_FILE_VERSION: int = 1


def _serialize_project() -> dict:
    """Convert schedule settings, submissions, and sessions into a JSON dict."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    submissions: list[Submission] = st.session_state.get("submissions") or []
    num_days = int(st.session_state["cfg_num_days"])
    rooms_text_per_day = [
        st.session_state.get(f"cfg_rooms_text_{i}", "") for i in range(num_days)
    ]
    return {
        "version": PROJECT_FILE_VERSION,
        "schedule_config": {
            "start_date": st.session_state["cfg_start_date"].isoformat(),
            "num_days": num_days,
            "rooms_text_per_day": rooms_text_per_day,
            "start_time": st.session_state["cfg_start_time"].strftime("%H:%M"),
            "end_time": st.session_state["cfg_end_time"].strftime("%H:%M"),
            "slot_minutes": int(st.session_state["cfg_slot_minutes"]),
        },
        "submissions": [
            {
                "id": s.id,
                "title": s.title,
                "authors": s.authors,
                "affiliations": s.affiliations,
                "abstract": s.abstract,
                "keywords": s.keywords,
                "category": s.category,
                "presentation_type": s.presentation_type,
                "extras": s.extras,
            }
            for s in submissions
        ],
        "sessions": [
            {
                "id": s.id,
                "day": s.day.isoformat(),
                "room": s.room,
                "start_time": s.start_time.strftime("%H:%M"),
                "end_time": s.end_time.strftime("%H:%M"),
                "title": s.title,
                "chair": s.chair,
                "talk_minutes": s.talk_minutes,
                "auto_allocate": s.auto_allocate,
                "talks": [
                    {
                        "id": t.id,
                        "submission_id": t.submission_id,
                        "start_time": t.start_time.strftime("%H:%M"),
                        "end_time": t.end_time.strftime("%H:%M"),
                        "title_override": t.title_override,
                    }
                    for t in s.talks
                ],
            }
            for s in sessions
        ],
    }


def _deserialize_project(data: dict) -> None:
    """Restore schedule settings, submissions, and sessions from a saved dict."""
    cfg = data.get("schedule_config") or {}
    if "start_date" in cfg:
        st.session_state["cfg_start_date"] = date.fromisoformat(cfg["start_date"])
    if "num_days" in cfg:
        st.session_state["cfg_num_days"] = int(cfg["num_days"])
    rooms_per_day: list[str] = cfg.get("rooms_text_per_day") or []
    if not rooms_per_day and "rooms_text" in cfg:
        rooms_per_day = [cfg["rooms_text"]]  # backward-compat for older files
    num_days = int(cfg.get("num_days", len(rooms_per_day) or 1))
    for i in range(num_days):
        value = rooms_per_day[i] if i < len(rooms_per_day) else (
            rooms_per_day[0] if rooms_per_day else DEFAULT_ROOMS_TEXT
        )
        st.session_state[f"cfg_rooms_text_{i}"] = value
    if "start_time" in cfg:
        st.session_state["cfg_start_time"] = time.fromisoformat(cfg["start_time"])
    if "end_time" in cfg:
        st.session_state["cfg_end_time"] = time.fromisoformat(cfg["end_time"])
    if "slot_minutes" in cfg:
        st.session_state["cfg_slot_minutes"] = int(cfg["slot_minutes"])

    st.session_state["submissions"] = [
        Submission(
            id=s["id"],
            title=s.get("title", ""),
            authors=list(s.get("authors", [])),
            affiliations=list(s.get("affiliations", [])),
            abstract=s.get("abstract", ""),
            keywords=list(s.get("keywords", [])),
            category=s.get("category", ""),
            presentation_type=s.get("presentation_type", ""),
            extras=dict(s.get("extras", {})),
        )
        for s in data.get("submissions", [])
    ]

    st.session_state["sessions"] = [
        Session(
            id=s["id"],
            day=date.fromisoformat(s["day"]),
            room=s["room"],
            start_time=time.fromisoformat(s["start_time"]),
            end_time=time.fromisoformat(s["end_time"]),
            title=s.get("title", ""),
            chair=s.get("chair", ""),
            talk_minutes=int(s.get("talk_minutes", 15)),
            auto_allocate=bool(s.get("auto_allocate", True)),
            talks=[
                Talk(
                    id=t["id"],
                    submission_id=t["submission_id"],
                    start_time=time.fromisoformat(t["start_time"]),
                    end_time=time.fromisoformat(t["end_time"]),
                    title_override=t.get("title_override", ""),
                )
                for t in s.get("talks", [])
            ],
        )
        for s in data.get("sessions", [])
    ]


def _apply_pending_restore() -> None:
    """Apply a queued project payload before any widgets are instantiated.

    Writing to a widget's session_state key after the widget has rendered
    raises a StreamlitAPIException, so project restoration is deferred to
    the next rerun and executed here (called at the top of `main`).
    """
    data = st.session_state.pop("_pending_restore", None)
    if data is None:
        return
    try:
        _deserialize_project(data)
        st.toast("プロジェクトを復元しました。")
    except Exception as exc:
        st.toast(f"復元に失敗しました: {exc}")


def _render_project_persistence() -> None:
    """Sidebar UI for saving the current project to JSON and loading it back."""
    payload = json.dumps(_serialize_project(), ensure_ascii=False, indent=2)
    st.download_button(
        "現在の状態を保存",
        data=payload.encode("utf-8"),
        file_name=f"program_project_{date.today().isoformat()}.json",
        mime="application/json",
        width="stretch",
        key="btn_save_project",
    )

    uploaded = st.file_uploader(
        "保存したJSONを読み込む",
        type=["json"],
        key="load_project_file",
    )
    if uploaded is not None:
        if st.button(
            "このファイルから復元",
            key="btn_load_project",
            width="stretch",
            type="primary",
        ):
            try:
                data = json.loads(uploaded.getvalue().decode("utf-8"))
            except Exception as exc:
                st.error(f"JSONの解析に失敗しました: {exc}")
                return
            st.session_state["_pending_restore"] = data
            st.rerun()


EN_WEEKDAYS: tuple[str, ...] = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")


@dataclass
class _HtmlExportOpts:
    """Options controlling the standalone HTML program output."""

    title: str
    language: str  # "ja" | "en"
    pdf_url_field: tuple[str, str] | None  # (column_name, kind) or None


def _format_day_en(d: date) -> str:
    """Format a date as 'M/D (Mon)' using English weekday abbreviations."""
    return f"{d.month}/{d.day} ({EN_WEEKDAYS[d.weekday()]})"


_HTML_I18N = {
    "ja": {
        "chairPrefix": "座長: ",
        "authors": "著者",
        "category": "分野",
        "type": "形式",
        "keywords": "キーワード",
        "openPdf": "要旨PDFを開く",
        "untitled": "(無題)",
    },
    "en": {
        "chairPrefix": "Chair: ",
        "authors": "Authors",
        "category": "Category",
        "type": "Type",
        "keywords": "Keywords",
        "openPdf": "Open abstract PDF",
        "untitled": "(Untitled)",
    },
}


_HTML_CSS = """
* { box-sizing: border-box; }
body {
    font-family: system-ui, -apple-system, "Hiragino Kaku Gothic ProN",
        "Yu Gothic", sans-serif;
    margin: 16px;
    background: #fff;
    color: #111;
}
.program-title { font-size: 1.4rem; margin: 0 0 1rem 0; }
.day-tabs {
    display: flex;
    flex-wrap: wrap;
    gap: 2px;
    border-bottom: 2px solid #d9dce2;
    margin-bottom: 12px;
}
.day-tab {
    padding: 6px 14px;
    background: #f0f0f0;
    border: none;
    cursor: pointer;
    border-radius: 4px 4px 0 0;
    font: inherit;
    color: #444;
}
.day-tab.active {
    background: #1565c0;
    color: #fff;
    font-weight: 600;
}
.day-panel[hidden] { display: none; }
.grid {
    border: 1px solid #d9dce2;
    border-radius: 6px;
    overflow: hidden;
    background: #fff;
    font-size: 0.78rem;
}
.grid-header, .grid-body { display: grid; }
.grid-header { background: #eceef3; font-weight: 600; }
.grid-header > div {
    padding: 6px 8px;
    border-right: 1px solid #d9dce2;
    border-bottom: 1px solid #d9dce2;
    text-align: center;
}
.grid-header > div:last-child { border-right: none; }
.grid-body { position: relative; }
.time-axis {
    position: relative;
    background: #f7f7fa;
    border-right: 1px solid #d9dce2;
}
.time-label {
    position: absolute;
    right: 6px;
    color: #6b6f76;
    font-size: 0.7rem;
    font-variant-numeric: tabular-nums;
    line-height: 1;
    padding-top: 1px;
}
.room-col {
    position: relative;
    border-right: 1px solid #eceef3;
    background-image: linear-gradient(#eceef3 1px, transparent 1px);
    background-repeat: repeat-y;
}
.room-col:last-child { border-right: none; }
.session-block {
    position: absolute;
    left: 3px;
    right: 3px;
    background: #e3f2fd;
    border: 1px solid #90caf9;
    border-radius: 4px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    line-height: 1.2;
}
.session-header {
    padding: 3px 6px;
    background: rgba(255, 255, 255, 0.55);
    border-bottom: 1px solid #90caf9;
    flex: 0 0 auto;
}
.session-time {
    color: #1565c0;
    font-weight: 600;
    font-variant-numeric: tabular-nums;
    font-size: 0.68rem;
}
.session-title {
    font-weight: 600;
    color: #0d3b6b;
    margin-top: 1px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}
.session-chair {
    color: #5f6368;
    font-size: 0.66rem;
    margin-top: 1px;
}
.session-talks-row {
    flex: 1 1 auto;
    display: flex;
    flex-direction: row;
    min-height: 0;
}
.talk-tile {
    flex: 1 1 0;
    min-width: 0;
    padding: 3px 5px;
    background: #fff8e1;
    border-right: 1px solid #ffca28;
    overflow: hidden;
    cursor: pointer;
    transition: background 0.12s ease;
}
.talk-tile:hover { background: #ffe69a; }
.talk-tile:last-child { border-right: none; }
.talk-time {
    color: #a47300;
    font-weight: 600;
    font-variant-numeric: tabular-nums;
    font-size: 0.62rem;
}
.talk-title {
    font-weight: 600;
    color: #3e2723;
    margin-top: 1px;
    overflow: hidden;
}
.talk-authors {
    color: #5f6368;
    font-size: 0.62rem;
    margin-top: 1px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}
.session-empty {
    flex: 1 1 auto;
    padding: 4px 6px;
    color: #8a8d91;
    font-size: 0.66rem;
    font-style: italic;
}
.modal-backdrop {
    position: fixed;
    inset: 0;
    background: rgba(0, 0, 0, 0.5);
    display: flex;
    align-items: center;
    justify-content: center;
    z-index: 100;
    padding: 16px;
}
.modal-backdrop[hidden] { display: none; }
.modal {
    background: #fff;
    max-width: 640px;
    width: 100%;
    max-height: 85vh;
    overflow-y: auto;
    border-radius: 8px;
    padding: 24px 28px;
    position: relative;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
    font-size: 0.9rem;
}
.modal-close {
    position: absolute;
    top: 8px;
    right: 14px;
    background: none;
    border: none;
    font-size: 22px;
    cursor: pointer;
    color: #6b6f76;
    line-height: 1;
}
.modal h2 { margin: 0 0 6px 0; font-size: 1.2rem; color: #111; }
.modal .time-room { color: #5f6368; margin-bottom: 14px; }
.modal .field { margin-bottom: 10px; }
.modal .field-label {
    font-weight: 600;
    color: #333;
    font-size: 0.82rem;
    display: inline-block;
    margin-right: 6px;
}
.modal .abstract {
    white-space: pre-wrap;
    background: #f7f7fa;
    padding: 10px 12px;
    border-radius: 4px;
    margin-top: 4px;
    line-height: 1.5;
}
.modal .chip {
    display: inline-block;
    background: #e0f2f1;
    color: #00695c;
    padding: 2px 8px;
    border-radius: 12px;
    font-size: 0.75rem;
    margin: 0 4px 4px 0;
}
.modal a { color: #1565c0; }
"""

_HTML_JS = """
const data = JSON.parse(document.getElementById('program-data').textContent);
const dayTabsEl = document.getElementById('day-tabs');
const dayPanelsEl = document.getElementById('day-panels');
const modalBackdrop = document.getElementById('modal-backdrop');
const modalBody = document.getElementById('modal-body');
const modalClose = document.querySelector('.modal-close');

function escapeHtml(s) {
    if (s == null) return '';
    return String(s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function selectDay(idx) {
    document.querySelectorAll('.day-tab').forEach((el, i) => {
        el.classList.toggle('active', i === idx);
    });
    document.querySelectorAll('.day-panel').forEach((el, i) => {
        el.hidden = i !== idx;
    });
}

function renderTabs() {
    data.days.forEach((day, idx) => {
        const btn = document.createElement('button');
        btn.className = 'day-tab' + (idx === 0 ? ' active' : '');
        btn.textContent = day.label;
        btn.addEventListener('click', () => selectDay(idx));
        dayTabsEl.appendChild(btn);
    });
}

function renderPanels() {
    data.days.forEach((day, idx) => {
        const panel = document.createElement('div');
        panel.className = 'day-panel';
        panel.hidden = idx !== 0;
        panel.appendChild(buildGrid(day));
        dayPanelsEl.appendChild(panel);
    });
}

function buildGrid(day) {
    const rooms = day.rooms || [];
    const startMin = data.startMinutes;
    const endMin = data.endMinutes;
    const slotMin = data.slotMinutes;
    const ppm = data.pxPerMinute;
    const totalMin = endMin - startMin;
    const bodyHeight = totalMin * ppm;
    const cols = '56px repeat(' + rooms.length + ', 1fr)';

    const wrap = document.createElement('div');
    wrap.className = 'grid';

    const header = document.createElement('div');
    header.className = 'grid-header';
    header.style.gridTemplateColumns = cols;
    header.appendChild(document.createElement('div'));
    rooms.forEach((room) => {
        const cell = document.createElement('div');
        cell.textContent = room;
        header.appendChild(cell);
    });
    wrap.appendChild(header);

    const body = document.createElement('div');
    body.className = 'grid-body';
    body.style.gridTemplateColumns = cols;
    body.style.height = bodyHeight + 'px';

    const timeAxis = document.createElement('div');
    timeAxis.className = 'time-axis';
    for (let m = startMin; m < endMin; m += slotMin) {
        const lbl = document.createElement('span');
        lbl.className = 'time-label';
        lbl.style.top = ((m - startMin) * ppm) + 'px';
        const h = Math.floor(m / 60);
        const mm = m % 60;
        lbl.textContent = String(h).padStart(2, '0') + ':' + String(mm).padStart(2, '0');
        timeAxis.appendChild(lbl);
    }
    body.appendChild(timeAxis);

    rooms.forEach((room) => {
        const col = document.createElement('div');
        col.className = 'room-col';
        col.style.backgroundSize = '100% ' + (slotMin * ppm) + 'px';
        day.sessions.filter((s) => s.room === room).forEach((session) => {
            col.appendChild(buildSessionBlock(session));
        });
        body.appendChild(col);
    });
    wrap.appendChild(body);
    return wrap;
}

function buildSessionBlock(session) {
    const ppm = data.pxPerMinute;
    const startMin = data.startMinutes;
    const top = Math.max(0, (session.startMinutes - startMin) * ppm);
    const height = Math.max(24, (session.endMinutes - session.startMinutes) * ppm);
    const block = document.createElement('div');
    block.className = 'session-block';
    block.style.top = top + 'px';
    block.style.height = height + 'px';

    const header = document.createElement('div');
    header.className = 'session-header';
    header.innerHTML =
        '<div class="session-time">' +
        session.startTime + ' – ' + session.endTime +
        '</div>' +
        '<div class="session-title">' + escapeHtml(session.title || data.i18n.untitled) + '</div>' +
        (session.chair ? '<div class="session-chair">' + data.i18n.chairPrefix + escapeHtml(session.chair) + '</div>' : '');
    block.appendChild(header);

    if (session.talks && session.talks.length > 0) {
        const row = document.createElement('div');
        row.className = 'session-talks-row';
        session.talks.forEach((talk) => row.appendChild(buildTalkTile(talk)));
        block.appendChild(row);
    }
    return block;
}

function buildTalkTile(talk) {
    const tile = document.createElement('div');
    tile.className = 'talk-tile';
    tile.innerHTML =
        '<div class="talk-time">' + talk.startTime + '–' + talk.endTime + '</div>' +
        '<div class="talk-title">' + escapeHtml(talk.title) + '</div>' +
        (talk.authors && talk.authors.length > 0
            ? '<div class="talk-authors">' + escapeHtml(talk.authors.join(', ')) + '</div>'
            : '');
    tile.addEventListener('click', () => showTalkModal(talk));
    return tile;
}

function showTalkModal(talk) {
    let html = '<h2>' + escapeHtml(talk.title) + '</h2>';
    html += '<div class="time-room">' + talk.startTime + ' – ' + talk.endTime + '</div>';

    if (talk.authors && talk.authors.length > 0) {
        const list = talk.authors.map((a, i) => {
            const aff = (talk.affiliations && talk.affiliations[i]) || '';
            return aff ? escapeHtml(a) + ' (' + escapeHtml(aff) + ')' : escapeHtml(a);
        }).join(', ');
        html += '<div class="field"><span class="field-label">' + data.i18n.authors + ':</span>' + list + '</div>';
    }
    if (talk.category) {
        html += '<div class="field"><span class="field-label">' + data.i18n.category + ':</span>' + escapeHtml(talk.category) + '</div>';
    }
    if (talk.presentationType) {
        html += '<div class="field"><span class="field-label">' + data.i18n.type + ':</span>' + escapeHtml(talk.presentationType) + '</div>';
    }
    if (talk.keywords && talk.keywords.length > 0) {
        const chips = talk.keywords.map((k) => '<span class="chip">' + escapeHtml(k) + '</span>').join('');
        html += '<div class="field"><span class="field-label">' + data.i18n.keywords + ':</span>' + chips + '</div>';
    }
    if (talk.pdfUrl) {
        html += '<div class="field"><a href="' + escapeHtml(talk.pdfUrl) + '" target="_blank" rel="noopener">' + data.i18n.openPdf + '</a></div>';
    }
    if (talk.extras) {
        Object.entries(talk.extras).forEach(([k, v]) => {
            if (v) {
                html += '<div class="field"><span class="field-label">' + escapeHtml(k) + ':</span>' + escapeHtml(v) + '</div>';
            }
        });
    }

    modalBody.innerHTML = html;
    modalBackdrop.hidden = false;
}

function closeModal() { modalBackdrop.hidden = true; }

modalClose.addEventListener('click', closeModal);
modalBackdrop.addEventListener('click', (e) => {
    if (e.target === modalBackdrop) closeModal();
});
document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeModal();
});

renderTabs();
renderPanels();
"""

_HTML_TEMPLATE = string.Template(
    """<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>$title</title>
<style>$css</style>
</head>
<body>
<h1 class="program-title">$title</h1>
<div class="day-tabs" id="day-tabs"></div>
<div class="day-panels" id="day-panels"></div>

<div class="modal-backdrop" id="modal-backdrop" hidden>
  <div class="modal" role="dialog" aria-modal="true">
    <button class="modal-close" aria-label="閉じる">×</button>
    <div class="modal-body" id="modal-body"></div>
  </div>
</div>

<script id="program-data" type="application/json">$data_json</script>
<script>$js</script>
</body>
</html>
"""
)


def _build_program_html(
    sessions: list[Session],
    cfg: ScheduleConfig,
    sub_by_id: dict[str, Submission],
    opts: _HtmlExportOpts,
) -> str:
    """Render the program as a single self-contained HTML string."""
    day_formatter = _format_day if opts.language == "ja" else _format_day_en
    days_payload = []
    for d in cfg.days:
        day_sessions = sorted(
            (s for s in sessions if s.day == d),
            key=lambda s: (s.start_time, s.room),
        )
        days_payload.append(
            {
                "label": day_formatter(d),
                "date": d.isoformat(),
                "rooms": cfg.rooms_for_day(d),
                "sessions": [
                    _session_to_payload(s, sub_by_id, opts) for s in day_sessions
                ],
            }
        )

    payload = {
        "title": opts.title,
        "startMinutes": _minutes_from_midnight(cfg.start_time),
        "endMinutes": _minutes_from_midnight(cfg.end_time),
        "slotMinutes": cfg.slot_minutes,
        "pxPerMinute": PX_PER_MINUTE,
        "days": days_payload,
        "i18n": _HTML_I18N.get(opts.language, _HTML_I18N["ja"]),
    }
    data_json = json.dumps(payload, ensure_ascii=False).replace("</", r"<\/")
    return _HTML_TEMPLATE.substitute(
        title=escape(opts.title),
        css=_HTML_CSS,
        js=_HTML_JS,
        data_json=data_json,
    )


def _session_to_payload(
    session: Session, sub_by_id: dict[str, Submission], opts: _HtmlExportOpts
) -> dict:
    return {
        "id": session.id,
        "room": session.room,
        "startTime": session.start_time.strftime("%H:%M"),
        "endTime": session.end_time.strftime("%H:%M"),
        "startMinutes": _minutes_from_midnight(session.start_time),
        "endMinutes": _minutes_from_midnight(session.end_time),
        "title": session.title,
        "chair": session.chair,
        "talks": [
            _talk_to_payload(t, sub_by_id, opts)
            for t in sorted(session.talks, key=lambda x: x.start_time)
        ],
    }


def _talk_to_payload(
    talk: Talk, sub_by_id: dict[str, Submission], opts: _HtmlExportOpts
) -> dict:
    sub = sub_by_id.get(talk.submission_id)
    pdf_url = ""
    if opts.pdf_url_field and sub:
        col, kind = opts.pdf_url_field
        pdf_url = _get_field_value(sub, col, kind)
    return {
        "id": talk.id,
        "startTime": talk.start_time.strftime("%H:%M"),
        "endTime": talk.end_time.strftime("%H:%M"),
        "title": talk.title_override or (sub.title if sub else ""),
        "authors": sub.authors if sub else [],
        "affiliations": sub.affiliations if sub else [],
        "keywords": sub.keywords if sub else [],
        "category": sub.category if sub else "",
        "presentationType": sub.presentation_type if sub else "",
        "extras": dict(sub.extras) if sub else {},
        "pdfUrl": pdf_url,
    }


@st.dialog("Webプログラム出力 (HTML)", width="medium")
def _html_export_dialog() -> None:
    """Modal: configure HTML output options and download a single self-contained file."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    submissions: list[Submission] = st.session_state.get("submissions") or []
    if not sessions:
        st.info("出力するセッションがありません。")
        return

    title = st.text_input(
        "タイトル",
        value=st.session_state.get("html_exp_title", "学術講演会プログラム"),
        key="html_exp_title",
    )
    language = st.radio(
        "言語",
        options=["ja", "en"],
        format_func=lambda x: "日本語" if x == "ja" else "English",
        horizontal=True,
        key="html_exp_language",
    )

    pdf_spec: tuple[str, str] | None = None
    pdf_fields = [f for f in _filterable_fields(submissions) if f[2] in ("extras", "raw")]
    if pdf_fields:
        labels = ["（なし）", *[f[0] for f in pdf_fields]]
        picked = st.selectbox(
            "要旨PDFのURLを含むカラム（任意）",
            options=labels,
            key="html_exp_pdf_field",
            help="選択したカラムの値がURLとして、詳細モーダルにPDFリンクを表示します。",
        )
        if picked != "（なし）":
            _, col_name, kind = pdf_fields[labels.index(picked) - 1]
            pdf_spec = (col_name, kind)

    opts = _HtmlExportOpts(
        title=title or "学術講演会プログラム",
        language=str(language),
        pdf_url_field=pdf_spec,
    )
    cfg = _current_schedule_config()
    sub_by_id = {s.id: s for s in submissions}
    html_str = _build_program_html(sessions, cfg, sub_by_id, opts)

    st.download_button(
        "HTMLをダウンロード",
        data=html_str.encode("utf-8"),
        file_name=f"program_{date.today().isoformat()}.html",
        mime="text/html",
        type="primary",
        width="stretch",
        key="btn_html_exp_download",
    )
    st.caption(
        "単一のHTMLファイルです。Webサーバに置くかiframeで埋め込んで利用できます。"
    )


@dataclass
class _ExportOpts:
    """Options for what to include in each talk cell of the exported workbook."""

    include_id: bool
    include_title: bool
    authors_mode: str  # "none" | "first" | "all"
    include_affiliation: bool


@st.dialog("プログラム出力 (Excel)", width="medium")
def _export_dialog() -> None:
    """Modal: choose fields, generate an Excel workbook, and download it."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    submissions: list[Submission] = st.session_state.get("submissions") or []
    if not sessions:
        st.info("出力するセッションがありません。")
        return

    st.caption("各講演セルに出力する項目を選択してください。")
    c1, c2 = st.columns(2)
    with c1:
        include_id = st.checkbox("番号 (ID)", value=True, key="exp_id")
        include_title = st.checkbox("タイトル", value=True, key="exp_title")
    with c2:
        authors_mode = st.radio(
            "著者",
            options=["none", "first", "all"],
            format_func=lambda x: {
                "none": "なし",
                "first": "筆頭著者のみ",
                "all": "著者全員",
            }[x],
            index=1,
            key="exp_authors_mode",
        )
        include_affiliation = st.checkbox(
            "所属を併記", value=True, key="exp_affiliation"
        )

    opts = _ExportOpts(
        include_id=include_id,
        include_title=include_title,
        authors_mode=str(authors_mode),
        include_affiliation=include_affiliation,
    )

    cfg = _current_schedule_config()
    sub_by_id = {s.id: s for s in submissions}
    wb = _build_program_workbook(sessions, cfg, sub_by_id, opts)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    st.download_button(
        "Excelをダウンロード",
        data=buf.getvalue(),
        file_name=f"program_{date.today().isoformat()}.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        type="primary",
        width="stretch",
        key="btn_exp_download",
    )


def _format_talk_cell(talk: Talk, sub_by_id: dict[str, Submission], opts: _ExportOpts) -> str:
    """Format one talk's content for an Excel cell based on export options."""
    sub = sub_by_id.get(talk.submission_id)
    lines: list[str] = []
    if opts.include_id and sub:
        lines.append(f"[{sub.id}]")
    if opts.include_title:
        lines.append(talk.title_override or (sub.title if sub else "(不明)"))

    if sub and opts.authors_mode != "none" and sub.authors:
        if opts.authors_mode == "first":
            author = sub.authors[0]
            if opts.include_affiliation and sub.affiliations:
                author = f"{author} ({sub.affiliations[0]})"
            lines.append(author)
        else:  # "all"
            if opts.include_affiliation and sub.affiliations:
                paired: list[str] = []
                for i, a in enumerate(sub.authors):
                    aff = sub.affiliations[i] if i < len(sub.affiliations) else ""
                    paired.append(f"{a} ({aff})" if aff else a)
                lines.append(", ".join(paired))
            else:
                lines.append(", ".join(sub.authors))

    return "\n".join(lines)


def _build_program_workbook(
    sessions: list[Session],
    cfg: ScheduleConfig,
    sub_by_id: dict[str, Submission],
    opts: _ExportOpts,
) -> Workbook:
    """Build a program-book-style xlsx workbook (one sheet per conference day)."""
    wb = Workbook()
    wb.remove(wb.active)

    days_with_sessions = [d for d in cfg.days if any(s.day == d for s in sessions)]
    if not days_with_sessions:
        wb.create_sheet(title="Program")
        return wb

    for day in days_with_sessions:
        sheet_title = day.strftime("%m-%d")
        ws = wb.create_sheet(title=sheet_title)
        day_sessions = [s for s in sessions if s.day == day]
        _write_day_sheet(
            ws, day, day_sessions, cfg.rooms_for_day(day), sub_by_id, opts
        )
    return wb


_HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
_SESSION_FILL = PatternFill("solid", fgColor="FFD966")
_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


COLS_PER_ROOM: int = 3


def _write_day_sheet(
    ws,
    day: date,
    day_sessions: list[Session],
    rooms: list[str],
    sub_by_id: dict[str, Submission],
    opts: _ExportOpts,
) -> None:
    """Write one day's program with 3 columns per room (start/end/content).

    Rooms lay out in parallel horizontally so each room can have its own
    independent talk timing without needing cell merges across rooms.
    """
    ws.cell(row=1, column=1, value=f"{day.isoformat()} ({JP_WEEKDAYS[day.weekday()]})")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14)

    row = 3
    # Room name header (merged across the 3 sub-columns of each room)
    for i, room in enumerate(rooms):
        start_col = 1 + i * COLS_PER_ROOM
        end_col = start_col + COLS_PER_ROOM - 1
        ws.merge_cells(
            start_row=row, start_column=start_col, end_row=row, end_column=end_col
        )
        cell = ws.cell(row, start_col, room)
        cell.fill = _HEADER_FILL
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for c in range(start_col, end_col + 1):
            ws.cell(row, c).border = _BORDER
    row += 1

    # Sub-header: 開始 / 終了 / 内容 per room
    for i in range(len(rooms)):
        start_col = 1 + i * COLS_PER_ROOM
        for j, label in enumerate(("開始", "終了", "内容")):
            c = ws.cell(row, start_col + j, label)
            c.fill = _HEADER_FILL
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center")
            c.border = _BORDER
    row += 1

    # Group sessions by (start, end) time so session title rows align across rooms
    groups: dict[tuple[time, time], dict[str, Session]] = {}
    for s in day_sessions:
        groups.setdefault((s.start_time, s.end_time), {})[s.room] = s

    for (g_start, g_end) in sorted(groups.keys()):
        group = groups[(g_start, g_end)]

        # Session title row: for each room, merge its 3 columns and write the title
        for i, room in enumerate(rooms):
            start_col = 1 + i * COLS_PER_ROOM
            end_col = start_col + COLS_PER_ROOM - 1
            session = group.get(room)
            ws.merge_cells(
                start_row=row, start_column=start_col, end_row=row, end_column=end_col
            )
            cell = ws.cell(row, start_col)
            for c in range(start_col, end_col + 1):
                ws.cell(row, c).border = _BORDER
            if session:
                cell.value = session.title or ""
                cell.fill = _SESSION_FILL
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
        row += 1

        # Talk rows — as many as the room with the most talks in this group.
        # Each room fills its own three columns independently in order.
        max_talks = max((len(s.talks) for s in group.values()), default=0)
        if max_talks == 0:
            for i, room in enumerate(rooms):
                start_col = 1 + i * COLS_PER_ROOM
                session = group.get(room)
                if session:
                    ws.cell(row, start_col, g_start.strftime("%H:%M"))
                    ws.cell(row, start_col + 1, g_end.strftime("%H:%M"))
                for j in range(COLS_PER_ROOM):
                    ws.cell(row, start_col + j).border = _BORDER
            row += 1
            continue

        room_talks = {
            room: sorted(group[room].talks, key=lambda t: t.start_time)
            for room in rooms
            if room in group
        }
        for talk_idx in range(max_talks):
            for i, room in enumerate(rooms):
                start_col = 1 + i * COLS_PER_ROOM
                talks = room_talks.get(room, [])
                for j in range(COLS_PER_ROOM):
                    ws.cell(row, start_col + j).border = _BORDER
                if talk_idx < len(talks):
                    talk = talks[talk_idx]
                    ws.cell(row, start_col, talk.start_time.strftime("%H:%M"))
                    ws.cell(row, start_col + 1, talk.end_time.strftime("%H:%M"))
                    content_cell = ws.cell(
                        row, start_col + 2, _format_talk_cell(talk, sub_by_id, opts)
                    )
                    content_cell.alignment = Alignment(wrap_text=True, vertical="center")
                    ws.cell(row, start_col).alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
                    ws.cell(row, start_col + 1).alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
            row += 1

    # Column widths
    for i in range(len(rooms)):
        start_col = 1 + i * COLS_PER_ROOM
        ws.column_dimensions[get_column_letter(start_col)].width = 8
        ws.column_dimensions[get_column_letter(start_col + 1)].width = 8
        ws.column_dimensions[get_column_letter(start_col + 2)].width = 34


FILTERABLE_SEMANTIC_FIELDS: tuple[str, ...] = ("category", "presentation_type")


def _filterable_fields(
    submissions: list[Submission],
) -> list[tuple[str, str, str]]:
    """Return (label, column_name, kind) for fields usable in talk allocation.

    `kind` is one of "semantic", "extras", or "raw" and tells the resolver
    where to look up the value on a submission.
    """
    fields: list[tuple[str, str, str]] = []
    for name in FILTERABLE_SEMANTIC_FIELDS:
        if any(getattr(s, name, "") for s in submissions):
            fields.append((f"{name}（意味フィールド）", name, "semantic"))
    extra_names: set[str] = set()
    for s in submissions:
        extra_names.update(s.extras.keys())
    for name in sorted(extra_names):
        fields.append((f"{name}（カスタム）", name, "extras"))
    raw_names: set[str] = set()
    for s in submissions:
        raw_names.update(str(c) for c in s.raw.keys())
    for name in sorted(raw_names):
        fields.append((f"{name}（元データ）", name, "raw"))
    return fields


def _get_field_value(submission: Submission, column: str, kind: str) -> str:
    """Return the string value of a column on a submission for filter comparison."""
    if kind == "semantic":
        value = getattr(submission, column, "")
    elif kind == "extras":
        value = submission.extras.get(column, "")
    elif kind == "raw":
        value = submission.raw.get(column, "")
    else:
        value = ""
    if value is None:
        return ""
    return str(value).strip()


def _unique_field_values(
    submissions: list[Submission], column: str, kind: str
) -> list[str]:
    """Return sorted unique non-empty values of a column across submissions."""
    values = {_get_field_value(s, column, kind) for s in submissions}
    values.discard("")
    return sorted(values)


def _render_talk_auto_allocator() -> None:
    """Render the talk-auto-allocate form (column + value filter + run button)."""
    submissions: list[Submission] = st.session_state.get("submissions") or []
    sessions: list[Session] = st.session_state.get("sessions", [])

    if not submissions:
        st.info("先に応募データをインポートしてください。")
        return
    if not any(s.auto_allocate for s in sessions):
        st.info("自動割り当て対象のセッションがありません。")
        return

    fields = _filterable_fields(submissions)
    if not fields:
        st.info("フィルタ可能なカラムがありません。")
        return

    field_labels = [f[0] for f in fields]
    picked_label = st.selectbox(
        "対象カラム",
        options=field_labels,
        key="talloc_column",
        help="このカラムの値が下の値と一致する発表が割り当て対象になります。",
    )
    picked = fields[field_labels.index(picked_label)]
    _, col_name, kind = picked

    values = _unique_field_values(submissions, col_name, kind)
    if not values:
        st.info("選択したカラムに有効な値がありません。")
        return
    target_value = st.selectbox("対象値", options=values, key="talloc_value")

    if st.button(
        "講演を自動割り当て",
        width="stretch",
        type="primary",
        key="btn_talloc_run",
    ):
        assigned, unassigned = _auto_allocate_talks(col_name, kind, target_value)
        parts = [f"{assigned} 件割当"]
        if unassigned:
            parts.append(f"{unassigned} 件未割当（枠不足）")
        st.success(" / ".join(parts) + " しました。")
        st.rerun()


def _auto_allocate_talks(
    column: str, kind: str, target_value: str
) -> tuple[int, int]:
    """Fill eligible submissions into auto-allocate sessions in order.

    Returns (assigned_count, remaining_unassigned_count). Sessions are
    processed by (day, start_time, room); eligible submissions are those
    matching the filter and not already used in any talk.
    """
    submissions: list[Submission] = st.session_state.get("submissions") or []
    sessions: list[Session] = st.session_state.get("sessions", [])
    used = {t.submission_id for s in sessions for t in s.talks}
    eligible = [
        s
        for s in submissions
        if s.id not in used
        and _get_field_value(s, column, kind) == target_value
    ]
    if not eligible:
        return 0, 0

    targets = sorted(
        (s for s in sessions if s.auto_allocate),
        key=lambda s: (s.day, s.start_time, s.room),
    )
    idx = 0
    assigned = 0
    for session in targets:
        session_end = _minutes_from_midnight(session.end_time)
        cursor = _minutes_from_midnight(
            max(t.end_time for t in session.talks)
            if session.talks
            else session.start_time
        )
        while cursor + session.talk_minutes <= session_end and idx < len(eligible):
            end_min = cursor + session.talk_minutes
            session.talks.append(
                Talk(
                    id=uuid.uuid4().hex[:8],
                    submission_id=eligible[idx].id,
                    start_time=time(cursor // 60, cursor % 60),
                    end_time=time(end_min // 60, end_min % 60),
                )
            )
            cursor = end_min
            idx += 1
            assigned += 1
        if idx >= len(eligible):
            break
    return assigned, len(eligible) - idx


def _auto_generate_sessions(
    cfg: ScheduleConfig,
    base_minutes: int,
    replace: bool,
    skip_filled: bool,
) -> tuple[int, int]:
    """Generate back-to-back sessions for each day × room pair.

    Returns (created_count, skipped_room_count). If `replace` is True, all
    existing sessions are dropped before generation. Otherwise, when
    `skip_filled` is True, any day/room that already has a session is left
    untouched; when False, new sessions are appended regardless.
    """
    start_total = _minutes_from_midnight(cfg.start_time)
    end_total = _minutes_from_midnight(cfg.end_time)
    if base_minutes <= 0 or end_total - start_total < base_minutes:
        return 0, 0

    existing: list[Session] = (
        [] if replace else list(st.session_state.get("sessions", []))
    )
    filled_pairs = {(s.day, s.room) for s in existing}

    new_sessions: list[Session] = []
    skipped_rooms = 0
    for day in cfg.days:
        for room in cfg.rooms_for_day(day):
            if not replace and skip_filled and (day, room) in filled_pairs:
                skipped_rooms += 1
                continue
            cursor = start_total
            while cursor + base_minutes <= end_total:
                end_min = cursor + base_minutes
                new_sessions.append(
                    Session(
                        id=uuid.uuid4().hex[:8],
                        day=day,
                        room=room,
                        start_time=time(cursor // 60, cursor % 60),
                        end_time=time(end_min // 60, end_min % 60),
                    )
                )
                cursor = end_min

    st.session_state["sessions"] = existing + new_sessions
    return len(new_sessions), skipped_rooms


def _open_edit_session_dialog(session_id: str, cfg: ScheduleConfig) -> None:
    """Reset edit-dialog widget state and open the dialog for `session_id`."""
    for key in _EDIT_DIALOG_KEYS:
        st.session_state.pop(key, None)
    _edit_session_dialog(session_id, cfg)


@st.dialog("セッションを編集", width="large")
def _edit_session_dialog(session_id: str, cfg: ScheduleConfig) -> None:
    """Modal to edit session properties and manage nested talks."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    session = next((s for s in sessions if s.id == session_id), None)
    if session is None:
        st.error("セッションが見つかりません。")
        return

    st.caption(f"日付: **{_format_day(session.day)}**")
    day_rooms = cfg.rooms_for_day(session.day)
    room_options = day_rooms if day_rooms else [session.room]
    room_idx = room_options.index(session.room) if session.room in room_options else 0
    room = st.selectbox(
        "会場", options=room_options, index=room_idx, key="edit_ss_room"
    )
    c1, c2 = st.columns(2)
    with c1:
        start = st.time_input(
            "開始時刻",
            value=session.start_time,
            step=timedelta(minutes=5),
            key="edit_ss_start",
        )
    with c2:
        end = st.time_input(
            "終了時刻",
            value=session.end_time,
            step=timedelta(minutes=5),
            key="edit_ss_end",
        )
    title = st.text_input("セッション名", value=session.title, key="edit_ss_title")
    chair = st.text_input("座長", value=session.chair, key="edit_ss_chair")
    talk_min = st.number_input(
        "1講演の長さ（分）",
        min_value=1,
        max_value=180,
        value=session.talk_minutes,
        step=5,
        key="edit_ss_talk_min",
        help="このセッション内で1講演あたりに割り当てる既定の時間です。",
    )
    auto_alloc = st.checkbox(
        "自動割り当ての対象",
        value=session.auto_allocate,
        key="edit_ss_auto",
        help="OFFにすると、講演自動割り当ての対象外となります。",
    )

    if st.button("保存", type="primary", width="stretch", key="edit_ss_save"):
        if end <= start:
            st.error("終了時刻は開始時刻より後にしてください。")
            return
        if start < cfg.start_time or end > cfg.end_time:
            st.error(
                f"セッションはグリッド時間範囲 "
                f"{cfg.start_time.strftime('%H:%M')}–"
                f"{cfg.end_time.strftime('%H:%M')} 内に収めてください。"
            )
            return
        session.room = room
        session.start_time = start
        session.end_time = end
        session.title = title.strip()
        session.chair = chair.strip()
        session.talk_minutes = int(talk_min)
        session.auto_allocate = bool(auto_alloc)
        st.rerun()

    st.divider()
    st.markdown("##### 講演")
    _talks_editor_fragment(session.id)


@st.fragment
def _talks_editor_fragment(session_id: str) -> None:
    """Render the list of nested talks and a form to add new ones."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    session = next((s for s in sessions if s.id == session_id), None)
    if session is None:
        return
    submissions: list[Submission] = st.session_state.get("submissions") or []
    sub_by_id = {s.id: s for s in submissions}

    talks = sorted(session.talks, key=lambda t: t.start_time)
    if talks:
        ratios = (2.5, 3.0, 5.0, 0.8)
        headers = ("時刻", "発表者", "タイトル", "")
        hdr = st.columns(ratios)
        for col, lbl in zip(hdr, headers):
            col.markdown(f"**{lbl}**")
        for talk in talks:
            sub = sub_by_id.get(talk.submission_id)
            row = st.columns(ratios)
            row[0].text(
                f"{talk.start_time.strftime('%H:%M')}–{talk.end_time.strftime('%H:%M')}"
            )
            row[1].text(", ".join(sub.authors) if sub else "(不明)")
            row[2].text(talk.title_override or (sub.title if sub else "(不明)"))
            with row[3]:
                if st.button("×", key=f"del_talk_{talk.id}", help="講演を削除"):
                    session.talks[:] = [
                        t for t in session.talks if t.id != talk.id
                    ]
                    st.rerun(scope="fragment")
    else:
        st.caption("まだ講演がありません。")

    if not submissions:
        st.info("講演を追加するには、先に応募データをインポートしてください。")
        return

    st.markdown("**講演を追加**")
    session_end_min = _minutes_from_midnight(session.end_time)
    next_start = (
        max(t.end_time for t in session.talks)
        if session.talks
        else session.start_time
    )
    next_start_min = _minutes_from_midnight(next_start)
    next_end_min = next_start_min + session.talk_minutes
    over_capacity = (
        next_start_min >= session_end_min or next_end_min > session_end_min
    )

    all_sessions = st.session_state.get("sessions", [])
    assigned_sub_ids = {
        t.submission_id for sess in all_sessions for t in sess.talks
    }
    available = [s for s in submissions if s.id not in assigned_sub_ids]

    if over_capacity:
        remaining = max(0, session_end_min - next_start_min)
        st.warning(
            f"これ以上講演を追加できません（残り {remaining} 分、1講演 "
            f"{session.talk_minutes} 分）。 "
            "1講演の長さを短くするか、セッションを延長してください。"
        )
    elif not available:
        st.info("すべての発表がいずれかのセッションに割当済みです。")
    else:
        next_end = time(next_end_min // 60, next_end_min % 60)
        st.caption(
            f"追加位置: **{next_start.strftime('%H:%M')}–{next_end.strftime('%H:%M')}** "
            f"（{session.talk_minutes} 分）"
        )

    sub_choice_id: str | None = None
    filtered_available = available
    if available:
        fields = _filterable_fields(submissions)
        if fields:
            label_to_spec = {f[0]: f for f in fields}
            selected_labels: list[str] = st.multiselect(
                "絞り込みカラム（複数選択可）",
                options=list(label_to_spec.keys()),
                key=f"talk_filter_cols_{session_id}",
                help="選択したカラムごとに値を指定し、すべての条件に一致する発表だけが候補になります。",
            )
            for lbl in selected_labels:
                _, col_name, kind = label_to_spec[lbl]
                values = _unique_field_values(submissions, col_name, kind)
                if not values:
                    continue
                picked = st.selectbox(
                    f"{lbl} の値",
                    options=values,
                    key=f"talk_filter_val_{session_id}_{lbl}",
                )
                filtered_available = [
                    s
                    for s in filtered_available
                    if _get_field_value(s, col_name, kind) == picked
                ]

        if filtered_available:
            sub_ids = [s.id for s in filtered_available]
            sub_choice_id = st.selectbox(
                "発表",
                options=sub_ids,
                format_func=lambda sid: f"[{sid}] {sub_by_id[sid].title}",
                key=f"talk_sub_{session_id}",
            )
        else:
            st.info("絞り込み条件に一致する未割当の発表がありません。")
    override = st.text_input(
        "タイトル上書き（任意）",
        key=f"talk_override_{session_id}",
        placeholder="空欄なら元タイトルを使用",
    )

    disable_add = over_capacity or sub_choice_id is None
    if st.button(
        "＋ 講演を追加",
        type="primary",
        width="stretch",
        key=f"add_talk_{session_id}",
        disabled=disable_add,
    ):
        if sub_choice_id is None:
            return
        next_end = time(next_end_min // 60, next_end_min % 60)
        session.talks.append(
            Talk(
                id=uuid.uuid4().hex[:8],
                submission_id=sub_choice_id,
                start_time=next_start,
                end_time=next_end,
                title_override=override.strip(),
            )
        )
        st.rerun(scope="fragment")


def _render_submissions_summary(submissions: list[Submission]) -> None:
    """Show aggregate counts per key field below the submissions list."""
    st.divider()
    st.markdown("##### 集計")
    sessions: list[Session] = st.session_state.get("sessions", [])
    assigned_ids = {t.submission_id for s in sessions for t in s.talks}
    assigned_count = sum(1 for s in submissions if s.id in assigned_ids)
    unassigned_count = len(submissions) - assigned_count
    st.caption(
        f"総件数: **{len(submissions)}** / "
        f"割当済: **{assigned_count}** / 未割当: **{unassigned_count}**"
    )

    breakdowns: list[tuple[str, Counter]] = []
    for attr, label in (
        ("category", "分野／希望セッション"),
        ("presentation_type", "発表形式"),
    ):
        counter = Counter(
            (getattr(s, attr) or "(未設定)") for s in submissions
        )
        if counter and (len(counter) > 1 or "(未設定)" not in counter):
            breakdowns.append((label, counter))

    extra_names: set[str] = set()
    for s in submissions:
        extra_names.update(s.extras.keys())
    for name in sorted(extra_names):
        counter = Counter(
            (s.extras.get(name) or "(未設定)") for s in submissions
        )
        if counter and len(counter) > 1:
            breakdowns.append((f"{name}（カスタム）", counter))

    if not breakdowns:
        st.caption("集計対象のカテゴリ的フィールドがありません。")
        return

    cols = st.columns(min(len(breakdowns), 3))
    for idx, (label, counter) in enumerate(breakdowns):
        with cols[idx % len(cols)]:
            st.caption(f"**{label}別**")
            df = pd.DataFrame(
                sorted(counter.items(), key=lambda kv: (-kv[1], kv[0])),
                columns=[label, "件数"],
            )
            st.dataframe(df, use_container_width=True, hide_index=True)


def _submissions_preview(submissions: list[Submission]) -> pd.DataFrame:
    """Build a compact DataFrame preview of normalized submissions."""
    sessions: list[Session] = st.session_state.get("sessions", [])
    assigned_ids = {t.submission_id for s in sessions for t in s.talks}
    rows = []
    for s in submissions:
        row: dict[str, str] = {
            "割当": "割当済" if s.id in assigned_ids else "未",
            "id": s.id,
            "title": s.title,
            "authors": ", ".join(s.authors),
            "affiliations": ", ".join(s.affiliations),
            "keywords": ", ".join(s.keywords),
            "category": s.category,
            "type": s.presentation_type,
        }
        row.update(s.extras)
        rows.append(row)
    return pd.DataFrame(rows)


if __name__ == "__main__":
    main()
