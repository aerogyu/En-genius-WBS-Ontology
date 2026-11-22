"""저장 되돌리기 (v0.7, docs/07 4장) — 칸 고치기·일정 옮기기·줄 편집을 저장 전으로 · 칸 단위 겹침 · 다시 하기 · 권한 · 기록 창."""
from __future__ import annotations

import sqlite3
from datetime import date

import pytest
from openpyxl import Workbook

from engenius_wbs import auth, snapshot
from engenius_wbs.bulk import shift
from engenius_wbs.collab import set_edit_open
from engenius_wbs.edit import EditError, apply_edits, history
from engenius_wbs.rows import apply_row_op
from engenius_wbs.store import SCHEMA_VERSION, UNDO_KEEP, Store
from engenius_wbs.undo import undo
from test_collab import client_two  # noqa: F401  (fixture)
from test_edit import PW, dates, make_two, two, uid  # noqa: F401  (fixture)
from test_wbs import CFG

COLS = ("parent_uid", "pos", "name", "work_days", "duration_days", "start_floor", "staff", "man_hours", "deliverables", "deleted", "start", "finish")


def state(st, only=None):
    """입력 칸 + 날짜 + 선행 (판 번호 rev 는 보지 않음). only = 이 uid 들만 (새로 생긴 줄을 빼고 볼 때)."""
    t = {r["uid"]: tuple(r[k] for k in COLS) for r in st.db.execute("SELECT * FROM task") if only is None or r["uid"] in only}
    d = sorted((r["succ_uid"], r["pred_uid"], r["ord"], r["type"], r["lag_text"], r["suffix"], r["relax_days"]) for r in st.db.execute("SELECT * FROM dep"))
    return t, d


def test_undo_edit_then_redo(two):
    st, R, _ = two
    s0 = state(st)
    a = apply_edits(st, CFG, R["fan"], 1, [{"uid": uid(st, 7), "duration": 8, "name": "B 바꿈", "staff": 3, "deliverables": "x; y"},
                                          {"uid": uid(st, 10), "preds": "7"}])["txn"]
    s1 = state(st)
    pre = undo(st, CFG, R["fan"], st.rev(), a, dry_run=True)                 # 미리 계산 = 저장과 같은 계산, 아무것도 안 남음
    assert pre["dry_run"] and pre["txn"] is None and st.rev() == a and state(st) == s1
    assert pre["tasks"] == 2 and pre["moved"] > 0 and pre["what"] == "칸 고치기"
    assert {c["label"] for c in pre["changes"]} >= {"기간(평일)", "이름", "투입인력", "산출물", "선행"}
    u = undo(st, CFG, R["fan"], st.rev(), a)
    assert u["txn"] == u["rev"] == st.rev() == a + 1 and (u["cells"], u["moved"]) == (pre["cells"], pre["moved"])
    assert state(st) == s0                                                    # 입력 칸·선행·날짜 모두 저장 전
    h = {x["txn"]: x for x in history(st, CFG)}
    assert h[u["txn"]]["kind"] == "undo" and h[u["txn"]]["undo_of"] == a and h[a]["undone_by"] == [u["txn"]]
    assert h[a]["can_undo"] and h[u["txn"]]["can_undo"]
    with pytest.raises(EditError) as x:                                       # 같은 것을 또 되돌리기
        undo(st, CFG, R["fan"], st.rev(), a)
    assert x.value.kind == "conflict" and f"#{u['txn']}" in str(x.value)
    v = undo(st, CFG, R["fan"], st.rev(), u["txn"])                           # 되돌림을 되돌림 = 다시 하기
    assert state(st) == s1 and v["what"] == f"#{a} 되돌리기"
    undo(st, CFG, R["fan"], st.rev(), a)                                       # 다시 한 뒤에는 처음 저장을 또 되돌릴 수 있다
    assert state(st) == s0
    with pytest.raises(EditError) as x:                                       # 낡은 화면에서 되돌린 업무를 고치면 겹침 거절
        apply_edits(st, CFG, R["fan"], a, [{"uid": uid(st, 7), "name": "낡은 화면"}])
    assert x.value.kind == "conflict"


def test_undo_by_column_and_order(two):
    st, R, _ = two
    s0 = state(st)
    a = shift(st, CFG, R["admin"], 1, None, 10)["txn"]                       # 전체 +10 평일 (시작 하한)
    b = apply_edits(st, CFG, R["fan"], st.rev(), [{"uid": uid(st, 7), "duration": 6}])["txn"]     # 뒤의 저장 = 다른 칸 (기간)
    undo(st, CFG, R["admin"], st.rev(), a)                                    # 칸이 다르면 앞의 저장도 되돌린다
    t, _ = state(st)
    assert t[uid(st, 7)][COLS.index("work_days")] == 6
    assert all(t[k][COLS.index("start_floor")] == v[COLS.index("start_floor")] for k, v in s0[0].items())
    assert t[uid(st, 6)][COLS.index("start")] == s0[0][uid(st, 6)][COLS.index("start")]
    undo(st, CFG, R["fan"], st.rev(), b)
    assert state(st) == s0
    # 같은 칸을 두 번 — 뒤의 것을 먼저 되돌려야 앞의 것이 된다
    c = shift(st, CFG, R["fan"], st.rev(), uid(st, 1), 5)["txn"]
    d = shift(st, CFG, R["fan"], st.rev(), uid(st, 1), 3)["txn"]
    with pytest.raises(EditError) as x:
        undo(st, CFG, R["fan"], st.rev(), c)
    assert x.value.kind == "conflict" and x.value.items and x.value.items[0]["txn"] == d and "시작 하한" in x.value.items[0]["field"]
    undo(st, CFG, R["fan"], st.rev(), d)
    undo(st, CFG, R["fan"], st.rev(), c)
    assert state(st) == s0


@pytest.mark.parametrize("pre, op, no", [
    (None, {"op": "add", "where": "after", "name": "새 업무", "duration": 3}, 12),
    (None, {"op": "add", "where": "child", "name": "새 하위", "duration": 2, "preds": "6"}, 5),
    (None, {"op": "delete"}, 10), (None, {"op": "delete"}, 8), (None, {"op": "up"}, 11),
    (None, {"op": "outdent"}, 12), (None, {"op": "ungroup"}, 9),
    ({"op": "outdent"}, {"op": "indent"}, 12),                                # Lv5 로 나온 12 를 다시 9 아래로
    ({"op": "outdent"}, {"op": "outdent"}, 11)])                              # 9 아래가 비면 9 가 하위 업무가 된다
def test_undo_rows(two, pre, op, no):
    """줄 편집 — 추가(→ 지움) · 삭제(후속 선행·하한까지) · 옮기기 · 들여/내어쓰기(요약 ↔ 하위 업무) · 풀기."""
    st, R, _ = two
    who = R["admin"]                                                          # 권한은 따로 본다 (8 삭제는 다른 모듈 후속이 걸려 관리자만)
    if pre:
        apply_row_op(st, CFG, who, st.rev(), pre | {"uid": uid(st, 12)})
    target = st.model(CFG).wbs.uids[no] if not pre else None
    if pre and no == 11:                                                       # 10 도 내어써서 9 아래를 11 하나만 남긴다
        apply_row_op(st, CFG, who, st.rev(), {"op": "outdent", "uid": uid(st, 10)})
    u = target or next(r[0] for r in st.db.execute("SELECT uid FROM task WHERE name = ?", ({12: "E", 11: "D"}[no],)))
    s0 = state(st)
    live0 = st.count()
    r = apply_row_op(st, CFG, who, st.rev(), op | {"uid": u})
    assert state(st) != s0
    undo(st, CFG, who, st.rev(), r["txn"])
    assert st.count() == live0 and state(st, only=set(s0[0])) == s0 and not st.db.execute(
        "SELECT 1 FROM task WHERE deleted = 0 AND uid NOT IN (%s)" % ",".join(map(str, s0[0]))).fetchone()


def test_undo_refused(two):
    st, R, _ = two
    a = apply_edits(st, CFG, R["fan"], 1, [{"uid": uid(st, 7), "name": "B2"}])["txn"]
    for who, kind in (("view", "denied"), ("hpc", "denied")):                 # 조회자 · 다른 역할
        with pytest.raises(EditError) as x:
            undo(st, CFG, R[who], st.rev(), a)
        assert x.value.kind == kind
    with pytest.raises(EditError) as x:                                       # 낡은 판
        undo(st, CFG, R["fan"], a - 1, a)
    assert x.value.kind == "conflict"
    s = snapshot.freeze(st, CFG, R["admin"], "1차본")                          # 판 확정·없는 번호는 되돌리지 않음
    for t in (st.db.execute("SELECT MAX(id) FROM txn").fetchone()[0], 999, None):
        with pytest.raises(EditError) as x:
            undo(st, CFG, R["admin"], st.rev(), t)
        assert x.value.kind == "invalid"
    assert s["rev"] == st.rev()
    set_edit_open(st, R["admin"], False, "취합 중")                             # 편집이 닫히면 관리자만
    with pytest.raises(EditError) as x:
        undo(st, CFG, R["fan"], st.rev(), a)
    assert x.value.kind == "locked"
    undo(st, CFG, R["admin"], st.rev(), a)                                    # 관리자는 남의 저장도
    set_edit_open(st, R["admin"], True)
    # 새로 넣은 줄 아래에 뒤의 저장이 줄을 넣음 · 새로 넣은 줄을 뒤의 저장이 선행으로 걺 → 앞의 저장은 못 되돌림
    n = apply_row_op(st, CFG, R["fan"], st.rev(), {"op": "add", "where": "after", "uid": uid(st, 9), "name": "N", "duration": 2})       # Lv5
    apply_row_op(st, CFG, R["fan"], st.rev(), {"op": "add", "where": "child", "uid": n["uid"], "name": "N 아래", "duration": 1})
    with pytest.raises(EditError) as x:
        undo(st, CFG, R["fan"], st.rev(), n["txn"])
    assert x.value.kind == "conflict" and "지운 묶음 아래" in str(x.value)
    ub = uid(st, 7)                                                           # B (M 을 넣으면 번호가 밀린다)
    m = apply_row_op(st, CFG, R["fan"], st.rev(), {"op": "add", "where": "after", "uid": uid(st, 6), "name": "M", "duration": 2})
    apply_edits(st, CFG, R["fan"], st.rev(), [{"uid": ub, "preds": f"6,{m['no']}"}])
    with pytest.raises(EditError) as x:
        undo(st, CFG, R["fan"], st.rev(), m["txn"])
    assert x.value.kind == "conflict" and "선행으로 걸었다" in str(x.value)


def test_undo_record_window(two):
    st, R, tmp = two
    a = apply_edits(st, CFG, R["fan"], 1, [{"uid": uid(st, 7), "name": "B2"}])["txn"]
    for _ in range(UNDO_KEEP):                                                # 저장 전 모습은 최근 UNDO_KEEP 건만
        st._txn("edit", "관리자 1")
    st.db.commit()
    with pytest.raises(EditError) as x:
        undo(st, CFG, R["fan"], st.rev(), a)
    assert x.value.kind == "invalid" and f"최근 {UNDO_KEEP}건" in str(x.value)
    assert not history(st, CFG, limit=200)[-1]["can_undo"]


def test_old_db_is_upgraded(tmp_path):
    db = tmp_path / "wbs.db"
    with Store(db) as st:
        st.import_xlsx(make_two(tmp_path / "two.xlsx"), CFG)
        admin = auth.add_role(st.db, "admin1", "관리자 1", "admin", PW)
        a = apply_edits(st, CFG, admin, 1, [{"uid": uid(st, 7), "name": "B2"}])["txn"]
    con = sqlite3.connect(db)                                                 # v0.6 까지의 DB (판 2) 처럼 되돌린다
    for (name, kind) in con.execute("SELECT name, type FROM sqlite_master WHERE name LIKE 'undo%' AND type IN ('table', 'trigger')").fetchall():
        con.execute(f"DROP {kind.upper()} IF EXISTS {name}")
    con.execute("UPDATE meta SET value = '2' WHERE key = 'schema_version'")
    con.commit()
    con.close()
    with Store(db) as st:
        assert st.meta("schema_version") == SCHEMA_VERSION == 3 and st.meta("undo_from") == a + 1
        admin = auth.verify(st.db, "admin1", PW)
        with pytest.raises(EditError) as x:
            undo(st, CFG, admin, st.rev(), a)
        assert "판 3 이전" in str(x.value)
        b = apply_edits(st, CFG, admin, st.rev(), [{"uid": uid(st, 7), "name": "B3"}])["txn"]
        undo(st, CFG, admin, st.rev(), b)
        assert st.model(CFG).wbs.tasks[7].name == "B2"


def test_undo_bare_summary_shift(tmp_path):
    """날짜 있는 하위 업무가 없는 요약 — 일정 옮기기가 적힌 날짜를 직접 옮긴 것도 되돌린다."""
    wb = Workbook()
    ws = wb.active
    ws.append(["번호", "WBS", "작업 이름", "기간", "시작", "완료", "선행 작업"])
    for row in ((1, "1", "Fan", None, None, None, None), (2, "1.1", "   묶음 가", "5 일", "27-01-04 (월)", "27-01-08 (금)", None),
                (3, "1.1.1", "      날짜 없는 업무", None, None, None, None), (4, "1.2", "   업무 나", "2 일", "27-01-11 (월)", "27-01-12 (화)", None)):
        ws.append(row)
    wb.save(tmp_path / "bare.xlsx")
    with Store(tmp_path / "wbs.db") as st:
        st.import_xlsx(tmp_path / "bare.xlsx", CFG)
        admin = auth.add_role(st.db, "admin1", "관리자 1", "admin", PW)
        d0, s0 = dates(st), state(st)
        a = shift(st, CFG, admin, 1, None, 5)["txn"]
        assert dates(st)[2] == (date(2027, 1, 11), date(2027, 1, 15))
        u = undo(st, CFG, admin, st.rev(), a)
        assert dates(st) == d0 and state(st) == s0 and "일정 옮김" in {c["label"] for c in u["changes"]}


def test_undo_api(client_two):
    app, as_, st, R = client_two
    admin, fan, hpc, view = as_("admin1"), as_("fan"), as_("hpc"), as_("view")
    s0 = state(st)
    r = fan.post("/api/save", json={"base_rev": 1, "edits": [{"uid": uid(st, 7), "duration": 9}]})
    a = r.json()["rev"]
    for c, code in ((view, 403), (hpc, 403)):
        assert c.post("/api/undo", json={"txn": a, "base_rev": a, "dry_run": True}).status_code == code
    assert fan.post("/api/undo", json={"txn": a, "base_rev": 1}).status_code == 409                # 낡은 판
    r = fan.post("/api/undo", json={"txn": a, "base_rev": a, "dry_run": True})
    assert r.status_code == 200 and r.json()["dry_run"] and fan.get("/api/status").json()["rev"] == a
    r = fan.post("/api/undo", json={"txn": a, "base_rev": a})
    assert r.status_code == 200 and r.json()["rev"] == a + 1 and state(st) == s0
    h = admin.get("/api/history?limit=5").json()
    assert h[0]["kind"] == "undo" and h[0]["undo_of"] == a and h[1]["undone_by"] == [a + 1] and h[1]["can_undo"]
    assert f'"rev":{a + 1}' in admin.get("/data.js").text
