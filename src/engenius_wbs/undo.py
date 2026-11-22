"""저장 되돌리기 (v0.7, docs/07 4장) — 저장 한 건을 그 저장 전 값으로 되돌린다.

  기록   저장(칸 고치기 · 줄 편집 · 일정 옮기기 · 되돌리기)마다 바뀌는 줄의 저장 전 모습을 DB 트리거가 남긴다 (store.SCHEMA_3, 최근 UNDO_KEEP 건).
         업무 줄의 입력 칸(위치 · 이름 · 기간 · 시작 하한 · MH · 투입인력 · 산출물 · 삭제 표시 …)과 그 업무의 선행 목록.
  되돌림 그 저장이 바꾼 칸만 저장 전 값으로 → 날짜 다시 짜기 → 이것도 저장 한 건 (kind 'undo', 이력 '#n 되돌림').
         되돌림을 다시 되돌리면 = 다시 하기. 그 저장에서 새로 생긴 줄은 '지움' 으로 (번호를 다시 쓰지 않게 — 줄 삭제와 같음).
  겹침   칸 단위로 본다. '그 저장 직후 값' = 뒤의 저장이 처음 그 줄을 건드리기 직전 값 (없으면 지금 값).
         그 저장이 바꾼 칸의 지금 값이 그 저장 직후 값과 다르면 거절 (뒤의 저장이 또 바꿈 — 목록을 돌려줌).
         뒤의 저장이 다른 칸만 고쳤으면(예: 일정 옮기기 뒤 기간 고침) 되돌린다. 뒤의 저장을 먼저 되돌리면 앞의 것도 된다.
         되돌린 뒤 지운 묶음 아래 살아 있는 줄 · 지운 업무를 가리키는 선행 · 같은 묶음 순서 겹침 · 새 선행 고리가 생기면 거절.
  권한   관리자 = 모든 저장 · 모듈 리더 = 자기 역할이 한 저장만 · 조회자 없음 · 편집이 닫히면 관리자만.
  미리   dry_run = 실제로 해 보고 되돌림 (확인 창 숫자 = 저장 결과). 내가 본 판(base_rev) 뒤에 다른 저장이 있으면 거절.
  날짜   날짜는 다시 짠다. 다만 하한·선행이 없는 하위 업무는 적힌 날짜가 그대로 쓰이므로 되돌린 줄의 저장 전 날짜를 함께 적고,
         날짜 있는 하위 업무가 없는 요약(일정 옮기기가 날짜를 직접 옮긴 것)은 날짜도 칸으로 본다.
"""
from __future__ import annotations

import json

from .auth import Role
from .edit import KIND_KO, LABEL, _fmt
from .rows import OP_KO, EditError, check_cycles, check_open, cycle_uids
from .schedule import event_values
from .store import UNDO_KEEP, UNDO_KINDS, Store

CMP = ("parent_uid", "pos", "name", "dur_text", "work_days", "start_floor", "staff", "man_hours", "mh_sum", "deliverables", "extra", "deleted")
DATES = ("start", "finish", "start_text", "finish_text")
FIELD = {"name": "name", "work_days": "duration", "start_floor": "start", "staff": "staff", "man_hours": "man_hours",
         "deliverables": "deliverables", "dur_text": "dur_text", "mh_sum": "mh_sum", "extra": "extra"}
SHOW = 60


def _dkey(rows) -> list[tuple]:
    """선행 목록 비교용 (id 는 보지 않음)."""
    return sorted(((r["pred_uid"], r["ord"], r["type"], r["lag_text"], r["suffix"], r["lag_days"], r["relax_days"]) for r in rows),
                  key=lambda x: x[:5])


def _what(x, note: dict) -> str:
    """되돌릴 저장을 한 줄로 (이력·확인 창)."""
    if note.get("shift"):
        s = note["shift"]
        return f"일정 옮기기 {s.get('scope', '')} {'+' if s.get('days', 0) > 0 else ''}{s.get('days')} 평일"
    if note.get("undo"):
        return f"#{note['undo'].get('txn')} 되돌리기"
    if note.get("op"):
        return f"줄 {OP_KO.get(note['op'], note['op'])}"
    return KIND_KO.get(x["kind"], x["kind"])


def undone_by(st: Store) -> dict[int, list[int]]:
    """{저장 번호: 그것을 되돌린 저장 번호들}."""
    out: dict[int, list[int]] = {}
    for r in st.db.execute("SELECT id, note FROM txn WHERE kind = 'undo' ORDER BY id"):
        try:
            a = json.loads(r["note"] or "{}").get("undo", {}).get("txn")
        except ValueError:
            a = None
        if a:
            out.setdefault(a, []).append(r["id"])
    return out


def has_record(st: Store, txn_id: int) -> bool:
    return bool(st.db.execute("SELECT 1 FROM undo_task WHERE txn_id = ? UNION ALL SELECT 1 FROM undo_dep_succ WHERE txn_id = ? LIMIT 1",
                              (txn_id, txn_id)).fetchone())


def undo(st: Store, cfg: dict, role: Role, base_rev: int, txn_id, dry_run: bool = False) -> dict:
    """→ {txn, rev, undo_of, what, tasks, cells, moved, end_before, end_after, changes, dry_run}. 안 되면 EditError (아무것도 쓰지 않음)."""
    if role.kind == "viewer":
        raise EditError("denied", "조회자는 되돌릴 수 없다")
    check_open(st, role)
    if isinstance(txn_id, bool) or not isinstance(txn_id, int):
        raise EditError("invalid", "되돌릴 저장 번호가 없다")
    x = st.db.execute("SELECT * FROM txn WHERE id = ?", (txn_id,)).fetchone()
    if x is None:
        raise EditError("invalid", f"없는 저장: #{txn_id}")
    if x["kind"] not in UNDO_KINDS:
        raise EditError("invalid", f"#{txn_id} 는 {KIND_KO.get(x['kind'], x['kind'])} — 칸 고치기·줄 편집·일정 옮기기·되돌리기만 되돌린다")
    if not role.is_admin and x["role"] != role.label:
        raise EditError("denied", f"#{txn_id} 는 '{x['role']}' 이(가) 한 저장 — 다른 역할의 저장은 관리자만 되돌린다")
    if base_rev != st.rev():
        raise EditError("conflict", "내가 본 판 뒤에 다른 저장이 있었다 — 새로 고친 뒤 다시")
    note = json.loads(x["note"]) if x["note"] and x["note"].startswith("{") else {}
    what = _what(x, note)

    caps = {r["uid"]: r for r in st.db.execute("SELECT * FROM undo_task WHERE txn_id = ?", (txn_id,))}
    dsucc = [r[0] for r in st.db.execute("SELECT succ_uid FROM undo_dep_succ WHERE txn_id = ?", (txn_id,))]
    if not caps and not dsucc:
        since = st.meta("undo_from") or 1
        raise EditError("invalid", f"#{txn_id} 는 되돌리기 기록이 없다 — " +
                        ("되돌리기를 넣기 전(DB 판 3 이전)의 저장" if txn_id < since else f"최근 {UNDO_KEEP}건보다 오래된 저장"))

    # 그 저장 직후 모습 = 뒤의 저장이 처음 건드리기 직전 기록 (없으면 지금)
    later = {r["uid"]: r for r in st.db.execute(
        "SELECT l.* FROM undo_task l JOIN (SELECT u.uid, MIN(u.txn_id) AS t FROM undo_task u "
        "JOIN undo_task a ON a.uid = u.uid AND a.txn_id = ? WHERE u.txn_id > ? GROUP BY u.uid) m ON l.uid = m.uid AND l.txn_id = m.t",
        (txn_id, txn_id))}
    cur = {r["uid"]: r for r in st.db.execute("SELECT t.* FROM task t JOIN undo_task a ON a.uid = t.uid AND a.txn_id = ?", (txn_id,))}
    m = st.model(cfg)
    tasks, uids = m.wbs.tasks, m.wbs.uids
    no_of = {u: n for n, u in uids.items()}
    val0, _ = event_values(tasks)

    def bare(u) -> bool:
        no = no_of.get(u)
        if no is None or not tasks[no].children:
            return False
        return 2 * no in val0 and not any(2 * c in val0 for c in tasks[no].children)

    def info(u) -> dict:
        no = no_of.get(u)
        if no is not None:
            return {"uid": u, "no": no, "wbs": tasks[no].wbs, "name": tasks[no].name}
        r = cur.get(u)
        return {"uid": u, "no": None, "wbs": "", "name": (r["name"] if r else "") + " (지운 업무)"}

    conflicts: dict[int, dict] = {}

    def clash(u, label, later_txn):
        c = conflicts.setdefault(u, info(u) | {"fields": [], "txn": later_txn})
        c["fields"].append(label)

    plan: dict[int, dict] = {}
    for u, b in caps.items():
        c = cur.get(u)
        if c is None:
            continue
        a = later.get(u, c)
        lt = a["txn_id"] if u in later else None
        if b["absent"]:                                          # 그 저장에서 새로 생긴 줄 → 지움
            bad = [k for k in CMP if c[k] != a[k]]
            if bad:
                clash(u, "새로 넣은 줄을 뒤의 저장이 고침", lt)
            elif not c["deleted"]:
                plan[u] = {"deleted": 1}
            continue
        cols = [k for k in CMP if b[k] != a[k]]
        if bare(u) and (b["start"], b["finish"]) != (a["start"], a["finish"]):
            cols += list(DATES)
        for k in cols:
            if c[k] != a[k]:
                clash(u, "날짜" if k in DATES else "위치" if k in ("parent_uid", "pos") else "삭제" if k == "deleted" else LABEL.get(FIELD.get(k, k), k), lt)
        if cols:
            ch = {k: b[k] for k in cols}
            if "work_days" in cols:
                ch["duration_days"] = b["duration_days"]
            plan[u] = ch

    dplan: dict[int, list] = {}
    for s in dsucc:
        bl = st.db.execute("SELECT * FROM undo_dep WHERE txn_id = ? AND succ_uid = ? ORDER BY ord, id", (txn_id, s)).fetchall()
        nxt = st.db.execute("SELECT MIN(txn_id) FROM undo_dep_succ WHERE succ_uid = ? AND txn_id > ?", (s, txn_id)).fetchone()[0]
        now = st.db.execute("SELECT * FROM dep WHERE succ_uid = ? ORDER BY ord, id", (s,)).fetchall()
        al = st.db.execute("SELECT * FROM undo_dep WHERE txn_id = ? AND succ_uid = ?", (nxt, s)).fetchall() if nxt else now
        if _dkey(bl) == _dkey(al):
            continue
        if _dkey(now) != _dkey(al):
            clash(s, "선행", nxt)
            continue
        dplan[s] = bl

    if conflicts:
        items = sorted(conflicts.values(), key=lambda i: (i["no"] is None, i["no"] or 0))
        for i in items:
            t = st.db.execute("SELECT at, role FROM txn WHERE id = ?", (i["txn"],)).fetchone() if i["txn"] else None
            i |= {"field": ", ".join(dict.fromkeys(i.pop("fields"))), "at": t["at"] if t else "", "role": t["role"] if t else ""}
        done = [u for u in undone_by(st).get(txn_id, []) if u > txn_id]
        msg = (f"이미 #{done[-1]} 에서 되돌린 저장이다" if done else
               f"이 저장 뒤 다른 저장이 같은 업무 {len(items)}개의 같은 칸을 또 고쳤다 — 그 저장을 먼저 되돌리거나 손으로 고칠 것")
        raise EditError("conflict", msg, items[:50])
    if not plan and not dplan:
        raise EditError("invalid", "되돌릴 것이 없다 — 뒤의 저장이 이미 같은 값으로 돌려놓았다")

    # --- 쓰기 (한 트랜잭션 — 미리 계산이면 마지막에 되돌림) ---
    db = st.db
    end_before = db.execute("SELECT MAX(finish) FROM task WHERE deleted = 0").fetchone()[0]
    d0 = {r[0]: (r[1], r[2]) for r in db.execute("SELECT uid, start, finish FROM task WHERE deleted = 0")}

    def problems() -> dict[str, set]:
        return {
            "orphan": {r[0] for r in db.execute("SELECT c.uid FROM task c JOIN task p ON p.uid = c.parent_uid WHERE c.deleted = 0 AND p.deleted = 1")},
            "dangling": {r[0] for r in db.execute("SELECT d.succ_uid FROM dep d JOIN task s ON s.uid = d.succ_uid JOIN task p ON p.uid = d.pred_uid "
                                                   "WHERE s.deleted = 0 AND p.deleted = 1")},
            "pos": {r[0] for r in db.execute("SELECT MIN(uid) FROM task WHERE deleted = 0 GROUP BY parent_uid, pos HAVING COUNT(*) > 1")}}

    p0 = problems()
    cyc0 = cycle_uids(m)
    try:
        txn = st._txn("undo", role.label)

        def log(u, field, old, new):
            db.execute("INSERT INTO change(txn_id, task_uid, field, old, new) VALUES(?,?,?,?,?)", (txn, u, field, _fmt(old), _fmt(new)))

        for u, ch in plan.items():
            db.execute(f"UPDATE task SET {', '.join(k + ' = ?' for k in ch)} WHERE uid = ?", (*ch.values(), u))
        for u in set(plan) | set(dplan):                         # 하한·선행이 없는 하위 업무는 적힌 날짜가 쓰인다 → 저장 전 날짜도
            b, no = caps.get(u), no_of.get(u)
            if b is not None and not b["absent"] and no is not None and not tasks[no].children and "start" not in plan.get(u, {}):
                db.execute("UPDATE task SET start = ?, finish = ? WHERE uid = ?", (b["start"], b["finish"], u))
        for s, rows in dplan.items():
            db.execute("DELETE FROM dep WHERE succ_uid = ?", (s,))
            for r in rows:
                db.execute("INSERT INTO dep(id, succ_uid, pred_uid, ord, type, lag_days, lag_text, suffix, relax_days) VALUES(?,?,?,?,?,?,?,?,?)",
                           (r["id"], s, r["pred_uid"], r["ord"], r["type"], r["lag_days"], r["lag_text"], r["suffix"], r["relax_days"]))

        p1 = problems()
        why = {"orphan": "지운 묶음 아래에 뒤의 저장이 넣은 줄이 남는다", "dangling": "뒤의 저장이 이 업무를 선행으로 걸었다",
               "pos": "같은 묶음의 줄 순서가 뒤의 저장과 겹친다"}
        new = {k: p1[k] - p0[k] for k in p1}
        if any(new.values()):
            k = next(k for k in new if new[k])
            raise EditError("conflict", f"되돌리면 맞지 않는 곳이 생긴다 — {why[k]} (업무 {len(new[k])}개). 그 저장을 먼저 되돌릴 것",
                            [info(u) for u in sorted(new[k])][:50])
        m2 = st.model(cfg)
        check_cycles(cyc0, m2)
        no2 = {u: n for n, u in m2.wbs.uids.items()}

        def wbs_name(mm, nn, u):
            n = nn.get(u)
            return f"{mm.wbs.tasks[n].wbs} {mm.wbs.tasks[n].name}" if n is not None else None

        def preds_text(mm, nn, rows):
            return ",".join(f"{nn[r['pred_uid']]}{r['suffix']}" for r in rows if r["pred_uid"] in nn) or None

        for u, ch in plan.items():
            c = cur[u]
            if "deleted" in ch:
                if ch["deleted"]:
                    log(u, "delete", wbs_name(m, no_of, u), None)
                else:
                    log(u, "restore", None, wbs_name(m2, no2, u))
            if "parent_uid" in ch or "pos" in ch:
                n1, n2 = no_of.get(u), no2.get(u)
                if n1 is not None and n2 is not None and tasks[n1].wbs != m2.wbs.tasks[n2].wbs:
                    log(u, "move", tasks[n1].wbs, m2.wbs.tasks[n2].wbs)
            for k in ch:
                if k in FIELD:
                    log(u, FIELD[k], c[k], ch[k])
            if "start" in ch:
                log(u, "shift", f"{c['start']} ~ {c['finish']}", f"{ch['start']} ~ {ch['finish']}")
        for s, rows in dplan.items():
            now = db.execute("SELECT * FROM undo_dep WHERE txn_id = ? AND succ_uid = ? ORDER BY ord, id", (txn, s)).fetchall()
            a, b = preds_text(m, no_of, now), preds_text(m2, no2, rows)
            if a != b:
                log(s, "preds", a, b)
            else:
                log(s, "relax", sum(r["relax_days"] or 0 for r in now), sum(r["relax_days"] or 0 for r in rows))
        n = db.execute("SELECT COUNT(*) FROM change WHERE txn_id = ?", (txn,)).fetchone()[0]
        db.execute("UPDATE task SET rev = rev + 1 WHERE uid IN (SELECT DISTINCT task_uid FROM change WHERE txn_id = ?)", (txn,))
        st.recompute(cfg, m2)
        d1 = {r[0]: (r[1], r[2]) for r in db.execute("SELECT uid, start, finish FROM task WHERE deleted = 0")}
        moved = sum(1 for u, v in d1.items() if u in d0 and d0[u] != v)
        end_after = db.execute("SELECT MAX(finish) FROM task WHERE deleted = 0").fetchone()[0]
        n_tasks = db.execute("SELECT COUNT(DISTINCT task_uid) FROM change WHERE txn_id = ?", (txn,)).fetchone()[0]
        changes = []
        for c in db.execute(f"SELECT * FROM change WHERE txn_id = ? ORDER BY id LIMIT {SHOW}", (txn,)):
            k = no2.get(c["task_uid"], no_of.get(c["task_uid"]))
            t = (m2.wbs.tasks if c["task_uid"] in no2 else tasks).get(k) if k is not None else None
            changes.append({"uid": c["task_uid"], "no": no2.get(c["task_uid"]), "wbs": t.wbs if t else "", "name": t.name if t else "",
                            "field": c["field"], "label": LABEL.get(c["field"], c["field"]), "old": c["old"], "new": c["new"]})
        res = {"undo_of": txn_id, "what": what, "of_role": x["role"], "of_at": x["at"], "tasks": n_tasks, "cells": n, "moved": moved,
               "end_before": end_before, "end_after": end_after, "changes": changes, "dry_run": dry_run}
        if dry_run:
            db.rollback()
            return res | {"txn": None, "rev": base_rev}
        db.execute("UPDATE txn SET note = ? WHERE id = ?", (json.dumps(
            {"undo": {"txn": txn_id, "what": what, "role": x["role"], "at": x["at"]}, "tasks": n_tasks, "cells": n, "moved": moved,
             "end_before": end_before, "end_after": end_after}, ensure_ascii=False), txn))
        db.commit()
        return res | {"txn": txn, "rev": txn}
    except BaseException:
        db.rollback()
        raise
