"""구조 바꾸기 (v0.8, docs/08) — 옛 WBS(Lv3 = Tollgate·개발 단계, 6레벨)를 새 구조(5레벨)로. 사내에서 실제 WBS 로 돌린다.

  옛 Lv1 구성품 · Lv2 최상위 업무 → 그대로
  옛 Lv3 (Tollgate)              → 뺀다. --tollgate 이면 Lv2 아래 기간 0 줄로 남긴다 (날짜 = 그 단계 하위 범위의 완료 · 간트 ▼)
  옛 Lv4                        → 새 Lv3 (SAS). 같은 Lv2 아래 같은 이름(공백 정규화)이면 하나로 합친다 — 아래 업무를 단계 순서대로 이어 붙임
  옛 Lv5 → 새 Lv4 (산출물 업무) · 옛 Lv6 → 새 Lv5 (하위 업무)
  합친 묶음 안에서 다른 단계에서 온 같은 이름은 이름 뒤에 ' (옛 단계 이름)' 을 붙인다 (--no-phase-tag 이면 그대로).

하위 업무의 날짜·기간·MH·산출물·투입인력은 그대로. 요약의 날짜·MH 합은 새 묶음 기준으로 다시 (내보낼 때 계산).
선행: 남는 줄끼리는 그대로 (번호만 새로). 없어지는 줄(뺀 단계·합쳐지는 SAS)에 걸린 선행은 아래 '단위'로 내려 붙인다.
  단위   = 남는 줄 중 가장 가까운 것 (합쳐지지 않는 SAS 는 그 자신, 합쳐지는 SAS 는 그 아래 업무, 아래가 없는 줄은 그 자신)
  후속이 없어지는 줄  시작 쪽(FS·SS) → 단위 모두 (묶음에 건 선행은 그 아래 전부를 묶는다)
                     완료 쪽(FF·SF) → 지금 가장 늦게 끝나는 단위
  선행이 없어지는 줄  완료 쪽(FS·FF) → 지금 가장 늦게 끝나는 단위 (Tollgate 줄을 남기면 그 줄 — 그 줄은 단위 모두를 FS 선행으로)
                     시작 쪽(SS·SF) → 지금 가장 먼저 시작하는 단위
  → 지금 날짜에서는 요구가 원래와 똑같다. '가장 늦게/먼저' 하나만 고른 것은 나중에 날짜를 고치면 근사 (건수를 알린다).
날짜가 하나도 움직이지 않게 시작 하한·느슨함을 들여오기와 같은 규칙(store.freeze)으로 다시 굳힌다
→ 원본 양식 엑셀 `<원본>_새구조.xlsx` (+ '변환 요약'·'대응표'·'이름 겹침' 시트). 만든 엑셀을 다시 들여와 날짜·MH 합·사업 기간을 스스로 대조한다.
"""
from __future__ import annotations

import re
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from .analyze import analyze
from .config import nfkc
from .schedule import EPS, date_schedule, ends, finish_date, start_date
from .store import UID_HEADER, Store, _iso, freeze

TG_PREFIX = "Tollgate · "
BOLD = Font(bold=True)
HEAD = PatternFill("solid", fgColor="DDEBF7")


def name_key(s) -> str:
    return re.sub(r"\s+", " ", nfkc(s)).strip()


def next_name(src: Path, out_dir: Path) -> Path:
    stem = re.sub(r"_새구조(_v\d+)?$", "", src.stem)
    p = out_dir / f"{stem}_새구조.xlsx"
    k = 2
    while p.exists():
        p = out_dir / f"{stem}_새구조_v{k:02d}.xlsx"
        k += 1
    return p


@dataclass
class ReshapeReport:
    source: str = ""
    out: str = ""
    seconds: float = 0.0
    tasks_before: int = 0
    tasks_after: int = 0
    leaves_before: int = 0
    leaves_after: int = 0
    levels_before: dict = field(default_factory=dict)
    levels_after: dict = field(default_factory=dict)
    dropped: int = 0                 # 뺀 단계 줄
    phase_leaves: int = 0            # 단계 레벨인데 아래가 없어 그대로 둔 줄 (새 Lv3 하위 업무)
    sas: int = 0                     # 새 SAS (단계 레벨 아래 묶음)
    sas_merged: int = 0              # 둘 이상이 합쳐진 SAS
    sas_rows_gone: int = 0           # 합쳐져 없어진 SAS 줄
    milestones: int = 0              # Tollgate 줄
    no_date_gates: int = 0           # 날짜 있는 아래 업무가 없어 Tollgate 줄을 못 만든 단계
    deps_before: int = 0
    deps_after: int = 0
    deps_moved: int = 0              # 없어지는 줄에 걸려 아래로 옮긴 원래 선행
    deps_new: int = 0                # 그 결과 생긴 선행
    deps_gate: int = 0               # Tollgate 줄로 들어가는 선행 (단위 → Tollgate)
    approx: int = 0                  # '가장 늦게/먼저' 하나만 고른 것
    dup: int = 0                     # 같은 두 업무 사이 선행이 이미 있어 하나로
    self_dep: int = 0                # 내려 붙이니 자기 자신 → 버림
    no_unit: int = 0                 # 날짜 있는 단위가 없어 버린 선행
    tagged: int = 0                  # 같은 묶음에서 이름이 겹쳐 뒤에 (옛 단계 이름)을 붙인 줄
    staff_cleared: int = 0           # 합친 SAS 의 투입인력이 서로 달라 비움
    deliv_lost: int = 0              # 뺀 단계 줄에 적혀 있던 산출물 (Tollgate 줄을 남기면 그 줄로)
    mh_before: float = 0.0
    mh_after: float = 0.0
    start_before: str = ""
    end_before: str = ""
    start_after: str = ""
    end_after: str = ""
    critical_before: int = 0
    critical_after: int = 0
    cycles_before: int = 0
    cycles_after: int = 0
    moved: int = 0                   # 날짜가 움직인 하위 업무 (0 이어야)
    check_moved: int = 0             # 만든 엑셀을 다시 들여올 때 움직인 것 (0 이어야)
    check_same: bool = False         # 다시 들여온 하위 업무 이름·날짜·MH = 변환 결과
    same_names: list = field(default_factory=list)   # (묶음 WBS, 이름, 수) — 같은 묶음 안 같은 이름

    def ok(self) -> bool:
        return (not self.moved and not self.check_moved and self.check_same and self.start_before == self.start_after
                and self.end_before == self.end_after and abs(self.mh_before - self.mh_after) < 0.05)


def reshape(src: str | Path, cfg: dict, out: str | Path | None = None, sheet: str | None = None,
            drop_level: int = 3, tollgate: bool = False, phase_tag: bool = True) -> ReshapeReport:
    t0 = time.perf_counter()
    src = Path(src)
    out = Path(out) if out else next_name(src, src.parent)
    rep = ReshapeReport(source=src.name, out=str(out))
    st = Store.memory()
    st.import_xlsx(src, cfg, sheet)
    m0 = st.model(cfg)
    tasks, uids = m0.wbs.tasks, m0.wbs.uids
    a0 = analyze(m0.wbs, cfg)
    val0 = a0.schedule.val
    rep.tasks_before, rep.leaves_before = len(tasks), sum(1 for t in tasks.values() if not t.children)
    rep.levels_before = dict(sorted(Counter(t.level for t in tasks.values()).items()))
    rep.deps_before, rep.cycles_before, rep.critical_before = len(m0.edges), len(a0.cycles), len(a0.schedule.critical)
    rep.mh_before = round(a0.workload.total_mh, 1)
    rep.start_before, rep.end_before = _span(a0.schedule)
    if max(rep.levels_before, default=0) <= drop_level or cfg.get("level_set"):
        raise ValueError(f"이미 바꾼 구조로 보인다 — 레벨별 수 {rep.levels_before} (가장 깊은 레벨이 설정 levels_by_depth 에 있거나 Lv{drop_level} 아래가 없음)")

    # --- 새 트리 ---
    gates = [no for no, t in tasks.items() if t.level == drop_level and t.children]
    rep.dropped = len(gates)
    rep.phase_leaves = sum(1 for t in tasks.values() if t.level == drop_level and not t.children)
    gate_set = set(gates)
    parents = sorted({tasks[g].parent for g in gates if tasks[g].parent is not None})
    if any(tasks[g].parent is None for g in gates):
        raise ValueError(f"Lv{drop_level} 업무에 위 묶음이 없다 — drop_level 을 확인할 것")
    new_kids: dict[int, list[int]] = {}             # 위 묶음 번호 → 새 아래 순서
    members: dict[tuple[int, str], list[int]] = {}  # (위 묶음, 이름) → 합칠 SAS (단계 순서)
    for p in parents:
        order: list = []
        for c in tasks[p].children:
            if c not in gate_set:
                order.append(c)
                continue
            for s in tasks[c].children:
                if tasks[s].children:
                    k = (p, name_key(tasks[s].name))
                    if k not in members:
                        members[k] = []
                        order.append(k)
                    members[k].append(s)
                else:
                    order.append(s)
        new_kids[p] = order
    rep.sas = len(members)
    merged = {k: v for k, v in members.items() if len(v) > 1}
    rep.sas_merged = len(merged)
    rep.sas_rows_gone = sum(len(v) - 1 for v in merged.values())
    vanish = gate_set | {s for v in merged.values() for s in v}
    group_of = {s: k for k, v in merged.items() for s in v}

    def units(x: int) -> list[int]:
        out_ = []
        for c in tasks[x].children:
            out_.extend(tasks[c].children if c in vanish else [c])
        return out_

    def dated(us):
        return [u for u in us if 2 * u in val0]

    # Tollgate 줄 (번호 대신 표시용 키 ('gate', g))
    gate_ms: dict[int, int] = {}                    # 단계 번호 → 새 uid
    next_uid = int(st.db.execute("SELECT COALESCE(MAX(uid), 0) FROM task").fetchone()[0]) + 1
    db = st.db
    rows = m0.rows
    for g in gates:
        d = dated(units(g))
        if rows[g]["deliverables"] and not tollgate:
            rep.deliv_lost += 1
        if not tollgate:
            continue
        if not d:
            rep.no_date_gates += 1
            continue
        fin = finish_date(max(val0[2 * u + 1] for u in d))
        db.execute("INSERT INTO task(uid, parent_uid, pos, name, duration_days, dur_text, work_days, start, finish, deliverables, src_no, src_wbs)"
                   " VALUES(?,?,?,?,0,NULL,0,?,?,?,NULL,NULL)",
                   (next_uid, uids[tasks[g].parent], 10 ** 6, TG_PREFIX + rows[g]["name"], _iso(fin), _iso(fin), rows[g]["deliverables"]))
        gate_ms[g] = next_uid
        next_uid += 1
    rep.milestones = len(gate_ms)

    # 줄 옮기기 · 지우기 · 합친 SAS 의 칸
    for g in gates:
        db.execute("UPDATE task SET deleted = 1 WHERE uid = ?", (uids[g],))
    sibs: list[list[int]] = []                       # 새 형제 목록 (이름 겹침 표시용)
    for p, order in new_kids.items():
        seq = [members[x][0] if isinstance(x, tuple) else x for x in order]
        seq_u = [uids[n] for n in seq] + [gate_ms[g] for g in tasks[p].children if g in gate_ms]
        for i, u in enumerate(seq_u):
            db.execute("UPDATE task SET parent_uid = ?, pos = ? WHERE uid = ?", (uids[p], i, u))
        sibs.append(seq)
    for k, ss in merged.items():
        head = ss[0]
        kids = [c for s in ss for c in tasks[s].children]
        for i, c in enumerate(kids):
            db.execute("UPDATE task SET parent_uid = ?, pos = ? WHERE uid = ?", (uids[head], i, uids[c]))
        sibs.append(kids)
    if phase_tag:                                    # 다른 단계에서 온 같은 이름 → 이름 뒤에 (옛 단계 이름)
        gate_of = {}
        for g in gates:
            for s in tasks[g].children:
                gate_of[s] = g
                for c in tasks[s].children:
                    gate_of[c] = g
        for seq in sibs:
            cnt = Counter(name_key(tasks[n].name) for n in seq)
            for n in seq:
                g = gate_of.get(n)
                if g is not None and cnt[name_key(tasks[n].name)] > 1 and n not in vanish:
                    db.execute("UPDATE task SET name = ? WHERE uid = ?", (f"{rows[n]['name']} ({name_key(tasks[g].name)})", uids[n]))
                    rep.tagged += 1
        for s in ss[1:]:
            db.execute("UPDATE task SET deleted = 1 WHERE uid = ?", (uids[s],))
        rs = [rows[s] for s in ss]
        dl = []
        for r in rs:
            if r["deliverables"] and r["deliverables"] not in dl:
                dl.append(r["deliverables"])
        mh = [r["man_hours"] for r in rs if r["man_hours"] is not None]
        staff = {r["staff"] for r in rs if r["staff"] is not None}
        if len(staff) > 1:
            rep.staff_cleared += 1
        db.execute("UPDATE task SET deliverables = ?, man_hours = ?, mh_sum = ?, staff = ? WHERE uid = ?",
                   ("\n".join(dl) or None, sum(mh) if mh else None, max(r["mh_sum"] for r in rs),
                    next(iter(staff)) if len(staff) == 1 else None, uids[head]))

    # --- 선행 다시 걸기 ---
    def pred_side(x: int, a: int) -> list[int]:
        if x in gate_ms and a == 1:
            return [-x]                              # Tollgate 줄 (아래에서 uid 로)
        d = dated(units(x))
        if not d:
            return []
        if len(d) > 1:
            rep.approx += 1
        return [max(d, key=lambda u: val0[2 * u + 1])] if a == 1 else [min(d, key=lambda u: val0[2 * u])]

    def succ_side(x: int, b: int) -> list[int]:
        us = units(x)
        if b == 0:
            return us
        d = dated(us)
        if not d:
            return []
        if len(d) > 1:
            rep.approx += 1
        return [max(d, key=lambda u: val0[2 * u + 1])]

    def uid_of(n: int) -> int:
        return gate_ms[-n] if n < 0 else uids[n]

    no_of = {u: n for n, u in uids.items()}
    old = [dict(r) for r in db.execute("SELECT * FROM dep ORDER BY succ_uid, ord, id")]
    final: dict[int, list[dict]] = defaultdict(list)       # 후속 uid → 선행 (순서대로)
    pairs: set[tuple[int, int]] = set()
    for d in old:                                          # 남는 줄끼리 먼저 (이미 있는 짝을 알아 둔다)
        if no_of[d["pred_uid"]] not in vanish and no_of[d["succ_uid"]] not in vanish:
            final[d["succ_uid"]].append(d)
            pairs.add((d["pred_uid"], d["succ_uid"]))
    for d in old:
        p, s = no_of[d["pred_uid"]], no_of[d["succ_uid"]]
        if p not in vanish and s not in vanish:
            continue
        rep.deps_moved += 1
        a, b = ends(d["type"])
        ps = pred_side(p, a) if p in vanish else [p]
        ss = succ_side(s, b) if s in vanish else [s]
        if not ps or not ss:
            rep.no_unit += 1
            continue
        for pp in ps:
            for sn in ss:
                pu, su = uid_of(pp), uid_of(sn)
                if pu == su:
                    rep.self_dep += 1
                    continue
                if (pu, su) in pairs:
                    rep.dup += 1
                    continue
                pairs.add((pu, su))
                final[su].append(d | {"pred_uid": pu, "succ_uid": su, "relax_days": 0.0})
                rep.deps_new += 1
    for g, mu in gate_ms.items():                         # Tollgate 줄 ← 그 단계의 단위 모두 (FS)
        for u in units(g):
            final[mu].append({"pred_uid": uids[u], "succ_uid": mu, "type": "FS", "lag_days": None, "lag_text": "", "suffix": "",
                              "relax_days": 0.0})
            rep.deps_gate += 1
    db.execute("DELETE FROM dep")
    for su, ds in final.items():
        for i, d in enumerate(ds):
            db.execute("INSERT INTO dep(succ_uid, pred_uid, ord, type, lag_days, lag_text, suffix, relax_days) VALUES(?,?,?,?,?,?,?,?)",
                       (su, d["pred_uid"], i, d["type"], d["lag_days"], d["lag_text"], d["suffix"], d["relax_days"]))

    # --- 날짜가 안 움직이게 다시 굳히고, 요약 날짜를 새 묶음으로 ---
    m1 = st.model(cfg)
    t1 = m1.wbs.tasks
    sch = date_schedule(t1, m1.edges)
    floor, work, relax, rep.moved = freeze(t1, m1.edges, sch.val, sch.gaps)
    for no, t in t1.items():
        if t.children:
            continue
        fl = floor.get(no)
        fdate = None if fl is None else (finish_date(fl) if t.is_milestone else start_date(fl))
        db.execute("UPDATE task SET start_floor = ?, work_days = COALESCE(?, work_days) WHERE uid = ?",
                   (_iso(fdate), work.get(no), m1.wbs.uids[no]))
    i = 0
    for t in t1.values():
        for _, row in zip(t.deps, m1.deps[t.no]):
            db.execute("UPDATE dep SET relax_days = ? WHERE id = ?", (relax[i], row["id"]))
            i += 1
    before = {u: (r["start"], r["finish"]) for u, r in ((m1.wbs.uids[n], m1.rows[n]) for n, t in t1.items() if not t.children)}
    st.recompute(cfg)
    rep.moved += sum(1 for u, (s, f) in before.items()
                     if tuple(db.execute("SELECT start, finish FROM task WHERE uid = ?", (u,)).fetchone()) != (s, f))
    levels = st.meta("template_levels", [])                # 서식 본보기: 새 Lv3 = 옛 Lv4 모양 …
    st.set_meta("template_levels", [0 if lv == drop_level else lv - 1 if lv > drop_level else lv for lv in levels])
    db.commit()

    m2 = st.model(cfg)
    t2 = m2.wbs.tasks
    a2 = analyze(m2.wbs, cfg)
    rep.tasks_after, rep.leaves_after = len(t2), sum(1 for t in t2.values() if not t.children)
    rep.levels_after = dict(sorted(Counter(t.level for t in t2.values()).items()))
    rep.deps_after, rep.cycles_after, rep.critical_after = len(m2.edges), len(a2.cycles), len(a2.schedule.critical)
    rep.mh_after = round(a2.workload.total_mh, 1)
    rep.start_after, rep.end_after = _span(a2.schedule)
    dup = Counter((t.parent, name_key(t.name)) for t in t2.values() if t.parent is not None)
    rep.same_names = sorted(((t2[p].wbs, nm, n) for (p, nm), n in dup.items() if n > 1), key=lambda x: (-x[2], x[0]))

    # --- 엑셀 ---
    st.export_xlsx(out, cfg)
    wb = load_workbook(out)
    ws = wb.worksheets[0]
    hr = int(st.meta("header_row", 1))
    for c in range(ws.max_column, 0, -1):                 # 임시 DB 의 UID 칸은 뺀다 (들여올 때 새로 매김)
        if nfkc(ws.cell(hr, c).value or "").strip() == UID_HEADER:
            ws.delete_cols(c)
    _sheets(wb, rep, m0, m2, gate_ms, group_of, merged, vanish, drop_level, cfg)
    wb.save(out)

    # --- 스스로 대조: 만든 엑셀을 다시 들여온다 ---
    chk = Store.memory()
    r2 = chk.import_xlsx(out, cfg)
    rep.check_moved = r2.moved
    m3 = chk.model(cfg)

    def leaf_sig(m):
        return [(t.name, t.start, t.finish, t.man_hours, t.duration_days) for t in m.wbs.tasks.values() if not t.children]
    rep.check_same = leaf_sig(m3) == leaf_sig(m2) and len(m3.edges) == len(m2.edges)
    rep.seconds = round(time.perf_counter() - t0, 1)
    return rep


def _span(sch) -> tuple[str, str]:
    return (sch.start_date.isoformat() if sch.start_date else "", sch.end_date.isoformat() if sch.end_date else "")


def _sheet(wb, title, head, widths):
    ws = wb.create_sheet(title)
    ws.append(head)
    for c in ws[1]:
        c.font, c.fill = BOLD, HEAD
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = "A2"
    return ws


def _sheets(wb, rep: ReshapeReport, m0, m2, gate_ms, group_of, merged, vanish, drop_level: int, cfg: dict) -> None:
    """'변환 요약' · '대응표'(옛 번호 → 새 번호) · '이름 겹침' 시트. 첫 시트(WBS)는 그대로라 이 파일을 그대로 들여올 수 있다."""
    t0, t2 = m0.wbs.tasks, m2.wbs.tasks
    new_of = {m2.wbs.uids[n]: n for n in t2}
    s = _sheet(wb, "변환 요약", ["항목", "값", "설명"], [34, 18, 90])
    lv_txt = lambda d: " · ".join(f"Lv{k} {v:,}" for k, v in d.items())
    for row in [
        ("원본", rep.source, "이 파일의 첫 시트가 새 구조 WBS — 그대로 import(서버) 또는 build(보기 HTML)"),
        ("업무 수 (전 → 후)", f"{rep.tasks_before:,} → {rep.tasks_after:,}", f"전 {lv_txt(rep.levels_before)} / 후 {lv_txt(rep.levels_after)}"),
        ("하위 업무 수 (전 → 후)", f"{rep.leaves_before:,} → {rep.leaves_after:,}", f"늘어난 것 = Tollgate 줄 {rep.milestones}"),
        (f"뺀 Lv{drop_level} 줄", rep.dropped, "아래가 있는 단계 레벨 줄 — 그 아래 SAS 가 한 레벨 올라감"),
        (f"Lv{drop_level} 인데 아래가 없어 둔 줄", rep.phase_leaves, "단계 레벨의 하위 업무 — 새 구조에서도 같은 자리"),
        ("새 SAS (합친 뒤)", rep.sas, f"둘 이상 합친 SAS {rep.sas_merged} · 합쳐져 없어진 줄 {rep.sas_rows_gone}"),
        ("Tollgate 줄", rep.milestones, "--tollgate 일 때만 (기간 0, 날짜 = 그 단계 하위 범위 완료). 그 단계의 산출물 업무(묶음)를 선행으로 받으므로"
         " 검사 C04(알림: 묶음이 선행에 걸림)가 그만큼 늘어난다" +
         (f" · 날짜 있는 아래 업무가 없어 못 만든 단계 {rep.no_date_gates}" if rep.no_date_gates else "")),
        ("선행 수 (전 → 후)", f"{rep.deps_before:,} → {rep.deps_after:,}", "후 = 남은 것 + 내려 붙인 것 + Tollgate 줄로 들어가는 것"),
        ("없어지는 줄에 걸린 선행", rep.deps_moved, f"아래로 내려 붙여 생긴 선행 {rep.deps_new:,} · Tollgate 줄로 {rep.deps_gate:,}"),
        ("'가장 늦게/먼저' 하나로 고른 것", rep.approx, "지금 날짜에서는 요구가 같다 — 나중에 날짜를 고치면 근사"),
        ("겹쳐서 하나로 둔 선행", rep.dup, "같은 두 업무 사이 선행이 이미 있었음"),
        ("버린 선행", rep.self_dep + rep.no_unit, f"자기 자신 {rep.self_dep} · 날짜 있는 아래 업무 없음 {rep.no_unit}"),
        ("이름 뒤에 (옛 단계)를 붙인 줄", rep.tagged, "합친 묶음 안에서 다른 단계에서 온 같은 이름 — 구별용 (--no-phase-tag 이면 안 붙임)"),
        ("합친 SAS 의 투입인력 비움", rep.staff_cleared, "단계마다 값이 달라 한 값으로 못 적음"),
        ("뺀 단계 줄의 산출물", rep.deliv_lost, "그 줄에 적혀 있던 산출물 — Tollgate 줄을 남기면 그 줄로 옮김"),
        ("Man Hours 합 (전 → 후)", f"{rep.mh_before:,.1f} → {rep.mh_after:,.1f}", "월별 공수 규칙 (아래에 적힌 것 우선) — 같아야 한다"),
        ("사업 기간 (전)", f"{rep.start_before} ~ {rep.end_before}", ""),
        ("사업 기간 (후)", f"{rep.start_after} ~ {rep.end_after}", "같아야 한다"),
        ("주경로 하위 업무 (전 → 후)", f"{rep.critical_before:,} → {rep.critical_after:,}", "선행을 내려 붙여 조금 다를 수 있다"),
        ("순환 (전 → 후)", f"{rep.cycles_before} → {rep.cycles_after}", ""),
        ("날짜가 움직인 하위 업무", rep.moved, "0 이어야 한다"),
        ("다시 들여와 대조", "일치" if rep.check_same and not rep.check_moved else "다름",
         f"이 파일을 다시 들여와 하위 업무 이름·날짜·MH·기간이 같은지 · 움직인 것 {rep.check_moved}"),
        ("같은 묶음 안 같은 이름", len(rep.same_names), "'이름 겹침' 시트 — 합친 SAS 아래 단계마다 같은 이름이 있던 업무 등 (그대로 둠)"),
        ("걸린 시간(초)", rep.seconds, ""),
    ]:
        s.append(list(row))
    s = _sheet(wb, "대응표", ["옛 번호", "옛 WBS", "옛 레벨", "옛 이름", "처리", "새 번호", "새 WBS", "새 레벨"],
               [8, 16, 7, 44, 26, 8, 16, 7])
    uids0 = m0.wbs.uids
    for no, t in t0.items():
        u = uids0[no]
        if no in gate_ms:
            what, target = "뺌 → Tollgate 줄", gate_ms[no]
        elif t.level == drop_level and t.children:
            what, target = "뺌 (단계)", None
        elif no in group_of:
            head = merged[group_of[no]][0]
            what = f"SAS {len(merged[group_of[no]])}개를 하나로" if no == head else "합쳐짐 →"
            target = uids0[head]
        else:
            what, target = "그대로", u
        n2 = new_of.get(target) if target is not None else None
        s.append([no, t.wbs, t.level, "  " * (t.level - 1) + t.name, what,
                  n2, t2[n2].wbs if n2 else None, t2[n2].level if n2 else None])
    s.auto_filter.ref = s.dimensions
    s = _sheet(wb, "이름 겹침", ["묶음 WBS", "이름", "같은 이름 수"], [16, 50, 10])
    for row in rep.same_names[:5000]:
        s.append(list(row))
