"""구조 바꾸기 (v0.8) — 옛 6레벨(Lv3 = 단계) → 새 5레벨(SAS · 산출물 업무 · 하위 업무). 손으로 셈한 작은 WBS + 가짜 12,827행."""
from __future__ import annotations

from pathlib import Path

import pytest
import yaml
from openpyxl import Workbook, load_workbook

from engenius_wbs.__main__ import main
from engenius_wbs.analyze import analyze
from engenius_wbs.config import CONFIG_DIR, load_config
from engenius_wbs.parse import read_wbs
from engenius_wbs.report import write_report
from engenius_wbs.reshape import TG_PREFIX, reshape
from engenius_wbs.rows import max_level
from engenius_wbs.store import Store
from engenius_wbs.synth import date_text, generate, workday
from engenius_wbs.viz import payload

ROOT = Path(__file__).resolve().parents[1]

# (번호, WBS, 이름, 기간, 근무일 시작, 선행) — 날짜는 선행을 다 지킨다 (12 ← 3 FS, 17 ← 4 FS, 19 ← 8 SS+2, 20 ← 3 FF, 21 ← 12 FS)
GATED = [
    (1, "1", "Fan", None, None, ""),
    (2, "1.1", "설계통합", None, None, ""),
    (3, "1.1.1", "기본설계", None, None, ""),
    (4, "1.1.1.1", "성능", None, None, ""),
    (5, "1.1.1.1.1", "성능 해석", None, None, ""),
    (6, "1.1.1.1.1.1", "A", 5, 0, ""),
    (7, "1.1.1.1.1.2", "B", 3, 5, "6"),
    (8, "1.1.1.2", "이차유로", None, None, ""),
    (9, "1.1.1.2.1", "유로 해석", None, None, ""),
    (10, "1.1.1.2.1.1", "C", 4, 0, ""),
    (11, "1.1.1.2.1.2", "D", 6, 4, "10"),
    (12, "1.1.2", "상세설계", None, None, "3"),
    (13, "1.1.2.1", "성능", None, None, ""),
    (14, "1.1.2.1.1", "성능 해석", None, None, ""),
    (15, "1.1.2.1.1.1", "E", 5, 10, ""),
    (16, "1.1.2.1.1.2", "F", 2, 15, "15"),
    (17, "1.1.2.2", "이차유로", None, None, "4"),
    (18, "1.1.2.2.1", "유로 상세", None, None, ""),
    (19, "1.1.2.2.1.1", "G", 3, 12, "8SS+2일"),
    (20, "1.1.2.2.1.2", "H", 4, 15, "19,3FF"),
    (21, "1.1.3", "사업 검토", 1, 20, "12"),
]


def make_gated(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.append(["번호", "WBS", "작업 이름", "기간", "시작", "완료", "선행 작업", "후속 작업", "작성자", "투입인력(명)", "Man Hours", "산출물"])
    for no, code, name, dur, es, preds in GATED:
        lv = code.count(".") + 1
        st = date_text(workday(es)) if es is not None else None
        fi = date_text(workday(es + dur - 1)) if es is not None else None
        ws.append([no, code, "   " * (lv - 1) + name, f"{dur} 일" if dur else None, st, fi, preds or None, None,
                   "가나다", 2 if dur else None, dur * 16 if dur else None, "검토 자료" if no == 3 else None])
    wb.save(path)
    return path


def model_of(path: Path, cfg: dict):
    st = Store.memory()
    st.import_xlsx(path, cfg)
    return st, st.model(cfg)


def deps_by_name(m) -> set[tuple[str, str, str]]:
    t = m.wbs.tasks
    return {(t[e.pred].name, t[e.succ].name, e.type + e.lag_text) for e in m.edges}


def test_reshape_small(tmp_path):
    cfg = load_config(ROOT / "config" / "wbs.yaml")
    src = make_gated(tmp_path / "gated.xlsx")
    rep = reshape(src, cfg)
    assert rep.ok(), rep
    assert Path(rep.out) == tmp_path / "gated_새구조.xlsx"
    assert rep.levels_after == {1: 1, 2: 1, 3: 3, 4: 4, 5: 8}
    assert (rep.dropped, rep.phase_leaves, rep.sas, rep.sas_merged, rep.sas_rows_gone) == (2, 1, 2, 2, 2)
    assert (rep.deps_before, rep.deps_moved, rep.deps_new, rep.deps_after, rep.approx, rep.dup) == (9, 5, 6, 10, 3, 0)
    assert rep.tagged == 2 and rep.deliv_lost == 1 and rep.milestones == 0
    st, m = model_of(Path(rep.out), cfg)
    # 레벨 이름표 = 5레벨 새 구조 (설정 levels_by_depth)
    assert cfg["level_set"] == 5 and cfg["levels"][3]["label"] == "SAS" and cfg["phase_level"] is None and max_level(cfg) == 5
    t = m.wbs.tasks
    tree = [(x.level, x.name) for x in t.values()]
    assert tree[:5] == [(1, "Fan"), (2, "설계통합"), (3, "성능"), (4, "성능 해석 (기본설계)"), (5, "A")]
    assert (4, "성능 해석 (상세설계)") in tree and (3, "사업 검토") in tree and (4, "유로 상세") in tree
    assert [x.name for x in t.values() if x.level == 3] == ["성능", "이차유로", "사업 검토"]
    # 없어지는 줄에 걸린 선행 → 아래 단위로 (선행 쪽 = 지금 가장 늦게 끝나는 단위, 후속 쪽 시작 = 단위 모두)
    assert deps_by_name(m) == {
        ("A", "B", "FS"), ("C", "D", "FS"), ("E", "F", "FS"), ("G", "H", "FS"),
        ("유로 해석", "성능 해석 (상세설계)", "FS"), ("유로 해석", "유로 상세", "FS"),     # 12 ← 3
        ("성능 해석 (기본설계)", "유로 상세", "FS"),                                     # 17 ← 4
        ("유로 해석", "G", "SS+2일"), ("유로 해석", "H", "FF"),                           # 19 ← 8 SS+2 · 20 ← 3 FF
        ("유로 상세", "사업 검토", "FS")}                                                # 21 ← 12
    # 날짜·MH 그대로
    st0, m0 = model_of(src, cfg)
    leaves = lambda mm: {x.name.split(" (")[0]: (x.start, x.finish, x.man_hours) for x in mm.wbs.tasks.values() if not x.children}
    assert leaves(m) == leaves(m0)
    assert cfg.get("level_set") is None and max_level(cfg) == 6          # 옛 WBS 를 읽으면 옛 이름표로 돌아간다
    wb = load_workbook(rep.out)
    assert wb.sheetnames == ["Sheet", "변환 요약", "대응표", "이름 겹침"]
    mp = {r[0]: r for r in wb["대응표"].iter_rows(min_row=2, values_only=True)}
    assert mp[3][4] == "뺌 (단계)" and mp[12][4] == "뺌 (단계)"
    assert mp[4][4] == "SAS 2개를 하나로" and mp[13][4] == "합쳐짐 →" and mp[13][5] == mp[4][5]
    assert mp[6][4] == "그대로" and mp[6][7] == 5
    assert all(c.value != "UID" for c in wb.worksheets[0][1])
    assert "가나다" not in {c for row in wb.worksheets[0].iter_rows(values_only=True) for c in row}


def test_reshape_tollgate(tmp_path):
    cfg = load_config(ROOT / "config" / "wbs.yaml")
    src = make_gated(tmp_path / "gated.xlsx")
    rep = reshape(src, cfg, tmp_path / "tg.xlsx", tollgate=True)
    assert rep.ok(), rep
    assert rep.milestones == 2 and rep.approx == 0 and rep.deliv_lost == 0 and rep.deps_gate == 4
    st, m = model_of(tmp_path / "tg.xlsx", cfg)
    t = m.wbs.tasks
    gates = {x.name: x for x in t.values() if x.name.startswith(TG_PREFIX)}
    g1, g2 = gates[TG_PREFIX + "기본설계"], gates[TG_PREFIX + "상세설계"]
    assert g1.is_milestone and g1.level == 3 and g1.finish == workday(9) and g2.finish == workday(18)
    assert g1.deliverables == ["검토 자료"]
    assert [x.name for x in t.values() if x.level == 3] == ["성능", "이차유로", "사업 검토", g1.name, g2.name]
    d = deps_by_name(m)
    assert {("성능 해석 (기본설계)", g1.name, "FS"), ("유로 해석", g1.name, "FS"),
            (g1.name, "성능 해석 (상세설계)", "FS"), (g1.name, "유로 상세", "FS"), (g1.name, "H", "FF"),
            (g2.name, "사업 검토", "FS")} <= d
    w = read_wbs(tmp_path / "tg.xlsx", cfg)
    a = analyze(w, cfg)
    assert sum(1 for x in w.tasks.values() if x.is_milestone) == 2
    p = payload(w, a, cfg)
    assert p["maxlv"] == 5 and p["levels"]["3"] == "SAS" and p["phase"] is None and p["disc"] == 3
    out = write_report(w, a, cfg, tmp_path / "r.xlsx")
    names = load_workbook(out).sheetnames
    assert "SAS 요약" in names and "산출물 업무 요약" in names and "단계 요약" not in names
    head = [c.value for c in load_workbook(out)["업무"][1]]
    assert head[4:6] == ["구성품", "SAS"]


def test_reshape_refuses_new_structure(tmp_path):
    cfg = load_config(ROOT / "config" / "wbs.yaml")
    rep = reshape(make_gated(tmp_path / "g.xlsx"), cfg, tmp_path / "once.xlsx")
    for lv in (3, 5):
        with pytest.raises(ValueError, match="이미 바꾼 구조"):
            reshape(rep.out, cfg, tmp_path / "twice.xlsx", drop_level=lv)
    rep2 = reshape(make_gated(tmp_path / "g.xlsx"), cfg)          # 이름이 겹치면 _v02
    assert Path(rep2.out).name == "g_새구조.xlsx"
    assert Path(reshape(tmp_path / "g.xlsx", cfg).out).name == "g_새구조_v02.xlsx"


def test_old_inhouse_config_gets_level_sets(tmp_path):
    """사내 조정본이 옛 판(levels_by_depth 없음)이어도 기본 설정의 5레벨 이름표를 쓴다."""
    d = yaml.safe_load((CONFIG_DIR / "wbs.yaml").read_text(encoding="utf-8"))
    d.pop("levels_by_depth")
    d.pop("summary_sheets")
    p = tmp_path / "old.yaml"
    p.write_text(yaml.safe_dump(d, allow_unicode=True), encoding="utf-8")
    cfg = load_config(p)
    assert cfg["levels_by_depth"][5]["levels"][3]["label"] == "SAS"
    src = make_gated(tmp_path / "g.xlsx")
    w = read_wbs(src, cfg)
    write_report(w, analyze(w, cfg), cfg, tmp_path / "old.xlsx")
    assert cfg.get("level_set") is None and cfg["phase_level"] == 3
    assert {"단계 요약", "분야 요약"} <= set(load_workbook(tmp_path / "old.xlsx").sheetnames)
    rep = reshape(src, cfg, tmp_path / "new.xlsx")
    w5 = read_wbs(rep.out, cfg)
    write_report(w5, analyze(w5, cfg), cfg, tmp_path / "new_r.xlsx")
    assert cfg["level_set"] == 5
    assert {"SAS 요약", "산출물 업무 요약"} <= set(load_workbook(tmp_path / "new_r.xlsx").sheetnames)


@pytest.fixture(scope="module")
def synth_reshaped(tmp_path_factory):
    d = tmp_path_factory.mktemp("reshape")
    src = d / "wbs_synthetic.xlsx"
    generate(src)
    cfg = load_config(ROOT / "config" / "wbs.yaml")
    return src, reshape(src, cfg, d / "new.xlsx"), cfg


def test_reshape_synthetic(synth_reshaped):
    src, rep, cfg = synth_reshaped
    assert rep.ok()
    assert rep.levels_before == {1: 7, 2: 28, 3: 84, 4: 588, 5: 1741, 6: 10379}
    assert rep.levels_after == {1: 7, 2: 28, 3: 196, 4: 1741, 5: 10379}
    assert rep.leaves_before == rep.leaves_after and rep.deps_before == rep.deps_after
    assert rep.critical_before == rep.critical_after and rep.cycles_before == rep.cycles_after
    assert rep.tagged > 0 and not rep.same_names


def test_cli_reshape_then_import_serves_5_levels(synth_reshaped, tmp_path, capsys):
    src, rep, cfg = synth_reshaped
    out = tmp_path / "cli.xlsx"
    assert main(["reshape", str(src), "--out", str(out)]) == 0
    text = capsys.readouterr().out
    assert "날짜가 움직인 하위 업무 0" in text and "다시 들여와 대조: 일치" in text
    db = tmp_path / "w.db"
    assert main(["import", str(out), "--db", str(db)]) == 0
    with Store(db) as st:
        m = st.model(cfg)
        assert max(t.level for t in m.wbs.tasks.values()) == 5 and max_level(cfg) == 5
