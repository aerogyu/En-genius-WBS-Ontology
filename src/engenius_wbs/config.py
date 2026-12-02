"""설정 읽기 — config/wbs.yaml (사내 조정본 data/real/config/wbs.yaml 이 있으면 그쪽)."""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
CONFIG_DIR = REPO_ROOT / "config"
REAL_CONFIG_DIR = REPO_ROOT / "data" / "real" / "config"


def find_config(name: str = "wbs.yaml", explicit: str | Path | None = None) -> Path:
    if explicit:
        return Path(explicit)
    real = REAL_CONFIG_DIR / name
    return real if real.exists() else CONFIG_DIR / name


LEVEL_KEYS = ("levels", "module_level", "phase_level", "discipline_level", "summary_sheets", "max_level")


def load_config(path: str | Path | None = None) -> dict:
    used = find_config(explicit=path)
    with open(used, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    cfg["levels"] = {int(k): v for k, v in cfg["levels"].items()}
    if "levels_by_depth" not in cfg and used.resolve() != (CONFIG_DIR / "wbs.yaml").resolve():
        with open(CONFIG_DIR / "wbs.yaml", encoding="utf-8") as f:       # 사내 조정본이 옛 판이면 기본 설정의 것
            cfg["levels_by_depth"] = (yaml.safe_load(f) or {}).get("levels_by_depth")
    cfg["levels_by_depth"] = {int(k): v for k, v in (cfg.get("levels_by_depth") or {}).items()}
    return cfg


def fit_levels(cfg: dict, depth: int) -> dict:
    """WBS 의 가장 깊은 레벨(depth)에 맞는 레벨 이름표로 cfg 를 그 자리에서 맞춘다 (levels_by_depth) — 없으면 기본 그대로.
    트리를 이을 때(parse.link_tree) 부른다 → 같은 cfg 를 받는 검사·보고서·보기·서버가 같은 이름표를 본다."""
    alt = (cfg.get("levels_by_depth") or {}).get(depth) or {}
    want = depth if alt else None
    if cfg.get("level_set") == want:              # 이미 맞는 이름표 — 부른 쪽이 고친 값(max_level 등)은 그대로
        return cfg
    if cfg.get("level_set") is None:              # 기본 이름표를 떠날 때 그 값을 적어 둔다 (돌아올 때 되돌림)
        cfg["_level_base"] = {k: cfg.get(k) for k in LEVEL_KEYS}
    base = cfg["_level_base"]
    for k in LEVEL_KEYS:
        cfg[k] = (alt[k] if k in alt else None if k == "max_level" else base[k]) if alt else base[k]
    cfg["levels"] = {int(k): v for k, v in cfg["levels"].items()}
    if cfg.get("summary_sheets"):
        cfg["summary_sheets"] = {int(k): v for k, v in cfg["summary_sheets"].items()}
    cfg["level_set"] = want
    return cfg


def nfkc(s) -> str:
    return unicodedata.normalize("NFKC", "" if s is None else str(s))


def norm_header(h) -> str:
    return re.sub(r"[\s()\[\]*<>]", "", nfkc(h)).lower()
