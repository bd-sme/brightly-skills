"""The licensed Morningstar fee file may live outside the repo (the public copy omits it).
find_mstar_file honours the env var, then data/, then the newest morningstar_fees*.json in
the synced Superfund PDS folder, and returns None when nothing is reachable.
find_superfund_pds_folder honours its env var, then the synced SharePoint library."""
import importlib.util
import json
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1] / "client-fee-comparison" / "scripts"


def _load(tmp_path, monkeypatch, home=True):
    spec = importlib.util.spec_from_file_location("mstar_location", SCRIPTS / "mstar_location.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    for v in ("BRIGHTLY_MSTAR_FEES", "BRIGHTLY_SUPERFUND_PDS"):
        monkeypatch.delenv(v, raising=False)
    # pretend the skill has no data/ copy and the home folder is empty
    monkeypatch.setattr(m, "__file__", str(tmp_path / "skill" / "scripts" / "mstar_location.py"))
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    (tmp_path / "home").mkdir(exist_ok=True)
    return m


def _write(p):
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps({"holdings": {}}), encoding="utf-8")
    return p


def test_env_var_file_and_folder_win(tmp_path, monkeypatch):
    m = _load(tmp_path, monkeypatch)
    f = _write(tmp_path / "x" / "morningstar_fees.json")
    monkeypatch.setenv("BRIGHTLY_MSTAR_FEES", str(f))
    assert m.find_mstar_file() == f
    monkeypatch.setenv("BRIGHTLY_MSTAR_FEES", str(f.parent))
    assert m.find_mstar_file() == f


def test_newest_copy_in_synced_superfund_pds_folder(tmp_path, monkeypatch):
    m = _load(tmp_path, monkeypatch)
    pds = tmp_path / "home" / "brightday" / m._LIBRARY / m.ADMIN / m.PDS_DIR
    _write(pds / "morningstar_fees_2026-09-17.json")
    newest = _write(pds / "morningstar_fees_2026-11-03.json")
    assert m.find_superfund_pds_folder() == pds
    assert m.find_mstar_file() == newest


def test_macos_admin_shortcut(tmp_path, monkeypatch):
    m = _load(tmp_path, monkeypatch)
    pds = tmp_path / "home" / "Library" / "CloudStorage" / "OneDrive-brightday" / \
        f"Brightday Australia - {m.ADMIN}" / m.PDS_DIR
    f = _write(pds / "morningstar_fees.json")
    assert m.find_superfund_pds_folder() == pds
    assert m.find_mstar_file() == f


def test_superfund_pds_env_var(tmp_path, monkeypatch):
    m = _load(tmp_path, monkeypatch)
    pds = tmp_path / "elsewhere"
    f = _write(pds / "morningstar_fees.json")
    monkeypatch.setenv("BRIGHTLY_SUPERFUND_PDS", str(pds))
    assert m.find_superfund_pds_folder() == pds
    assert m.find_mstar_file() == f


def test_none_when_unreachable(tmp_path, monkeypatch):
    m = _load(tmp_path, monkeypatch)
    assert m.find_superfund_pds_folder() is None
    assert m.find_mstar_file() is None
