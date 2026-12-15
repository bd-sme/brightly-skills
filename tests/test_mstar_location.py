"""The licensed Morningstar fee file may live outside the repo (the public copy omits it).
mstar_location.find_mstar_file must honour the env var, then data/, then a synced
SharePoint backup folder, and return None when nothing is reachable."""
import importlib.util
import json
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1] / "client-fee-comparison" / "scripts"


def _load():
    spec = importlib.util.spec_from_file_location("mstar_location", SCRIPTS / "mstar_location.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def _write(p):
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps({"holdings": {}}), encoding="utf-8")
    return p


def test_env_var_file_and_folder_win(tmp_path, monkeypatch):
    m = _load()
    f = _write(tmp_path / "x" / "morningstar_fees.json")
    monkeypatch.setenv("BRIGHTLY_MSTAR_FEES", str(f))
    assert m.find_mstar_file() == f
    monkeypatch.setenv("BRIGHTLY_MSTAR_FEES", str(f.parent))
    assert m.find_mstar_file() == f


def test_synced_sharepoint_folder_found(tmp_path, monkeypatch):
    m = _load()
    monkeypatch.delenv("BRIGHTLY_MSTAR_FEES", raising=False)
    monkeypatch.setattr(m, "__file__", str(tmp_path / "skill" / "scripts" / "mstar_location.py"))
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    f = _write(tmp_path / "home" / "brightday" / "Brightday Australia - Documents" / m._IN_BACKUP)
    assert m.find_mstar_file() == f


def test_none_when_unreachable(tmp_path, monkeypatch):
    m = _load()
    monkeypatch.delenv("BRIGHTLY_MSTAR_FEES", raising=False)
    monkeypatch.setattr(m, "__file__", str(tmp_path / "skill" / "scripts" / "mstar_location.py"))
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    assert m.find_mstar_file() is None
