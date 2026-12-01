import sys
import types

import pytest

try:
    import streamlit  # noqa: F401
except ImportError:                                   # tiny stand-in so the pure logic can be tested without Streamlit
    fake = types.ModuleType("streamlit")
    def _deco(*a, **k):
        def wrap(fn):
            fn.clear = lambda: None
            return fn
        return wrap(a[0]) if a and callable(a[0]) else wrap
    fake.cache_resource = fake.cache_data = _deco
    fake.session_state, fake.secrets = {}, {}
    sys.modules["streamlit"] = fake

import admin_store as adm


@pytest.fixture()
def store(monkeypatch):
    s = adm.MemoryStore()
    monkeypatch.setattr(adm, "get_store", lambda: s)
    monkeypatch.setattr(adm, "_cached_settings", lambda: s.settings_all())
    return s


def test_log_and_find_report(store):
    assert adm.log_usage("HLO-1", "Single report", "helio 26", "Afeef", "a.csv", "ab12", 100, "Asia/Dhaka")
    assert adm.find_report(" hlo-1 ")[0]["Device"] == "helio 26"
    assert adm.find_report("HLO-2") == [] and adm.find_report("") == []


def test_logging_failure_never_raises(monkeypatch):
    class Broken(adm.MemoryStore):
        def usage_append(self, row):
            raise RuntimeError("google is down")
    monkeypatch.setattr(adm, "get_store", lambda: Broken())
    assert adm.log_usage("HLO-1", "Single report", "x", "y") is False


def test_no_storage_is_fine(monkeypatch):
    monkeypatch.setattr(adm, "get_store", lambda: None)
    assert adm.log_usage("HLO-1", "k", "d", "t") is False and adm.read_usage() == []


def test_pause_notice_and_picklists(store, monkeypatch):
    assert not adm.is_paused()
    store.setting_set("paused", "1")
    store.setting_set("options::Battery", '["4000mAh", "5000mAh"]')
    store.setting_set("options::Connector", "")
    assert adm.is_paused()
    assert adm.pick_list("Battery", ["x"]) == ["4000mAh", "5000mAh"]
    assert adm.pick_list("Connector", ["B-C", "C-C"]) == ["B-C", "C-C"]          # empty override -> default
    assert adm.pick_list("Missing", ["z"]) == ["z"]


def test_settings_fail_open(monkeypatch):
    def boom():
        raise RuntimeError("down")
    monkeypatch.setattr(adm, "_cached_settings", boom)
    assert adm.settings() == {} and not adm.is_paused()


def test_password_check(monkeypatch):
    monkeypatch.setattr(adm.st, "secrets", {"admin": {"password": "s3cret-long"}}, raising=False)
    assert adm.check_password("s3cret-long") and not adm.check_password("nope")
    monkeypatch.setattr(adm.st, "secrets", {}, raising=False)
    assert not adm.check_password("anything") and not adm.admin_configured()
