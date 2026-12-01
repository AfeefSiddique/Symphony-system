"""Admin back end: usage log, site settings (pause switch, notice, pick-lists) and report verification.

Data is kept in a private Google Sheet, because Streamlit Community Cloud forgets local files on every restart.
The sheet is reached through a small Google Apps Script attached to it (free, no Google Cloud account needed).
The script URL and a secret token are stored in Streamlit's Secrets, never in the code:

    [admin]
    password = "a-long-admin-password"
    webhook_url = "https://script.google.com/macros/s/.../exec"
    token = "the same long random text that is inside the script"

If the secrets are missing, the app still works normally: nothing is logged and the admin page explains what to set up.
Storage problems never stop a person from generating a report.
"""
from __future__ import annotations

import datetime as dt
import hmac
import json
import time

import streamlit as st

USAGE_SHEET, SETTINGS_SHEET = "Usage", "Settings"
USAGE_COLUMNS = ["Time (UTC)", "Report ID", "Type", "Device", "Tester", "Source file", "Source SHA-256",
                 "Readings", "Time zone"]
SETTINGS_COLUMNS = ["Key", "Value"]
SETTINGS_TTL = 30                         # seconds a setting is cached (limits Google Sheets calls)


# ----------------------------------------------------------------------------
# Storage back ends
# ----------------------------------------------------------------------------
class MemoryStore:
    """Used by the tests (and could back a local demo)."""
    def __init__(self):
        self.usage, self.settings = [], {}

    def usage_append(self, row):
        self.usage.append(dict(zip(USAGE_COLUMNS, row)))

    def usage_all(self):
        return list(self.usage)

    def settings_all(self):
        return dict(self.settings)

    def setting_set(self, key, value):
        self.settings[key] = value


class AppsScriptStore:
    """Talks to the Google Apps Script web app attached to the admin Google Sheet (see README_ADMIN.md)."""
    def __init__(self, url, token):
        self.url, self.token = url, token

    def _call(self, **payload):
        import requests                                   # installed together with Streamlit
        resp = requests.post(self.url, json={"token": self.token, **payload}, timeout=10)
        resp.raise_for_status()
        data = resp.json()
        if not data.get("ok"):
            raise RuntimeError(data.get("error", "request failed"))
        return data

    def usage_append(self, row):
        self._call(action="append_usage", row=[str(v) for v in row])

    def usage_all(self):
        return self._call(action="get_usage")["rows"]

    def settings_all(self):
        return {r["Key"]: r["Value"] for r in self._call(action="get_settings")["rows"]}

    def setting_set(self, key, value):
        self._call(action="set_setting", key=key, value=str(value))


@st.cache_resource(show_spinner=False)
def _connect():
    try:
        return AppsScriptStore(st.secrets["admin"]["webhook_url"], st.secrets["admin"]["token"])
    except Exception:
        return None


def get_store():
    """The active store, or None when the admin secrets are not configured."""
    return _connect()


# ----------------------------------------------------------------------------
# Usage log
# ----------------------------------------------------------------------------
def log_usage(report_id, kind, device, tester, source_file="", source_sha256="", readings="", tz_name=""):
    """Record one generated report. Returns True when stored; never raises."""
    store = get_store()
    if store is None:
        return False
    try:
        now = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
        store.usage_append([now, report_id, kind, device, tester, source_file, source_sha256, readings, tz_name or "UTC"])
        return True
    except Exception:
        return False


def read_usage():
    store = get_store()
    return [] if store is None else store.usage_all()


def find_report(report_id):
    rid = (report_id or "").strip().upper()
    return [r for r in read_usage() if str(r.get("Report ID", "")).strip().upper() == rid] if rid else []


# ----------------------------------------------------------------------------
# Site settings: pause switch, notice, pick-list overrides
# ----------------------------------------------------------------------------
@st.cache_data(ttl=SETTINGS_TTL, show_spinner=False)
def _cached_settings():
    store = get_store()
    return {} if store is None else store.settings_all()


def settings():
    try:
        return _cached_settings()
    except Exception:
        return {}                                          # fail open: a storage problem must not block the team


def set_setting(key, value):
    store = get_store()
    if store is None:
        raise RuntimeError("Admin storage is not configured.")
    store.setting_set(key, value)
    _cached_settings.clear()


def is_paused():
    return str(settings().get("paused", "")).strip() in ("1", "true", "True", "yes")


def notice():
    return str(settings().get("notice", "")).strip()


def pick_list(field, default):
    """The admin's edited list for a field, or the built-in default."""
    raw = settings().get(f"options::{field}")
    if raw:
        try:
            values = json.loads(raw)
            if isinstance(values, list):
                return [str(v) for v in values if str(v).strip()]
        except ValueError:
            pass
    return list(default)


def enforce_pause_and_notice():
    """Call on every user-facing page: shows the admin's notice and stops the page while the site is paused."""
    text = notice()
    if text:
        st.info(text)
    if is_paused():
        st.warning("The report generator is temporarily paused by the administrator. Please try again later.")
        st.stop()


# ----------------------------------------------------------------------------
# Admin sign-in
# ----------------------------------------------------------------------------
def admin_configured():
    try:
        return bool(st.secrets["admin"]["password"])
    except Exception:
        return False


def check_password(attempt):
    try:
        return hmac.compare_digest(str(attempt).encode(), str(st.secrets["admin"]["password"]).encode())
    except Exception:
        return False


def login_gate():
    """Shows the password box; returns True once this browser session is signed in as admin."""
    if st.session_state.get("is_admin"):
        return True
    if not admin_configured():
        st.error("No admin password is set. Add an [admin] section with a password to the app's Secrets "
                 "(Manage app → Settings → Secrets).")
        return False
    locked_until = st.session_state.get("admin_locked_until", 0)
    if time.time() < locked_until:
        st.error(f"Too many wrong attempts. Try again in {int(locked_until - time.time())} seconds.")
        return False
    with st.form("admin_login"):
        pw = st.text_input("Admin password", type="password")
        if st.form_submit_button("Sign in", type="primary"):
            if check_password(pw):
                st.session_state["is_admin"] = True
                st.session_state["admin_fails"] = 0
                st.rerun()
            fails = st.session_state.get("admin_fails", 0) + 1
            st.session_state["admin_fails"] = fails
            if fails >= 5:
                st.session_state["admin_locked_until"] = time.time() + 120
                st.session_state["admin_fails"] = 0
            st.error("Wrong password.")
    return False
