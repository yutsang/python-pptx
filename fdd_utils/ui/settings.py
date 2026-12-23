"""How the page looks and how Streamlit runs it. The rest of the look is in look.py.

These stood in `.streamlit/config.toml` beside fdd_app.py until 2026-12-23. The product is a folder and one file now, and a dot-folder that is not
copied along was missed only by its effect: other colours, and a page that stood still while its first workbook was read. A setting that the
machine's own config.toml, or a flag, gives stays as it is given."""
from __future__ import annotations

from typing import Any, Dict

SETTINGS: Dict[str, Any] = {
    "client.toolbarMode": "viewer",
    "browser.gatherUsageStats": False,
    # the names after the first are for Chinese: left to the browser, a Windows machine may draw it in SimSun
    "theme.font": "'Source Sans', 'PingFang SC', 'Microsoft YaHei', sans-serif",
    "theme.primaryColor": "#b9532f",
    "theme.baseRadius": "0.6rem",
    "theme.baseFontSize": 15,
    "theme.showWidgetBorder": True,
    # Streamlit before 1.51 does not know the light and dark sections and uses its own two themes
    "theme.light.primaryColor": "#b9532f",
    "theme.light.backgroundColor": "#faf9f5",
    "theme.light.secondaryBackgroundColor": "#f1efe7",
    "theme.light.textColor": "#1f1e1d",
    "theme.light.borderColor": "#dedbd0",
    "theme.dark.primaryColor": "#d97757",
    "theme.dark.backgroundColor": "#262624",
    "theme.dark.secondaryBackgroundColor": "#30302e",
    "theme.dark.textColor": "#f0eee6",
    "theme.dark.borderColor": "#45443f",
}

_applied = False


def apply() -> bool:
    """Put the settings in place, once in the life of the server. True when the page has to be drawn again to have them: a browser is sent the theme as a
    run of the page begins, and the first run of the first page after a start had begun without it."""
    global _applied
    if _applied:
        return False
    _applied = True
    from streamlit import config
    changed = False
    for name, value in SETTINGS.items():
        try:
            if not config.is_manually_set(name):
                config.set_option(name, value)
                changed = True
        except Exception:                                                    # noqa: BLE001 -- a setting this Streamlit does not have: the page does without it
            continue
    _watch_no_files()
    return changed


def _watch_no_files() -> None:
    """Watching the source files is for whoever changes them. The server registers every module a run has loaded, on the thread that also sends the page, and
    in the first run after a start the page stood on the form until the whole workbook was read. New code needs a restart of the page. By the time the page
    runs the server has chosen its watcher, so server.fileWatcherType comes too late here."""
    try:
        from streamlit import config
        from streamlit.watcher import local_sources_watcher as watcher
        if not config.is_manually_set("server.fileWatcherType") and hasattr(watcher, "PathWatcher"):
            watcher.PathWatcher = watcher.NoOpPathWatcher
    except Exception:                                                        # noqa: BLE001 -- Streamlit moved it: the page is slower to change in its first run, and works
        pass
