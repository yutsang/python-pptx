"""One small call to the model the app would use, to tell a credential the provider refuses from a fault in the page.

    python ad-hoc/workbench/ping_model.py --list         # the dropdown's models and whether each has what it needs (no call, free)
    python ad-hoc/workbench/ping_model.py                # one call of about 30 tokens to the model the app starts on
    python ad-hoc/workbench/ping_model.py --like-chat    # one call as big as a chat turn: about 1,900 prompt tokens, max_tokens 1500
    python ad-hoc/workbench/ping_model.py --choice NAME  # the dropdown entry whose label contains NAME

Prints the provider, the model, the host the request goes to and whether a key is set (never the key), then the reply or the provider's own
error text. If the small call and the chat-sized call fail the same way, the size is not the cause. A few cents at most.
"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--like-chat", action="store_true")
    ap.add_argument("--choice", default="")
    args = ap.parse_args()

    from fdd_utils.ui.sidebar import _build_model_choices
    choices, default_key = _build_model_choices()
    for c in choices:
        print(("* " if c["key"] == default_key else "  ") + f"{c['label']}  [{c.get('model_type')} / {c.get('model_name') or 'default model'}]  "
              + ("ready" if c.get("ready", True) else "NOT CONFIGURED (no api_key)"))
    if args.list:
        return 0
    chosen = next((c for c in choices if args.choice and args.choice.lower() in c["label"].lower()), None) or next((c for c in choices if c["key"] == default_key), None)
    if chosen is None:
        print("no model is listed in fdd_utils/config.yml")
        return 1

    from fdd_utils.agent.controller import AIClientModel
    model = AIClientModel(model_type=chosen.get("model_type") or "local", model_name=chosen.get("model_name"))
    details = getattr(model.client, "config_details", None) or {}
    print(f"\nasking: {chosen['label']}  provider={model.provider}  model={model.chat_model or '?'}  "
          f"host={urlparse(str(details.get('api_base') or '')).netloc or '?'}  key set={'yes' if details.get('api_key') else 'NO'}")
    if model.provider_fallback:
        print(f"note: '{chosen.get('model_type')}' is not configured, the client would use '{model.provider}' instead")
    user, max_tokens = "Reply with the single word OK.", 16
    if args.like_chat:
        filler = "Account balances are shown in thousands of yuan, one row per counterparty. "
        while model.client._estimate_text_tokens(user) < 1900:
            user += filler
        max_tokens = 1500
    print(f"request: about {model.client._estimate_text_tokens(user)} prompt tokens, max_tokens {max_tokens}")
    started = time.time()
    try:
        reply = model("You answer in one word.", user, max_tokens)
    except Exception as exc:                                                # noqa: BLE001
        print(f"FAILED after {time.time() - started:.1f}s: {type(exc).__name__}: {str(exc)[:600]}")
        return 2
    print(f"OK after {time.time() - started:.1f}s: {str((reply or {}).get('content'))[:80]!r}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
