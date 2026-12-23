"""The model's side of the data: the configuration and the model list, the client that calls a provider (one door for every request), the evidence
contract each account is read into, the QoE and NAV bridge contracts, and the figures Python works out (figures.py).

There is no sentence verifier here. A paragraph names its figures by handle and Python prints them (report/evidence.py, report/checks.py).
"""
from __future__ import annotations

from .config import (  # noqa: F401
    FDDConfig,
    default_model_choice_key,
    get_default_config_path,
    is_provider_ready,
    list_model_choices,
    load_yaml_config,
)
from .client import AIClient  # noqa: F401
from .validator import strip_thinking  # noqa: F401
