from __future__ import annotations


from .config import FDDConfig, normalize_language_code
import json
import os
import ssl
import time
import math
import re as _re_client
from typing import Dict, List, Optional, Any
import logging

from ..financial_common import package_file_path

def _provider_sdk():
    """(httpx, OpenAI, AzureOpenAI), imported when a client is built and not when this module is.

    FDD Agent 2.0, 2026-12-21: the first product imported both at the top of this file, so a machine without `httpx` could not start at all (the
    company machine did exactly that once: ModuleNotFoundError before the page drew). Here reading a workbook, the offline analyst, the tests and
    the page need neither; only a run on a real model does, and it says which package is missing and how to install it."""
    try:
        import httpx
        from openai import OpenAI, AzureOpenAI
    except ModuleNotFoundError as exc:
        raise ModuleNotFoundError(
            f"the Python package '{exc.name}' is not installed and a real model needs it: run  python -m pip install -r fdd_utils/requirements.txt  "
            "where fdd_app.py is. The offline analyst runs without it.", name=exc.name) from exc
    return httpx, OpenAI, AzureOpenAI


def tls_is_off(details: Dict[str, Any]) -> bool:
    """Whether a provider block turns the check of the service's certificate off."""
    return str(details.get("verify_tls", "")).strip().lower() in ("false", "no", "off", "0")


def tls_of(details: Dict[str, Any], folder: str = "") -> Any:
    """What the service's certificate is checked against (httpx's `verify`): the certificates this machine trusts, which on a company's machine hold the company's
    own, those httpx brings, and the file a provider block names as `ca_file`. `verify_tls: false` in the block turns the check off.

    Until 2026-12-25 nothing was checked, for any provider (the review of e49c431, S2): whoever stood between this machine and the gateway could read the databook's
    figures and the key, and answer in the model's place."""
    if tls_is_off(details):
        return False
    import httpx
    context = httpx.create_ssl_context()
    context.load_default_certs()
    context.verify_flags &= ~getattr(ssl, "VERIFY_X509_STRICT", 0)           # on by default from Python 3.13: it refuses the certificates of many a company's own authority
    own = str(details.get("ca_file") or "").strip()
    if own:
        path = own if os.path.isabs(own) else os.path.join(folder, own)
        try:
            with open(path, "rb") as handle:
                held = handle.read()
            context.load_verify_locations(cadata=held.decode("ascii", "ignore") if b"-----BEGIN" in held else held)      # as text, or as Windows exports it
        except (OSError, ValueError) as exc:                                 # ssl.SSLError is an OSError
            raise ValueError(f"ca_file of config.yml names {path}, and no certificate could be read from it ({exc})") from exc
    return context


_REJECTED_PARAM_RE = _re_client.compile(r"'param':\s*'([a-zA-Z_][a-zA-Z0-9_]*)'")


def _extract_rejected_param(exc: Exception) -> Optional[str]:
    """Best-effort extraction of the param name an OpenAI-style 400 rejected.

    Gateways evolve — every new sampling knob this model doesn't support (so
    far: temperature, max_tokens, top_p) would otherwise need its own
    hardcoded keyword check. Instead, read the SAME machine-readable 'param'
    field OpenAI's error body already gives us (checked first on the SDK's
    parsed .body, falling back to a regex over str(exc) for other raise
    shapes), so a NEW unsupported param self-heals without a code change.
    """
    body = getattr(exc, 'body', None)
    if isinstance(body, dict):
        err = body.get('error')
        if isinstance(err, dict) and err.get('param'):
            return str(err['param'])
    match = _REJECTED_PARAM_RE.search(str(exc))
    return match.group(1) if match else None


class AIClient:
    """
    Reusable AI helper class supporting multiple agents and models.
    Supports: content generation, value checks, content refinement, and formatting checks.
    """
    _logged_fallbacks = set()
    
    def __init__(
        self,
        model_type: str = 'deepseek',
        agent_name: str = 'agent_1',
        language: str = 'Eng',
        use_heuristic: bool = False,
        config_path: Optional[str] = None,
        model_name: Optional[str] = None,
    ):
        """
        Initialize AIClient with specified model and agent configuration.

        Args:
            model_type: Type of model ('openai', 'local', 'deepseek', 'workbench', 'dashscope')
            agent_name: Name of the agent ('agent_1', 'agent_2', 'agent_3', 'agent_4')
            language: Language for prompts ('Eng' or 'Chi')
            use_heuristic: Whether to use heuristic mode instead of AI
            config_path: Path to config file (optional)
            model_name: Optional specific model id within the provider (e.g. pick
                GPT-5.4 instead of the provider's configured default GPT-5.5).
                Overrides config_details['chat_model'] after config load.
        """
        self.model_type_requested = model_type
        self.model_name_requested = model_name
        self.agent_name = agent_name
        # Normalize "Chn" -> "Chi" once here: AIClient is built by every pipeline
        # entry point, so this guarantees prompt lookups and styling get the right
        # code regardless of which entry point (pipeline, reprompt, validator) ran.
        language = normalize_language_code(language)
        self.language = language
        self.use_heuristic = use_heuristic

        # Load configuration (may resolve e.g. local -> deepseek if local has no api_base/api_key)
        self.config_path = config_path or package_file_path('config.yml')
        self.config_manager = FDDConfig(
            config_path=self.config_path,
            language=language,
            model_type=model_type,
        )
        self.model_type = self.config_manager.model_type
        self.full_config = self.config_manager.config
        if self.use_heuristic:
            self.config_details = self.full_config.get(self.model_type, {})
        else:
            self.config_details = self.config_manager.get_model_config()
        if model_name:
            # Copy before mutating — config_details may be a reference into the
            # shared, cached config dict; overriding in place would leak this
            # instance's model choice into every other AIClient using the same
            # provider (e.g. a concurrent thread on a different agent/account).
            self.config_details = dict(self.config_details)
            self.config_details['chat_model'] = model_name

        agent_config = self.config_manager.get_agent_config(agent_name)
        self.temperature = agent_config.get('temperature')
        self.max_tokens = agent_config.get('max_tokens')
        self.top_p = agent_config.get('top_p')
        self.frequency_penalty = agent_config.get('frequency_penalty')
        self.presence_penalty = agent_config.get('presence_penalty')
        
        # Initialize client only if not using heuristic mode
        if not self.use_heuristic:
            self.validate_config()
            self.client, self.model = self.initialize_client()
        else:
            self.client = None
            self.model = None
            
        # Setup logging
        self.logger = logging.getLogger(f'AIClient.{agent_name}')
        self._configure_external_logging()
        if self.model_type_requested != self.model_type:
            fallback_key = (agent_name, self.model_type_requested, self.model_type)
            if fallback_key not in self._logged_fallbacks:
                self.logger.debug(
                    "Requested model '%s' is not configured; using '%s' from config.",
                    self.model_type_requested,
                    self.model_type,
                )
                self._logged_fallbacks.add(fallback_key)
        self.logger.debug(f"Initialized {agent_name} with temperature={self.temperature}, max_tokens={self.max_tokens}")


    def validate_config(self):
        """Validate required configuration keys for the model type."""
        self.config_manager.get_model_config()
        return True

    def _configure_external_logging(self):
        """Reduce noisy client logs unless explicitly enabled."""
        suppress_logs = self.config_manager.get_logging_config().get('suppress_http_logs', True)
        debug_enabled = os.getenv('HR_DEBUG') == '1' or os.getenv('FDD_DEBUG') == '1'
        if suppress_logs and not debug_enabled:
            logging.getLogger('httpx').setLevel(logging.WARNING)
            logging.getLogger('openai').setLevel(logging.WARNING)

    def initialize_client(self):
        """Initialize the appropriate AI client based on model type."""
        httpx, OpenAI, AzureOpenAI = _provider_sdk()
        tls = tls_of(self.config_details, os.path.dirname(os.path.abspath(str(self.config_path))))
        if self.model_type == 'openai':
            client = AzureOpenAI(
                api_key=self.config_details['api_key'],
                base_url=self.config_details['api_base'],
                api_version=self.config_details['api_version_completion'],
                http_client=httpx.Client(verify=tls, timeout=httpx.Timeout(120.0, connect=10.0))
            )
            model = self.config_details['chat_model']

        elif self.model_type == 'workbench':
            # Enterprise Workbench gateway (Azure OpenAI-compatible). The gateway
            # requires the subscription key duplicated as a header (not just
            # api_key) plus enterprise billing/routing headers. charge_code and
            # region_override are configurable per config.yml; defaults match
            # the values in the reference snippet.
            subscription_key = self.config_details['api_key']
            headers = {
                'Ocp-Apim-Subscription-Key': subscription_key,
            }
            header_names = self.config_details.get('header_names') or {}
            for field, default in [('charge_code', '0000'), ('region_override', 'westeurope')]:
                name = header_names.get(field)
                if name:
                    headers[str(name)] = str(self.config_details.get(field) or default)
            self._workbench_headers = headers
            client = AzureOpenAI(
                api_key=subscription_key,
                base_url=self.config_details['api_base'],
                api_version=self.config_details['api_version'],
                default_headers=headers,
                http_client=httpx.Client(verify=tls, timeout=httpx.Timeout(180.0, connect=10.0)),
            )
            model = self.config_details['chat_model']

        elif self.model_type == 'local':
            client = OpenAI(
                base_url=self.config_details['api_base'],
                api_key=self.config_details['api_key'],
                http_client=httpx.Client(verify=tls, timeout=httpx.Timeout(120.0, connect=10.0))
            )
            model = self.config_details['chat_model']

        elif self.model_type in ('deepseek', 'dashscope'):
            # Both are OpenAI-compatible bearer gateways. dashscope is the CN
            # AI Workbench host (…/aiworkbench/openAi/v1) validated by
            # test_dashscope_connectivity.py — same client shape as deepseek.
            client = OpenAI(
                base_url=self.config_details['api_base'],
                api_key=self.config_details['api_key'],
                http_client=httpx.Client(verify=tls, timeout=httpx.Timeout(120.0, connect=10.0))
            )
            model = self.config_details['chat_model']
        else:
            raise ValueError(f"Invalid model type: {self.model_type}")
        
        return client, model

    def get_agent_settings(self, agent_name: Optional[str] = None) -> Dict[str, Any]:
        """Get config-backed settings for a specific pipeline agent."""
        return self.config_manager.get_agent_config(agent_name or self.agent_name)
    
    @staticmethod
    def _read_cache_usage(usage: Any) -> Dict[str, Optional[int]]:
        """Read whatever prompt-cache counters the provider happened to send.

        Providers disagree on the shape: OpenAI-style nests
        `prompt_tokens_details.cached_tokens`, DeepSeek puts
        `prompt_cache_hit_tokens` / `prompt_cache_miss_tokens` straight on the
        usage object, and local vLLM/SGLang sends neither. Every read is a
        getattr with a default, so a provider without the field logs None
        rather than raising. Reading only — no request parameter changes here.
        """
        if usage is None:
            return {}
        details = getattr(usage, 'prompt_tokens_details', None)
        if isinstance(details, dict):
            # OpenAI-compatible gateways sometimes pass the nested block
            # through unparsed, as a plain dict.
            cached_prompt_tokens = details.get('cached_tokens')
        else:
            cached_prompt_tokens = getattr(details, 'cached_tokens', None)
        return {
            'cached_prompt_tokens': cached_prompt_tokens,
            'prompt_cache_hit_tokens': getattr(usage, 'prompt_cache_hit_tokens', None),
            'prompt_cache_miss_tokens': getattr(usage, 'prompt_cache_miss_tokens', None),
        }

    def _thinking_extra_body(self, allow_thinking: Optional[bool], reasoning_effort: Optional[str]) -> Optional[Dict[str, Any]]:
        """The request body a provider block declares for thinking (thinking_extra_body: {on: {...}, off: {...}, high: {...}}), or None.
        Nothing is sent when the block declares nothing or the caller asked for nothing (allow_thinking None, no effort)."""
        mapping = (self.config_details or {}).get('thinking_extra_body')
        if not isinstance(mapping, dict) or (allow_thinking is None and not reasoning_effort):
            return None
        key = reasoning_effort if reasoning_effort and reasoning_effort in mapping else ('on' if allow_thinking else 'off')
        body = mapping.get(key)
        return dict(body) if isinstance(body, dict) and body else None

    def _identity_body(self) -> Dict[str, Any]:
        """The identifier a gateway asks for in the request body, at the level of model, messages, stream and enable_thinking (the OpenAI SDK's
        extra_body is merged there): the provider block of config.yml names it kIdentity_Id (kIdentityID is read the same way), and the field
        is sent under the name the block spells it with. Only the DashScope gateway asks for it; nothing is sent while the value is empty."""
        return {str(k): str(v).strip() for k, v in (self.config_details or {}).items()
                if str(k).casefold().replace('_', '') == 'kidentityid' and v is not None and str(v).strip()}

    @staticmethod
    def _read_reasoning_tokens(usage: Any) -> Optional[int]:
        """Tokens the model spent thinking, where the provider says so (OpenAI-style `completion_tokens_details.
        reasoning_tokens`). They are already inside completion_tokens and billed as such; this only makes them visible,
        so a thinking model's cost is not read as long answers. None when the provider does not report it."""
        if usage is None:
            return None
        details = getattr(usage, 'completion_tokens_details', None)
        value = details.get('reasoning_tokens') if isinstance(details, dict) else getattr(details, 'reasoning_tokens', None)
        return int(value) if isinstance(value, (int, float)) else None

    # CJK ideographs plus the fullwidth/CJK punctuation blocks that Chinese
    # prompts are full of (，。（）：《》 and the fullwidth digits).
    _CJK_CHAR_RE = _re_client.compile(
        r"[　-〿㐀-䶿一-鿿豈-﫿＀-￯]"
    )

    @staticmethod
    def _estimate_text_tokens(text: Optional[str]) -> int:
        """Rough token count, counting CJK separately from everything else.

        len/4 is the English heuristic and it is badly wrong on a Chinese
        prompt. What that cost, on a real run: the provider rejected a call
        with "Range of input length should be [1, 32768]" while this function
        put that same prompt at 25,633 -- comfortably inside the limit. The
        report and the provider disagreed, and the report was believed.

        The same run bounds the true rate, because one prompt failed and the
        next-largest did not:

            应付账款   67,288 chars  succeeded  ->  rate <= 32768/67288 = 0.487
            货币资金  102,529 chars  FAILED     ->  rate >  32768/102529 = 0.320

        So the real rate is between 0.32 and 0.49 tokens per character where
        this assumed 0.25. Counting a CJK character as one token and
        everything else at the usual four-per-token lands inside that band for
        any CJK share between roughly a fifth and a third of the text, which is
        what these prompts look like -- Chinese labels and prose around ASCII
        numbers, dates and markdown tables.

        Still an estimate, and deliberately the pessimistic one: over-stating a
        prompt flags a risk early, while under-stating it is what hid this. It
        feeds reporting and log metadata only -- no budget, no gate, nothing
        that decides whether a call is made.
        """
        normalized = str(text or "").strip()
        if not normalized:
            return 0
        cjk = len(AIClient._CJK_CHAR_RE.findall(normalized))
        return max(1, math.ceil(cjk + (len(normalized) - cjk) / 4))

    def _build_logging_metadata(
        self,
        *,
        user_prompt: str,
        system_prompt: str,
        content: str,
        duration: float,
        mode: str,
        temperature: Optional[float] = None,
        max_tokens: Optional[int] = None,
        top_p: Optional[float] = None,
        frequency_penalty: Optional[float] = None,
        presence_penalty: Optional[float] = None,
        prompt_tokens: Optional[int] = None,
        completion_tokens: Optional[int] = None,
        total_tokens: Optional[int] = None,
        cached_prompt_tokens: Optional[int] = None,
        prompt_cache_hit_tokens: Optional[int] = None,
        prompt_cache_miss_tokens: Optional[int] = None,
    ) -> Dict[str, Any]:
        system_prompt = str(system_prompt or "")
        user_prompt = str(user_prompt or "")
        content = str(content or "")

        estimated_system_prompt_tokens = self._estimate_text_tokens(system_prompt)
        estimated_user_prompt_tokens = self._estimate_text_tokens(user_prompt)
        estimated_prompt_tokens = estimated_system_prompt_tokens + estimated_user_prompt_tokens
        estimated_output_tokens = self._estimate_text_tokens(content)
        estimated_total_tokens = estimated_prompt_tokens + estimated_output_tokens

        resolved_total_tokens = (
            total_tokens
            if total_tokens is not None
            else (
                (prompt_tokens or 0) + (completion_tokens or 0)
                if prompt_tokens is not None or completion_tokens is not None
                else estimated_total_tokens
            )
        )

        # The two provider shapes name the same quantity differently; normalise
        # to one ratio so consumers do not have to know which provider ran.
        cache_hit_tokens = (
            prompt_cache_hit_tokens if prompt_cache_hit_tokens is not None else cached_prompt_tokens
        )
        prompt_cache_hit_ratio = (
            round(cache_hit_tokens / prompt_tokens, 4)
            if cache_hit_tokens is not None and prompt_tokens
            else None
        )

        if prompt_tokens is not None or completion_tokens is not None or total_tokens is not None:
            token_usage_source = "provider_usage"
        elif mode == "heuristic":
            token_usage_source = "heuristic_estimate"
        else:
            token_usage_source = "estimated"

        return {
            "mode": mode,
            "model_type": self.model_type,
            "model": self.model,
            "provider": self.model_type,
            "agent_name": self.agent_name,
            "language": self.language,
            "duration": duration,
            "temperature": temperature if temperature is not None else self.temperature,
            "max_tokens": max_tokens if max_tokens is not None else self.max_tokens,
            "top_p": top_p if top_p is not None else self.top_p,
            "frequency_penalty": (
                frequency_penalty if frequency_penalty is not None else self.frequency_penalty
            ),
            "presence_penalty": (
                presence_penalty if presence_penalty is not None else self.presence_penalty
            ),
            "system_prompt_length": len(system_prompt),
            "user_prompt_length": len(user_prompt),
            "prompt_length": len(system_prompt) + len(user_prompt),
            "output_length": len(content),
            "prompt_tokens": prompt_tokens,
            "completion_tokens": completion_tokens,
            "total_tokens": total_tokens,
            "cached_prompt_tokens": cached_prompt_tokens,
            "prompt_cache_hit_tokens": prompt_cache_hit_tokens,
            "prompt_cache_miss_tokens": prompt_cache_miss_tokens,
            "prompt_cache_hit_ratio": prompt_cache_hit_ratio,
            "estimated_system_prompt_tokens": estimated_system_prompt_tokens,
            "estimated_user_prompt_tokens": estimated_user_prompt_tokens,
            "estimated_prompt_tokens": estimated_prompt_tokens,
            "estimated_output_tokens": estimated_output_tokens,
            "estimated_total_tokens": estimated_total_tokens,
            "expected_max_output_tokens": max_tokens if max_tokens is not None else self.max_tokens,
            "tokens_used": resolved_total_tokens,
            "token_usage_source": token_usage_source,
        }

    @staticmethod
    def _coerce_message_content(content: Any) -> str:
        if content is None:
            return ""
        if isinstance(content, str):
            return content
        if isinstance(content, list):
            parts: list[str] = []
            for item in content:
                if isinstance(item, str):
                    parts.append(item)
                    continue
                if isinstance(item, dict):
                    text_value = item.get("text") or item.get("content")
                    if isinstance(text_value, str):
                        parts.append(text_value)
                    continue
                text_value = getattr(item, "text", None) or getattr(item, "content", None)
                if isinstance(text_value, str):
                    parts.append(text_value)
            return "".join(parts)
        return str(content)

    @classmethod
    def _extract_content_from_choice(cls, choice: Any) -> str:
        if choice is None:
            return ""
        if isinstance(choice, dict):
            message = choice.get("message")
            if isinstance(message, dict):
                return cls._coerce_message_content(message.get("content"))
            if message is not None:
                return cls._coerce_message_content(getattr(message, "content", None))
            delta = choice.get("delta")
            if isinstance(delta, dict):
                return cls._coerce_message_content(delta.get("content"))
            if delta is not None:
                return cls._coerce_message_content(getattr(delta, "content", None))
            return cls._coerce_message_content(choice.get("text") or choice.get("content"))

        message = getattr(choice, "message", None)
        if message is not None:
            return cls._coerce_message_content(getattr(message, "content", None))
        delta = getattr(choice, "delta", None)
        if delta is not None:
            return cls._coerce_message_content(getattr(delta, "content", None))
        return cls._coerce_message_content(getattr(choice, "text", None) or getattr(choice, "content", None))

    @classmethod
    def _extract_response_content(cls, response: Any) -> str:
        if response is None:
            return ""
        if isinstance(response, str):
            return response
        if isinstance(response, dict):
            if isinstance(response.get("content"), str):
                return response["content"]
            choices = response.get("choices")
            if isinstance(choices, list) and choices:
                return cls._extract_content_from_choice(choices[0])
            if isinstance(response.get("output_text"), str):
                return response["output_text"]
        choices = getattr(response, "choices", None)
        if choices:
            return cls._extract_content_from_choice(choices[0])
        output_text = getattr(response, "output_text", None)
        if isinstance(output_text, str):
            return output_text
        return cls._coerce_message_content(response)

    @classmethod
    def _extract_stream_response_content(cls, response: Any) -> str:
        if response is None:
            return ""
        if isinstance(response, str):
            return response
        if isinstance(response, dict):
            return cls._extract_response_content(response)

        response_buffer: list[str] = []
        try:
            iterator = iter(response)
        except TypeError:
            return cls._extract_response_content(response)

        for chunk in iterator:
            if isinstance(chunk, str):
                response_buffer.append(chunk)
                continue
            chunk_choices = getattr(chunk, "choices", None)
            if chunk_choices is None and isinstance(chunk, dict):
                chunk_choices = chunk.get("choices")
            if chunk_choices:
                for choice in chunk_choices:
                    piece = cls._extract_content_from_choice(choice)
                    if piece:
                        response_buffer.append(piece)
                continue
            piece = cls._extract_response_content(chunk)
            if piece:
                response_buffer.append(piece)
        return "".join(response_buffer)
    
    def get_response(
        self,
        user_prompt: str,
        system_prompt: Optional[str] = None,
        temperature: Optional[float] = None,
        max_tokens: Optional[int] = None,
        top_p: Optional[float] = None,
        frequency_penalty: Optional[float] = None,
        presence_penalty: Optional[float] = None,
        allow_thinking: Optional[bool] = None,
        reasoning_effort: Optional[str] = None,
    ) -> Dict[str, Any]:
        """_get_response, with one usage_ledger line per call -- successful,
        served from the response cache, or failed. This is the single door every
        LLM call in the app goes through, so the ledger is complete by
        construction rather than by each caller remembering to log."""
        from .. import usage_ledger

        started = time.time()
        base = {
            "client_agent": self.agent_name,
            "provider": self.model_type,
            "model": (self.config_details or {}).get("chat_model") if not self.use_heuristic else "heuristic",
        }
        try:
            payload = self._get_response(
                user_prompt, system_prompt, temperature, max_tokens, top_p,
                frequency_penalty, presence_penalty, allow_thinking, reasoning_effort,
            )
        except Exception as exc:
            try:
                estimate = self._estimate_text_tokens(system_prompt or "") + self._estimate_text_tokens(user_prompt)
            except Exception:
                estimate = None
            usage_ledger.record_llm_call(
                **base, ok=False, duration_s=round(time.time() - started, 2),
                estimated_prompt_tokens=estimate, error=f"{type(exc).__name__}: {str(exc)[:300]}",
            )
            raise
        try:
            usage_ledger.record_llm_call(
                **base, ok=True, duration_s=round(time.time() - started, 2),
                prompt_tokens=payload.get("prompt_tokens"),
                completion_tokens=payload.get("completion_tokens"),
                total_tokens=payload.get("total_tokens"),
                cached_prompt_tokens=payload.get("cached_prompt_tokens") or payload.get("prompt_cache_hit_tokens"),
                reasoning_tokens=payload.get("reasoning_tokens"),
                model_reported=payload.get("model_reported"),
                estimated_prompt_tokens=payload.get("estimated_prompt_tokens"),
                estimated_output_tokens=payload.get("estimated_output_tokens"),
                token_source=payload.get("token_usage_source"),
                saved_prompt_tokens=payload.get("saved_prompt_tokens"),
                saved_completion_tokens=payload.get("saved_completion_tokens"),
            )
        except Exception:
            pass
        return payload

    def _get_response(
        self,
        user_prompt: str,
        system_prompt: Optional[str] = None,
        temperature: Optional[float] = None,
        max_tokens: Optional[int] = None,
        top_p: Optional[float] = None,
        frequency_penalty: Optional[float] = None,
        presence_penalty: Optional[float] = None,
        allow_thinking: Optional[bool] = None,
        reasoning_effort: Optional[str] = None,
    ) -> Dict[str, Any]:
        """The model's answer to this request -- from response_cache when the
        identical request has been answered before and the cache is on (see
        that module for what "identical" covers and why it is safe), otherwise
        from the provider. A served answer reports zero tokens and
        token_usage_source "response_cache", with what the original call used
        under saved_*_tokens, so a run's cost table shows what it did not spend.
        """
        from . import response_cache

        cache = None if self.use_heuristic else response_cache.settings(self.full_config)
        if cache is None:
            return self._request(
                user_prompt, system_prompt, temperature, max_tokens, top_p,
                frequency_penalty, presence_penalty, allow_thinking, reasoning_effort,
            )
        started = time.time()
        if system_prompt is None:
            system_prompt = ""
        resolved = {
            "temperature": temperature if temperature is not None else self.temperature,
            "max_tokens": max_tokens if max_tokens is not None else self.max_tokens,
            "top_p": top_p if top_p is not None else self.top_p,
            "frequency_penalty": frequency_penalty if frequency_penalty is not None else self.frequency_penalty,
            "presence_penalty": presence_penalty if presence_penalty is not None else self.presence_penalty,
        }
        key = response_cache.request_key(
            provider=self.model_type, model=self.config_details.get("chat_model"),
            system=system_prompt, user=user_prompt, allow_thinking=allow_thinking,
            reasoning_effort=(reasoning_effort if reasoning_effort is not None
                              else self.config_details.get("reasoning_effort")),
            **resolved,
        )
        entry = response_cache.load(cache, key)
        if entry is not None:
            content = str(entry["content"])
            duration = time.time() - started
            payload = {"content": content, "mode": "ai", "duration": duration, **resolved}
            payload.update(self._build_logging_metadata(
                user_prompt=user_prompt, system_prompt=system_prompt, content=content,
                duration=duration, mode="ai", prompt_tokens=0, completion_tokens=0, total_tokens=0,
                **resolved,
            ))
            payload.update(resolved)
            payload["token_usage_source"] = "response_cache"
            payload["saved_prompt_tokens"] = entry.get("prompt_tokens")
            payload["saved_completion_tokens"] = entry.get("completion_tokens")
            return payload
        payload = self._request(
            user_prompt, system_prompt, temperature, max_tokens, top_p,
            frequency_penalty, presence_penalty, allow_thinking, reasoning_effort,
        )
        response_cache.store(cache, key, {
            "content": payload.get("content"),
            "prompt_tokens": payload.get("prompt_tokens"),
            "completion_tokens": payload.get("completion_tokens"),
            "model": self.config_details.get("chat_model"),
            "stored_at": time.time(),
        })
        return payload

    def _request(
        self,
        user_prompt: str,
        system_prompt: Optional[str] = None,
        temperature: Optional[float] = None,
        max_tokens: Optional[int] = None,
        top_p: Optional[float] = None,
        frequency_penalty: Optional[float] = None,
        presence_penalty: Optional[float] = None,
        allow_thinking: Optional[bool] = None,
        reasoning_effort: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Get response from AI model or heuristic.

        Args:
            user_prompt: User prompt text
            system_prompt: System prompt (optional, will load from config if not provided)
            temperature: Temperature for response generation (optional, uses config default)
            max_tokens: Maximum tokens in response (optional, uses config default)
            top_p: Nucleus sampling parameter (optional, uses config default)
            frequency_penalty: Frequency penalty (optional, uses config default)
            presence_penalty: Presence penalty (optional, uses config default)
            reasoning_effort: Per-call override for workbench.reasoning_effort (optional,
                falls back to the provider-level config default — see agents.*.reasoning_effort)

        Returns:
            Dictionary with response data including content, tokens, and duration
        """
        start_time = time.time()

        # Use config defaults if not provided
        temperature = temperature if temperature is not None else self.temperature
        max_tokens = max_tokens if max_tokens is not None else self.max_tokens
        top_p = top_p if top_p is not None else self.top_p
        frequency_penalty = frequency_penalty if frequency_penalty is not None else self.frequency_penalty
        presence_penalty = presence_penalty if presence_penalty is not None else self.presence_penalty
        
        # Use heuristic mode if enabled
        if self.use_heuristic:
            response_content = self._heuristic_response(user_prompt)
            duration = time.time() - start_time
            response = {
                'content': response_content,
                'mode': 'heuristic',
                'duration': duration,
                'temperature': temperature,
                'max_tokens': max_tokens
            }
            response.update(
                self._build_logging_metadata(
                    user_prompt=user_prompt,
                    system_prompt=system_prompt or "",
                    content=response_content,
                    duration=duration,
                    mode='heuristic',
                    temperature=temperature,
                    max_tokens=max_tokens,
                    top_p=top_p,
                    frequency_penalty=frequency_penalty,
                    presence_penalty=presence_penalty,
                )
            )
            response["temperature"] = temperature
            response["max_tokens"] = max_tokens
            return response
        
        # Load system prompt if not provided
        if system_prompt is None:
            system_prompt = ""
        
        # Prepare messages
        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ]

        try:
            response, content, usage = self._send(messages, temperature, max_tokens, top_p, frequency_penalty, presence_penalty,
                                                  allow_thinking, reasoning_effort)

            duration = time.time() - start_time
            prompt_tokens = getattr(usage, 'prompt_tokens', None) if usage is not None else None
            completion_tokens = getattr(usage, 'completion_tokens', None) if usage is not None else None
            total_tokens = getattr(usage, 'total_tokens', None) if usage is not None else None
            cache_usage = self._read_cache_usage(usage)

            response_payload = {
                'content': content,
                'mode': 'ai',
                'duration': duration,
                'temperature': temperature,
                'max_tokens': max_tokens,
                'top_p': top_p,
                'frequency_penalty': frequency_penalty,
                'presence_penalty': presence_penalty,
            }
            response_payload.update(
                self._build_logging_metadata(
                    user_prompt=user_prompt,
                    system_prompt=system_prompt,
                    content=content,
                    duration=duration,
                    mode='ai',
                    temperature=temperature,
                    max_tokens=max_tokens,
                    top_p=top_p,
                    frequency_penalty=frequency_penalty,
                    presence_penalty=presence_penalty,
                    prompt_tokens=prompt_tokens,
                    completion_tokens=completion_tokens,
                    total_tokens=total_tokens,
                    **cache_usage,
                )
            )
            response_payload["reasoning_tokens"] = self._read_reasoning_tokens(usage)
            # the model id the provider says answered (a gateway alias can resolve to a dated version); None when it does not say
            reported_model = getattr(response, 'model', None)
            response_payload["model_reported"] = str(reported_model) if isinstance(reported_model, str) and reported_model else None
            response_payload["temperature"] = temperature
            response_payload["max_tokens"] = max_tokens
            response_payload["top_p"] = top_p
            response_payload["frequency_penalty"] = frequency_penalty
            response_payload["presence_penalty"] = presence_penalty
            return response_payload
            
        except Exception as e:
            # Say how big the input WAS, not only that it was too big. A failed
            # call writes no usage record, so the per-stage token table is built
            # entirely from calls that SUCCEEDED -- and the one prompt worth
            # measuring is always the one that failed. A real run came back
            # "Range of input length should be [1, 32768]" while every prompt
            # the table could see topped out at 10,425, which reads as if the
            # limit were being hit by nothing at all. The estimate is computed
            # from the prompt text, so it is available whether or not the
            # provider ever answered.
            self.logger.error(
                "Error getting response: %s | estimated prompt tokens: %s "
                "(system %s + user %s), max_tokens: %s",
                e,
                self._estimate_text_tokens(system_prompt) + self._estimate_text_tokens(user_prompt),
                self._estimate_text_tokens(system_prompt),
                self._estimate_text_tokens(user_prompt),
                max_tokens,
            )
            raise

    def _send(self, messages, temperature, max_tokens, top_p, frequency_penalty, presence_penalty, allow_thinking, reasoning_effort,
              tools=None, tool_choice=None):
        """One request to the provider: (response, content, usage). The parameters each gateway accepts, the workbench retry that drops a
        parameter the gateway names, and the thinking switch are all here, for the one-prompt door (`_request`) and the conversation door
        (`chat`) alike. `tools` is the OpenAI function-tool list; a reply that calls tools is read whole, never as a stream."""
        from .. import offline as _offline
        _offline.note_attempt(f"{self.model_type}:{self.model}")        # counted, and refused when the product is offline
        effective_reasoning_effort = (
            reasoning_effort if reasoning_effort is not None else self.config_details.get('reasoning_effort')
        )
        response_method = self.client.chat.completions.create

        # Common parameters
        params = {
            'model': self.model,
            'messages': messages,
            'temperature': temperature
        }

        # Add optional parameters if provided
        if max_tokens:
            params['max_tokens'] = max_tokens
        if top_p is not None:
            params['top_p'] = top_p
        if frequency_penalty is not None:
            params['frequency_penalty'] = frequency_penalty
        if presence_penalty is not None:
            params['presence_penalty'] = presence_penalty
        if tools:
            params['tools'] = tools
            if tool_choice is not None:
                params['tool_choice'] = tool_choice
        identity = self._identity_body()
        if identity:
            params['extra_body'] = dict(identity)

        if self.model_type == 'openai':
            response = response_method(**params)
            content = self._extract_response_content(response)
            usage = getattr(response, 'usage', None)

        elif self.model_type == 'workbench':
            # The gateway's reference snippet sends the auth/billing headers BOTH as
            # default_headers (set once on the client) and as extra_headers
            # on every call — keep both, since some gateway configurations
            # only honour per-call headers.
            wb_params = dict(params)
            wb_params['extra_headers'] = dict(getattr(self, '_workbench_headers', {}) or {})

            # Model capability flags — config-driven so a new deployment's
            # quirks (confirmed against the real gateway, not guessed) can
            # be tuned in config.yml without a code change. Defaults match
            # the GPT-5-class reasoning models currently behind this
            # gateway, which reject temperature, top_p, frequency_penalty,
            # and presence_penalty outright (reasoning models don't expose
            # traditional sampling controls) and rename max_tokens.
            if not bool(self.config_details.get('supports_temperature', False)):
                wb_params.pop('temperature', None)
            if not bool(self.config_details.get('supports_sampling_params', False)):
                for _p in ('top_p', 'frequency_penalty', 'presence_penalty'):
                    wb_params.pop(_p, None)
            if bool(self.config_details.get('use_max_completion_tokens', True)) and 'max_tokens' in wb_params:
                wb_params['max_completion_tokens'] = wb_params.pop('max_tokens')
            if effective_reasoning_effort:
                wb_params['reasoning_effort'] = effective_reasoning_effort

            # Reasoning models spend max_completion_tokens on HIDDEN
            # reasoning tokens before the visible answer — the per-agent
            # max_tokens values in config.yml (1200-1400) are sized for
            # local Qwen3, which has no hidden-token cost for structured
            # stages (allow_thinking=false skips <think> entirely). For
            # workbench, a complex multi-component account (e.g.
            # Investment properties, Operating costs) can exhaust that
            # budget on reasoning alone with reasoning_effort=high,
            # leaving nothing for the answer — a real 200/no-exception
            # response with EMPTY content (confirmed via a private reference workbook:
            # 2/20 accounts came back blank). min_max_tokens is a floor,
            # not a replacement — it only raises the budget when the
            # agent's own setting is smaller.
            min_max_tokens = self.config_details.get('min_max_tokens')
            if min_max_tokens:
                current_budget = wb_params.get('max_completion_tokens', wb_params.get('max_tokens', 0)) or 0
                if current_budget < int(min_max_tokens):
                    budget_key = 'max_completion_tokens' if 'max_completion_tokens' in wb_params else 'max_tokens'
                    wb_params[budget_key] = int(min_max_tokens)

            _MAX_TOKENS_ALIASES = ('max_tokens', 'max_completion_tokens')

            def _drop_rejected_param(exc: Exception) -> bool:
                """Read the 'param' the gateway's 400 named and adjust
                wb_params generically — no hardcoded keyword list, so a
                param we haven't seen yet (the config flags above only
                cover known ones) still self-heals. Returns True if
                wb_params changed (worth retrying)."""
                param = _extract_rejected_param(exc)
                if not param:
                    return False
                if param in _MAX_TOKENS_ALIASES:
                    other = 'max_completion_tokens' if param == 'max_tokens' else 'max_tokens'
                    if param in wb_params:
                        wb_params[other] = wb_params.pop(param)
                        return True
                    return False
                if param in wb_params:
                    wb_params.pop(param, None)
                    return True
                return False

            try:
                response = response_method(**wb_params)
            except TypeError:
                # SDK-level rejection of a kwarg (older openai-python that
                # doesn't know reasoning_effort at all) — drop and retry.
                wb_params.pop('reasoning_effort', None)
                response = response_method(**wb_params)
            except Exception as first_exc:
                # Gateway-level rejection (400) — retry a few times in case
                # dropping one param surfaces another unsupported one right
                # after (seen in practice: temperature, then top_p, then
                # frequency_penalty, one at a time). Uses an explicit
                # sentinel-based loop (not for/else + bare raise) so the
                # re-raised exception is always the exact object we mean.
                last_exc = first_exc
                response = None
                for _ in range(4):
                    if not _drop_rejected_param(last_exc):
                        raise last_exc
                    try:
                        response = response_method(**wb_params)
                        break
                    except Exception as retry_exc:
                        last_exc = retry_exc
                if response is None:
                    raise last_exc
            content = self._extract_response_content(response)
            usage = getattr(response, 'usage', None)

        elif self.model_type == 'local':
            params['stream'] = not tools                  # a reply that calls tools is read whole
            # Qwen3: turn OFF thinking for structured/JSON stages (Auditor,
            # Validator) — it adds latency and pollutes output with no quality
            # gain. vLLM/SGLang honour chat_template_kwargs.enable_thinking.
            # If a different server rejects the field, retry without it
            # (strip_thinking still cleans any inline <think> as a fallback).
            if allow_thinking is False:
                local_params = dict(params)
                local_params['extra_body'] = {**identity, 'chat_template_kwargs': {'enable_thinking': False}}
                try:
                    response = response_method(**local_params)
                except TypeError:
                    response = response_method(**params)
                except Exception as exc:
                    if 'extra_body' in str(exc) or 'enable_thinking' in str(exc) or 'chat_template' in str(exc):
                        response = response_method(**params)
                    else:
                        raise
            else:
                response = response_method(**params)

            content = (self._extract_stream_response_content(response) if params['stream']
                       else self._extract_response_content(response))
            usage = getattr(response, 'usage', None)

        elif self.model_type in ('deepseek', 'dashscope'):
            ds_params = dict(params)
            thinking_body = self._thinking_extra_body(allow_thinking, reasoning_effort)
            if thinking_body:
                # Only a provider block that DECLARES its thinking parameter (thinking_extra_body in config.yml) gets one; this
                # branch sent none before, and whether a given gateway honours it is unverified until a probe says so.
                ds_params['extra_body'] = {**identity, **thinking_body}
            response = response_method(**ds_params)
            content = self._extract_response_content(response)
            usage = getattr(response, 'usage', None)
        else:
            raise ValueError(f"Invalid model type: {self.model_type}")
        return response, content, usage

    @staticmethod
    def _extract_tool_calls(response: Any) -> List[Dict[str, str]]:
        """The tool calls of the reply as the provider wrote them: id, name and the arguments as text (the caller parses, so that a call whose
        arguments are not JSON is a recorded format error and not an exception here)."""
        def get(obj, key):
            return obj.get(key) if isinstance(obj, dict) else getattr(obj, key, None)
        choices = get(response, "choices") or []
        if not choices:
            return []
        message = get(choices[0], "message")
        out: List[Dict[str, str]] = []
        for call in (get(message, "tool_calls") or []) if message is not None else []:
            fn = get(call, "function")
            args = get(fn, "arguments") if fn is not None else ""
            out.append({"id": str(get(call, "id") or ""), "name": str((get(fn, "name") if fn is not None else "") or ""),
                        "arguments": args if isinstance(args, str) else json.dumps(args if args is not None else {}, ensure_ascii=False)})
        return out

    def chat(self, messages: List[Dict[str, Any]], tools: Optional[List[Dict[str, Any]]] = None, tool_choice: Optional[Any] = None,
             temperature: Optional[float] = None, max_tokens: Optional[int] = None, top_p: Optional[float] = None,
             allow_thinking: Optional[bool] = None, reasoning_effort: Optional[str] = None) -> Dict[str, Any]:
        """The conversation door (FDD Agent 2.0). Ordered messages in (system, user, assistant with its tool calls, tool results by call id),
        the assistant's one message out: {"content", "tool_calls": [{"id", "name", "arguments"}], "reasoning_content", "finish_reason"} with the
        same token fields get_response reports. One usage_ledger line per call, served from the response cache when the identical request has
        been answered and the cache is on. Nothing here decides what the model may do: that is the tool registry's business."""
        from .. import usage_ledger
        from . import response_cache

        started = time.time()
        temperature = self.temperature if temperature is None else temperature
        max_tokens = self.max_tokens if max_tokens is None else max_tokens
        top_p = self.top_p if top_p is None else top_p
        base = {"client_agent": self.agent_name, "provider": self.model_type, "model": (self.config_details or {}).get("chat_model")}
        wire = json.dumps(messages, ensure_ascii=False, sort_keys=True, default=str)
        tool_wire = json.dumps(tools or [], ensure_ascii=False, sort_keys=True, default=str)
        estimate = self._estimate_text_tokens(wire) + self._estimate_text_tokens(tool_wire)
        effort = reasoning_effort if reasoning_effort is not None else (self.config_details or {}).get("reasoning_effort")
        cache = response_cache.settings(self.full_config)
        key = None
        if cache is not None:
            key = response_cache.request_key(provider=self.model_type, model=(self.config_details or {}).get("chat_model"), door="chat",
                                             messages=wire, tools=tool_wire, tool_choice=tool_choice, allow_thinking=allow_thinking,
                                             reasoning_effort=effort, temperature=temperature, max_tokens=max_tokens, top_p=top_p)
            entry = response_cache.load(cache, key)
            if entry is not None:
                payload = {"content": str(entry.get("content") or ""), "tool_calls": list(entry.get("tool_calls") or []),
                           "reasoning_content": "", "finish_reason": entry.get("finish_reason"), "prompt_tokens": 0, "completion_tokens": 0,
                           "total_tokens": 0, "token_usage_source": "response_cache", "saved_prompt_tokens": entry.get("prompt_tokens"),
                           "saved_completion_tokens": entry.get("completion_tokens"), "estimated_prompt_tokens": estimate,
                           "model_reported": entry.get("model_reported"), "duration": time.time() - started}
                try:
                    usage_ledger.record_llm_call(**base, ok=True, duration_s=round(time.time() - started, 2), prompt_tokens=0, completion_tokens=0,
                                                 total_tokens=0, estimated_prompt_tokens=estimate, token_source="response_cache",
                                                 saved_prompt_tokens=entry.get("prompt_tokens"), saved_completion_tokens=entry.get("completion_tokens"))
                except Exception:
                    pass
                return payload
        try:
            response, content, usage = self._send(list(messages), temperature, max_tokens, top_p, None, None, allow_thinking, reasoning_effort,
                                                  tools=tools or None, tool_choice=tool_choice)
        except Exception as exc:
            try:
                usage_ledger.record_llm_call(**base, ok=False, duration_s=round(time.time() - started, 2), estimated_prompt_tokens=estimate,
                                             error=f"{type(exc).__name__}: {str(exc)[:300]}")
            except Exception:
                pass
            raise
        calls = self._extract_tool_calls(response)
        choices = getattr(response, "choices", None) or (response.get("choices") if isinstance(response, dict) else None) or []
        first = choices[0] if choices else None
        message = (first.get("message") if isinstance(first, dict) else getattr(first, "message", None)) if first is not None else None
        reasoning = (message.get("reasoning_content") if isinstance(message, dict) else getattr(message, "reasoning_content", None)) if message is not None else None
        finish = (first.get("finish_reason") if isinstance(first, dict) else getattr(first, "finish_reason", None)) if first is not None else None
        reported = getattr(response, "model", None)
        cache_usage = self._read_cache_usage(usage)
        payload = {
            "content": content or "", "tool_calls": calls, "reasoning_content": str(reasoning or ""), "finish_reason": finish,
            "prompt_tokens": getattr(usage, "prompt_tokens", None) if usage is not None else None,
            "completion_tokens": getattr(usage, "completion_tokens", None) if usage is not None else None,
            "total_tokens": getattr(usage, "total_tokens", None) if usage is not None else None,
            "cached_prompt_tokens": cache_usage.get("cached_prompt_tokens") or cache_usage.get("prompt_cache_hit_tokens"),
            "reasoning_tokens": self._read_reasoning_tokens(usage),
            "model_reported": str(reported) if isinstance(reported, str) and reported else None,
            "estimated_prompt_tokens": estimate, "token_usage_source": "provider" if usage is not None else "estimate",
            "duration": time.time() - started,
        }
        try:
            usage_ledger.record_llm_call(**base, ok=True, duration_s=round(time.time() - started, 2), prompt_tokens=payload["prompt_tokens"],
                                         completion_tokens=payload["completion_tokens"], total_tokens=payload["total_tokens"],
                                         cached_prompt_tokens=payload["cached_prompt_tokens"], reasoning_tokens=payload["reasoning_tokens"],
                                         model_reported=payload["model_reported"], estimated_prompt_tokens=estimate,
                                         token_source=payload["token_usage_source"], tool_calls=len(calls))
        except Exception:
            pass
        if cache is not None and key is not None:
            response_cache.store(cache, key, {"content": payload["content"], "tool_calls": calls, "finish_reason": finish,
                                              "prompt_tokens": payload["prompt_tokens"], "completion_tokens": payload["completion_tokens"],
                                              "model_reported": payload["model_reported"], "stored_at": time.time()})
        return payload

    def _heuristic_response(self, user_prompt: str) -> str:
        """
        Generate heuristic response without AI (rule-based).
        
        Args:
            user_prompt: User prompt text
            
        Returns:
            Heuristic response string
        """
        # Simple heuristic logic - can be expanded based on requirements
        return f"[Heuristic mode] Processed prompt with {len(user_prompt)} characters."
# --- end ai/client.py ---
