"""
Pluggable Optional AI Adapter (Gemini / OpenAI-compatible / Local Ollama / Disabled).
Zero external SDK dependency (uses Python stdlib urllib.request).
Deterministic math & KS checks NEVER depend on AI; AI is strictly an optional assistant
for unstructured text polishing, CAD-to-Excel mapping proposals, and PDF rule draft extraction.
"""
import json
import os
import re
import time
import urllib.error
import urllib.request
from typing import Any, Dict, List, Optional, Tuple

DEFAULT_SETTINGS_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    ".qto_cache",
    "ai_settings.json",
)

PROVIDER_DEFAULT_MODELS: Dict[str, str] = {
    "gemini": "gemini-2.5-flash",
    "openai": "gpt-4o-mini",
    "ollama": "qwen2.5:7b",
}

TRANSIENT_HTTP_CODES = {429, 500, 502, 503, 504}

# In-memory cache of live fetched models per (provider, key_tail, base_url): (timestamp, models_list)
_LIVE_MODELS_CACHE: Dict[Tuple[str, str, str], Tuple[float, List[Dict[str, str]]]] = {}
_LIVE_MODELS_TTL_SEC = 600.0


_GEMINI_STANDARD_RE = re.compile(
    r"^gemini-(?:\d+(?:\.\d+)?-(?:flash-lite|flash|pro)(?:-(?:preview|latest)(?:-\d{2}-\d{2,4})?)?|(?:flash-lite|flash|pro)-latest)$",
    re.IGNORECASE,
)


def _score_gemini_model(mid: str) -> Tuple[int, int, float, int, str]:
    """
    Rank Gemini models cleanly:
    1) Standard official text models first (stable GA strictly above preview/latest)
    2) Newest major.minor version first
    3) flash > flash-lite > pro
    """
    low = mid.lower()
    m_ver = re.search(r"gemini-(\d+(?:\.\d+)?)", low)
    ver = float(m_ver.group(1)) if m_ver else 0.0
    is_standard = 1 if _GEMINI_STANDARD_RE.match(low) else 0
    is_stable = 0 if any(k in low for k in ("exp", "preview", "alpha", "beta", "latest")) else 1
    if "flash-lite" in low:
        tier = 2
    elif "flash" in low:
        tier = 3
    elif "pro" in low:
        tier = 1
    else:
        tier = 0
    return (is_standard, is_stable, ver, tier, low)


def _score_openai_model(mid: str) -> Tuple[int, float, int, str]:
    low = mid.lower()
    m_ver = re.search(r"gpt-(\d+(?:\.\d+)?)", low)
    if m_ver:
        ver = float(m_ver.group(1))
        tier = 3 if "mini" in low else 2
        return (2, ver, tier, low)
    m_o = re.search(r"\bo(\d+)", low)
    if m_o:
        return (1, float(m_o.group(1)), 2 if "mini" in low else 1, low)
    return (0, 0.0, 0, low)

DEFAULT_SETTINGS: Dict[str, Any] = {
    "provider": "disabled",  # "disabled" | "gemini" | "openai" | "ollama"
    "api_key": "",
    "model": "",             # Blank = automatically uses PROVIDER_DEFAULT_MODELS[provider]
    "base_url": "",          # Optional: e.g. http://127.0.0.1:11434 for ollama or proxy endpoint
}


def resolve_model(provider: str, model: str = "") -> str:
    """
    Resolve effective model name. Leaving model blank NEVER breaks execution:
    it automatically falls back to the recommended default model for the chosen provider.
    """
    prov = (provider or "disabled").strip().lower()
    m = (model or "").strip()
    if not m:
        return PROVIDER_DEFAULT_MODELS.get(prov, "")
    # Guard against stale model name left over after switching providers
    if prov == "openai" and m.lower().startswith("gemini"):
        return PROVIDER_DEFAULT_MODELS["openai"]
    if prov == "gemini" and (m.lower().startswith("gpt-") or ":" in m):
        return PROVIDER_DEFAULT_MODELS["gemini"]
    if prov == "ollama" and (m.lower().startswith("gemini") or m.lower().startswith("gpt-")):
        return PROVIDER_DEFAULT_MODELS["ollama"]
    return m


def load_ai_settings(path: str = DEFAULT_SETTINGS_PATH) -> Dict[str, Any]:
    cfg = dict(DEFAULT_SETTINGS)
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            if isinstance(data, dict):
                cfg.update(data)
        except Exception:
            pass
    # Allow environment variable overrides for team server deployments
    if os.environ.get("QTO_AI_PROVIDER"):
        cfg["provider"] = os.environ["QTO_AI_PROVIDER"].strip().lower()
    if os.environ.get("QTO_AI_API_KEY"):
        cfg["api_key"] = os.environ["QTO_AI_API_KEY"].strip()
    elif os.environ.get("GEMINI_API_KEY") and cfg["provider"] == "gemini" and not cfg["api_key"]:
        cfg["api_key"] = os.environ["GEMINI_API_KEY"].strip()
    elif os.environ.get("OPENAI_API_KEY") and cfg["provider"] == "openai" and not cfg["api_key"]:
        cfg["api_key"] = os.environ["OPENAI_API_KEY"].strip()
    if os.environ.get("QTO_AI_MODEL"):
        cfg["model"] = os.environ["QTO_AI_MODEL"].strip()
    if os.environ.get("QTO_AI_BASE_URL"):
        cfg["base_url"] = os.environ["QTO_AI_BASE_URL"].strip()
    return cfg


def save_ai_settings(settings: Dict[str, Any], path: str = DEFAULT_SETTINGS_PATH) -> Dict[str, Any]:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    # Load ONLY persisted file settings (NEVER persist server os.environ secrets to plaintext disk!)
    merged: Dict[str, Any] = {
        "provider": "disabled",
        "api_key": "",
        "model": "",
        "base_url": "",
    }
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            if isinstance(data, dict):
                merged.update(data)
        except Exception:
            pass
    for k in ("provider", "api_key", "model", "base_url"):
        if k in settings:
            val_raw = settings[k]
            val_str = "" if val_raw is None else str(val_raw).strip()
            # Never erase existing API key if UI sends masked placeholder
            if k == "api_key" and val_str.startswith("****"):
                continue
            merged[k] = val_str
    prov = (merged.get("provider") or "disabled").lower()
    if prov != "disabled":
        # Preserve blank model = "자동 최신 모델 선택"; only guard stale cross-provider model names
        cur_m = (merged.get("model") or "").strip()
        if cur_m:
            merged["model"] = resolve_model(prov, cur_m)
    with open(path, "w", encoding="utf-8") as fp:
        json.dump(merged, fp, ensure_ascii=False, indent=2)
    return load_ai_settings(path)


def mask_ai_settings(settings: Dict[str, Any]) -> Dict[str, Any]:
    out = dict(settings)
    key = out.get("api_key", "")
    if key and len(key) > 6:
        out["api_key"] = "****" + key[-4:]
    elif key:
        out["api_key"] = "****"
    out["configured"] = is_ai_ready(settings)
    out["effective_model"] = resolve_model(out.get("provider", "disabled"), out.get("model", ""))
    out["default_models"] = dict(PROVIDER_DEFAULT_MODELS)
    return out


def is_ai_ready(settings: Optional[Dict[str, Any]] = None) -> bool:
    s = settings or load_ai_settings()
    prov = (s.get("provider") or "disabled").lower()
    if prov == "disabled":
        return False
    if prov == "ollama":
        return True
    return bool(s.get("api_key"))


class AIClient:
    """Thin multi-provider LLM client with strict timeout and graceful fallback."""

    def __init__(self, settings: Optional[Dict[str, Any]] = None):
        self.settings = settings or load_ai_settings()
        self.last_used_model: str = ""
        self.fallback_from: str = ""

    def list_available_models(self, timeout: int = 12, force_refresh: bool = False) -> List[Dict[str, str]]:
        """
        Query provider's live /models endpoint to fetch currently usable models for this API key.
        Returns sorted list of {'id': str, 'label': str} with newest recommended models first.
        """
        prov = (self.settings.get("provider") or "disabled").lower()
        api_key = (self.settings.get("api_key") or "").strip()
        base_url = (self.settings.get("base_url") or "").strip().rstrip("/")
        if prov == "disabled":
            return []

        cache_key = (prov, api_key[-8:] if api_key else "", base_url)
        now = time.time()
        if not force_refresh and cache_key in _LIVE_MODELS_CACHE:
            ts, cached = _LIVE_MODELS_CACHE[cache_key]
            if now - ts < _LIVE_MODELS_TTL_SEC and cached:
                return list(cached)

        out: List[Dict[str, str]] = []
        try:
            if prov == "gemini":
                if not api_key:
                    return []
                url = (
                    f"{base_url or 'https://generativelanguage.googleapis.com'}"
                    f"/v1beta/models?pageSize=100"
                )
                req = urllib.request.Request(url, headers={"x-goog-api-key": api_key}, method="GET")
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                skip_kw = (
                    "embedding", "aqa", "imagen", "image", "veo", "tts", "audio", "live",
                    "robotics", "computer-use", "vision", "learnlm", "deep-research",
                    "customtools", "thinking", "tuning", "-001", "-002", "-exp",
                )
                raw_items = []
                for m in data.get("models", []):
                    methods = m.get("supportedGenerationMethods") or []
                    if "generateContent" not in methods:
                        continue
                    mid = str(m.get("name", "")).replace("models/", "").strip()
                    low = mid.lower()
                    if not mid or not low.startswith("gemini-"):
                        continue
                    if any(sk in low for sk in skip_kw):
                        continue
                    # Keep ONLY official Gemini text-generation models (filters out internal/codename models)
                    if not _GEMINI_STANDARD_RE.match(low):
                        continue
                    disp = str(m.get("displayName") or mid).strip()
                    raw_items.append((mid, disp))
                raw_items.sort(key=lambda x: _score_gemini_model(x[0]), reverse=True)
                seen = set()
                for mid, disp in raw_items:
                    if mid in seen:
                        continue
                    seen.add(mid)
                    tag = " [미리보기]" if "preview" in mid.lower() else ""
                    lbl = f"{disp} ({mid}){tag}" if disp.lower() != mid.lower() else f"{mid}{tag}"
                    out.append({"id": mid, "label": lbl})

            elif prov == "openai":
                if not api_key and not base_url:
                    return []
                url = f"{base_url or 'https://api.openai.com/v1'}/models"
                headers = {}
                if api_key:
                    headers["Authorization"] = f"Bearer {api_key}"
                req = urllib.request.Request(url, headers=headers, method="GET")
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                skip_kw = (
                    "audio", "realtime", "transcribe", "tts", "whisper", "dall-e",
                    "embedding", "moderation", "search", "image", "instruct", "babbage", "davinci",
                )
                raw_ids = []
                for m in data.get("data", []):
                    mid = str(m.get("id", "")).strip()
                    low = mid.lower()
                    if not mid or any(sk in low for sk in skip_kw):
                        continue
                    if low.startswith(("gpt-", "o1", "o3", "o4", "chatgpt-")) or base_url:
                        raw_ids.append(mid)
                raw_ids.sort(key=_score_openai_model, reverse=True)
                for mid in raw_ids[:20]:
                    out.append({"id": mid, "label": mid})

            elif prov == "ollama":
                url = f"{base_url or 'http://127.0.0.1:11434'}/api/tags"
                req = urllib.request.Request(url, method="GET")
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                for m in data.get("models", []):
                    mid = str(m.get("name", "")).strip()
                    if mid:
                        out.append({"id": mid, "label": mid})
        except Exception:
            return []

        if out:
            _LIVE_MODELS_CACHE[cache_key] = (now, list(out))
        return out[:20]

    def _call_once(self, prov: str, model: str, api_key: str, base_url: str, system_prompt: str, user_prompt: str, timeout: int) -> str:
        if prov == "gemini":
            if not api_key:
                raise RuntimeError("Google Gemini API Key가 비어 있습니다. 설정에서 API Key를 입력해 주세요.")
            url = (
                f"{base_url or 'https://generativelanguage.googleapis.com'}"
                f"/v1beta/models/{model}:generateContent"
            )
            payload = {
                "system_instruction": {"parts": [{"text": system_prompt}]},
                "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
                # Gemini 2.5/3.x counts internal thinking tokens inside maxOutputTokens;
                # 16384 ensures thinking + full 4-section Korean report is NEVER cut off mid-sentence!
                "generationConfig": {"temperature": 0.2, "maxOutputTokens": 16384},
            }
            req = urllib.request.Request(
                url,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            cands = data.get("candidates") or []
            if not cands:
                raise RuntimeError("Gemini 응답이 비어 있습니다.")
            content_obj = cands[0].get("content") or {}
            parts = content_obj.get("parts") or []
            out_txt = "".join(p.get("text", "") for p in parts if isinstance(p, dict) and not p.get("thought")).strip()
            if not out_txt:
                fin = cands[0].get("finishReason") or "EMPTY"
                raise RuntimeError(f"Gemini 응답 텍스트가 비어 있습니다 (사유: {fin}).")
            return out_txt

        if prov == "openai":
            if not api_key and not base_url:
                raise RuntimeError("OpenAI API Key가 비어 있습니다. 설정에서 API Key를 입력해 주세요.")
            url = f"{base_url or 'https://api.openai.com/v1'}/chat/completions"
            low_m = (model or "").lower()
            is_reasoning = low_m.startswith(("o1", "o3", "o4", "gpt-5"))
            payload = {
                "model": model,
                "messages": [
                    {"role": "developer" if is_reasoning else "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
            }
            if not is_reasoning:
                payload["temperature"] = 0.2
            headers = {"Content-Type": "application/json"}
            if api_key:
                headers["Authorization"] = f"Bearer {api_key}"
            req = urllib.request.Request(
                url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST"
            )
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            choices = data.get("choices") or []
            if not choices or not isinstance(choices[0], dict):
                raise RuntimeError("OpenAI 응답이 비어 있습니다.")
            msg_obj = choices[0].get("message") or {}
            content_str = msg_obj.get("content")
            if not isinstance(content_str, str) or not content_str.strip():
                refusal = msg_obj.get("refusal") or ""
                raise RuntimeError(f"OpenAI 응답 텍스트가 비어 있습니다.{(' (' + str(refusal)[:80] + ')') if refusal else ''}")
            return content_str.strip()

        if prov == "ollama":
            url = f"{base_url or 'http://127.0.0.1:11434'}/api/generate"
            payload = {
                "model": model,
                "prompt": f"{system_prompt}\n\n{user_prompt}",
                "stream": False,
            }
            req = urllib.request.Request(
                url,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            return str(data.get("response", "")).strip()

        raise RuntimeError(f"지원하지 않는 AI 제공자입니다: {prov}")

    def generate_text(
        self,
        system_prompt: str,
        user_prompt: str,
        timeout: int = 35,
        allow_fallback: bool = True,
    ) -> str:
        prov = (self.settings.get("provider") or "disabled").lower()
        if prov == "disabled":
            raise RuntimeError(
                "현재 AI 보조가 꺼져 있습니다. (AI 없이도 수량 검토는 100% 작동합니다. AI 심층 진단·문구 다듬기를 쓰려면 상단 [⚙️ 설정]에서 AI를 켜주세요.)"
            )

        self.last_used_model = ""
        self.fallback_from = ""
        configured_model = (self.settings.get("model") or "").strip()
        api_key = (self.settings.get("api_key") or "").strip()
        base_url = (self.settings.get("base_url") or "").strip().rstrip("/")

        # Resolve primary model: if blank ("자동 최신 선택"), fetch live newest stable model first!
        live_models_fetched: Optional[List[Dict[str, str]]] = None
        if not configured_model:
            live_models_fetched = self.list_available_models(timeout=10)
            primary_model = live_models_fetched[0]["id"] if live_models_fetched else resolve_model(prov, "")
        else:
            primary_model = resolve_model(prov, configured_model)

        models_to_try: List[str] = [primary_model]
        tried_live_discovery = live_models_fetched is not None
        if allow_fallback and live_models_fetched:
            for item in live_models_fetched:
                if item["id"] not in models_to_try and len(models_to_try) < 4:
                    models_to_try.append(item["id"])

        primary_http_err: Optional[urllib.error.HTTPError] = None
        primary_timed_out = False
        last_http_err: Optional[urllib.error.HTTPError] = None
        idx = 0

        while idx < len(models_to_try):
            cur_model = models_to_try[idx]
            max_tries = 2 if idx == 0 else 1
            for attempt in range(max_tries):
                try:
                    res_text = self._call_once(prov, cur_model, api_key, base_url, system_prompt, user_prompt, timeout)
                    self.last_used_model = cur_model
                    if cur_model != primary_model:
                        self.fallback_from = primary_model
                    return res_text
                except urllib.error.HTTPError as he:
                    if idx == 0 and primary_http_err is None:
                        primary_http_err = he
                    last_http_err = he
                    if he.code in (401, 403):
                        raise RuntimeError("API Key가 올바르지 않거나 권한이 없습니다. 키를 다시 확인해 주세요.") from he
                    if he.code in TRANSIENT_HTTP_CODES or he.code == 404:
                        if he.code in TRANSIENT_HTTP_CODES and attempt + 1 < max_tries:
                            time.sleep(1.5 * (attempt + 1))
                            continue
                        if not allow_fallback:
                            break
                        # Dynamically fetch live usable models when primary hits 404 (deprecated) or 503 (overloaded)
                        if not tried_live_discovery:
                            tried_live_discovery = True
                            live_list = self.list_available_models(timeout=10, force_refresh=True)
                            for item in live_list:
                                if item["id"] not in models_to_try and len(models_to_try) < 4:
                                    models_to_try.append(item["id"])
                        break
                    raise RuntimeError(f"AI 서버 응답 오류 (HTTP {he.code})") from he
                except urllib.error.URLError as ue:
                    # urllib wraps TCP/SSL connect timeouts inside URLError(reason=TimeoutError)
                    if isinstance(getattr(ue, "reason", None), TimeoutError) or "timed out" in str(ue.reason).lower():
                        if idx == 0:
                            primary_timed_out = True
                        if attempt + 1 < max_tries:
                            time.sleep(1.0)
                            continue
                        if allow_fallback and not tried_live_discovery:
                            tried_live_discovery = True
                            live_list = self.list_available_models(timeout=10, force_refresh=True)
                            for item in live_list:
                                if item["id"] not in models_to_try and len(models_to_try) < 4:
                                    models_to_try.append(item["id"])
                        if allow_fallback and idx + 1 < len(models_to_try):
                            break
                        raise RuntimeError("AI 서버 응답 시간이 초과되었습니다. 잠시 후 다시 시도해 주세요.") from ue
                    if prov == "ollama":
                        raise RuntimeError("로컬 Ollama 서버에 연결할 수 없습니다. Ollama가 실행 중인지 확인해 주세요.") from ue
                    raise RuntimeError("네트워크 연결을 확인해 주세요 (사내 방화벽 또는 오프라인 상태일 수 있습니다).") from ue
                except TimeoutError as te:
                    if idx == 0:
                        primary_timed_out = True
                    if attempt + 1 < max_tries:
                        time.sleep(1.0)
                        continue
                    if allow_fallback and not tried_live_discovery:
                        tried_live_discovery = True
                        live_list = self.list_available_models(timeout=10, force_refresh=True)
                        for item in live_list:
                            if item["id"] not in models_to_try and len(models_to_try) < 4:
                                models_to_try.append(item["id"])
                    if allow_fallback and idx + 1 < len(models_to_try):
                        break
                    raise RuntimeError("AI 서버 응답 시간이 초과되었습니다. 잠시 후 다시 시도해 주세요.") from te
            idx += 1

        # Always report the error accurately for primary_model without misattributing a fallback's 404
        if primary_timed_out and primary_http_err is None:
            raise RuntimeError(f"선택한 모델({primary_model})의 응답 시간이 초과되었습니다. 잠시 후 다시 시도해 주세요.")
        err_to_report = primary_http_err or last_http_err
        if err_to_report is not None:
            code = err_to_report.code
            if code in (502, 503, 504):
                raise RuntimeError(
                    f"AI 서버가 일시적으로 혼잡합니다 (모델: {primary_model}, HTTP {code}). 연결과 API Key는 정상이며, 10~30초 후 다시 눌러 주세요."
                ) from err_to_report
            if code == 429:
                raise RuntimeError(
                    f"선택한 모델({primary_model})의 API 호출 한도/할당량을 초과했습니다 (HTTP 429). 잠시 후 다시 시도하거나 다른 모델을 선택해 주세요."
                ) from err_to_report
            if code == 404:
                raise RuntimeError(
                    f"선택한 모델({primary_model})을 현재 API 키에서 사용할 수 없습니다 (HTTP 404). '✨ 자동 추천' 또는 드롭다운의 안정 모델을 선택해 주세요."
                ) from err_to_report
            raise RuntimeError(f"AI 서버 응답 오류 (모델: {primary_model}, HTTP {code})") from err_to_report
        raise RuntimeError("AI 응답을 받지 못했습니다. 잠시 후 다시 시도해 주세요.")

    def test_connection(self, timeout: int = 15) -> Dict[str, Any]:
        prov = (self.settings.get("provider") or "disabled").lower()
        if prov == "disabled":
            return {
                "ok": True,
                "provider": "disabled",
                "model": "",
                "message": "AI 사용 안 함 모드입니다. 별도 설정 없이 모든 엑셀·CAD 수량 검토가 100% 정상 작동합니다.",
            }
        live_models = self.list_available_models(timeout=10, force_refresh=True)
        explicit_model = (self.settings.get("model") or "").strip()
        # When user explicitly chose a specific model, test THAT EXACT model (no silent switch!)
        reply = self.generate_text(
            "짧게 답하세요.",
            "연결 테스트입니다. '연결 성공'이라고만 답하세요.",
            timeout=timeout,
            allow_fallback=(not explicit_model),
        )
        used = self.last_used_model or resolve_model(prov, explicit_model)
        mode_lbl = f"선택 모델: {used}" if explicit_model else f"자동 선택 모델: {used}"
        return {
            "ok": True,
            "provider": prov,
            "model": used,
            "models": live_models,
            "reply": reply[:60],
            "message": f"AI 연결 성공! ({prov.upper()} · {mode_lbl} · 사용 가능 모델 {len(live_models)}개 확인)",
        }

    def polish_revision_instruction(self, issue: Dict[str, Any]) -> str:
        sys_p = (
            "당신은 대한민국 토목·구조 설계감리 수석 엔지니어입니다. "
            "주어진 수량산출서 검토 이슈를 바탕으로 발주처/설계사에 전달할 간결하고 명확한 '수정지시 문구'를 1~2문장으로 다듬어 주세요. "
            "숫자·셀 좌표·규격·단위는 절대 임의로 변경하거나 창작하지 말고 입력된 사실만 그대로 인용하세요."
        )
        usr_p = (
            f"오류유형: {issue.get('category')}\n"
            f"파일/시트/위치: {issue.get('file_name')} / {issue.get('sheet_or_drawing')} / {issue.get('location')}\n"
            f"항목: {issue.get('item_name')}\n"
            f"기존값: {issue.get('current_value')} / 적정값: {issue.get('expected_value')} ({issue.get('unit')})\n"
            f"근거식: {issue.get('formula_or_expr')}\n"
            f"검토근거: {issue.get('detail')}\n"
            f"기존 지시문: {issue.get('instruction')}\n"
            "다듬은 수정지시 문구만 출력하세요."
        )
        return self.generate_text(sys_p, usr_p)

    def extract_rule_pack_draft(self, excerpt_text: str, domain_name: str) -> Dict[str, Any]:
        sys_p = (
            "당신은 토목 수량산출 기준 JSON 룰팩 작성 전문가입니다. "
            "주어진 편람/기준 발췌문에서 자동 검토 가능한 연계공종(companion_checks) 또는 수치 기준을 추출해 "
            "순수 JSON 객체만 반환하세요. 형식: "
            '{"pack_name": "...", "companion_checks": [{"trigger_keywords": [...], "expected_keywords": [...], "message": "...", "source_ref": "..."}]}'
        )
        raw = self.generate_text(sys_p, f"분야: {domain_name}\n\n발췌문:\n{excerpt_text[:6000]}")
        s = raw.strip()
        if "```" in s:
            parts = s.split("```")
            for p in parts:
                p_strip = p.strip()
                if p_strip.lower().startswith("json"):
                    p_strip = p_strip[4:].strip()
                if p_strip.startswith("{"):
                    s = p_strip
                    break
        if not s.startswith("{"):
            i0 = s.find("{")
            i1 = s.rfind("}")
            if i0 != -1 and i1 > i0:
                s = s[i0 : i1 + 1]
        return json.loads(s)

    def deep_engineering_review(
        self,
        project_name: str,
        quantity_analysis: Dict[str, Any],
        issue_summary: Dict[str, Any],
        user_length_m: Optional[float] = None,
        scale_note: str = "",
    ) -> str:
        """
        Senior civil/structural QTO reviewer synthesis grounded strictly in deterministic
        per-trade material totals, anomalies, and audit issue counts.
        """
        sys_p = (
            "당신은 25년 경력의 대한민국 토목·구조 수량산출서 수석 감리 기술사입니다.\n"
            "아래 제공되는 '공종별 물량 합계', '공종별 세부 품목·규격 리스트(BOM)', 'CAD 도면 주기·설계기준', '자동 검출 이상치', '오류 통계'만을 사실 근거로 삼아 "
            "실무 검토자가 한눈에 보고 바로 조치할 수 있는 구조화된 감리 리포트를 작성하세요.\n"
            "규칙:\n"
            "1. 제공되지 않은 숫자를 지어내지 말고, 입력된 수치·품목명·도면 주기만 그대로 인용하세요.\n"
            "2. 획일적인 고정 기준 범위(예: 110~230)를 기계적으로 나열하지 말고, 이 프로젝트의 실제 품목 구성·연장·규모·도면 주기 관점에서 구체적으로 이상하거나 누락된 점에 집중하세요.\n"
            "3. 긴 줄글 대신 핵심 표(마크다운 테이블)와 짧은 글머리 기호(-) 위주로 간결하게 정리하세요.\n"
            "4. 반드시 아래 4개 소제목을 정확히 사용해 작성하세요:\n"
            "   [1] 공종별 물량·규모 타당성 및 이상치 진단\n"
            "   [2] 공종별 세부 품목 누락 · 품셈 규격 적정성 점검\n"
            "   [3] CAD 도면 주기(설계강도·철근강종·강재·공법) ↔ 산출서 정합성 점검\n"
            "   [4] 검출 오류 우선 조치 TOP 3 및 설계사 질의 포인트 (표 형식 권장: | 순위 | 대상 공종·항목 | 핵심 문제 | 설계사 질의·조치사항 |)"
        )
        eff_len = user_length_m or quantity_analysis.get("user_length_m") or quantity_analysis.get("detected_length_m")
        trades_compact = []
        for t in quantity_analysis.get("trades", []):
            # Compact BOM list per trade: ["항목명(수량단위)", ...] up to 22 items
            bom_short = [
                f"{li.get('item')} ({li.get('qty')}{li.get('unit')})"
                for li in (t.get("line_items") or [])[:22]
            ]
            entry = {
                "공종": t.get("trade"),
                "콘크리트_m3": t.get("concrete_m3"),
                "콘크리트비중_%": t.get("concrete_share_pct"),
                "철근_ton": t.get("rebar_ton"),
                "철근비중_%": t.get("rebar_share_pct"),
                "거푸집_m2": t.get("formwork_m2"),
                "터파기_m3": t.get("excavation_m3"),
                "되메우기_m3": t.get("backfill_m3"),
                "잔토_m3": t.get("spoil_m3"),
                "강재_ton": t.get("steel_ton"),
                "철근비_kg_m3": t.get("rebar_ratio_kg_m3"),
                "거푸집비_m2_m3": t.get("formwork_ratio_m2_m3"),
                "판정": t.get("verdict"),
                "세부품목리스트": bom_short,
            }
            if eff_len and eff_len > 0:
                if t.get("concrete_m3"):
                    entry["m당_콘크리트"] = round(t["concrete_m3"] / eff_len, 2)
                if t.get("rebar_ton"):
                    entry["m당_철근"] = round(t["rebar_ton"] / eff_len, 3)
                if t.get("excavation_m3"):
                    entry["m당_터파기"] = round(t["excavation_m3"] / eff_len, 2)
            trades_compact.append(entry)

        cad_notes = quantity_analysis.get("cad_notes") or {}
        payload = {
            "프로젝트명": project_name,
            "적용연장_m": eff_len,
            "규모메모": scale_note or "",
            "전체합계": quantity_analysis.get("totals", {}),
            "레미콘규격별": quantity_analysis.get("concrete_by_spec", []),
            "철근직경별": quantity_analysis.get("rebar_by_dia", []),
            "공종별물량_및_세부품목": trades_compact,
            "총괄표대조": quantity_analysis.get("master_comparisons", []),
            "CAD도면주기_설계기준": cad_notes,
            "자동검출_물량이상치": quantity_analysis.get("anomalies", [])[:15],
            "세부오류통계": issue_summary,
        }
        # Priority-aware payload compaction: NEVER slice raw JSON mid-token or drop CAD notes / anomalies / issue stats!
        payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
        for bom_cap in (12, 6, 3, 0):
            if len(payload_json) <= 14000:
                break
            for entry in payload["공종별물량_및_세부품목"]:
                if bom_cap == 0:
                    entry.pop("세부품목리스트", None)
                elif "세부품목리스트" in entry:
                    entry["세부품목리스트"] = entry["세부품목리스트"][:bom_cap]
            payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
        if len(payload_json) > 14000 and isinstance(payload.get("CAD도면주기_설계기준"), dict):
            cn = dict(payload["CAD도면주기_설계기준"])
            if isinstance(cn.get("sample_notes"), list):
                cn["sample_notes"] = cn["sample_notes"][:8]
            payload["CAD도면주기_설계기준"] = cn
            payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))

        usr_p = (
            "다음 수량산출서 공종별 세부 품목(BOM)과 CAD 도면 주기, 오류 통계를 바탕으로 시니어 감리 심층 진단을 작성하세요:\n"
            + payload_json
        )
        return self.generate_text(sys_p, usr_p, timeout=75)
