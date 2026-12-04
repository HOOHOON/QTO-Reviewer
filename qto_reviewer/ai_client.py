"""
Pluggable Optional AI Adapter (Gemini / OpenAI-compatible / Local Ollama / Disabled).
Zero external SDK dependency (uses Python stdlib urllib.request).
Deterministic math & KS checks NEVER depend on AI; AI is strictly an optional assistant
for unstructured text polishing, CAD-to-Excel mapping proposals, and PDF rule draft extraction.
"""
import json
import os
import urllib.error
import urllib.request
from typing import Any, Dict, Optional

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
    merged = load_ai_settings(path)
    for k in ("provider", "api_key", "model", "base_url"):
        if k in settings:
            # Never erase existing API key if UI sends masked placeholder
            if k == "api_key" and str(settings[k]).startswith("****"):
                continue
            merged[k] = str(settings[k]).strip()
    prov = (merged.get("provider") or "disabled").lower()
    if prov != "disabled":
        merged["model"] = resolve_model(prov, merged.get("model", ""))
    with open(path, "w", encoding="utf-8") as fp:
        json.dump(merged, fp, ensure_ascii=False, indent=2)
    return merged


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

    def generate_text(self, system_prompt: str, user_prompt: str, timeout: int = 30) -> str:
        prov = (self.settings.get("provider") or "disabled").lower()
        if prov == "disabled":
            raise RuntimeError(
                "현재 AI 보조가 꺼져 있습니다. (AI 없이도 수량 검토는 100% 작동합니다. 문구 다듬기 기능을 쓰려면 상단 [⚙️ 설정]에서 AI를 켜주세요.)"
            )

        model = resolve_model(prov, self.settings.get("model", ""))
        api_key = (self.settings.get("api_key") or "").strip()
        base_url = (self.settings.get("base_url") or "").strip().rstrip("/")

        try:
            if prov == "gemini":
                if not api_key:
                    raise RuntimeError("Google Gemini API Key가 비어 있습니다. 설정에서 API Key를 입력해 주세요.")
                url = (
                    f"{base_url or 'https://generativelanguage.googleapis.com'}"
                    f"/v1beta/models/{model}:generateContent?key={api_key}"
                )
                payload = {
                    "system_instruction": {"parts": [{"text": system_prompt}]},
                    "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
                    "generationConfig": {"temperature": 0.2},
                }
                req = urllib.request.Request(
                    url,
                    data=json.dumps(payload).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                cands = data.get("candidates") or []
                if not cands:
                    raise RuntimeError("Gemini 응답이 비어 있습니다.")
                return "".join(p.get("text", "") for p in cands[0].get("content", {}).get("parts", [])).strip()

            if prov == "openai":
                if not api_key and not base_url:
                    raise RuntimeError("OpenAI API Key가 비어 있습니다. 설정에서 API Key를 입력해 주세요.")
                url = f"{base_url or 'https://api.openai.com/v1'}/chat/completions"
                payload = {
                    "model": model,
                    "temperature": 0.2,
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt},
                    ],
                }
                headers = {"Content-Type": "application/json"}
                if api_key:
                    headers["Authorization"] = f"Bearer {api_key}"
                req = urllib.request.Request(
                    url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST"
                )
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                return data["choices"][0]["message"]["content"].strip()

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
        except urllib.error.HTTPError as he:
            if he.code in (401, 403):
                raise RuntimeError("API Key가 올바르지 않거나 권한이 없습니다. 키를 다시 확인해 주세요.") from he
            if he.code == 404:
                raise RuntimeError(f"모델({model}) 또는 서버 주소를 찾을 수 없습니다. 추천 기본 모델을 선택해 보세요.") from he
            if he.code == 429:
                raise RuntimeError("API 호출 한도(요금/할당량)를 초과했습니다. 잠시 후 다시 시도하거나 키 상태를 확인하세요.") from he
            raise RuntimeError(f"AI 서버 응답 오류 (HTTP {he.code})") from he
        except urllib.error.URLError as ue:
            if prov == "ollama":
                raise RuntimeError("로컬 Ollama 서버에 연결할 수 없습니다. Ollama가 실행 중인지 확인해 주세요.") from ue
            raise RuntimeError("네트워크 연결을 확인해 주세요 (사내 방화벽 또는 오프라인 상태일 수 있습니다).") from ue

    def test_connection(self, timeout: int = 15) -> Dict[str, Any]:
        prov = (self.settings.get("provider") or "disabled").lower()
        if prov == "disabled":
            return {
                "ok": True,
                "provider": "disabled",
                "model": "",
                "message": "AI 사용 안 함 모드입니다. 별도 설정 없이 모든 엑셀·CAD 수량 검토가 100% 정상 작동합니다.",
            }
        model = resolve_model(prov, self.settings.get("model", ""))
        reply = self.generate_text(
            "짧게 답하세요.",
            "연결 테스트입니다. '연결 성공'이라고만 답하세요.",
            timeout=timeout,
        )
        return {
            "ok": True,
            "provider": prov,
            "model": model,
            "reply": reply[:60],
            "message": f"AI 연결 성공! ({prov.upper()} · 사용 모델: {model})",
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
                if p_strip.startswith("json"):
                    p_strip = p_strip[4:].strip()
                if p_strip.startswith("{"):
                    s = p_strip
                    break
        return json.loads(s)
