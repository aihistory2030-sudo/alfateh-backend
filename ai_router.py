"""
Al-Fateh Multi-AI Smart Router (Load Distribution + Automatic Failover)
Supports 8 free-tier / low-cost AI providers with zero extra dependencies (httpx only):
  - Google Gemini (single GEMINI_API_KEY or comma-separated GEMINI_API_KEYS + 4-model rotation)
  - Cerebras Inference (1M tokens/day FREE — primary for text tasks)
  - Groq (blazing fast FREE — Vision + Text)
  - NVIDIA NIM (~40 RPM FREE — Vision + Text)
  - Mistral AI / Pixtral (FREE tier — great for Arabic/French + table OCR)
  - OpenRouter (:free models — Vision + Text)
  - SambaNova Cloud (FREE tier — Vision + Text)
  - Cohere (FREE trial — Command A Arabic text)
"""

import json
import os
import re
import time
from typing import Any, Dict, List, Optional, Tuple

import httpx

# Cooldown map: key -> unix timestamp until which this provider/model is skipped after 429/503
_COOLDOWNS: Dict[str, float] = {}
COOLDOWN_SECONDS = 60.0


def _is_cooled_down(tag: str) -> bool:
    until = _COOLDOWNS.get(tag, 0.0)
    return time.time() < until


def _mark_cooldown(tag: str, seconds: float = COOLDOWN_SECONDS) -> None:
    _COOLDOWNS[tag] = time.time() + seconds


def _get_gemini_keys(override: Optional[str] = None) -> List[str]:
    keys: List[str] = []
    multi = os.getenv("GEMINI_API_KEYS", "").strip()
    if multi:
        for k in multi.split(","):
            k = k.strip()
            if k and k not in keys:
                keys.append(k)
    single = os.getenv("GEMINI_API_KEY", "").strip()
    if single and single not in keys:
        keys.append(single)
    ov = (override or "").strip()
    if ov and ov not in keys:
        keys.append(ov)
    return keys


def _get_github_models_token() -> str:
    return (
        os.getenv("GITHUB_MODELS_TOKEN", "").strip()
        or os.getenv("GITHUB_TOKEN", "").strip()
    )


def get_configured_providers(gemini_override: Optional[str] = None) -> Dict[str, Any]:
    gkeys = _get_gemini_keys(gemini_override)
    providers = {
        "gemini": len(gkeys),
        "github_models": bool(_get_github_models_token()),
        "cerebras": bool(os.getenv("CEREBRAS_API_KEY", "").strip()),
        "groq": bool(os.getenv("GROQ_API_KEY", "").strip()),
        "nvidia": bool(os.getenv("NVIDIA_API_KEY", "").strip()),
        "zai": bool(os.getenv("ZAI_API_KEY", "").strip()),
        "siliconflow": bool(os.getenv("SILICONFLOW_API_KEY", "").strip()),
        "mistral": bool(os.getenv("MISTRAL_API_KEY", "").strip()),
        "openrouter": bool(os.getenv("OPENROUTER_API_KEY", "").strip()),
        "sambanova": bool(os.getenv("SAMBANOVA_API_KEY", "").strip()),
        "cohere": bool(os.getenv("COHERE_API_KEY", "").strip()),
    }
    active = [name for name, val in providers.items() if val]
    return {"providers": providers, "active_list": active, "active_count": len(active)}


def has_any_ai_key(gemini_override: Optional[str] = None, vision_required: bool = False) -> bool:
    if _get_gemini_keys(gemini_override):
        return True
    if _get_github_models_token():
        return True
    if os.getenv("GROQ_API_KEY", "").strip():
        return True
    if os.getenv("MISTRAL_API_KEY", "").strip():
        return True
    if os.getenv("NVIDIA_API_KEY", "").strip():
        return True
    if os.getenv("ZAI_API_KEY", "").strip():
        return True
    if os.getenv("SILICONFLOW_API_KEY", "").strip():
        return True
    if os.getenv("OPENROUTER_API_KEY", "").strip():
        return True
    if os.getenv("SAMBANOVA_API_KEY", "").strip():
        return True
    if not vision_required:
        if os.getenv("CEREBRAS_API_KEY", "").strip():
            return True
        if os.getenv("COHERE_API_KEY", "").strip():
            return True
    return False


def extract_json_object(raw_text: str) -> Dict[str, Any]:
    """Robustly extracts a JSON object from any LLM response (strips markdown fences/chatter)."""
    text = (raw_text or "").strip()
    # Strip <think>...</think> blocks from reasoning models (Qwen3/DeepSeek)
    text = re.sub(r"<think>[\s\S]*?</think>", "", text, flags=re.IGNORECASE).strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```$", "", text)
        text = text.strip()
    try:
        obj = json.loads(text)
        if isinstance(obj, dict):
            return obj
    except Exception:
        pass
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        return json.loads(text[start : end + 1])
    raise ValueError("تعذر استخراج JSON صالح من استجابة نموذج الذكاء الاصطناعي")


def _gemini_parts_to_openai_content(parts: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Converts Gemini `parts` (text + inline_data images) to OpenAI-compatible multimodal content."""
    content: List[Dict[str, Any]] = []
    for p in parts:
        if "text" in p and p["text"]:
            content.append({"type": "text", "text": str(p["text"])})
        elif "inline_data" in p:
            inline = p["inline_data"]
            mime = inline.get("mime_type", "image/jpeg")
            b64 = inline.get("data", "")
            if mime.startswith("image/") and b64:
                content.append(
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{b64}"},
                    }
                )
    return content


async def _call_gemini(
    client: httpx.AsyncClient,
    parts: List[Dict[str, Any]],
    models: List[str],
    api_keys: List[str],
    temperature: float,
    json_mode: bool = True,
) -> Tuple[Optional[str], str, str]:
    last_err = ""
    gen_cfg: Dict[str, Any] = {"temperature": temperature}
    if json_mode:
        gen_cfg["responseMimeType"] = "application/json"
    payload = {"contents": [{"role": "user", "parts": parts}], "generationConfig": gen_cfg}

    for k_idx, key in enumerate(api_keys):
        for model in models:
            tag = f"gemini:{k_idx}:{model}"
            if _is_cooled_down(tag):
                continue
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={key}"
            try:
                # Gemma models don't support responseMimeType=application/json in v1beta
                req_payload = payload
                if model.startswith("gemma"):
                    req_payload = {
                        "contents": [{"role": "user", "parts": parts}],
                        "generationConfig": {"temperature": temperature},
                    }
                resp = await client.post(url, json=req_payload)
                if resp.status_code == 200:
                    data = resp.json()
                    text = data["candidates"][0]["content"]["parts"][0]["text"]
                    return text, f"gemini:{model}", ""
                if resp.status_code in (429, 503):
                    _mark_cooldown(tag, 60.0)
                    last_err = f"gemini/{model}: HTTP {resp.status_code}"
                    continue
                if resp.status_code in (402, 404):
                    _mark_cooldown(tag, 600.0)
                    last_err = f"gemini/{model}: HTTP {resp.status_code}"
                    continue
                last_err = f"gemini/{model}: HTTP {resp.status_code}"
            except Exception as e:
                last_err = f"gemini/{model}: {e}"
    return None, "", last_err


async def _call_openai_compat(
    client: httpx.AsyncClient,
    provider_name: str,
    url: str,
    api_key: str,
    models: List[str],
    messages: List[Dict[str, Any]],
    temperature: float,
    extra_headers: Optional[Dict[str, str]] = None,
    use_json_format: bool = True,
) -> Tuple[Optional[str], str, str]:
    last_err = ""
    # Support multiple comma-separated API keys for automatic quota pooling & failover!
    key_list = [k.strip() for k in (api_key or "").split(",") if k.strip()]
    if not key_list:
        return None, "", f"{provider_name}: no key"

    for k_idx, single_key in enumerate(key_list):
        headers = {
            "Authorization": f"Bearer {single_key}",
            "Content-Type": "application/json",
        }
        if extra_headers:
            headers.update(extra_headers)

        for model in models:
            tag = f"{provider_name}:{k_idx}:{model}"
            if _is_cooled_down(tag):
                continue
            body: Dict[str, Any] = {
                "model": model,
                "messages": messages,
                "temperature": temperature,
            }
            if use_json_format:
                body["response_format"] = {"type": "json_object"}
            try:
                resp = await client.post(url, headers=headers, json=body)
                # Retry once without response_format if provider rejects json_object on vision models
                if resp.status_code == 400 and use_json_format:
                    body.pop("response_format", None)
                    resp = await client.post(url, headers=headers, json=body)
                if resp.status_code == 200:
                    data = resp.json()
                    text = data["choices"][0]["message"]["content"]
                    if isinstance(text, list):
                        text = "".join(
                            seg.get("text", "") for seg in text if isinstance(seg, dict)
                        )
                    if text and text.strip():
                        return text, f"{provider_name}:{model}", ""
                if resp.status_code in (429, 503):
                    _mark_cooldown(tag, 60.0)
                    last_err = f"{provider_name}/{model}: HTTP {resp.status_code}"
                    continue
                if resp.status_code in (402, 404):
                    _mark_cooldown(tag, 600.0)
                    last_err = f"{provider_name}/{model}: HTTP {resp.status_code}"
                    continue
                last_err = f"{provider_name}/{model}: HTTP {resp.status_code}"
            except Exception as e:
                last_err = f"{provider_name}/{model}: {e}"
    return None, "", last_err


async def _call_cohere_text(
    client: httpx.AsyncClient,
    api_key: str,
    prompt: str,
    temperature: float,
) -> Tuple[Optional[str], str, str]:
    tag = "cohere:command-a-03-2025"
    if _is_cooled_down(tag):
        return None, "", "cohere cooled down"
    try:
        resp = await client.post(
            "https://api.cohere.com/v2/chat",
            headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
            json={
                "model": "command-a-03-2025",
                "messages": [{"role": "user", "content": prompt}],
                "temperature": temperature,
            },
        )
        if resp.status_code == 200:
            data = resp.json()
            parts = data.get("message", {}).get("content", [])
            text = "".join(p.get("text", "") for p in parts if isinstance(p, dict))
            if text.strip():
                return text, "cohere:command-a", ""
        if resp.status_code in (429, 503):
            _mark_cooldown(tag, 60.0)
        return None, "", f"cohere: HTTP {resp.status_code}"
    except Exception as e:
        return None, "", f"cohere: {e}"


async def generate_text_json(
    prompt: str,
    temperature: float = 0.4,
    gemini_override: Optional[str] = None,
    timeout: float = 32.0,
) -> Tuple[Dict[str, Any], str]:
    """
    Routes TEXT generation across live-verified fast providers with strict per-provider
    timeouts (<=32s) so long BEM exam/lesson-plan JSON never hits Render's HTTP timeout!
    Order: Gemini (flash-lite-latest -> flash-latest) -> Groq -> Z.AI -> NVIDIA NIM ->
    Cerebras -> Mistral -> SiliconFlow -> SambaNova -> OpenRouter -> Cohere.
    Dead/out-of-credit (402/404) endpoints auto-cool-down for 10 minutes.
    """
    messages = [
        {
            "role": "system",
            "content": "أنت خبير تربوي جزائري ومفتش مركزي. أجب دائماً بصيغة JSON صالحة فقط بدون أي نص خارج JSON.",
        },
        {"role": "user", "content": prompt},
    ]
    errors: List[str] = []
    per_call_timeout = min(float(timeout), 32.0)
    http_timeout = httpx.Timeout(connect=10.0, read=per_call_timeout, write=15.0, pool=10.0)

    async with httpx.AsyncClient(timeout=http_timeout) as client:
        # 1. Google Gemini (Fastest & strongest Arabic BEM/ONEC structured JSON — 5-8s!)
        gkeys = _get_gemini_keys(gemini_override)
        if gkeys:
            gemini_text_models = [
                "gemini-flash-lite-latest",
                "gemini-flash-latest",
                "gemini-2.5-flash",
                "gemini-2.0-flash",
                "gemma-3-27b-it",
            ]
            txt, used, err = await _call_gemini(
                client, [{"text": prompt}], gemini_text_models, gkeys, temperature
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"gemini json: {e}")
            elif err:
                errors.append(err)

        # 2. Groq (Blazing fast fallback when within daily/minute token quota)
        gk = os.getenv("GROQ_API_KEY", "").strip()
        if gk:
            txt, used, err = await _call_openai_compat(
                client,
                "groq",
                "https://api.groq.com/openai/v1/chat/completions",
                gk,
                ["qwen/qwen3.8-27b", "openai/gpt-oss-120b", "openai/gpt-oss-20b"],
                messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"groq json: {e}")
            elif err:
                errors.append(err)

        # 3. Z.AI / Zhipu GLM-4.5-Flash (100% FREE forever — live-verified HTTP 200)
        zk = os.getenv("ZAI_API_KEY", "").strip()
        if zk:
            txt, used, err = await _call_openai_compat(
                client,
                "zai",
                "https://api.z.ai/api/paas/v4/chat/completions",
                zk,
                ["glm-4.5-flash"],
                messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"zai json: {e}")
            elif err:
                errors.append(err)

        # 4. NVIDIA NIM (~40 RPM FREE — live-verified HTTP 200 models)
        nk = os.getenv("NVIDIA_API_KEY", "").strip()
        if nk:
            txt, used, err = await _call_openai_compat(
                client,
                "nvidia",
                "https://integrate.api.nvidia.com/v1/chat/completions",
                nk,
                ["mistralai/mistral-large-4-1t-a52b", "z-ai/glm-5.3-flash"],
                messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"nvidia json: {e}")
            elif err:
                errors.append(err)

        # 5. Cerebras (backup — auto-skipped for 10m if HTTP 402)
        ck = os.getenv("CEREBRAS_API_KEY", "").strip()
        if ck:
            txt, used, err = await _call_openai_compat(
                client,
                "cerebras",
                "https://api.cerebras.ai/v1/chat/completions",
                ck,
                ["qwen-3.8-27b", "gpt-oss-120b"],
                messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"cerebras json: {e}")
            elif err:
                errors.append(err)

        # 6. SiliconFlow Global (backup — auto-skipped for 10m if HTTP 402)
        sfk = os.getenv("SILICONFLOW_API_KEY", "").strip()
        if sfk:
            txt, used, err = await _call_openai_compat(
                client,
                "siliconflow",
                "https://api.siliconflow.com/v1/chat/completions",
                sfk,
                ["Qwen/Qwen3-8B", "Qwen/Qwen2.5-7B-Instruct"],
                messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"siliconflow json: {e}")
            elif err:
                errors.append(err)

        # 7. Mistral AI (backup — auto-skipped for 10m if HTTP 402)
        mk = os.getenv("MISTRAL_API_KEY", "").strip()
        if mk:
            txt, used, err = await _call_openai_compat(
                client,
                "mistral",
                "https://api.mistral.ai/v1/chat/completions",
                mk,
                ["mistral-small-latest", "mistral-medium-latest"],
                messages,
                temperature,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"mistral json: {e}")
            elif err:
                errors.append(err)

        # 8. SambaNova Cloud (FREE tier)
        sk = os.getenv("SAMBANOVA_API_KEY", "").strip()
        if sk:
            txt, used, err = await _call_openai_compat(
                client,
                "sambanova",
                "https://api.sambanova.ai/v1/chat/completions",
                sk,
                ["Meta-Llama-3.3-70B-Instruct", "Qwen2.5-72B-Instruct"],
                messages,
                temperature,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"sambanova json: {e}")
            elif err:
                errors.append(err)

        # 9. OpenRouter (:free 1000/day first, then ultra-cheap paid safety net)
        ok = os.getenv("OPENROUTER_API_KEY", "").strip()
        if ok:
            txt, used, err = await _call_openai_compat(
                client,
                "openrouter",
                "https://openrouter.ai/api/v1/chat/completions",
                ok,
                [
                    "qwen/qwen3-32b:free",
                    "meta-llama/llama-3.3-70b-instruct:free",
                    "google/gemma-3-27b-it:free",
                    "google/gemini-2.5-flash-lite",
                    "deepseek/deepseek-chat",
                    "openai/gpt-4o-mini",
                ],
                messages,
                temperature,
                extra_headers={
                    "HTTP-Referer": "https://fathamohamed.com",
                    "X-Title": "Al-Fateh Platform",
                },
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"openrouter json: {e}")
            elif err:
                errors.append(err)

        # 10. GitHub Models (FREE GPT-4o-mini / GPT-4o / DeepSeek-V3)
        ght = _get_github_models_token()
        if ght:
            txt, used, err = await _call_openai_compat(
                client,
                "github_models",
                "https://models.inference.ai.azure.com/chat/completions",
                ght,
                ["gpt-4o-mini", "gpt-4o", "DeepSeek-V3"],
                messages,
                temperature,
                use_json_format=True,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"github_models json: {e}")
            elif err:
                errors.append(err)

        # 11. Cohere (Command A Arabic)
        coh = os.getenv("COHERE_API_KEY", "").strip()
        if coh:
            txt, used, err = await _call_cohere_text(client, coh, prompt, temperature)
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"cohere json: {e}")
            elif err:
                errors.append(err)

    raise RuntimeError("جميع مزوّدي الذكاء الاصطناعي مشغولون حالياً: " + " | ".join(errors[-3:]))


async def generate_vision_json(
    gemini_parts: List[Dict[str, Any]],
    temperature: float = 0.1,
    gemini_override: Optional[str] = None,
    timeout: float = 35.0,
) -> Tuple[Dict[str, Any], str]:
    """
    Routes VISION / OCR / Exam Grading tasks across live-verified fast multimodal providers
    with strict per-provider timeouts (<=35s) so paper grading never hits Render's HTTP timeout.
    Order: Gemini (flash-lite-latest -> flash-latest -> 2.5-flash) -> Groq Vision ->
    Z.AI GLM-4.6V-Flash -> NVIDIA NIM Vision -> Mistral -> SiliconFlow -> OpenRouter -> SambaNova.
    """
    errors: List[str] = []
    openai_content = _gemini_parts_to_openai_content(gemini_parts)
    openai_messages = [{"role": "user", "content": openai_content}]
    per_call_timeout = min(float(timeout), 35.0)
    http_timeout = httpx.Timeout(connect=10.0, read=per_call_timeout, write=20.0, pool=10.0)

    async with httpx.AsyncClient(timeout=http_timeout) as client:
        # 1. Google Gemini Vision (Primary — fastest Arabic handwriting + native PDF support)
        gkeys = _get_gemini_keys(gemini_override)
        if gkeys:
            gemini_vision_models = [
                "gemini-2.5-flash",
                "gemini-2.5-flash-lite",
                "gemini-flash-latest",
                "gemini-flash-lite-latest",
                "gemini-2.0-flash",
            ]
            txt, used, err = await _call_gemini(
                client, gemini_parts, gemini_vision_models, gkeys, temperature
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"gemini json: {e}")
            elif err:
                errors.append(err)

        # 2. GitHub Models Vision (FREE GPT-4o-mini / GPT-4o — top Arabic handwriting accuracy)
        ght = _get_github_models_token()
        if ght:
            txt, used, err = await _call_openai_compat(
                client,
                "github_models",
                "https://models.inference.ai.azure.com/chat/completions",
                ght,
                ["gpt-4o-mini", "gpt-4o"],
                openai_messages,
                temperature,
                use_json_format=True,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"github_models vision json: {e}")
            elif err:
                errors.append(err)

        # 3. Groq Vision (Ultra-fast Llama 4 Maverick + Scout Vision)
        gk = os.getenv("GROQ_API_KEY", "").strip()
        if gk:
            txt, used, err = await _call_openai_compat(
                client,
                "groq",
                "https://api.groq.com/openai/v1/chat/completions",
                gk,
                [
                    "meta-llama/llama-4-maverick-17b-128e-instruct",
                    "meta-llama/llama-4-scout-17b-16e-instruct",
                ],
                openai_messages,
                temperature,
                use_json_format=True,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"groq vision json: {e}")
            elif err:
                errors.append(err)

        # 3. Z.AI / Zhipu GLM-4.6V-Flash Vision (FREE Vision fallback)
        zk = os.getenv("ZAI_API_KEY", "").strip()
        if zk:
            txt, used, err = await _call_openai_compat(
                client,
                "zai",
                "https://api.z.ai/api/paas/v4/chat/completions",
                zk,
                ["glm-4.6v-flash"],
                openai_messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"zai vision json: {e}")
            elif err:
                errors.append(err)

        # 4. NVIDIA NIM Vision (~40 RPM FREE — live-verified HTTP 200 VL models)
        nk = os.getenv("NVIDIA_API_KEY", "").strip()
        if nk:
            txt, used, err = await _call_openai_compat(
                client,
                "nvidia",
                "https://integrate.api.nvidia.com/v1/chat/completions",
                nk,
                ["nvidia/nemotron-3.5-super-vl-120b-a12b", "nvidia/nemotron-3-nano-omni-30b-a3b-reasoning"],
                openai_messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"nvidia vision json: {e}")
            elif err:
                errors.append(err)

        # 5. Mistral Multimodal (backup — auto-skipped 10m if HTTP 402)
        mk = os.getenv("MISTRAL_API_KEY", "").strip()
        if mk:
            txt, used, err = await _call_openai_compat(
                client,
                "mistral",
                "https://api.mistral.ai/v1/chat/completions",
                mk,
                ["mistral-small-latest", "mistral-medium-latest"],
                openai_messages,
                temperature,
                use_json_format=True,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"mistral vision json: {e}")
            elif err:
                errors.append(err)

        # 6. SiliconFlow Vision (backup — auto-skipped 10m if HTTP 402)
        sfk = os.getenv("SILICONFLOW_API_KEY", "").strip()
        if sfk:
            txt, used, err = await _call_openai_compat(
                client,
                "siliconflow",
                "https://api.siliconflow.com/v1/chat/completions",
                sfk,
                ["Qwen/Qwen3-VL-32B-Instruct", "Qwen/Qwen3-VL-8B-Instruct"],
                openai_messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"siliconflow vision json: {e}")
            elif err:
                errors.append(err)

        # 7. OpenRouter Vision (:free 1000/day first, then ultra-cheap paid Gemini/GPT-4o-mini/Qwen-VL)
        ok = os.getenv("OPENROUTER_API_KEY", "").strip()
        if ok:
            txt, used, err = await _call_openai_compat(
                client,
                "openrouter",
                "https://openrouter.ai/api/v1/chat/completions",
                ok,
                [
                    "qwen/qwen2.5-vl-72b-instruct:free",
                    "google/gemma-3-27b-it:free",
                    "google/gemini-2.5-flash-lite",
                    "google/gemini-2.5-flash",
                    "openai/gpt-4o-mini",
                    "qwen/qwen-2.5-vl-72b-instruct",
                ],
                openai_messages,
                temperature,
                extra_headers={
                    "HTTP-Referer": "https://fathamohamed.com",
                    "X-Title": "Al-Fateh Platform",
                },
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"openrouter vision json: {e}")
            elif err:
                errors.append(err)

        # 6. SambaNova Vision
        sk = os.getenv("SAMBANOVA_API_KEY", "").strip()
        if sk:
            txt, used, err = await _call_openai_compat(
                client,
                "sambanova",
                "https://api.sambanova.ai/v1/chat/completions",
                sk,
                ["Llama-3.2-90B-Vision-Instruct"],
                openai_messages,
                temperature,
                use_json_format=False,
            )
            if txt:
                try:
                    return extract_json_object(txt), used
                except Exception as e:
                    errors.append(f"sambanova vision json: {e}")
            elif err:
                errors.append(err)

    raise RuntimeError("جميع نماذج الذكاء الاصطناعي للرؤية مشغولة حالياً: " + " | ".join(errors[-3:]))
