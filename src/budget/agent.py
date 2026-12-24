"""Tool-using completion: model may read stored budget tables and search the web. Raises on any failure (caller falls back)."""
import json
import os
import re
from pathlib import Path

import requests

from .llm import _check

MAX_ROUNDS = 6
MAX_SEARCHES = 4
DATA_CAP = 30_000

TOOLS = {
    "list_datasets": ("List stored parsed budget JSON files (e.g. 2025.json, 2025_detail.json, 2026_exp.json).",
                      {"type": "object", "properties": {}}),
    "get_dataset": ("Read one stored parsed budget file by name. Optional 'key' picks one top-level section. "
                    "Reports if the file is not stored.",
                    {"type": "object", "properties": {"name": {"type": "string"}, "key": {"type": "string"}},
                     "required": ["name"]}),
    "web_search": ("Search the web for current information not in the data (news, official statements, market levels).",
                   {"type": "object", "properties": {"query": {"type": "string"}}, "required": ["query"]}),
}


class Toolbox:
    def __init__(self, dirs=(), store=None, provider="", api_key="", search_keys=None, model=""):
        self.dirs, self.store, self.provider, self.api_key, self.model = [Path(d) for d in dirs], store, provider, api_key, model
        sk = search_keys or {}
        self.tavily = sk.get("tavily") or os.environ.get("TAVILY_API_KEY", "")
        self.brave = sk.get("brave") or os.environ.get("BRAVE_API_KEY", "")
        self.sources, self.missing, self.used, self.seen_text, self.searches = [], [], [], [], 0

    @property
    def has_search(self):
        return bool(self.tavily or self.brave or self.provider in ("anthropic", "openai", "gemini"))

    def names(self):
        out = {p.name for d in self.dirs for p in (d / "parsed").glob("*.json")}
        if self.store:
            try:
                out |= set(self.store.list(""))
            except Exception:
                pass
        return sorted(out)

    def run(self, name, args) -> str:
        try:
            out = {"list_datasets": lambda: json.dumps(self.names()),
                   "get_dataset": lambda: self.get(args.get("name", ""), args.get("key")),
                   "web_search": lambda: self.search(args.get("query", ""))}[name]()
        except KeyError:
            out = f"unknown tool {name}"
        except Exception as e:
            out = f"tool error: {e}"
        self.seen_text.append(out)
        return out

    def get(self, name, key=None) -> str:
        if not re.fullmatch(r"[\w.-]+\.json", name or ""):
            return "bad name"
        raw = None
        for d in self.dirs:
            p = d / "parsed" / name
            if p.exists():
                raw = p.read_text()
                break
        if raw is None and self.store:
            b = self.store.get(name)
            raw = b.decode() if b else None
        if raw is None:
            self.missing.append(name)
            return f"{name} is not stored. Say in the report that this document was not available; the user can upload it in the app."
        self.used.append(name)
        if name.endswith("_detail.json"):  # the model must see borrowing the way the report shows it
            from .detail import without_switches
            try:
                raw = json.dumps(without_switches(json.loads(raw)))
            except ValueError:
                pass
        if key:
            try:
                raw = json.dumps(json.loads(raw).get(key, f"no key {key}"))
            except Exception:
                pass
        return raw[:DATA_CAP] + (" ...[truncated; request one 'key']" if len(raw) > DATA_CAP else "")

    def search(self, query) -> str:
        if self.searches >= MAX_SEARCHES:
            return "search limit reached"
        self.searches += 1
        if self.tavily:
            j = requests.post("https://api.tavily.com/search", timeout=30,
                              json={"api_key": self.tavily, "query": query, "max_results": 5}).json()
            res = [(r["title"], r["url"], r.get("content", "")[:500]) for r in j.get("results", [])]
        elif self.brave:
            r = requests.get("https://api.search.brave.com/res/v1/web/search", timeout=30, params={"q": query, "count": 5},
                             headers={"X-Subscription-Token": self.brave})
            _check(r)
            res = [(x["title"], x["url"], x.get("description", "")[:500]) for x in r.json().get("web", {}).get("results", [])]
        elif self.provider == "openai":
            return self._openai_native(query)
        elif self.provider == "gemini":
            return self._gemini_native(query)
        else:
            return "web search unavailable (no search key set)"
        for t, u, _ in res:
            self._src(t, u)
        return "\n".join(f"- {t} ({u}): {c}" for t, u, c in res) or "no results"

    def _src(self, title, url):
        if url and url not in {s["url"] for s in self.sources}:
            self.sources.append({"title": title or url, "url": url})

    def _openai_native(self, query):
        r = requests.post("https://api.openai.com/v1/responses", timeout=120,
                          headers={"Authorization": f"Bearer {self.api_key}"},
                          json={"model": self.model, "tools": [{"type": "web_search"}], "input": query})
        _check(r)
        text = ""
        for o in r.json().get("output", []):
            for c in o.get("content", []) if o.get("type") == "message" else []:
                text += c.get("text", "")
                for a in c.get("annotations", []):
                    if a.get("type") == "url_citation":
                        self._src(a.get("title"), a.get("url"))
        return text or "no results"

    def _gemini_native(self, query):
        r = requests.post(f"https://generativelanguage.googleapis.com/v1beta/models/{self.model}:generateContent", timeout=120,
                          headers={"x-goog-api-key": self.api_key},
                          json={"contents": [{"role": "user", "parts": [{"text": query}]}], "tools": [{"google_search": {}}]})
        _check(r)
        c = r.json()["candidates"][0]
        for ch in c.get("groundingMetadata", {}).get("groundingChunks", []):
            w = ch.get("web", {})
            self._src(w.get("title"), w.get("uri"))
        return "".join(p.get("text", "") for p in c["content"]["parts"]) or "no results"


def _specs(tb, skip_search=False):
    return {n: v for n, v in TOOLS.items() if not (n == "web_search" and (skip_search or not tb.has_search))}


def complete(provider, api_key, model, system, prompt, tb: Toolbox, max_tokens=None, base_url="", client=None) -> str:
    if provider == "anthropic":
        return _anthropic(api_key, model, system, prompt, tb, max_tokens or 8000, client)
    if provider in ("openai", "compat"):
        return _openai(provider, api_key, model, system, prompt, tb, max_tokens, base_url)
    if provider == "gemini":
        return _gemini(api_key, model, system, prompt, tb, max_tokens or 8000)
    raise ValueError(f"unknown provider: {provider}")


def _anthropic(api_key, model, system, prompt, tb, max_tokens, client):
    if client is None:
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)
    tools = [{"name": n, "description": d, "input_schema": s} for n, (d, s) in _specs(tb, True).items()]
    if tb.has_search:
        tools.append({"type": "web_search_20250305", "name": "web_search", "max_uses": MAX_SEARCHES})
    msgs = [{"role": "user", "content": prompt}]
    for i in range(MAX_ROUNDS + 1):
        kw = {"tools": tools} if i < MAX_ROUNDS else {}
        m = client.messages.create(model=model, max_tokens=max_tokens, system=system, messages=msgs, **kw)
        for b in m.content:
            t = getattr(b, "type", "")
            if t == "web_search_tool_result" and isinstance(b.content, list):
                for x in b.content:
                    tb._src(getattr(x, "title", ""), getattr(x, "url", ""))
            for c in getattr(b, "citations", None) or []:
                tb._src(getattr(c, "title", ""), getattr(c, "url", ""))
        calls = [b for b in m.content if getattr(b, "type", "") == "tool_use"]
        if m.stop_reason == "pause_turn" or calls:
            msgs.append({"role": "assistant", "content": m.content})
            if calls:
                msgs.append({"role": "user", "content": [
                    {"type": "tool_result", "tool_use_id": b.id, "content": tb.run(b.name, b.input)} for b in calls]})
            continue
        return "".join(b.text for b in m.content if getattr(b, "type", "") == "text")
    raise RuntimeError("tool rounds exhausted")


def _openai(provider, api_key, model, system, prompt, tb, max_tokens, base_url):
    if provider == "compat":
        if not (model and base_url):
            raise ValueError("compat needs model and base URL")
        url = base_url.rstrip("/") + "/chat/completions"
    else:
        url = "https://api.openai.com/v1/chat/completions"
    headers = {"Authorization": f"Bearer {api_key}"}
    if provider == "compat":
        headers["api-subscription-key"] = api_key
    tools = [{"type": "function", "function": {"name": n, "description": d, "parameters": s}}
             for n, (d, s) in _specs(tb).items()]
    msgs = [{"role": "system", "content": system}, {"role": "user", "content": prompt}]
    for i in range(MAX_ROUNDS + 1):
        body = {"model": model, "messages": msgs}
        if i < MAX_ROUNDS:
            body["tools"] = tools
        if provider == "compat":
            body["max_tokens"] = max_tokens or int(os.environ.get("OPENAI_COMPAT_MAX_TOKENS") or 16000)
        r = requests.post(url, headers=headers, timeout=300, json=body)
        _check(r)
        ch = r.json()["choices"][0]
        m = ch["message"]
        if m.get("tool_calls"):
            msgs.append(m)
            for c in m["tool_calls"]:
                try:
                    a = json.loads(c["function"].get("arguments") or "{}")
                except json.JSONDecodeError:
                    a = {}
                msgs.append({"role": "tool", "tool_call_id": c["id"], "content": tb.run(c["function"]["name"], a)})
            continue
        if not (m.get("content") or ""):
            raise RuntimeError("empty reply" + (" (token limit)" if ch.get("finish_reason") == "length" else ""))
        return m["content"]
    raise RuntimeError("tool rounds exhausted")


def _gemini(api_key, model, system, prompt, tb, max_tokens):
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    decl = [{"name": n, "description": d, "parameters": s} for n, (d, s) in _specs(tb).items()]
    # Gemini rejects empty-property object schemas
    for dd in decl:
        if not dd["parameters"].get("properties"):
            dd.pop("parameters")
    contents = [{"role": "user", "parts": [{"text": prompt}]}]
    for i in range(MAX_ROUNDS + 1):
        body = {"systemInstruction": {"parts": [{"text": system}]}, "contents": contents,
                "generationConfig": {"maxOutputTokens": max_tokens}}
        if i < MAX_ROUNDS:
            body["tools"] = [{"functionDeclarations": decl}]
        r = requests.post(url, headers={"x-goog-api-key": api_key}, timeout=300, json=body)
        _check(r)
        content = r.json()["candidates"][0]["content"]
        calls = [p["functionCall"] for p in content.get("parts", []) if "functionCall" in p]
        if calls:
            contents.append(content)
            contents.append({"role": "user", "parts": [
                {"functionResponse": {"name": c["name"], "response": {"result": tb.run(c["name"], c.get("args") or {})}}}
                for c in calls]})
            continue
        return "".join(p.get("text", "") for p in content.get("parts", []))
    raise RuntimeError("tool rounds exhausted")
