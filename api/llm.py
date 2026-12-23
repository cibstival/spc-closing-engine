
""
import base64, hashlib, json, os, re, struct, time

from .budget import Budget, BudgetExceeded

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

def api_key():
    k = os.environ.get("ANTHROPIC_API_KEY")
    if k:
        return k.strip()
    p = os.path.join(HERE, ".env")
    if os.path.exists(p):
        for line in open(p, encoding="utf-8-sig"):
            m = re.match(r"\s*ANTHROPIC_API_KEY\s*=\s*['\"]?([^'\"\s]+)", line)
            if m:
                return m.group(1)
    return None

_CLIENT = None
_NO_SO = set()

class _Fallback(Exception):
    pass

def _strict(s):
    ""
    if isinstance(s, dict):
        s = {k: _strict(v) for k, v in s.items()}
        if s.get("type") == "object":
            s["additionalProperties"] = False
    elif isinstance(s, list):
        s = [_strict(v) for v in s]
    return s

def client():
    global _CLIENT
    if _CLIENT is None and api_key():
        import anthropic
        _CLIENT = anthropic.Anthropic(api_key=api_key(), max_retries=4, timeout=600)
    return _CLIENT

def text_block(s, cache=False):
    b = {"type": "text", "text": s}
    if cache:
        b["cache_control"] = {"type": "ephemeral"}
    return b

def _png_size(data):
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", data[16:24])
    return None

def image_block(path_or_bytes, media="image/png"):
    data = open(path_or_bytes, "rb").read() if isinstance(path_or_bytes, str) else path_or_bytes
    if isinstance(path_or_bytes, str):
        ext = os.path.splitext(path_or_bytes)[1].lower()
        media = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp"}.get(ext, "image/png")
    b = {"type": "image", "source": {"type": "base64", "media_type": media, "data": base64.b64encode(data).decode()}}
    sz = _png_size(data)
    b["_est"] = int((sz[0] * sz[1] / 750) * 1.35) if sz else 2200
    return b

def pdf_block(path):
    data = open(path, "rb").read()
    n = max(1, len(re.findall(rb"/Type\s*/Page[^s]", data)))
    return {"type": "document", "source": {"type": "base64", "media_type": "application/pdf",
                                           "data": base64.b64encode(data).decode()}, "_est": n * 3000}

def _strip(blocks):
    return [{k: v for k, v in b.items() if k != "_est"} for b in blocks]

def est_tokens(system, blocks, schema):
    ""
    n = len(system) + len(json.dumps(schema, ensure_ascii=False))
    for b in blocks:
        n += len(b.get("text", "")) if b["type"] == "text" else 0
    est = int(n * 1.05) + sum(b.get("_est", 0) for b in blocks if b["type"] != "text") + 400
    return est

def count_tokens(model, system, blocks, schema):
    c = client()
    if not c:
        return None
    try:
        r = c.messages.count_tokens(model=model, system=system, messages=[{"role": "user", "content": _strip(blocks)}])
        return r.input_tokens + len(json.dumps(schema, ensure_ascii=False)) + 200
    except Exception:
        return None

def _ascii_schema(schema):
    fwd, back = {}, {}

    def name(k):
        if re.fullmatch(r"[A-Za-z0-9_.-]{1,64}", k):
            return k
        if k not in fwd:
            fwd[k] = f"f{len(fwd)}"
            back[fwd[k]] = k
        return fwd[k]

    def walk(s):
        if not isinstance(s, dict):
            return s
        s = dict(s)
        if "properties" in s:
            s["properties"] = {name(k): dict(walk(v), description=(k + (" - " + v["description"] if isinstance(v, dict) and v.get("description") else "")))
                               for k, v in s["properties"].items()}
        if "required" in s:
            s["required"] = [name(k) for k in s["required"]]
        if "items" in s:
            s["items"] = walk(s["items"])
        return s
    return walk(schema), back

def _unmap(x, back):
    if isinstance(x, dict):
        return {back.get(k, k): _unmap(v, back) for k, v in x.items()}
    if isinstance(x, list):
        return [_unmap(v, back) for v in x]
    return x

def ask(B: Budget, task, model, system, blocks, schema, max_tokens=4000, cache_dir=None, note=""):
    ""
    key_src = json.dumps([model, system, _strip(blocks), schema, max_tokens], ensure_ascii=False, sort_keys=True)
    h = hashlib.sha256(key_src.encode("utf-8")).hexdigest()[:32]
    cp = os.path.join(cache_dir, f"{h}.json") if cache_dir else None
    if cp and os.path.exists(cp):
        d = json.load(open(cp, encoding="utf-8"))
        B.record(task, model, d.get("usage"), cached=True, note=note)
        return d["result"], "캐시"
    schema, back = _ascii_schema(schema)
    n_in = count_tokens(model, system, blocks, schema) or est_tokens(system, blocks, schema)
    worst = B.check(task, model, n_in, max_tokens, cache=True)
    c = client()
    if not c:
        B.record(task, model, {"input_tokens": n_in, "output_tokens": 0}, mock=True, est=worst,
                 note=f"{note} 예상 입력 {n_in:,}토큰, 최대 {worst:,.0f}원".strip())
        return None, f"모의(키 없음) - 예상 입력 {n_in:,}토큰, 최대 {worst:,.0f}원"
    t0 = time.time()
    try:
        if model in _NO_SO:
            raise _Fallback()
        r = c.messages.create(model=model, max_tokens=max_tokens,
                              system=[{"type": "text", "text": system, "cache_control": {"type": "ephemeral"}}],
                              messages=[{"role": "user", "content": _strip(blocks)}],
                              output_config={"format": {"type": "json_schema", "schema": _strict(schema)}})
        mode = "so"
    except _Fallback:
        r, mode = None, "tool"
    except Exception as e:
        if getattr(e, "status_code", None) == 400 and ("output_config" in str(e) or "format" in str(e) or "schema" in str(e)):
            _NO_SO.add(model)
            r, mode = None, "tool"
        else:
            raise
    if r is None:
        r = c.messages.create(model=model, max_tokens=max_tokens,
                              system=[{"type": "text", "text": system, "cache_control": {"type": "ephemeral"}}],
                              messages=[{"role": "user", "content": _strip(blocks)}],
                              tools=[{"name": "answer", "description": "결과를 이 꼴로 낸다", "input_schema": schema}],
                              tool_choice={"type": "tool", "name": "answer"})
    usage = {k: getattr(r.usage, k, 0) or 0 for k in ("input_tokens", "cache_creation_input_tokens",
                                                       "cache_read_input_tokens", "output_tokens")}
    won = B.record(task, model, usage, note=note)
    if mode == "so":
        txt = "".join(getattr(b, "text", "") for b in r.content if getattr(b, "type", "") == "text")
        try:
            out = json.loads(txt)
        except Exception:
            out = None
    else:
        out = next((b.input for b in r.content if getattr(b, "type", "") == "tool_use"), None)
    out = _unmap(out, back) if out is not None else None
    if r.stop_reason == "max_tokens":
        note2 = "출력 길이 한도에 걸림(결과 일부 잘렸을 수 있음)"
    else:
        note2 = ""
    if out is None and cache_dir:
        os.makedirs(cache_dir, exist_ok=True)
        open(os.path.join(cache_dir, f"_깨진답_{h}.txt"), "w", encoding="utf-8").write(
            "\n".join(str(getattr(b, "text", "") or getattr(b, "input", "")) for b in r.content))
        note2 = (note2 + " / " if note2 else "") + "답 꼴이 깨져 버림"
    if cp and out is not None and r.stop_reason != "max_tokens":
        os.makedirs(cache_dir, exist_ok=True)
        json.dump({"task": task, "model": model, "usage": usage, "result": out, "초": round(time.time() - t0, 1)},
                  open(cp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return out, f"실제 {won:,.1f}원" + (f" - {note2}" if note2 else "")
