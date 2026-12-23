
""
import os, sys, shutil, importlib, json

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

def main():
    print(f"python {sys.version.split()[0]} ({sys.executable})")
    for m in ("anthropic", "openpyxl", "xlrd", "fitz", "win32com.client"):
        try:
            x = importlib.import_module(m)
            print(f"  {m}: {getattr(x, '__version__', 'OK')}")
        except Exception as e:
            print(f"  {m}: 없음 ({type(e).__name__})")
    from api import llm, evidence
    k = llm.api_key()
    print(f"API 키: {'있음' if k else '없음'}" + (f" (.env, 길이 {len(k)}자)" if k else ""))
    so = evidence._soffice()
    print(f"LibreOffice: {so if so and os.path.exists(so) else '없음'}")
    print(f"HTTPS_PROXY: {'설정됨' if os.environ.get('HTTPS_PROXY') or os.environ.get('https_proxy') else '없음'}")
    if "--no-call" in sys.argv or not k:
        return 0
    try:
        import anthropic
        c = anthropic.Anthropic(api_key=k, max_retries=1, timeout=60)
        model = json.load(open(os.path.join(HERE, "설정.json"), encoding="utf-8"))["모델"]["판단"]
        r = c.messages.create(model=model, max_tokens=1, messages=[{"role": "user", "content": "1"}])
        print(f"API 호출: 성공 (모델 {r.model}, 입력 {r.usage.input_tokens}토큰, 출력 {r.usage.output_tokens}토큰)")
        from agent import accountant
        r = c.messages.create(model=accountant.MODEL, max_tokens=300, system=[{"type": "text", "text": "도구 '확인'을 한 번 부른다.", "cache_control": {"type": "ephemeral"}}],
                              tools=[{"name": "확인".encode("ascii", "ignore").decode() or "check", "description": "확인", "input_schema": {"type": "object", "properties": {"ok": {"type": "boolean"}}, "required": ["ok"]}}],
                              messages=[{"role": "user", "content": "ok=true로 도구를 불러라"}])
        print(f"회계사 모델 호출: 성공 (모델 {r.model}, 멈춘 까닭 {r.stop_reason}, 도구 {[b.name for b in r.content if b.type == 'tool_use']}, 출력 {r.usage.output_tokens}토큰)")
        return 0
    except Exception as e:
        msg = str(e).replace(k, "***")[:300]
        print(f"API 호출: 실패 {type(e).__name__}: {msg}")
        return 2

if __name__ == "__main__":
    sys.exit(main())
