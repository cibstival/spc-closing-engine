
""
import json, os, datetime as dt

PRICES = {
    "claude-opus-5-6":   dict(inp=4.00, cw=5.00, cr=0.20, out=20.00),
    "claude-sonnet-5-6": dict(inp=2.00, cw=2.50, cr=0.10, out=10.00),
    "claude-opus-5-5":   dict(inp=4.00, cw=5.00, cr=0.20, out=20.00),
    "claude-sonnet-5-5": dict(inp=2.00, cw=2.50, cr=0.10, out=10.00),
    "claude-haiku-5-5":  dict(inp=0.10, cw=0.125, cr=0.01, out=0.50),
}
HAIKU_LONG = dict(inp=0.50, cw=0.625, cr=0.05, out=2.50)

class BudgetExceeded(Exception):
    pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LEDGER = os.environ.get("SPC_API_LEDGER") or os.path.join(ROOT, "결과", "_API월장부.jsonl")

def credit_cfg():
    ""
    try:
        c = json.load(open(os.path.join(ROOT, "설정.json"), encoding="utf-8")).get("크레딧_기준")
        return c if c and float(c.get("잔액_USD", 0)) > 0 else None
    except Exception:
        return None

def ledger_usd_since(since):
    ""
    t = 0.0
    try:
        for line in open(LEDGER, encoding="utf-8"):
            try:
                r = json.loads(line)
            except ValueError:
                continue
            if str(r.get("시각", "")) > since:
                t += float(r.get("usd", 0) or 0)
    except OSError:
        pass
    return t

def credit_left():
    ""
    c = credit_cfg()
    if not c:
        return None
    exp = str(c.get("만료일", "9999-12-31"))
    return float(c["잔액_USD"]) - ledger_usd_since(str(c.get("기준시각", ""))), float(c["잔액_USD"]), f"{dt.date.today():%Y-%m-%d}" > exp

def price(model, prompt_tokens=0):
    if model not in PRICES:
        raise KeyError(f"단가 미등록 모델: {model} - api/budget.py PRICES에 추가")
    if model.startswith("claude-haiku-5-5") and prompt_tokens > 100_000:
        return HAIKU_LONG
    return PRICES[model]

def usd(model, inp=0, cw=0, cr=0, out=0):
    p = price(model, inp + cw + cr)
    return (inp * p["inp"] + cw * p["cw"] + cr * p["cr"] + out * p["out"]) / 1_000_000

class Budget:
    def __init__(self, path, cap_krw=2000, fx=1450, vat=True):
        self.path = path
        self.cap = float(cap_krw)
        self.krw_per_usd = float(fx) * (1.1 if vat else 1.0)
        self.run_mock = []
        self.d = {"상한_원": self.cap, "원per달러(부가세 포함)": self.krw_per_usd, "사용_원": 0.0, "호출": []}
        if os.path.exists(path):
            try:
                old = json.load(open(path, encoding="utf-8"))
                self.d["사용_원"] = float(old.get("사용_원", 0))
                self.d["호출"] = old.get("호출", [])
            except Exception:
                pass

    @property
    def used(self):
        return self.d["사용_원"]

    @property
    def left(self):
        return max(0.0, self.cap - self.used)

    def krw(self, model, **tok):
        return usd(model, **tok) * self.krw_per_usd

    def worst(self, model, in_tokens, max_tokens, cache=False):
        ""
        if cache:
            return self.krw(model, cw=in_tokens, out=max_tokens)
        return self.krw(model, inp=in_tokens, out=max_tokens)

    def check(self, task, model, in_tokens, max_tokens, cache=False):
        w = self.worst(model, in_tokens, max_tokens, cache)
        cl = credit_left()
        if cl is not None:
            left_usd, base, expired = cl
            c = credit_cfg()
            if expired:
                raise BudgetExceeded(f"[0원 멈춤] 프로모션 크레딧 만료({c.get('만료일')}) - 유료 호출 안 함(카드 결제 0)")
            if left_usd - w / self.krw_per_usd < base * float(c.get("멈춤_비율", 0.10)):
                raise BudgetExceeded(f"[0원 멈춤] 남은 프로모션 크레딧 US${left_usd:,.2f} - 이번 호출 뒤 기준 잔액 US${base:,.2f}의 "
                                     f"{float(c.get('멈춤_비율', 0.10)):.0%} 아래가 됨 - 유료 호출 안 함(카드 결제 0)")
        if self.used + w > self.cap:
            raise BudgetExceeded(f"{task}: 예상 최대 {w:,.0f}원 > 남은 예산 {self.left:,.0f}원(상한 {self.cap:,.0f}원) - 호출 안 함")
        return w

    def record(self, task, model, usage, cached=False, mock=False, note="", est=None):
        u = usage or {}
        tok = dict(inp=u.get("input_tokens", 0) or 0, cw=u.get("cache_creation_input_tokens", 0) or 0,
                   cr=u.get("cache_read_input_tokens", 0) or 0, out=u.get("output_tokens", 0) or 0)
        won = 0.0 if (cached or mock) else self.krw(model, **tok)
        self.d["사용_원"] = round(self.used + won, 2)
        self.d["호출"].append({"시각": f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}", "작업": task, "모델": model,
                              "토큰": tok, "원": round(won, 2),
                              "구분": "캐시(재사용·무료)" if cached else ("모의(키 없음·청구 없음)" if mock else "실제"),
                              "메모": note})
        if mock and est is not None:
            self.run_mock.append((task, est))
        self.save()
        if won > 0:
            try:
                os.makedirs(os.path.dirname(LEDGER), exist_ok=True)
                with open(LEDGER, "a", encoding="utf-8") as fo:
                    fo.write(json.dumps({"시각": self.d["호출"][-1]["시각"], "작업": task, "모델": model, "원": round(won, 2),
                                         "usd": round(usd(model, **tok), 6), "원장": os.path.relpath(os.path.abspath(self.path), ROOT)},
                                        ensure_ascii=False) + "\n")
            except OSError:
                pass
        return won

    def extend(self, new_cap, reason=""):
        ""
        new_cap = float(new_cap)
        if new_cap <= self.cap:
            return False
        self.d.setdefault("연장", []).append({"시각": f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}", "전_상한_원": self.cap,
                                              "새_상한_원": new_cap, "연장_때_사용_원": round(self.used, 2), "사유": reason})
        self.cap = new_cap
        self.d["상한_원"] = new_cap
        self.save()
        return True

    def save(self):
        os.makedirs(os.path.dirname(os.path.abspath(self.path)), exist_ok=True)
        json.dump(self.d, open(self.path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    def summary(self):
        by = {}
        for c in self.d["호출"]:
            if c.get("구분", "").startswith("모의"):
                continue
            k = f"{c['작업']} ({c.get('구분', '실제')[:2]})"
            by.setdefault(k, [0, 0.0])
            by[k][0] += 1
            by[k][1] += c["원"]
        return by
