
""
from api import llm
from api.budget import BudgetExceeded

SYSTEM = """당신은 대한민국 공인회계사(감사·검토 담당)다. 아래 자동 결산 결과를 검토자가 먼저 볼 순서로 정리한다.
규칙:
1. 아래 글에 있는 사실만 쓴다. 숫자는 글에 있는 그대로 옮긴다. 새 숫자·새 사실·추정을 만들지 않는다.
2. '중요'(재무제표 금액·공시에 영향, 금액 큰 순) → '확인'(사람 입력·판단) → '참고' 순.
3. 각 줄은 한 문장, 무엇을 어디서 확인할지 적는다.
4. 수탁사·기장 대행에 요청할 자료가 있으면 '요청자료'에 적는다."""

SCHEMA = {"type": "object", "properties": {
    "한줄요약": {"type": "string"},
    "중요": {"type": "array", "items": {"type": "string"}},
    "확인": {"type": "array", "items": {"type": "string"}},
    "참고": {"type": "array", "items": {"type": "string"}},
    "요청자료": {"type": "array", "items": {"type": "string"}}},
    "required": ["한줄요약", "중요", "확인", "참고", "요청자료"]}

def run(B, model, summary_text, cache_dir):
    try:
        res, st = llm.ask(B, "검토의견", model, SYSTEM, [llm.text_block(summary_text[:60000])], SCHEMA,
                          max_tokens=4000, cache_dir=cache_dir)
    except BudgetExceeded as e:
        return None, str(e)
    return res, st
