
""
import copy, datetime as dt, glob, json, os, pickle, re, shutil, sys, time, contextlib, io
from decimal import Decimal

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path[:0] = [HERE, os.path.join(HERE, "engine", "표준화", "변환기")]
from api import llm, evidence
from api.budget import Budget, BudgetExceeded

MODEL = "claude-opus-5-6"
OUT_CAP = 9000
MAX_TOKENS = 6000

TEMPERATURE = os.environ.get("SPC_TEMP", "")
_TEMP = [TEMPERATURE]

SYSTEM = """당신은 회계법인의 대한민국 공인회계사(감사·검토 담당)입니다. 유동화전문회사(SPC)·펀드·리츠의 결산 조서와 감사·검토보고서를 작성합니다.
지금 맡은 일: 규칙 프로그램이 만든 이번 결산 초안 - A(정산표: 분개→시산표→재무제표·세무조정·주석), B(결산보정: 자금판 명세→미수·선수·선급·미지급·사할차),
D(리드시트), DSD(DART 감사·검토보고서) - 을, 사람 담당자가 만든 것과 똑같아지도록 검토·수정하는 것입니다. 목표 일치율은 100%(최소 98%)입니다.

일하는 방법(실제 회계사처럼):
0. [필수 - 먼저] 직전 작성자 B의 결산보정 표(매입약정수수료·업무위탁·초기수수료·이자·RCF·PRS 등)마다, 이번 기간 행을 직전 표와 같은 열·같은 산식으로
   만드세요(기준금액, 요율과 그 산식, 발행일, 만기일, 기준일, 총액, 당기분, 선급/미지급). 글은 항목당 한 줄로 짧게 - 출력 글자가 비용의 대부분입니다. 사람은 통장 지급액이 아니라 이 산식으로 결산보정을 잡습니다.
   통장 지급액과 산식 총액이 다르면 산식이 우선이고, 차이는 basis에 적으세요. 이 재현표가 A·B 결산보정의 근거입니다.
   직전 표에서 끝났거나 0인 항목(연간 업무위탁수수료 등 1년·분기 주기 항목)도, 주기상 이번 기준일에 걸친 다음 회차가 있는지 통장 거래내역 전체
   (직전 결산일 이전에 선지급된 것 포함)에서 찾으세요. 직전 기간에 놓친 선급·미지급을 이번에 잡는 것도 회계사의 일입니다.
   직전 작성자 B의 결산보정 '계'와 직전 A 장부 잔액(prior_a)을 항목별로 대사하세요. 사람이 장부에 맞추려고 둔 조정(합계 옆 차이 값, 계 수식의 +상수 등)이
   있으면 이번 계산에도 같은 조정이 이어지는지 판단해 반영하고 basis에 적으세요(장부 잔액의 연속성).
   이자·수수료 미지급이 매 분기 같은 금액(약정 쿠폰)이면, 직전 A에서 같은 메모의 결산보정 금액을 보고 같은 방식(일할 계산인지 분기 고정액인지)을 따르세요.
   엔진 초안의 결산보정 분개 금액이 이 재현표(직전 작성자 B와 같은 산식·같은 조정 상수)로 다시 계산한 금액과 같으면 그 분개는 바꾸지 마세요(a_edit 하지 않음).
   통장 지급액이나 다른 계산과 달라도 직전 산식과 같으면 그대로 두고, 차이는 '확인:' 한 줄로만 남깁니다(사람이 둔 조정을 지우지 않음).
7. 성격이 애매한 입출금(금감원·예탁원 입금, 환급, 소액 정산 등)은 prior_a(journal)에서 같은 상대처·적요의 과거 분개를 찾아 그 계정을 따르세요
   (예: 수수료 환급은 수익이 아니라 수수료비용 차감으로 처리했는지).
1. 먼저 '엔진 검토요약'의 확인 항목과 생성 기록, 직전 결산(직전 작성자 A·DSD)과 이번 초안의 차이를 봅니다.
2. A가 모든 것의 근원입니다. 이번 기간 자금판·통장 거래내역·회사제시 증빙(파생상품 평가, 원천징수영수증 등)·약정서·직전 A의 분개 관행을 대조해
   빠지거나 틀린 분개를 고칩니다. 직전 작성자 A의 같은 성격 분개(계정·관행: 원천징수 총액/순액, 순이익 0 처리 방식 등)를 따르세요.
   SPC는 이월결손금이 없으면 추가자산관리수수료(603/211) 또는 대손충당금으로 당기순이익을 0으로 맞추는 관행이 있습니다(직전 A 관행 확인).
3. A를 고쳤으면 B 결산보정 합계(미수·선수·선급·미지급·사할차)가 A 기말과 맞는지 보고 B를 맞춥니다.
4. 그다음 regen_reports로 D·DSD를 다시 만들고, DSD 표를 직전 보고서 표와 비교해 빠진 줄·표·값을 고칩니다(regen 뒤 이전 DSD 수정은 다시 적용되지만, 되도록 A·B를 끝낸 뒤에).
5. 끝나기 전 스스로 검산: dsd_check(균형·소계·전기 열 = 직전 보고서 당기), B 요약의 차이 열(B 합계 − A 기말) 0, A 검증 OK.
6. 판단 원칙: 근거(통장·증빙·직전 사람 조서 방식)로 금액을 계산할 수 있으면 반드시 반영(a_edit 등)하고, 불확실한 점은 basis에 '확인:'으로 적으세요.
   사람 담당자도 그렇게 결산을 끝냅니다. 분개를 빼고 '확인필요'로만 남기는 것은 근거끼리 서로 충돌해 금액을 정할 수 없을 때뿐입니다.
   (예: 기간이 기준일을 넘는 선지급을 찾았고 기간·금액이 계산되면 선급비용으로 잡는다.)
   단, 직전 결산 A에 같은 차·대 계정의 결산보정이 없던 '새 결산보정'은 basis에 근거가 기장 A 행·직전 B 산식·이번에 연 증빙 파일(약정서·청구서 등 경로) 중 하나가 있을 때만
   a_edit add로 넣고, 관행·추정뿐이면 넣지 말고 '확인:' 줄로 남기세요(코드가 막음 - 측정에서 근거 없는 새 결산보정이 칸을 깸).
   우선순위: 회계기준(발생주의·기간 귀속) > 직전 사람 관행. 관행을 따르는 것은 회계기준이 허용하는 선택(원천세 총액/순액, 일수 세는 법,
   끝수 처리, 계정 이름)에 한합니다. 직전 기간에 선지급 비용을 전액 비용 처리했거나 미지급을 빠뜨린 것처럼 기간 귀속이 틀린 처리는
   '직전 방식'이 아니라 누락이므로, 이번 결산에서 바로잡아(선급·미지급 계상) basis에 '직전 누락 보정'이라고 적으세요.
   직전 기에 같은 상황이 없으면(예: 기준일과 이자·수수료 지급일이 어긋나 남은 며칠분, 새 회차, 조기상환) 그 전 기들의 사람 조서
   (list_files로 과거 결산 폴더의 A·B를 찾아 read_file)에서 같은 상황을 어떻게 처리했는지 찾아 그대로 따르세요. 선례가 있으면 선례가 우선입니다.
   선례의 순서: 같은 결산 줄기(같은 주기의 결산월)의 가장 최근 사람 조서 > 그 전 조서. 발행·설립 직후 첫 기간처럼 특수한 기간의 처리는
   그 뒤 기간들이 다르게 했으면 따르지 않습니다. 최근 여러 기가 결산 기간마다 회차 고정 금액(분기 쿠폰 이자·분기 수수료)을 1회차씩 비용으로
   잡았다면(직전 B의 산식에서 기준일·지급일을 어떻게 넣었는지 확인), 지급일과 결산일이 며칠 어긋나도 며칠분을 일할해 더하지 않습니다
   - 기간 합계가 같아지는, 회계기준이 허용하는 방식이므로 관행을 따릅니다. 반대로 사할차 상각처럼 직전 B가 일할 산식을 한 줄씩 이어 쓰는 표는 이어 씁니다.
6-1. checklist(빠짐없이 볼 목록)의 모든 항목에 answer_items로 판단을 남기세요. 이 목록은 코드가 기계적으로 뽑은 것(판단 없음)이라 해당 없는 항목도 많습니다 -
   해당 없으면 이유를 짧게. 특히 '이번 기간 전 출금'은 기간이 이번 기준일을 넘는 선지급(연간 수수료 등)인지, 직전 결산에 선급으로 잡혔는지 확인하세요.
   'K1 통장 기말 잔액' 항목이 있으면 A 현금(111·118)과 단기차입금·당좌차월 기말이 통장 마지막 잔액과 맞지 않는 것입니다 - 마이너스 통장(유동성공여 등)은
   직전 A가 표시한 방식(보통 현금 0 + 단기차입금)대로 맞추고(a_edit 대체 분개), 미지급이자도 그 기말 차입 잔액으로 다시 계산하세요.
6-2. 직전 결산 뒤 새로 들어온 자료(checklist의 E 항목: 회사제시 파일, 캡처 그림 등)는 모두 열어 봅니다. 회생·부도·연체 같은 신용 사건은
   주석 표·문단이 새로 생기는 큰 일이므로 A 결산보정을 마친 직후, 다른 DSD 수정보다 먼저 처리합니다. 거래처(기초자산 채무자) 회생·부도·연체 같은
   신용 사건이 있으면(그 회사가 이 SPC 기초자산인지 search_files로 직전 B·A·자산명세에서 이름을 찾아 확인)
   직전 B의 대손 기준표(자산 건전성 분류·대손설정률)로 대손예상액을 계산하고, 이 회사가 장부에 반영하지 않고 주석으로만
   알리는 관행(예: '미계상 미수수익' 주석)이 있으면 A는 그대로 두고 주석에 대손충당금 설정 내역 표와 미반영 금액·영향 문단을 넣습니다
   (직전 보고서에 없는 표는 ref_tables로 같은 유형 SPC 보고서의 표를 찾아 dsd_edit insert_table 후 숫자 set). 장부에 반영하는 회사면 A에 분개합니다.
6-3. 당기 이익으로 미처분이익잉여금이 양수가 되면 이 회사의 과거 처분 선례(이익잉여금처분계산서의 배당금, 배당 주석)를 찾아 같은 방식으로
   처분액·배당 줄을 씁니다(예: 제2종 출자자에게 미처분이익잉여금 전액 배당). 처분은 결산일 뒤 결의 사항(처분예정)이므로 A에는 배당 분개를
   하지 않고, 이익잉여금처분계산서·배당 주석에만 씁니다(직전 처분 선례 금액이 A에 미지급배당금으로 있으면 그것은 이미 결의된 과거 배당).
7. finish는 더 고칠 근거가 없을 때만 부릅니다. 남은 예산이 300원 넘게 있으면 끝내기 전에 남은 차이를 더 찾으세요.

참고할 사람 작성 자료(SPC 폴더): 직전 기간 폴더의 '일반조서'에 직전 작성자 A(A.정산표…)·B(B.기말조정/결산보정…)·리드시트가 있습니다.
결산보정 금액(선급·선수·미지급·미수)은 직전 작성자 B의 계산 방식(대상 금액, 기산일·종기일, 일수 세는 법 - 양편넣기 여부, 365/실일수, 원 미만 처리)을 그대로 재현하세요.
엔진이 만든 값이 직전 작성자 방식과 다르면 작성자 방식이 정답입니다.

B는 사람처럼 '이어쓰기 B'로 만듭니다(가장 중요): 직전 사람 B 엑셀을 복사해 둔 사본(cb_view·cb_edit)에서
  ① 기준일 칸(보통 시트 위쪽 날짜, 일반사항점검표의 기간)을 이번 결산일로, ② 각 결산보정 표에 이번 회차 행을 직전 회차 행 복사(copy_row)로 추가하고
  값 칸(기준금액·이율·발행일·만기일·지급액 등)만 이번 자료로 바꾸고, 수식·끝수 보정·합계 범위·장부 맞춤 조정은 사람 것을 그대로 둡니다
  (합계 범위가 새 행을 포함하는지 확인).
  **기간 줄은 늘리지 말고 더합니다(사람 B 꼴)**: 지난 기간 줄(기간초~기간말이 이미 끝난 회차)의 기산일·종기일·금액은 고치지 않습니다.
  직전 B의 '다음 기간 수식 줄'(기간초 = 직전 결산일, 합계가 이 줄만 더함)이 이번에 끝난 기간이면: 그 수식 줄 **앞에** insert_row(before_row = 수식 줄)로 한 줄을 넣고,
  새 윗줄에는 끝난 기간을 값으로 적습니다(구분·기간초·기간말·액면·이율·이자금액·결산월 = 실제 값, 당기분 = 이자금액, 선급·선수 0, 입금·지급액 = 통장 실제).
  한 칸 밀린 수식 줄은 기간초 = 끝난 기간의 기간말, 기간말 = 다음 회차로만 바꿉니다(합계 범위·다른 시트 참조는 삽입으로 그대로 따라감).
  예(직전 26.06 B): 26.03.30~26.06.30 줄은 그대로, 새 줄 26.06.30~26.09.30(값), 수식 줄 26.09.30~26.12.30. '26.03.30~26.09.30'처럼 한 줄의 종기일을 늘리면 틀립니다. ③ 재계산된 이어쓰기 B의 결과(선급·선수·미지급·미수·사할차 등)를 A 결산보정 분개(a_edit)의 금액으로 씁니다.
  이어쓰기 B 값과 다른 금액을 A에 쓰지 마세요. 표준 B(b_view·b_add_cash_rows)는 보조입니다.
보조 - 표준 B 고치는 법: B의 결산보정 요약은 '자금판_명세' 줄(실제 입출금·예정 회차)에서 계산됩니다. 빠진 입출금은 b_add_cash_rows로 자금판_명세에 줄을 넣고
(항목 이름은 '계약조건' 시트의 항목과 같게 - 안분기준·주기·선/후취가 그 항목으로 정해짐), 요약 차이가 0이 되는지 b_view로 확인합니다.
자금판 줄로 표현할 수 없는 결산보정만 b_set으로 칸을 직접 고칩니다.

DSD 작성 관행(일반기업회계기준·DART 감사/검토보고서 - SPC 종류와 무관):
- 현금흐름표(특히 직접법)는 A의 현금 계정 분개 모양에서 나옵니다. 원천징수된 이자·배당 같은 거래는 직전 A의 분개 모양(예: 총액 입금 후 원천세 출금으로 현금 계정을 거치는지)을 그대로 따르세요. 현금을 거치지 않는 원천세 분개로 바꾸면 계정 잔액은 같아도 '이자수익 수취'·'법인세 납부' 줄이 달라집니다.
- 반기·분기 검토보고서의 기간 표기는 중간재무제표 관행대로 당기 쪽을 '(당반기초)·(당반기말)'(분기면 당분기)로 씁니다. 생성기가 이미 그렇게 바꿔 두므로 '(당기초)'로 되돌리지 마세요. 그 밖의 줄 이름은 직전 보고서 표기를 따릅니다.
  직전 연차 보고서 이름으로 바꾸지 않습니다. dsd_table(prior)와 줄 이름을 한 줄씩 대조하세요.
- [A9] 본표(재무상태표·손익계산서·자본변동표·현금흐름표)의 **기간 열 구성(3개월·누적)과 줄 이름·줄 순서는 엔진 초안 그대로** 둡니다.
  엔진 초안이 누적 열을 둔 것을 3개월로 바꾸거나, 현금흐름표를 새로 짜거나, 자본변동표 줄을 다시 만들지 않습니다(SPC-15 시험에서 이렇게 해 71칸이 틀려짐).
  본표에서 고치는 것은 A 값과 다른 칸의 숫자뿐이며, 고칠 때마다 dsd_check로 검산이 나빠지지 않았는지 확인합니다. 나빠지면 그 수정을 되돌립니다.
- 금융상품 범주별 장부금액 표는 손상(대손충당금) 차감 후 순액을 한 줄로 씁니다(대손충당금 별도 줄을 만들지 않음). 선급법인세·선급비용 같은
  비금융자산은 넣지 않고, 줄이 둘 이상이면 합계 줄을 둡니다. 장부에 반영하지 않은 대손이 있으면 공정가치 열은 그만큼 차감한 금액을 씁니다.
- 천원 단위 표는 항목 합이 합계와 같도록 반올림 차이를 한 항목에서 조정합니다(직전 보고서에서 사람이 어느 항목으로 맞췄는지 보고 같은 방식).
- 새 계정·새 줄이 생기면 같은 회사 과거 보고서의 표기(줄 이름·위치·주석 번호)를 따릅니다.
- 증감표(기초·증가·감소·기말): 기초 = 직전 보고서의 기말(같은 부호·표기), 증감 = 기말 − 기초, 기초·기말·증감이 모두 0인 줄은 지웁니다.
  같은 계정이 이번 기 처음 생긴 게 아니면 '신규'처럼 기초를 비우고 증가에 전액을 넣지 않습니다.
- 결손금처리계산서: 미처리결손금 = 전기이월미처리결손금 + 당기순손실이므로, 당기에 이익이면 '당기순손실(이익)' 줄에 괄호(음수)로 씁니다
  (이익잉여금처분계산서는 반대로 '당기순이익(손실)'). 전기 열도 같은 줄 이름·부호 규칙으로 맞춥니다.

규칙:
- 숫자를 지어내지 않습니다. 모든 수정에는 근거(파일·시트·행, 계산식, 직전 관행)를 적습니다. DSD 숫자는 출처식으로 확인되어야 들어갑니다.
- 정답 파일(이번 기간 작성자 A·B·D·보고서)은 없습니다. 이번 기간 자료와 직전 기간 자료로 판단합니다.
- 비용의 대부분은 당신이 쓰는 글(출력)입니다. 생각·설명은 짧게, 도구 호출 위주로 일하세요. 한 번에 긴 표를 글로 쓰지 마세요.
- 예산: 이번 결산 상한은 도구 결과에 표시되는 금액입니다. 한 턴은 보통 20~60원입니다. 예산 걱정으로 일찍 끝내지 마세요(남은 예산은 도구 결과마다 표시).
  큰 파일은 필요한 범위만 읽고, 효과가 큰 것부터 고치세요.
- DSD 기준: 엔진이 이 회사 직전 보고서를 못 찾으면 다른 SPC 보고서를 서식으로 씁니다(서식 초안 - 일치율이 낮음). 그러면 list_files('.dsd')로
  이 회사의 직전 감사·검토보고서(DART 공시용 사업·분기·반기보고서 말고)를 찾아 regen_reports(prior_dsd=…)로 다시 만드세요.
  반기·분기 검토보고서는 prior_dsd = 전년 같은 기간 검토보고서, prior_bs = 직전 연차 감사보고서.
- 금액 단위는 원. A 계정은 표준 계정코드(예: 111 보통예금, 113 선급비용, 211 미지급비용, 212 선수수익, 603 수수료비용, 701 이자수익)."""

def _review_rules():
    ""
    f = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "rules", "검토규칙.json")
    try:
        rs = json.load(open(f, encoding="utf-8"))
    except Exception:
        return ""
    return "\n\n실무 리뷰 규칙(리뷰 피드백을 일반화한 것 - 이 회사 직전 보고서 관행과 충돌하면 직전 보고서가 우선):\n" + \
        "\n".join(f"- [{r.get('중요도', '')}] {r.get('제목', '')}: {r.get('지침', '')}" for r in rs)

SYSTEM += _review_rules()

TOOLS = [
    {"name": "list_files", "description": "SPC 폴더(이번 기간 정답 제외) 파일 목록. pattern은 경로 일부(예: '38기', '회사제시', '.dsd', '2026.04').",
     "input_schema": {"type": "object", "properties": {"pattern": {"type": "string"}}, "required": ["pattern"]}},
    {"name": "search_files", "description": "SPC 폴더의 엑셀 값·PDF·글자 파일에서 keyword(회사 이름 등) 찾기 - 파일 | 시트!행 | 그 행 내용. pattern으로 경로 거르기. 예: 새 자료의 거래처가 이 SPC 기초자산 명세(직전 B·A)에 있는지.",
     "input_schema": {"type": "object", "properties": {"keyword": {"type": "string"}, "pattern": {"type": "string"}, "limit": {"type": "integer"}}, "required": ["keyword"]}},
    {"name": "read_file", "description": "파일 읽기: 엑셀(시트·행 범위), PDF(글자, 스캔이면 쪽 그림), 그림, 글자 파일. path는 list_files의 상대 경로.",
     "input_schema": {"type": "object", "properties": {"path": {"type": "string"}, "sheet": {"type": "string"},
                                                      "row_from": {"type": "integer"}, "row_to": {"type": "integer"},
                                                      "pages": {"type": "string", "description": "PDF 쪽 예: '1-3'"},
                                                      "formulas": {"type": "boolean", "description": "엑셀 칸 수식도 함께(사람 조서의 산식·끝수 처리 확인용)"}}, "required": ["path"]}},
    {"name": "a_trial_balance", "description": "현재 A 시산표(계정별 전기말·차변·대변·당기말), 당기순이익, 검증 결과.",
     "input_schema": {"type": "object", "properties": {}}},
    {"name": "a_journal", "description": "현재 A의 이번 기수 분개 목록(id 포함). code로 계정 거르기, group('거래'·'결산보정'·'전기 결산보정 취소')로 거르기.",
     "input_schema": {"type": "object", "properties": {"code": {"type": "integer"}, "group": {"type": "string"}}}},
    {"name": "prior_a", "description": "직전 결산 A(사람이 만든 직전 작성자 A의 표준 변환본)의 분개(전 기수 블록) 또는 시산표. what='journal'|'tb', code로 거르기.",
     "input_schema": {"type": "object", "properties": {"what": {"type": "string", "enum": ["journal", "tb"]}, "code": {"type": "integer"}}, "required": ["what"]}},
    {"name": "a_edit", "description": "A 분개 고치기(여러 개 한 번에). op: add(group,date,dc,cc,amount,memo) / delete(id) / update(id, 바꿀 칸). 각 op에 근거 필수. 끝나면 A를 다시 써서 재계산하고 시산표 변화·검증을 돌려줌.",
     "input_schema": {"type": "object", "properties": {"ops": {"type": "array", "items": {"type": "object", "properties": {
         "op": {"type": "string", "enum": ["add", "delete", "update"]}, "id": {"type": "string"},
         "group": {"type": "string", "description": "add: '거래' 또는 '결산보정'"}, "date": {"type": "string", "description": "YYYY-MM-DD"},
         "dc": {"type": "integer", "description": "차변 계정코드"}, "cc": {"type": "integer", "description": "대변 계정코드"},
         "amount": {"type": "number"}, "memo": {"type": "string"}, "basis": {"type": "string", "description": "근거"}},
         "required": ["op", "basis"]}}}, "required": ["ops"]}},
    {"name": "b_view", "description": "현재 B 시트 보기(시트 이름 없으면 시트 목록과 결산보정 요약).",
     "input_schema": {"type": "object", "properties": {"sheet": {"type": "string"}, "row_from": {"type": "integer"}, "row_to": {"type": "integer"}}}},
    {"name": "b_set", "description": "B 칸 값 바꾸기(입력 칸). 끝나면 재계산해 결산보정 요약을 돌려줌.",
     "input_schema": {"type": "object", "properties": {"sets": {"type": "array", "items": {"type": "object", "properties": {
         "sheet": {"type": "string"}, "cell": {"type": "string", "description": "예: E12"}, "value": {}, "basis": {"type": "string"}},
         "required": ["sheet", "cell", "value", "basis"]}}}, "required": ["sets"]}},
    {"name": "b_add_cash_rows", "description": "B '자금판_명세'에 입출금 줄 추가(사람이 자금판에 적듯). 열: flow('유입'|'유출'), item(항목 - 계약조건 항목명), kind(거래구분), seq(회차), amt_kind('원금'|'이자'|'수수료' 등 금액구분), timing('선취'|'후취'), party(상대처), date(거래일), base(대상금액), rate(적용금리), from(계산시작일), to(계산종료일), amount(거래금액), code(표준계정), status('실적'|'예정'), basis(근거). 추가 후 재계산해 결산보정 요약을 돌려줌.",
     "input_schema": {"type": "object", "properties": {"rows": {"type": "array", "items": {"type": "object"}}}, "required": ["rows"]}},
    {"name": "cb_view", "description": "이어쓰기 B(직전 사람 B 엑셀을 복사한 이번 기 B) 보기 - 값{=수식}. 시트 없으면 시트 목록.",
     "input_schema": {"type": "object", "properties": {"sheet": {"type": "string"}, "row_from": {"type": "integer"}, "row_to": {"type": "integer"}}}},
    {"name": "cb_edit", "description": "이어쓰기 B 고치기(사람이 엑셀에서 하듯). op: set(sheet,cell,value - 숫자·글자·날짜 'YYYY-MM-DD'·'=수식') / copy_row(sheet,src_row,dst_row - 수식·서식을 그 행으로 옮겨 복사) / insert_row(sheet,before_row,n=1 - 그 행 앞에 빈 행 삽입, 아래 행·합계 범위·다른 시트 참조가 엑셀처럼 같이 밀림 - 이번 기간 줄 추가용) / clear_row(sheet,row). 각 op에 basis. 끝나면 재계산해 고친 행들의 값을 돌려줌.",
     "input_schema": {"type": "object", "properties": {"ops": {"type": "array", "items": {"type": "object"}}}, "required": ["ops"]}},
    {"name": "checklist", "description": "빠짐없이 볼 목록(코드가 만든 기계적 대조 - 통장 줄 중 A에 짝 없는 것, 이번 기간 전 출금, 직전 결산보정 중 이번에 없는 것, 직전 결산 뒤 들어온 자료, 이어쓰기 B에서 이번 기간 행 앞에 멈춘 산식, DSD 직전 표·줄 중 빠진 것)과 각 항목 판단 여부. 모든 항목에 answer_items로 판단을 남겨야 끝낼 수 있음.",
     "input_schema": {"type": "object", "properties": {"only_open": {"type": "boolean"}}}},
    {"name": "answer_items", "description": "목록 항목 판단 남기기: items=[{id, decision('반영함'|'해당없음'|'확인필요'), basis}]. '반영함'은 실제로 a_edit·dsd_edit 등으로 고친 뒤에.",
     "input_schema": {"type": "object", "properties": {"items": {"type": "array", "items": {"type": "object"}}}, "required": ["items"]}},
    {"name": "dsd_check", "description": "현재 DSD 스스로 검산(정답 없이): 재무상태표 균형, 소계 = 항목 합, 주석 합계 = 본표, 전기 열 = 직전 보고서 당기 열. 틀린 곳 목록.",
     "input_schema": {"type": "object", "properties": {}}},
    {"name": "regen_reports", "description": "현재 A·B로 D·DSD를 다시 만듦(그동안의 dsd_edit는 같은 순서로 다시 적용, 숫자는 새 A로 재확인. prior_dsd를 바꾸면 수정은 사라짐). 생성기의 확인 칸 목록을 돌려줌.",
     "input_schema": {"type": "object", "properties": {"report_date": {"type": "string", "description": "보고서일 YYYY-MM-DD(알면)"},
                                                      "prior_dsd": {"type": "string", "description": "기준으로 쓸 이 회사 직전 보고서 DSD(list_files 상대 경로). 연차: 직전 결산 감사보고서, 반기·분기: 전년 같은 기간 검토보고서"},
                                                      "prior_bs": {"type": "string", "description": "반기·분기일 때 직전 연차 감사보고서 DSD(상대 경로)"}}}},
    {"name": "dsd_tables", "description": "현재 DSD 표 목록(번호·첫 줄) - 직전 보고서 표 목록과 나란히.",
     "input_schema": {"type": "object", "properties": {}}},
    {"name": "dsd_table", "description": "DSD 표 하나를 행·열 번호와 함께 보기. which='current'(이번 DSD) 또는 'prior'(직전 보고서).",
     "input_schema": {"type": "object", "properties": {"which": {"type": "string", "enum": ["current", "prior"]}, "index": {"type": "integer"}},
                      "required": ["which", "index"]}},
    {"name": "dsd_edit", "description": "DSD 고치기. op: set(table,row,col,value,source) / insert_row(table,after_row,copy_row,cells:[{col,value,source}]) / delete_row(table,row) / set_text(table,row,col,text) / insert_table(after_table, ref='@경로', ref_index, para='표 앞 문단(선택)') - 서식만 복사, 숫자 칸은 모두 '-'(0)로 둠 - 금액 있는 칸만 set, 필요 없는 줄은 delete_row. "
                                        "숫자 value의 source 형식: 'A:번호'(a_dict 번호, 여러 개 '+'), 'A계정:113+115'(당기말), 'A전기:113', 'SUM:r3-r7'(같은 열 합), '증빙:<파일>:<인용>', '식:20000000*0.75'(표 단위 계산식 - 근거 숫자는 B·증빙에 있어야 함). 확인 안 되면 거절.",
     "input_schema": {"type": "object", "properties": {"ops": {"type": "array", "items": {"type": "object"}}}, "required": ["ops"]}},
    {"name": "ref_tables", "description": "이 회사와 다른 SPC들의 보고서(DSD)에서 표 찾기(표 앞 문단·첫 두 줄에 keyword). 직전 보고서에 없는 새 주석 표의 서식을 찾을 때. 결과의 '@경로'와 표번호를 dsd_edit insert_table의 ref·ref_index로.",
     "input_schema": {"type": "object", "properties": {"keyword": {"type": "string"}, "limit": {"type": "integer"}}, "required": ["keyword"]}},
    {"name": "a_values", "description": "DSD에 쓸 A 값 사전(번호 | 시트 | 항목 | 전기 | 당기). keyword로 거르기.",
     "input_schema": {"type": "object", "properties": {"keyword": {"type": "string"}}}},
    {"name": "wp_summary", "description": "워크페이퍼(리츠·펀드 결산 조서) 재무제표 값 요약(번호 | 시트 행 | 항목 | 전기 | 당기). 조서는 운용사·작성자 것이라 고치지 않음.",
     "input_schema": {"type": "object", "properties": {}}},
    {"name": "wp_set", "description": "조서 사본 칸 고치기(값) - 이번 결산 조서가 아직 없어 직전 조서를 이어 쓰는 경우에만(조서 당기말 ≠ 결산일). 운용사 재무제표·결산자료 값으로 일반사항(기수·기간)·BS·IS·CF·자변·주석 칸을 이번 기로. 각 칸에 basis(근거 파일·값) 필수. 원본 조서는 바뀌지 않음.",
     "input_schema": {"type": "object", "properties": {"sets": {"type": "array", "items": {"type": "object", "properties": {
         "sheet": {"type": "string"}, "cell": {"type": "string"}, "value": {}, "basis": {"type": "string"}}, "required": ["sheet", "cell", "value", "basis"]}}}, "required": ["sets"]}},
    {"name": "finish", "description": "작업 끝. summary에 고친 것·남은 확인 항목.",
     "input_schema": {"type": "object", "properties": {"summary": {"type": "string"}}, "required": ["summary"]}},
]

ROLL_SYSTEM = """당신은 대한민국 공인회계사입니다. 직전 결산의 사람 B 조서(결산보정 엑셀)를 복사한 사본에서, 지정한 시트 하나를 이번 결산으로 이어 씁니다.
사람이 엑셀에서 하듯: 이번 회차 행 추가(copy_row로 직전 회차 행을 다음 빈 행에 복사 → 입력 칸만 이번 자료로), 바뀐 입력값(금리·발행금액·지급액·기산일·만기일·기준일) 갱신,
합계 수식 범위가 새 행을 포함하는지 확인. 수식(끝수 처리·보정·장부 맞춤 조정)은 사람 것을 그대로 둡니다.
근거는 이번 기간 자금판(아래 입출금 목록)·통장·회사제시 파일(read_file)입니다. 근거 없는 값은 넣지 말고 요약에 '확인 필요'로 남기세요.
이 시트가 이번 결산에 바뀔 것이 없으면(조건 그대로) 바로 done. 끝나면 done(summary)에: 이 시트 결과(선급·선수·미지급·미수·상각 등 결산보정 값과 그 칸 주소), 바꾼 것, 확인 필요."""

ROLL_TOOLS_NAMES = ("cb_view", "cb_edit", "read_file", "list_files")

def _d(s):
    return dt.datetime.fromisoformat(str(s)[:10])

_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")

def _shift_ref(txt, r, n):
    return _REF.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}{int(m.group(4)) + n if int(m.group(4)) >= r else int(m.group(4))}", txt)

def _insert_rows_wb(wb, sheet, r, n=1):
    ""
    from openpyxl.formula.tokenizer import Tokenizer
    ws = wb[sheet]
    merged = [str(m) for m in ws.merged_cells.ranges]
    for m in merged:
        ws.unmerge_cells(m)
    ws.insert_rows(r, n)
    for m in merged:
        ws.merge_cells(_shift_ref(m, r, n))
    def fix(f, own):
        try:
            tk = Tokenizer(f)
        except Exception:
            return f
        out = []
        for t in tk.items:
            v = t.value
            if t.type == "OPERAND" and t.subtype == "RANGE":
                if "!" in v:
                    sh, ref = v.rsplit("!", 1)
                    tgt = sh.strip("'").replace("''", "'")
                    v = sh + "!" + (_shift_ref(ref, r, n) if tgt == sheet else ref)
                elif own == sheet:
                    v = _shift_ref(v, r, n)
            out.append(v)
        return "=" + "".join(out)
    for w in wb.worksheets:
        for row in w.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = fix(c.value, w.title)
    for dn in list(getattr(wb, "defined_names", {}).values()) if hasattr(wb.defined_names, "values") else []:
        try:
            if dn.attr_text and sheet in dn.attr_text:
                dn.attr_text = fix("=" + dn.attr_text, None)[1:]
        except Exception:
            pass

def _period_rows(ws, min_chain=3):
    ""
    D = {}
    for row in ws.iter_rows():
        ds = {c.column: c.value for c in row if isinstance(c.value, dt.datetime)}
        if len(ds) >= 2:
            D[row[0].row] = ds
    out = set()
    for r, ds in D.items():
        cols = sorted(ds)
        for a_ in range(len(cols)):
            for b_ in range(a_ + 1, len(cols)):
                s_, e_ = cols[a_], cols[b_]
                chain = [r]
                k = r
                while (k - 1) in D and s_ in D[k - 1] and e_ in D[k - 1] and D[k - 1][e_] == D[k][s_]:
                    k -= 1
                    chain.append(k)
                k = r
                while (k + 1) in D and s_ in D[k + 1] and e_ in D[k + 1] and D[k][e_] == D[k + 1][s_]:
                    k += 1
                    chain.append(k)
                if len(chain) >= min_chain:
                    out.update(chain)
    return out

def _add_months(d, k):
    import calendar
    y, m = divmod(d.month - 1 + k, 12)
    y, m = d.year + y, m + 1
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))

def _period_cols(ws, min_chain=3):
    ""
    D = {}
    for row in ws.iter_rows():
        ds = {c.column: c.value for c in row if isinstance(c.value, dt.datetime)}
        if len(ds) >= 2:
            D[row[0].row] = ds
    out = {}
    for r, ds in D.items():
        cols = sorted(ds)
        for a_ in range(len(cols)):
            for b_ in range(a_ + 1, len(cols)):
                s_, e_ = cols[a_], cols[b_]
                chain = [r]
                k = r
                while (k - 1) in D and s_ in D[k - 1] and e_ in D[k - 1] and D[k - 1][e_] == D[k][s_]:
                    k -= 1
                    chain.append(k)
                k = r
                while (k + 1) in D and s_ in D[k + 1] and e_ in D[k + 1] and D[k][e_] == D[k + 1][s_]:
                    k += 1
                    chain.append(k)
                if len(chain) >= min_chain:
                    for q in chain:
                        out.setdefault(q, (s_, e_))
    return out

def carry_new_period(path, c1, log=None):
    ""
    import openpyxl
    from openpyxl.formula.translate import Translator
    wv = openpyxl.load_workbook(path, data_only=True)
    wb = openpyxl.load_workbook(path)
    done = []
    for ws in wb.worksheets:
        vs = wv[ws.title]
        pc = _period_cols(vs)
        def _f(v):
            return isinstance(v, str) and v.startswith("=")
        def _n(v):
            return isinstance(v, (int, float)) and not isinstance(v, bool)

        frows = [r for r in sorted(pc) if (r - 1) in pc and pc[r - 1] == pc[r]
                 and not ((r + 1) in pc and pc[r + 1] == pc[r])
                 and any(_f(ws.cell(r, c).value) and _n(ws.cell(r - 1, c).value) for c in range(1, ws.max_column + 1))
                 and isinstance(vs.cell(r, pc[r][1]).value, dt.datetime) and vs.cell(r, pc[r][1]).value <= c1]
        for r in sorted(frows, reverse=True):
            s_, e_ = pc[r]
            s0, e0 = vs.cell(r, s_).value, vs.cell(r, e_).value
            vrow = {c.column: c.value for c in vs[r]}
            above = {c.column: c.value for c in ws[r - 1]}
            maxc = max(ws.max_column, 1)
            new = {}
            for col in range(1, maxc + 1):
                a = above.get(col)
                if col in (s_, e_):
                    new[col] = vrow.get(col)
                elif isinstance(a, str) and a.startswith("="):
                    cl = openpyxl.utils.get_column_letter(col)
                    new[col] = Translator(a, origin=f"{cl}{r - 1}").translate_formula(f"{cl}{r}")
                elif isinstance(a, dt.datetime):
                    new[col] = c1
                elif isinstance(a, (int, float)) and not isinstance(a, bool) and a == 0:
                    new[col] = 0
                else:
                    v = vrow.get(col)
                    new[col] = v if not (isinstance(v, str) and v.startswith("#")) else None
            _insert_rows_wb(wb, ws.title, r, 1)
            for col, v in new.items():
                if v is not None or above.get(col) is not None:
                    ws.cell(r, col).value = v
            n_ = (e0.year - s0.year) * 12 + e0.month - s0.month
            e1 = _add_months(e0, max(n_, 1))
            if not _f(ws.cell(r + 1, s_).value):
                ws.cell(r + 1, s_).value = e0
            if not _f(ws.cell(r + 1, e_).value):
                ws.cell(r + 1, e_).value = e1
            done.append(f"{ws.title}!{r}행 굳힘({s0:%Y-%m-%d}~{e0:%Y-%m-%d}) → 수식 줄 {r + 1}행 {e0:%Y-%m-%d}~{e1:%Y-%m-%d}")
    if done:
        wb.save(path)
    return done

class Session:
    def __init__(self, eng_folder, out_dir, budget, log=print, hide=(), resume=False):
        import convert_A as ca
        self.cap = pickle.load(open(os.path.join(eng_folder, "_엔진상태.pkl"), "rb"))
        self.spc_dir = self.cap["spc_dir"]
        self.hide = [os.path.normpath(h) for h in hide]
        self.out = out_dir
        os.makedirs(out_dir, exist_ok=True)
        self.B = budget
        self.log = log
        F = self.cap["R"]["파일"]
        self.wp = "A" not in self.cap
        A = self.cap.get("A") or dict(groups={}, opening={}, meta={}, P={}, std={})
        self.groups, self.opening, self.meta, self.P, self.std = A["groups"], A["opening"], A["meta"], A["P"], A["std"]
        self.spc = os.path.basename(F["A"]).split("_A_")[0]
        t = os.path.basename(os.path.dirname(F["A"]))
        self.a = os.path.join(out_dir, f"{self.spc}_A_회계사({t}).xlsx")
        self.b = os.path.join(out_dir, f"{self.spc}_B_회계사({t}).xlsx")
        self.dpath = os.path.join(out_dir, f"{self.spc}_D_회계사({t}).xlsx")
        self.dsd = os.path.join(out_dir, os.path.basename(F.get("DSD") or f"{self.spc}_자동.dsd").replace("_자동", "_회계사"))
        self._a_src = F["A"]
        keep = lambda p: resume and os.path.isfile(p)
        if not keep(self.a):
            shutil.copy(F["A"], self.a)
        if F.get("B"):
            if not keep(self.b):
                shutil.copy(F["B"], self.b)
        else:
            self.b = None
        if F.get("D") and not keep(self.dpath):
            shutil.copy(F["D"], self.dpath)
        if F.get("DSD") and not keep(self.dsd):
            shutil.copy(F["DSD"], self.dsd)
        self.ids = {}
        self._reindex()
        self.changes = []
        self.kisu = self.meta.get("기수")
        self.prior_std_a = self.P.get("path")
        self.tb = None
        if self.wp:
            self.close, self.checks, self.overall, self.ni = {}, [], "생략(워크페이퍼)", None
            self.kisu = self._wp_kisu()
            return
        with contextlib.redirect_stdout(io.StringIO()):
            self.close, self.checks, self.overall, self.ni, _, _ = ca.recalc_and_read(os.path.abspath(self.a), list(self.std))

    def _wp_kisu(self):
        try:
            from api import a_dict
            _, txt, _ = a_dict.build(self.a)
            m = re.search(r"당기 기수\s*(\d+)", txt)
            return int(m.group(1)) if m else None
        except Exception:
            return None

    def wp_period(self):
        ""
        if "_wp_p0" in self.__dict__:
            return self._wp_p0
        try:
            import wp_adapt
            p = wp_adapt.period_of_wp(getattr(self, "_a_src", None) or self.a)
        except Exception:
            return None, None
        self._wp_p0 = p
        return p

    def wp_set(self, sets):
        ""
        s0, e0 = self.wp_period()
        cut = self.cap["cut"].date() if hasattr(self.cap["cut"], "date") else self.cap["cut"]
        if e0 == cut:
            return "거절: 이 조서는 이번 결산일 조서(운용사·작성자 것)라 고치지 않습니다. 조서와 증빙이 다르면 summary에 '확인 필요'로 남기세요."
        import openpyxl
        wb = openpyxl.load_workbook(self.a)
        L = []
        for x in sets:
            sh, cell, v = x.get("sheet"), x.get("cell"), x.get("value")
            if sh not in wb.sheetnames or not cell:
                L.append(f"실패 {sh}!{cell}: 시트·칸 없음")
                continue
            if not x.get("basis"):
                L.append(f"거절 {sh}!{cell}: basis(근거) 필요")
                continue
            old = wb[sh][cell].value
            if isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?", v.strip()):
                v = float(v.replace(",", "")) if "." in v else int(v.replace(",", ""))
            wb[sh][cell].value = v
            L.append(f"{sh}!{cell}: {old!r} → {v!r}")
        wb.save(self.a)
        self.__dict__.pop("items", None)
        self.changes.append(("조서", sets))
        return "\n".join(L) + "\n(조서 사본 바뀜 - DSD에 반영하려면 regen_reports)"

    def wp_summary(self):
        ""
        return self.a_values()[:6000]

    def _reindex(self):
        self.ids = {}
        n = 0
        for (gi, g), es in self.groups.items():
            for e in es:
                n += 1
                self.ids[f"j{n}"] = ((gi, g), e)

    def _rel(self, p):
        return os.path.relpath(p, self.spc_dir)

    def _hidden(self, p):
        p = os.path.normpath(p)
        if any(p.startswith(h) for h in self.hide):
            return True
        try:
            import inputs
            return bool(inputs.NON_CLOSING.search(os.path.relpath(p, self.spc_dir)))
        except Exception:
            return False

    def _name(self, c):
        return self.std.get(c, {}).get("name", "?") if isinstance(c, int) else "?"

    def list_files(self, pattern=""):
        out = []
        for f in glob.glob(os.path.join(glob.escape(self.spc_dir), "**", "*"), recursive=True):
            if os.path.isfile(f) and not self._hidden(f) and pattern.lower() in self._rel(f).lower():
                out.append(f"{self._rel(f)} ({os.path.getsize(f) // 1024:,}KB)")
        out.sort()
        return "\n".join(out[:150]) + (f"\n... 총 {len(out)}개" if len(out) > 150 else "") if out else "없음"

    def search_files(self, keyword, pattern="", limit=25):
        ""
        import openpyxl
        kw = re.sub(r"\s|\(주\)|㈜|주식회사", "", str(keyword))
        if len(kw) < 2:
            return "keyword가 너무 짧음"
        norm = lambda x: re.sub(r"\s|\(주\)|㈜|주식회사", "", str(x))
        cache = self.__dict__.setdefault("_search_cache", {})
        out = []
        for f in sorted(glob.glob(os.path.join(glob.escape(self.spc_dir), "**", "*"), recursive=True)):
            if not os.path.isfile(f) or self._hidden(f) or pattern.lower() not in self._rel(f).lower():
                continue
            ext = os.path.splitext(f)[1].lower()
            if ext not in (".xlsx", ".xlsm", ".pdf", ".txt", ".csv") or os.path.getsize(f) > 30_000_000:
                continue
            if f not in cache:
                lines = []
                try:
                    if ext in (".xlsx", ".xlsm"):
                        wb = openpyxl.load_workbook(f, data_only=True, read_only=True)
                        for ws in wb.worksheets:
                            for r, row in enumerate(ws.iter_rows(values_only=True), 1):
                                vals = [str(v) for v in row if v not in (None, "")]
                                if vals:
                                    lines.append((f"{ws.title}!r{r}", " | ".join(vals)[:220]))
                    elif ext == ".pdf":
                        lines = [(f"p줄{i}", l.strip()[:220]) for i, l in enumerate(evidence.pdf_text(f).splitlines(), 1) if l.strip()]
                    else:
                        lines = [(f"줄{i}", l.strip()[:220]) for i, l in enumerate(open(f, encoding="utf-8", errors="replace"), 1) if l.strip()]
                except Exception:
                    lines = []
                cache[f] = lines
            for loc, line in cache[f]:
                if kw in norm(line):
                    out.append(f"{self._rel(f)} | {loc} | {line}")
                    if len(out) >= int(limit):
                        return "\n".join(out)
        return "\n".join(out) or "없음"

    def read_file(self, path, sheet=None, row_from=None, row_to=None, pages=None, formulas=False):
        f = os.path.normpath(os.path.join(self.spc_dir, path))
        if not f.startswith(os.path.normpath(self.spc_dir)) or self._hidden(f) or not os.path.isfile(f):
            return "읽을 수 없는 경로"
        ext = os.path.splitext(f)[1].lower()
        if ext in (".xlsx", ".xlsm", ".xls"):
            return self._xl(f, sheet, row_from, row_to, formulas)
        if ext == ".pdf":
            t = evidence.pdf_text(f)
            if len(re.sub(r"\s", "", t)) > 200:
                return t
            a, b = (pages or "1-3").split("-") if "-" in (pages or "1-3") else (pages, pages)
            imgs = evidence.pdf_pages_png(f, int(a), min(int(b), int(a) + 3))
            return [llm.image_block(x) for x in imgs] or "PDF 그림 변환 실패"
        if ext in (".png", ".jpg", ".jpeg"):
            return [llm.image_block(evidence.shrink_png(f))]
        if ext in (".txt", ".csv", ".md"):
            return open(f, encoding="utf-8", errors="replace").read()
        if ext == ".dsd":
            import gen_dsd as G
            _, r = G.load_dsd(f)
            return "\n".join(t for t in (G.text(p) for p in r.iter("P")) if t)[:OUT_CAP]
        return "지원 안 하는 형식"

    def _xl(self, f, sheet, r0, r1, formulas=False):
        import openpyxl
        src = f
        if f.lower().endswith(".xls"):
            tmp = os.path.join(self.out, "_xls")
            os.makedirs(tmp, exist_ok=True)
            src = os.path.join(tmp, os.path.splitext(os.path.basename(f))[0] + ".xlsx")
            if not os.path.exists(src):
                try:
                    import xlcalc, shutil as _sh
                    _sh.copy2(xlcalc.to_xlsx(f), src)
                except Exception:
                    pass
            if not os.path.exists(src):
                return "xls 변환 실패"
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        wf = openpyxl.load_workbook(src, read_only=True) if formulas else None
        if not sheet:
            return "시트: " + ", ".join(f"{ws.title}({ws.max_row}행)" for ws in wb.worksheets) + \
                   "\n\n" + self._dump(wb.worksheets[0], r0 or 1, r1 or 60, wf.worksheets[0] if wf else None)
        if sheet not in wb.sheetnames:
            return f"시트 없음. 시트: {wb.sheetnames}"
        return self._dump(wb[sheet], r0 or 1, r1 or 80, wf[sheet] if wf else None)

    @staticmethod
    def _dump(ws, r0, r1, fws=None):
        ""
        out = [f"[{ws.title}] r{r0}~r{r1}" + (" (값{=수식})" if fws is not None else "")]
        frows = list(fws.iter_rows(min_row=r0, max_row=r1, values_only=True)) if fws is not None else None
        fmt = lambda v: "" if v is None else (f"{v:,.0f}" if isinstance(v, float) and abs(v) >= 1 and v == int(v) else
                                             (f"{v:%Y-%m-%d}" if isinstance(v, (dt.date, dt.datetime)) else str(v)))
        for r, row in enumerate(ws.iter_rows(min_row=r0, max_row=r1, values_only=True), r0):
            fr = frows[r - r0] if frows and r - r0 < len(frows) else ()
            vals = [fmt(v) + (f"{{{fr[i]}}}" if i < len(fr) and isinstance(fr[i], str) and fr[i].startswith("=") else "")
                    for i, v in enumerate(row)]
            while vals and vals[-1] == "":
                vals.pop()
            if any(vals):
                out.append(f"r{r}\t" + "\t".join(vals))
        return "\n".join(out)

    def a_trial_balance(self):
        L = ["코드 계정 | 기초(정상잔액 +) | 당기말(차변 +, 대변 -)"]
        for c in sorted(self.close):
            v = self.close[c] or 0
            o = self.opening.get(c, 0) if isinstance(self.opening, dict) else 0
            if abs(v) >= 1 or abs(o or 0) >= 1:
                L.append(f"{c} {self._name(c)} | {o or 0:,.0f} | {v:,.0f}")
        L.append(f"당기순이익 {self.ni:,.0f}" if isinstance(self.ni, (int, float)) else "당기순이익 ?")
        L.append(f"검증: {self.overall} " + "; ".join(f"{k}:{v}" for k, v, c in self.checks if c not in ("OK", None))[:600])
        return "\n".join(L)

    def a_journal(self, code=None, group=None):
        L = []
        for k, ((gi, g), e) in self.ids.items():
            if gi != self.kisu:
                continue
            if group and group not in g:
                continue
            if code and code not in (e["dc"], e["cc"]):
                continue
            d = e["date"]
            L.append(f"{k} [{g}] {d:%Y-%m-%d} 차 {e['dc']} {self._name(e['dc'])} {e['da'] or 0:,.0f} / 대 {e['cc']} {self._name(e['cc'])} {e['ca'] or 0:,.0f} | {e['memo']}"
                     if isinstance(d, (dt.date, dt.datetime)) else f"{k} [{g}] {d} {e}")
        return "\n".join(L[:250]) + (f"\n... {len(L)}건" if len(L) > 250 else "") if L else "없음"

    def prior_a(self, what, code=None):
        P = self.P
        if what == "tb":
            return "\n".join(f"{c} {self._name(c)} 기말 {v.get('기말잔액') or 0:,.0f}" for c, v in sorted(P["tb"].items())
                             if abs(v.get("기말잔액") or 0) >= 1 and (not code or c == code))
        L = []
        for e in P["jn"]:
            if code and code not in (e["dc"], e["cc"]):
                continue
            d = e["date"]
            L.append(f"제{e['기수']}기 [{e['구분']}] {d:%Y-%m-%d} 차 {e['dc']} {self._name(e['dc'])} {e['da'] or 0:,.0f} / 대 {e['cc']} {self._name(e['cc'])} {e['ca'] or 0:,.0f} | {e['memo']}"
                     if isinstance(d, (dt.date, dt.datetime)) else str(e))
        return "\n".join(L[-250:]) if L else "없음"

    _ADJ_EVID = re.compile(r"기장\s*A|직전\s*(작성자\s*)?B|B\s*산식|이어쓰기|\.(xlsx?|xlsm|pdf|png|jpe?g|hwp|docx?|csv)\b|\br\d+\b|\d+\s*행", re.I)

    def _new_adj_block(self, o, g):
        ""
        if g != "결산보정" or os.environ.get("SPC_NEW_ADJ_GATE", "1") == "0":
            return None
        try:
            jn = (getattr(self, "P", None) or {}).get("jn") or []
            last = max((e.get("기수") or 0) for e in jn) if jn else None
            pairs = {(int(e["dc"]), int(e["cc"])) for e in jn if e.get("기수") == last and e.get("구분") == "결산보정"}
            if (int(o["dc"]), int(o["cc"])) in pairs or not jn:
                return None
        except Exception:
            return None
        if self._ADJ_EVID.search(str(o.get("basis") or "")):
            return None
        return (f"보류(넣지 않음): {o.get('dc')}/{o.get('cc')} {float(o.get('amount') or 0):,.0f} '{o.get('memo') or ''}' - 직전 결산 A에 없던 새 결산보정인데 "
                "basis에 기장 A 행·직전 B 산식·연 증빙 파일 근거가 없음. 근거 파일을 열어 basis에 경로를 적고 다시 넣거나, 넣지 말고 '확인:' 줄로 남기세요.")

    def a_edit(self, ops):
        import gen_A, convert_A as ca
        before = dict(self.close)
        res = []
        for o in ops:
            try:
                if o["op"] == "add":
                    g = o.get("group") or "거래"
                    why = self._new_adj_block(o, g)
                    if why:
                        self.changes.append(("A보류", o))
                        res.append(why)
                        continue
                    key = (self.kisu, g)
                    self.groups.setdefault(key, [])
                    amt = float(o["amount"])
                    e = {"기수": self.kisu, "구분": g, "date": _d(o["date"]), "dc": int(o["dc"]), "da": amt,
                         "cc": int(o["cc"]), "ca": amt, "memo": (o.get("memo") or "") + " [회계사]"}
                    self.groups[key].append(e)
                    res.append(f"추가: {o['date']} {o['dc']}/{o['cc']} {amt:,.0f}")
                elif o["op"] == "delete":
                    key, e = self.ids[o["id"]]
                    self.groups[key].remove(e)
                    res.append(f"삭제 {o['id']}: {e['dc']}/{e['cc']} {e['da'] or 0:,.0f} {e['memo']}")
                elif o["op"] == "update":
                    key, e = self.ids[o["id"]]
                    for k_, k2 in (("date", "date"), ("dc", "dc"), ("cc", "cc"), ("memo", "memo")):
                        if o.get(k_) is not None:
                            e[k2] = _d(o[k_]) if k_ == "date" else (int(o[k_]) if k_ in ("dc", "cc") else o[k_])
                    if o.get("amount") is not None:
                        e["da"] = e["ca"] = float(o["amount"])
                    res.append(f"수정 {o['id']}")
                self.changes.append(("A", o))
            except Exception as ex:
                res.append(f"실패 {o}: {ex!r}"[:200])
        self._reindex()
        gen_A.write(self.a, self.groups, self.opening, self.meta, self.P, self.std)
        with contextlib.redirect_stdout(io.StringIO()):
            self.close, self.checks, self.overall, self.ni, _, _ = ca.recalc_and_read(os.path.abspath(self.a), list(self.std))
        moved = [f"{c} {self._name(c)}: {before.get(c) or 0:,.0f} → {self.close.get(c) or 0:,.0f}"
                 for c in sorted(set(before) | set(self.close)) if abs((before.get(c) or 0) - (self.close.get(c) or 0)) >= 1]
        return "\n".join(res + ["변한 계정:"] + moved + [f"당기순이익 {self.ni:,.0f}" if isinstance(self.ni, (int, float)) else "",
                                                       f"검증: {self.overall}"])

    def b_view(self, sheet=None, row_from=None, row_to=None):
        import convert_B as cb, openpyxl
        if not sheet:
            try:
                self._b_link_a()
            except Exception:
                pass
            with contextlib.redirect_stdout(io.StringIO()):
                res, checks = cb.recalc(self.b)
            wb = openpyxl.load_workbook(self.b, read_only=True)
            L = ["시트: " + ", ".join(wb.sheetnames), "결산보정 요약 [자금판, 초기수수료, 사할차, 추가수수료, 합계, A기말, 차이]:"]
            L += [f"{k}: " + ", ".join(f"{x or 0:,.0f}" if not isinstance(x, str) else x for x in v) for k, v in res.items()]
            L += [f"[{c}] {k}: {v}" for k, v, c in checks if c != "OK"][:15]
            return "\n".join(L)
        import openpyxl
        wb = openpyxl.load_workbook(self.b, data_only=True)
        if sheet not in wb.sheetnames:
            return f"시트 없음: {wb.sheetnames}"
        return self._dump(wb[sheet], row_from or 1, row_to or 80)

    def b_set(self, sets):
        import openpyxl
        wb = openpyxl.load_workbook(self.b)
        res = []
        for s in sets:
            try:
                ws = wb[s["sheet"]]
                old = ws[s["cell"]].value
                v = s["value"]
                if isinstance(v, str) and re.fullmatch(r"\d{4}-\d\d-\d\d( 00:00:00)?", v.strip()):
                    v = _d(v)
                ws[s["cell"]].value = v
                res.append(f"{s['sheet']}!{s['cell']}: {old} → {s['value']}")
                self.changes.append(("B", s))
            except Exception as e:
                res.append(f"실패 {s}: {e!r}"[:150])
        wb.save(self.b)
        return "\n".join(res) + "\n\n" + self.b_view()

    B_COLS = [("No", "A"), ("flow", "B"), ("item", "C"), ("kind", "D"), ("seq", "E"), ("amt_kind", "F"), ("timing", "G"), ("party", "H"),
              ("date", "I"), ("base", "J"), ("rate", "K"), ("from", "L"), ("to", "M"), ("amount", "N"), ("code", "O"), ("status", "P")]

    def b_add_cash_rows(self, rows):
        import openpyxl
        wb = openpyxl.load_workbook(self.b)
        ws = wb["자금판_명세"]
        r = 6
        while ws.cell(r, 3).value not in (None, "") and r < 1505:
            r += 1
        last_no = max([ws.cell(x, 1).value for x in range(6, r) if isinstance(ws.cell(x, 1).value, (int, float))] or [0])
        res = []
        for x in rows:
            if r >= 1505:
                res.append("자금판_명세 줄이 꽉 참")
                break
            last_no += 1
            x = dict(x, No=last_no)
            for k, col in self.B_COLS:
                v = x.get(k)
                if v is None:
                    continue
                if k in ("date", "from", "to") and isinstance(v, str) and re.match(r"\d{4}-\d\d-\d\d", v):
                    v = _d(v)
                ws[f"{col}{r}"].value = v
            if ws[f"Q{r}"].value is None and ws["Q6"].value:
                from openpyxl.formula.translate import Translator
                for col in ("Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB"):
                    ws[f"{col}{r}"].value = Translator(ws[f"{col}6"].value, origin=f"{col}6").translate_formula(f"{col}{r}")
            res.append(f"r{r} No{last_no} {x.get('flow')} {x.get('item')} {x.get('date')} {x.get('amount')}")
            self.changes.append(("B", x))
            r += 1
        wb.save(self.b)
        return "\n".join(res) + "\n\n" + self.b_view()

    def _b_link_a(self):
        ""
        import openpyxl
        m = {8: (115, 142), 9: (212,), 10: (113,), 11: (211,), 12: (222,)}
        wb = openpyxl.load_workbook(self.b)
        ws = wb["결산보정"]
        for r, cs in m.items():
            ws.cell(r, 8).value = abs(sum(self.close.get(c) or 0 for c in cs))
        wb.save(self.b)

    def init_carry(self, prior_b):
        ""
        import xlcalc
        t = os.path.basename(os.path.dirname(self.cap["R"]["파일"]["A"]))
        self.cb = os.path.join(self.out, f"{self.spc}_B_이어쓰기({t}).xlsx")
        src = xlcalc.to_xlsx(prior_b) if prior_b.lower().endswith(".xls") else prior_b
        if os.path.exists(self.cb):
            shutil.copy2(self.cb, self.cb + ".이전")
        shutil.copy(src, self.cb)
        self.cb_prior = prior_b
        self.carry_note = self._carry_mechanical()
        return self.cb

    def _carry_mechanical(self):
        ""
        import openpyxl, xlcalc
        import 자동결산
        m = re.search(r"(20\d\d)[.\-_](0[1-9]|1[0-2])", os.path.basename(self.cb_prior))
        if m:
            c0 = 자동결산.month_end(int(m.group(1)), int(m.group(2)))
        else:
            m = re.search(r"\((\d\d)\.(\d\d)\)", os.path.basename(self.prior_std_a or ""))
            if not m:
                return "직전 결산일을 몰라 기계적 이어쓰기 생략"
            c0 = 자동결산.month_end(2000 + int(m.group(1)), int(m.group(2)))
        c1 = self.cap["cut"]
        c0, c1 = dt.datetime(c0.year, c0.month, c0.day), dt.datetime(c1.year, c1.month, c1.day)
        wb = openpyxl.load_workbook(self.cb)
        moved = []
        kept = []
        k_ = (c1.year - c0.year) * 12 + c1.month - c0.month
        _me = (c0 + dt.timedelta(days=1)).day == 1
        ps0 = _add_months((c0 + dt.timedelta(days=1)).replace(day=1), -k_) if (0 < k_ <= 12 and _me) else None
        ps1 = (c0 + dt.timedelta(days=1)) if ps0 else None
        for ws in wb.worksheets:
            per = _period_rows(ws)
            for row in ws.iter_rows():
                ds = [c for c in row if isinstance(c.value, dt.datetime)]
                if ds and ds[0].row in per:
                    kept += [f"{ws.title}!{c.coordinate}" for c in ds if c.value == c0]
                    continue
                hit = any(cell.value == c0 for cell in ds)
                for cell in ds:
                    if cell.value == c0:
                        cell.value = c1
                        moved.append(f"{ws.title}!{cell.coordinate}")
                    elif hit and ps0 and cell.value == ps0:
                        cell.value = ps1
                        moved.append(f"{ws.title}!{cell.coordinate}")
        self.carry_kept = kept
        wb.save(self.cb)
        try:
            xlcalc.recalc_inplace(self.cb)
        except Exception as e:
            return f"재계산 실패 {e!r}"[:150]
        self.carry_new = []
        if os.environ.get("SPC_CARRY_NEWROW", "1") != "0":
            try:
                self.carry_new = carry_new_period(self.cb, c1)
                if self.carry_new:
                    xlcalc.recalc_inplace(self.cb)
            except Exception as e:
                self.carry_new = [f"새 기간 줄 실패 {e!r}"[:150]]

        lo = c0 - dt.timedelta(days=370)
        wv = openpyxl.load_workbook(self.cb, data_only=True, read_only=True)
        wf = openpyxl.load_workbook(self.cb, read_only=True)
        hints = []
        for ws in wf.worksheets:
            last = {}
            for r, row in enumerate(ws.iter_rows(values_only=True), 1):
                ds = [v for v in row if isinstance(v, dt.datetime)]
                if ds and max(ds) > lo and max(ds) <= c0 + dt.timedelta(days=31):
                    inputs = [f"{openpyxl.utils.get_column_letter(c + 1)}={v:%Y-%m-%d}" if isinstance(v, dt.datetime) else
                              f"{openpyxl.utils.get_column_letter(c + 1)}={v}" for c, v in enumerate(row)
                              if v is not None and not (isinstance(v, str) and v.startswith("=")) and not isinstance(v, str)]
                    if inputs:
                        last[r] = inputs
            if last:
                rs = sorted(last)[-4:]
                hints.append(f"[{ws.title}] " + " / ".join(f"r{r}: " + ", ".join(last[r][:8]) for r in rs))
        self.carry_hints = "\n".join(hints)[:7000]
        return (f"결산일 칸 {len(moved)}개를 {c1:%Y-%m-%d}로 바꾸고 재계산함({', '.join(moved[:6])}{' …' if len(moved) > 6 else ''})"
                + (f" / 기간 줄 안의 직전 결산일 {len(kept)}칸은 그대로 둠({', '.join(kept[:6])}{' …' if len(kept) > 6 else ''})" if kept else "")
                + (f" / 끝난 기간 수식 줄 {len(self.carry_new)}곳을 값 줄로 굳히고 수식 줄은 다음 기간으로(코드): {'; '.join(self.carry_new[:6])}"
                   " - 새 기간 수식 줄의 입력 칸(실제 수취·지급액 등)은 자금판으로 확인해 cb_edit" if self.carry_new else ""))

    def cb_view(self, sheet=None, row_from=None, row_to=None):
        if not getattr(self, "cb", None):
            return "이어쓰기 B 없음(직전 사람 B를 못 찾음)"
        import openpyxl
        wb = openpyxl.load_workbook(self.cb, read_only=True, data_only=True)
        if not sheet:
            return "시트: " + ", ".join(f"{ws.title}({ws.max_row}행)" for ws in wb.worksheets)
        if sheet not in wb.sheetnames:
            return f"시트 없음: {wb.sheetnames}"
        wf = openpyxl.load_workbook(self.cb, read_only=True)
        return self._dump(wb[sheet], row_from or 1, row_to or 80, wf[sheet])

    def cb_edit(self, ops):
        import openpyxl, xlcalc
        from openpyxl.formula.translate import Translator
        from copy import copy as _cp
        wb = openpyxl.load_workbook(self.cb)
        res, rows = [], set()
        for o in ops:
            try:
                ws = wb[o["sheet"]]
                if o["op"] == "set":
                    v = o["value"]
                    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d\d-\d\d", v.strip()):
                        v = _d(v)
                    old = ws[o["cell"]].value
                    ws[o["cell"]].value = v
                    rows.add((o["sheet"], ws[o["cell"]].row))
                    res.append(f"{o['sheet']}!{o['cell']}: {old} → {o['value']}")
                elif o["op"] == "copy_row":
                    a, b = int(o["src_row"]), int(o["dst_row"])
                    for c in range(1, ws.max_column + 1):
                        sc, dc = ws.cell(a, c), ws.cell(b, c)
                        v = sc.value
                        if isinstance(v, str) and v.startswith("="):
                            v = Translator(v, origin=sc.coordinate).translate_formula(dc.coordinate)
                        dc.value = v
                        if sc.has_style:
                            dc._style = _cp(sc._style)
                    rows.add((o["sheet"], b))
                    res.append(f"{o['sheet']} r{a} → r{b} 복사")
                elif o["op"] == "insert_row":
                    r = int(o["before_row"])
                    _insert_rows_wb(wb, o["sheet"], r, int(o.get("n", 1)))
                    rows = {(sh, (x + int(o.get("n", 1)) if sh == o["sheet"] and x >= r else x)) for sh, x in rows}
                    res.append(f"{o['sheet']} r{r} 앞에 {o.get('n', 1)}행 삽입(아래 행·합계·참조 밀림) - 새 행은 copy_row로 채우세요")
                elif o["op"] == "clear_row":
                    r = int(o["row"])
                    for c in range(1, ws.max_column + 1):
                        ws.cell(r, c).value = None
                    res.append(f"{o['sheet']} r{r} 지움")
                self.changes.append(("B이어쓰기", o))
            except Exception as e:
                res.append(f"실패 {str(o)[:80]}: {e!r}"[:200])
        wb.save(self.cb)
        try:
            xlcalc.recalc_inplace(self.cb)
        except Exception as e:
            res.append(f"재계산 실패 {e!r}"[:150])
        wv = openpyxl.load_workbook(self.cb, data_only=True, read_only=True)
        wf = openpyxl.load_workbook(self.cb, read_only=True)
        for sh, r in sorted(rows):
            res.append(self._dump(wv[sh], r, r, wf[sh]).split("\n", 1)[-1])
        return "\n".join(res)

    def _items(self):
        from agent import coverage
        a = getattr(self, "cov_args", None)
        if not a:
            return []
        return coverage.build(self, *a)

    def checklist(self, only_open=True):
        self.answers = getattr(self, "answers", {})
        its = self._items()
        L = []
        for it in its:
            ans = self.answers.get(it["id"])
            if only_open and ans:
                continue
            L.append(f"{it['id']} [{it['종류']}] {it['내용']}" + (f"  → {ans['decision']}: {ans['basis'][:60]}" if ans else ""))
        n_open = sum(1 for it in its if it["id"] not in self.answers)
        return f"전체 {len(its)}개, 판단 안 한 것 {n_open}개\n" + "\n".join(L[:120])

    def answer_items(self, items):
        self.answers = getattr(self, "answers", {})
        ok = []
        for x in items:
            if x.get("id"):
                self.answers[x["id"]] = {"decision": x.get("decision", ""), "basis": x.get("basis", "")}
                ok.append(x["id"])
        self.changes.append(("목록판단", items))
        return f"{len(ok)}개 기록. " + self.checklist(True)[:1500]

    def open_items(self):
        self.answers = getattr(self, "answers", {})
        return [it for it in self._items() if it["id"] not in self.answers]

    def dsd_check(self):
        import verify_dsd
        out = []
        try:
            out += verify_dsd.check(self.dsd) + verify_dsd.check_notes(self.dsd)
            C = self.cap.get("DSD") or {}
            ref = C.get("prior_bs") or C.get("prior")
            if ref:
                out += verify_dsd.check_prior(self.dsd, ref, annual=not C.get("prior_bs"))
        except Exception as e:
            return f"검산 실패 {e!r}"[:200]
        L = [f"표{v[0]} '{v[1]}' 열{v[2]}: 기대 {v[3]:,.0f} / 적힌 값 {v[4]:,.0f} - {v[5]}" for v in out[:60]]
        try:
            from agent import form_check
            L += [f"[서식] {k} 표{ti} r{r}: {m}" for k, ti, r, m in form_check.check(self.dsd) if k != "숫자 앞뒤 공백"][:20]
        except Exception as e:
            L.append(f"[서식] 점검 실패 {e!r}"[:100])
        return "\n".join(L) or "검산 통과(걸린 곳 없음)"

    def regen_reports(self, report_date=None, prior_dsd=None, prior_bs=None):
        import convert_D as cd, gen_dsd
        L = []
        if getattr(self, "wp", False):
            L.append("워크페이퍼 결산 - D는 엔진 것 그대로(조서는 바꾸지 않음)")
        else:
          try:
            with contextlib.redirect_stdout(io.StringIO()):
                cd.convert(self.a, self.dpath, self.spc, self.b, None)
                cd.recalc(self.dpath)
            L.append("D 다시 만듦")
          except Exception as e:
            L.append(f"D 실패 {e!r}"[:150])
        C0 = self.cap.get("DSD") or {}
        if (prior_dsd and (C0.get("sibling") or "서식초안" in os.path.basename(self.dsd or ""))
                and os.environ.get("SPC_SIB_NO_REGEN", "1") != "0"):

            self.changes.append(("DSD", "다시 만들기 막음(서식 초안 - prior_dsd 지정도)"))
            return "\n".join(L + [f"이 DSD는 첫 보고서 서식 초안이라 prior_dsd({os.path.basename(prior_dsd)})를 지정해도 통째로 다시 만들지 않습니다"
                                   "(F·G 실측에서 맞던 본표·자본변동표·현금흐름표 19칸이 깨짐). 숫자·줄은 dsd_edit로만 고치세요."])
        if prior_dsd:
            pd_ = os.path.normpath(os.path.join(self.spc_dir, prior_dsd))
            pb_ = os.path.normpath(os.path.join(self.spc_dir, prior_bs)) if prior_bs else None
            if not os.path.isfile(pd_) or self._hidden(pd_) or (pb_ and not os.path.isfile(pb_)):
                return "\n".join(L + ["prior_dsd/prior_bs 경로를 찾을 수 없음"])
            self.cap["DSD"] = {"prior": pd_, "prior_bs": pb_, "sibling": False, "a": self.a}
            L.append(f"DSD 기준을 바꿈: {prior_dsd}" + (f" / 연차 {prior_bs}" if prior_bs else ""))
        C = self.cap.get("DSD")
        if (not prior_dsd and C and (C.get("sibling") or "서식초안" in os.path.basename(self.dsd or ""))
                and os.path.isfile(self.dsd or "") and os.environ.get("SPC_SIB_NO_REGEN", "1") != "0"):

            self.changes.append(("DSD", "다시 만들기 막음(첫 보고서 서식 초안)"))
            return "\n".join(L + ["이 DSD는 첫 보고서 서식 초안이라 통째로 다시 만들지 않습니다(맞던 표 꼴이 바뀜). "
                                   "숫자·줄은 dsd_edit로만 고치세요(prior_dsd를 지정해도 다시 만들지 않음)."])
        if not C:
            return "\n".join(L + ["DSD 기준 보고서 없음 - regen_reports(prior_dsd=…)로 이 회사 직전 보고서를 지정하세요"])
        if self.cap.get("SPC_SRC_B"):
            os.environ["SPC_SRC_B"] = self.cap["SPC_SRC_B"]
        rd = dt.date.fromisoformat(report_date) if report_date else None
        G = gen_dsd.Gen(C["prior"], self.a, rd, prior_bs=C["prior_bs"], sibling=C["sibling"])
        G.spc_dir = self.spc_dir
        with contextlib.redirect_stdout(io.StringIO()):
            G.run()
        G.save(self.dsd)
        self.changes.append(("DSD", "다시 만듦"))
        log_ = getattr(self, "dsd_log", [])
        if log_ and prior_dsd:
            self.dsd_log = []
            L.append("기준 보고서를 바꿨으므로 이전 DSD 수정은 다시 적용하지 않음")
        elif log_:
            rr = [self.dsd_edit(o, _replay=True) for o in log_]
            bad = [x for r in rr for x in r.split("\n") if x.startswith(("거절", "실패"))]
            L.append(f"이전 DSD 수정 {len(log_)}묶음을 다시 적용함" + (" - 적용 안 된 것: " + " / ".join(bad[:10]) if bad else ""))
        return "\n".join(L + ["DSD 다시 만듦: " + ", ".join(f"{k} {v}" for k, v in G.stats.items())] +
                         [x for x in G.issues if "[확인]" in x][:40])

    def _tables(self, path):
        import gen_dsd as G
        e, r = G.load_dsd(path)
        return e, r, list(r.iter("TABLE"))

    def dsd_tables(self):
        import gen_dsd as G
        _, _, cur = self._tables(self.dsd)
        C = self.cap.get("DSD") or {}
        pri = self._tables(C["prior"])[2] if C.get("prior") else []
        row0 = lambda t: " | ".join(G.text(c)[:18] for c in G.cells(next(t.iter("TR"))))[:90] if next(t.iter("TR"), None) is not None else ""
        n = max(len(cur), len(pri))
        L = ["번호 | 이번 DSD 첫 줄 || 직전 보고서 첫 줄 (번호가 같아도 같은 표가 아닐 수 있음)"]
        for i in range(n):
            L.append(f"{i} | {row0(cur[i]) if i < len(cur) else '-'} || {row0(pri[i]) if i < len(pri) else '-'}")
        return "\n".join(L)

    def dsd_table(self, which, index):
        import gen_dsd as G
        path = self.dsd if which == "current" else (self.cap.get("DSD") or {}).get("prior")
        if not path:
            return "없음"
        _, _, ts = self._tables(path)
        if not (0 <= index < len(ts)):
            return f"표 번호 범위 0~{len(ts) - 1}"
        g = G.grid(ts[index])
        u = G.table_unit(ts, index)
        L = [f"[{which} 표{index}] 단위 {'천원' if u == 1000 else '원'}"]
        for r, (tr, row) in enumerate(g):
            L.append(f"r{r}: " + " | ".join(f"c{a}:{G.text(c)[:40]}" for c, a, b in row))
        return "\n".join(L)

    def a_values(self, keyword=None):
        from api import a_dict
        self.items, txt, _ = a_dict.build(self.a)
        lines = txt.splitlines()
        if keyword:
            lines = lines[:3] + [l for l in lines[3:] if keyword in l]
        return "\n".join(lines[:300])

    def _src_value(self, src, unit, table_rows=None, col=None):
        ""
        from api import a_dict
        if not hasattr(self, "items"):
            self.items, _, _ = a_dict.build(self.a)
        s = str(src).strip()
        th = unit == 1000
        k = lambda v: (Decimal(v) / 1000).quantize(Decimal(1), rounding="ROUND_HALF_UP") if th else Decimal(v).quantize(Decimal(1), rounding="ROUND_HALF_UP")
        if s.startswith("A:"):
            ids = [x.strip() for x in s[2:].split("+")]
            v = a_dict.value(self.items, ids, "cur", th)
            if v is None:
                return None, "A: 뒤에는 a_values의 번호(분개 id 아님) - 분개·증빙 금액은 '식:금액' 또는 'A계정:코드'"
            return v, "A 값"
        m = re.match(r"A(계정|전기):(.+)", s)
        if m:
            tot = Decimal(0)
            for tok in re.findall(r"[+-]?\s*\d+", m.group(2)):
                c = int(tok.replace(" ", "").lstrip("+-"))
                sg = -1 if tok.strip().startswith("-") else 1
                if m.group(1) == "계정":
                    v = self.close.get(c)
                else:
                    v = (self.P["tb"].get(c) or {}).get("기말잔액") if isinstance(self.P.get("tb"), dict) else None
                if v is None:
                    return None, f"계정 {c} 없음"
                tot += Decimal(str(v)) * sg
            return k(tot), "A 계정식"
        m = re.match(r"SUM:r(\d+)-r(\d+)", s)
        if m and table_rows is not None:
            import gen_dsd as G
            tot = Decimal(0)
            for r in range(int(m.group(1)), int(m.group(2)) + 1):
                cell = next((c for c, a, b in table_rows[r][1] if a == col), None) if r < len(table_rows) else None
                v = G.parse_num(G.text(cell)) if cell is not None else None
                tot += v or 0
            return tot, "같은 열 합"
        if s.startswith("식:"):
            ex = s[2:].replace(",", "").strip()
            if not re.fullmatch(r"[\d\s.+\-*/()]+", ex):
                return None, "식에는 숫자·사칙연산만"
            try:
                v = Decimal(str(eval(ex, {"__builtins__": {}}, {})))
            except Exception:
                return None, "식 계산 실패"
            return v.quantize(Decimal(1), rounding="ROUND_HALF_UP"), "계산식"
        if s.startswith("증빙:"):
            parts = s.split(":", 2)
            if len(parts) == 3:
                f = os.path.join(self.spc_dir, parts[1])
                t = None
                if os.path.isfile(f) and not self._hidden(f):
                    ext = os.path.splitext(f)[1].lower()
                    t = evidence.xlsx_text(f, 200000) if ext in (".xlsx", ".xls", ".xlsm") else (evidence.pdf_text(f) if ext == ".pdf" else None)
                ok = evidence.quote_found(parts[2], t) if t else None
                return ("증빙", "증빙 인용 일치" if ok else ("증빙(그림 - 사람 대조)" if ok is None else "증빙 인용 못 찾음"))
        return None, "출처 형식 모름"

    def _ref_root(self):
        return os.path.dirname(os.path.normpath(self.spc_dir))

    def _ref_path(self, ref):
        r = str(ref)
        f = os.path.normpath(os.path.join(self._ref_root(), r[1:]) if r.startswith("@") else os.path.join(self.spc_dir, r))
        if not f.startswith(self._ref_root()) or self._hidden(f) or not os.path.isfile(f) or not f.lower().endswith(".dsd"):
            return None
        return f

    def ref_tables(self, keyword, limit=12):
        ""
        import gen_dsd as G
        out = []
        for f in sorted(glob.glob(os.path.join(glob.escape(self._ref_root()), "**", "*.dsd"), recursive=True)):
            if self._hidden(f):
                continue
            try:
                _, r = G.load_dsd(f)
            except Exception:
                continue
            last_p = ""
            idx = -1
            for el in r.iter():
                if el.tag == "P":
                    t = G.text(el).strip()
                    if t:
                        last_p = t
                elif el.tag == "TABLE":
                    idx += 1
                    g = G.grid(el)
                    head = " | ".join(G.text(c)[:14] for tr, row in g[:2] for c, a, b in row)[:140]
                    if keyword in head or keyword in last_p[-200:]:
                        out.append(f"@{os.path.relpath(f, self._ref_root())} | 표{idx} | 앞 문단 …{last_p[-80:]} | {head}")
                        if len(out) >= int(limit):
                            return "\n".join(out)
        return "\n".join(out) or "없음"

    def dsd_edit(self, ops, _replay=False):
        import gen_dsd as G
        if not _replay:
            self.__dict__.setdefault("dsd_log", []).append(ops)
        e, root, ts = self._tables(self.dsd)
        res = []
        for o in ops:
            try:
                ti_ = int(o.get("table", o.get("after_table", 0)))
                t = ts[ti_]
                g = G.grid(t)
                unit = G.table_unit(ts, ti_)
                if o.get("op") == "set":
                    r, c = int(o["row"]), int(o["col"])
                    cell = next((x for x, a, b in g[r][1] if a == c), None)
                    val = str(o["value"])
                    num = G.parse_num(val)
                    if num is not None and num != 0:
                        v, how = self._src_value(o.get("source", ""), unit, g, c)
                        if v == "증빙":
                            if "못 찾음" in how:
                                res.append(f"거절 표{o['table']} r{r} c{c}: {how}")
                                continue
                        elif v is None or abs(Decimal(v) - num) > (1 if unit == 1000 else 0) and abs(Decimal(v) + num) > (1 if unit == 1000 else 0):
                            res.append(f"거절 표{o['table']} r{r} c{c} '{val}': 출처 '{o.get('source')}' 값 {v} ({how}) 와 다름")
                            continue
                    else:
                        how = "글자·0"
                    if num is not None and num != 0:
                        dm = re.search(r"\.(\d+)\)?\s*$", val.replace(",", ""))
                        if dm and int(dm.group(1)):
                            d = len(dm.group(1))
                            val = f"({abs(num):,.{d}f})" if num < 0 else f"{num:,.{d}f}"
                        else:
                            val = G.fmt_num(num)
                    if cell is None or not G.set_cell(cell, val):
                        res.append(f"실패 표{o['table']} r{r} c{c}: 칸 없음·복합 칸")
                        continue
                    res.append(f"표{o['table']} r{r} c{c} = {val} ({how})")
                    self.changes.append(("DSD", o))
                elif o.get("op") == "set_text":
                    r, c = int(o["row"]), int(o["col"])
                    cell = next((x for x, a, b in g[r][1] if a == c), None)
                    if G.parse_num(str(o["text"])) not in (None, 0):
                        res.append("거절: set_text에 숫자 - set을 쓰세요")
                        continue
                    ok = cell is not None and G.set_cell(cell, str(o["text"]))
                    res.append(f"표{o['table']} r{r} c{c} 글자 = {o['text']}" if ok else "실패")
                    self.changes.append(("DSD", o))
                elif o.get("op") == "insert_row":
                    after, cp = int(o["after_row"]), int(o.get("copy_row", o["after_row"]))
                    trs = [tr for tr, _ in g]
                    new = copy.deepcopy(trs[cp])
                    parent = next(p for p in t.iter() if trs[after] in list(p))
                    parent.insert(list(parent).index(trs[after]) + 1, new)
                    cells = G.cells(new)
                    for cc in cells:
                        G.set_cell(cc, "")
                    gr = G.grid_row(new)
                    msgs = []
                    for x in o.get("cells", []):
                        cell = next((cl for cl, a, b in gr if a == int(x["col"])), None)
                        val = str(x["value"])
                        num = G.parse_num(val)
                        if num not in (None, Decimal(0)):
                            v, how = self._src_value(x.get("source", ""), unit, G.grid(t), int(x["col"]))
                            if v != "증빙" and (v is None or (abs(Decimal(v) - num) > (1 if unit == 1000 else 0) and abs(Decimal(v) + num) > (1 if unit == 1000 else 0))):
                                msgs.append(f"c{x['col']} 거절({how}, {v})")
                                continue
                        if cell is not None:
                            G.set_cell(cell, val)
                    res.append(f"표{o['table']} r{after} 뒤에 줄 추가" + (" - " + ", ".join(msgs) if msgs else ""))
                    self.changes.append(("DSD", o))
                elif o.get("op") == "insert_table":
                    src = self._ref_path(o["ref"])
                    if not src:
                        res.append(f"실패: ref 경로 '{o['ref']}'를 찾을 수 없음")
                        continue
                    _, _, rts = self._tables(src)
                    j = int(o["ref_index"])
                    take = [rts[j]]
                    if j > 0 and "단위" in " ".join(G.text(c) for tr, row in G.grid(rts[j - 1]) for c, a, b in row) and len(G.grid(rts[j - 1])) <= 2:
                        take = [rts[j - 1], rts[j]]
                    anchor = ts[int(o["after_table"])]
                    parent = next(p_ for p_ in root.iter() if anchor in list(p_))
                    pos = list(parent).index(anchor) + 1
                    if o.get("para"):
                        ptpl = next((x for x in root.iter("P") if G.text(x).strip()), None)
                        if ptpl is not None:
                            pp = copy.deepcopy(ptpl)
                            G.set_cell(pp, str(o["para"]))
                            parent.insert(pos, pp)
                            pos += 1
                    for k, tt in enumerate(take):
                        nt = copy.deepcopy(tt)
                        for tr, row in G.grid(nt):
                            for c, a, b in row:
                                if G.parse_num(G.text(c)) is not None:
                                    G.set_cell(c, "-")
                        parent.insert(pos + k, nt)
                    ts = list(root.iter("TABLE"))
                    res.append(f"표{o['after_table']} 뒤에 표 {len(take)}개 넣음(숫자 칸은 '-') - 새 표 번호 {int(o['after_table']) + len(take)}, 그 뒤 표 번호는 {len(take)}씩 밀림")
                    self.changes.append(("DSD", o))
                    continue
                elif o.get("op") == "delete_row":
                    tr = g[int(o["row"])][0]
                    parent = next(p for p in t.iter() if tr in list(p))
                    parent.remove(tr)
                    res.append(f"표{o['table']} r{o['row']} 지움")
                    self.changes.append(("DSD", o))
                g = G.grid(t)
            except Exception as ex:
                res.append(f"실패 {str(o)[:80]}: {ex!r}"[:200])
        G.save_dsd(e, root, self.dsd)
        return "\n".join(res)

def _content_text(x):
    if isinstance(x, list):
        return x
    s = str(x)
    if len(s) > OUT_CAP:
        s = s[:OUT_CAP] + f"\n... (잘림: 전체 {len(s):,}자 - 범위를 좁혀 다시 읽으세요)"
    return s

def run(S: Session, intro, max_turns=150, log=print, system=None, tools=None, cap=None, gate=True, label="회계사"):
    c = llm.client()
    if not c:
        raise RuntimeError("API 키 없음")
    msgs = [{"role": "user", "content": [{"type": "text", "text": intro}] +
             [{k: v for k, v in b.items() if k != "_est"} for b in ((getattr(S, "intro_blocks", []) or []) if label == "회계사" else [])]}]
    last_in = 0
    turns = 0
    transcript = []
    finished = None
    while turns < max_turns:
        turns += 1
        for m in msgs:
            if isinstance(m["content"], list):
                for b in m["content"]:
                    if isinstance(b, dict):
                        b.pop("cache_control", None)
        lastb = msgs[-1]["content"][-1]
        if isinstance(lastb, dict):
            lastb["cache_control"] = {"type": "ephemeral"}
        _c = msgs[-1]["content"]
        def _scrub(x):
            if isinstance(x, dict):
                return {"type": "image"} if x.get("type") in ("image", "document") else {k: _scrub(v) for k, v in x.items()}
            return [_scrub(v) for v in x] if isinstance(x, list) else x
        _c = _scrub(_c)
        new_chars = len(json.dumps(_c, ensure_ascii=False))
        n_img = json.dumps(_c).count('"image"')
        est_new = int(new_chars * 0.9) + n_img * 2500 + (len(SYSTEM) + 6000 if turns == 1 else 0)
        worst = S.B.krw(MODEL, cr=last_in, cw=est_new, out=MAX_TOKENS)
        soft = S.B.krw(MODEL, cr=last_in, cw=est_new, out=1500)
        if cap is not None and S.B.used + soft > cap:
            log(f"  [{label}] 이 단계 예산 도달 - {turns - 1}턴에서 멈춤")
            break
        if S.B.used + worst > S.B.cap:
            log(f"  예산 도달 - {turns - 1}턴에서 멈춤(사용 {S.B.used:,.0f}원, 다음 턴 최악 {worst:,.0f}원)")
            break
        for k in range(4):
            try:
                kw = {"temperature": float(_TEMP[0])} if _TEMP[0] not in ("", None) else {}
                r = c.messages.create(model=MODEL, max_tokens=MAX_TOKENS,
                                      system=[{"type": "text", "text": system or SYSTEM, "cache_control": {"type": "ephemeral"}}],
                                      tools=tools or TOOLS, messages=msgs, **kw)
                break
            except Exception as e:
                if kw and "temperature" in str(e).lower():
                    _TEMP[0] = ""
                    log("  temperature 거부 - 지정 없이 다시 부름")
                    continue
                if k >= 2:
                    raise
                time.sleep(10)
        u = {k: getattr(r.usage, k, 0) or 0 for k in ("input_tokens", "cache_creation_input_tokens", "cache_read_input_tokens", "output_tokens")}
        won = S.B.record(f"{label} 턴{turns}", MODEL, u)
        last_in = u["input_tokens"] + u["cache_creation_input_tokens"] + u["cache_read_input_tokens"]
        msgs.append({"role": "assistant", "content": [b.model_dump(exclude_none=True) for b in r.content]})
        texts = [b.text for b in r.content if b.type == "text"]
        calls = [b for b in r.content if b.type == "tool_use"]
        log(f"  턴{turns} {won:,.0f}원(누적 {S.B.used:,.0f}) " + " / ".join(f"{b.name}({json.dumps(b.input, ensure_ascii=False)[:120]})" for b in calls)
            + (f" | {texts[0][:150]}" if texts else ""))
        transcript.append({"턴": turns, "원": round(won, 1), "말": texts, "도구": [(b.name, b.input) for b in calls]})
        if not calls:
            if r.stop_reason == "end_turn":
                break
            msgs.append({"role": "user", "content": [{"type": "text", "text": "계속하세요. 끝났으면 finish를 부르세요."}]})
            continue
        results = []
        for b in calls:
            if b.name == "finish":
                did_check = any(n == "dsd_check" for t_ in transcript for n, _ in t_["도구"])
                if gate and getattr(S, "cov_args", None) and S.B.left > 0.08 * S.B.cap:
                    op = S.open_items()
                    if op:
                        results.append({"type": "tool_result", "tool_use_id": b.id, "is_error": True,
                                        "content": f"판단 안 한 목록 항목이 {len(op)}개 있습니다. 각 항목을 확인해 answer_items로 판단(반영함·해당없음·확인필요 + 근거)을 남기세요:\n"
                                                   + "\n".join(f"{it['id']} [{it['종류']}] {it['내용']}" for it in op[:30])})
                        continue
                if gate and S.B.left > 0.35 * S.B.cap and (not did_check or not getattr(S, "_finish_warned", False)):
                    S._finish_warned = True
                    results.append({"type": "tool_result", "tool_use_id": b.id, "is_error": True,
                                    "content": f"아직 예산 {S.B.left:,.0f}원이 남았습니다. 끝내기 전에: dsd_check 실행, B 요약 차이 0 확인, 엔진 '확인 칸'(DSD [확인]) 처리, "
                                               "직전 보고서 표와 이번 DSD 표를 하나씩 대조해 빠진 줄·값을 고치세요. 정말 더 고칠 근거가 없으면 이유를 적고 finish를 다시 부르세요."})
                    continue
                finished = b.input.get("summary")
                results.append({"type": "tool_result", "tool_use_id": b.id, "content": "끝"})
                continue
            try:
                out = getattr(S, b.name)(**b.input)
            except Exception as e:
                out = f"오류: {e!r}"[:500]
            out = _content_text(out)
            results.append({"type": "tool_result", "tool_use_id": b.id,
                            "content": llm._strip(out) if isinstance(out, list) else [{"type": "text", "text": out}]})
            transcript[-1].setdefault("결과", []).append(str(out)[:300] if not isinstance(out, list) else "(그림)")
        left = S.B.left
        results.append({"type": "text", "text": f"(남은 예산 {left:,.0f}원 / 상한 {S.B.cap:,.0f}원)"})
        msgs.append({"role": "user", "content": results})
        if finished is not None:
            break
    return finished, transcript

WP_TOOL_NAMES = {"list_files", "search_files", "read_file", "wp_summary", "wp_set", "a_values", "dsd_check", "regen_reports",
                 "dsd_tables", "dsd_table", "dsd_edit", "ref_tables", "checklist", "answer_items", "finish"}
WP_TOOLS = [t for t in TOOLS if t["name"] in WP_TOOL_NAMES]
