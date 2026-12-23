
""
import importlib, os, shutil, sys, tempfile, warnings
warnings.filterwarnings("ignore")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IS_API = os.path.exists(os.path.join(ROOT, "agent_run.py"))
ENG = os.path.join(ROOT, "engine", "표준화", "변환기") if IS_API else os.path.join(ROOT, "표준화", "변환기")

PKGS = [("openpyxl", "openpyxl"), ("xlrd", "xlrd"), ("lxml", "lxml"), ("fitz", "pymupdf"),
        ("pypdf", "pypdf"), ("pyzipper", "pyzipper")]
if IS_API:
    PKGS += [("anthropic", "anthropic"), ("PIL", "pillow")]

ok_all = True

def line(ok, what, fix=""):
    global ok_all
    ok_all = ok_all and ok
    print(("  [OK]   " if ok else "  [문제] ") + what)
    if not ok and fix:
        print("         → " + fix)

def soffice():
    for name in ("soffice", "soffice.exe", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None

def excel():
    if os.name != "nt":
        return False, "Windows가 아님"
    try:
        import win32com.client
    except Exception:
        return False, "pywin32 없음"
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application"))
        return True, "Excel 설치됨"
    except Exception:
        return False, "Excel 미설치"

def main():
    print(f"SPC 결산 자동화 환경 점검 — {'엔진 초벌 + API' if IS_API else '엔진만'} 버전\n폴더: {ROOT}\n")

    print("1) 파이썬")
    v = sys.version_info
    line(v >= (3, 12), f"파이썬 {v.major}.{v.minor}.{v.micro}",
         "파이썬 3.12 이상을 python.org에서 설치(설치 화면에서 'Add python.exe to PATH' 체크)")

    print("2) 패키지")
    for mod, pip_name in PKGS:
        try:
            importlib.import_module(mod)
            line(True, pip_name)
        except Exception:
            line(False, pip_name, "시작하기\\설치.bat 을 다시 실행하거나: python -m pip install -r 시작하기/requirements.txt")

    print("3) 재계산 프로그램(엑셀 수식 계산용 — 둘 중 하나만 있으면 됨)")
    ex_ok, ex_msg = excel()
    lo = soffice()
    print(f"         Excel: {ex_msg} / LibreOffice: {lo or '없음'}")
    line(ex_ok or bool(lo), "Excel(Windows) 또는 LibreOffice",
         "Windows면 Microsoft Excel + pywin32, 아니면 LibreOffice(무료, libreoffice.org) 설치")

    print("4) 엔진 파일")
    need = ["자동결산.py", "gen_A.py", "gen_dsd.py", "inputs.py", "xlcalc.py"]
    miss = [f for f in need if not os.path.exists(os.path.join(ENG, f))]
    line(not miss, "엔진 파일 " + ("모두 있음" if not miss else "없음: " + ", ".join(miss)),
         "저장소를 다시 받기(git clone -b <브랜치> …)")

    if IS_API:
        print("5) API 키(.env)")
        key = os.environ.get("ANTHROPIC_API_KEY")
        envp = os.path.join(ROOT, ".env")
        if not key and os.path.exists(envp):
            key = any(l.strip().startswith("ANTHROPIC_API_KEY=") and len(l.strip()) > 25 for l in open(envp, encoding="utf-8"))
        if key:
            line(True, "ANTHROPIC_API_KEY 있음(값은 표시 안 함)")
        else:
            print("  [주의] ANTHROPIC_API_KEY 없음 — 엔진 초안('엔진만')은 되고, API 회계사 단계만 못 씀")
            print(f"         → 쓰려면 {envp} 파일을 만들고 한 줄: ANTHROPIC_API_KEY=발급받은키  (담당자에게 받기, 절대 커밋 금지)")

    print(("6" if IS_API else "5") + ") 출력 폴더 쓰기")
    try:
        with tempfile.NamedTemporaryFile(dir=ROOT, delete=True):
            pass
        line(True, "이 폴더에 파일을 쓸 수 있음")
    except Exception as e:
        line(False, f"쓰기 실패: {e}", "OneDrive·읽기 전용이 아닌 폴더(예: 문서\\spc-closing-automation)로 옮겨 받기")

    print("\n결과: " + ("준비 완료 — 시작하기\\결산실행.bat 로 SPC 하나를 돌려 보세요." if ok_all
                     else "위 [문제] 항목을 고친 뒤 다시 점검하세요."))
    return 0 if ok_all else 1

if __name__ == "__main__":
    sys.exit(main())
