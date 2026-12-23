
""
import datetime as dt, glob, json, os, re, subprocess, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IS_API = os.path.exists(os.path.join(ROOT, "agent_run.py"))
PY = sys.executable

def die(msg):
    print("\n[멈춤] " + msg)
    sys.exit(1)

def main():
    a = sys.argv[1:]
    opt = lambda k: a[a.index(k) + 1] if k in a and a.index(k) + 1 < len(a) else None
    spc_dir, cut, out = opt("--spc-dir"), opt("--cut"), opt("--out")
    if not spc_dir or not cut:
        print(__doc__)
        die("--spc-dir 와 --cut 은 꼭 넣어야 합니다.")
    spc_dir = os.path.abspath(spc_dir.strip('"'))
    if not os.path.isdir(spc_dir):
        die(f"SPC 폴더가 없습니다: {spc_dir}")
    try:
        d = dt.date.fromisoformat(cut)
    except ValueError:
        die(f"결산일 형식이 틀렸습니다: {cut} (예: 2026-11-30)")
    out = os.path.abspath((out or os.path.join(os.path.dirname(ROOT), "SPC결과")).strip('"'))
    if os.path.commonpath([out, spc_dir]) == spc_dir:
        die("결과 폴더를 SPC 폴더 안에 둘 수 없습니다(결산 자료와 섞임). 다른 곳을 지정하세요.")
    os.makedirs(out, exist_ok=True)
    spc = os.path.basename(os.path.normpath(spc_dir))
    print(f"SPC: {spc}\n결산일: {d}\n자료: {spc_dir}\n결과: {out}\n")
    print("※ 결산 자료는 그 결산의 결산 폴더·결산일까지 자료만 씁니다('연결' 폴더·결산일 뒤 자료는 엔진이 읽지 않음).\n")
    if d >= dt.date.today():
        print("[주의] 결산일이 아직 지나지 않았습니다 — 엔진은 '대기'로 두고 만들지 않습니다.\n")
    names = [f for _, _, fs in os.walk(spc_dir) for f in fs]
    ab = [f for f in names if re.search(r"^A[\s.\-_]|정산표|SPC표준조서|^B[\s.\-_]|결산보정|^WP[-_]", f)]
    dsd = [f for f in names if f.lower().endswith(".dsd")]
    print(f"폴더 확인: 파일 {len(names)}개 · 사람 조서(A·B·WP) 후보 {len(ab)}개 · 보고서(.dsd) {len(dsd)}개")
    if not ab:
        print("[주의] 직전 결산 사람 조서(A 정산표·B 결산보정)가 안 보입니다. 엔진은 직전 결산 조서를 출발점으로 삼으므로\n"
              "       없으면 '출발점 없음'으로 멈춥니다(첫 결산은 사람이 작성).\n")

    if not IS_API:
        eng = os.path.join(ROOT, "표준화", "변환기", "자동결산.py")
        r = subprocess.run([PY, eng, "--spc", spc, "--spc-dir", spc_dir, "--cut", cut, "--work", out])
        res = os.path.join(out, spc, f"{d:%y.%m}")
        made = os.path.isdir(res) and any(f.lower().endswith(".dsd") or f.endswith(".xlsx") for f in os.listdir(res))
        if r.returncode == 0 and made:
            print(f"\n완료. 결과 폴더: {res}\n먼저 '검토요약.md'의 '확인' 항목부터 보세요.")
            return 0
        print(f"\n결과가 만들어지지 않았습니다. 위의 '대기'·'오류' 줄이 까닭입니다(로그: {os.path.join(out, '_자동결산로그.md')}).\n"
              "모르겠으면 그 로그를 담당자에게 보내 주세요.")
        return r.returncode or 1

    work = os.path.join(out, "_엔진")
    os.makedirs(work, exist_ok=True)
    print("== 1단계: 엔진 초안(토큰 0원)")
    p = subprocess.run([PY, os.path.join(ROOT, "시험", "run_engine.py"), spc_dir, cut, work],
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
    print(p.stdout[-6000:])
    if p.returncode != 0:
        die(f"엔진이 오류로 끝났습니다(코드 {p.returncode}). 위 메시지를 담당자에게 보내 주세요.")
    folder = None
    for ln in reversed(p.stdout.strip().splitlines()):
        if ln.startswith("{"):
            try:
                folder = json.loads(ln).get("폴더")
                break
            except ValueError:
                pass
    if not folder:
        c = sorted(glob.glob(os.path.join(work, "**", "_엔진상태.pkl"), recursive=True), key=os.path.getmtime)
        folder = os.path.dirname(c[-1]) if c else None
    if not folder:
        die("엔진 결과 폴더를 찾지 못했습니다.")
    print(f"엔진 초안: {folder}")
    if "--엔진만" in a:
        print("\n'--엔진만' — API 단계는 건너뜀. 먼저 '검토요약.md'의 '확인' 항목부터 보세요.")
        return 0

    print("\n== 2단계: API 회계사 마무리(비용 발생 — 상한을 넘는 호출은 보내지 않음)")
    cmd = [PY, os.path.join(ROOT, "agent_run.py"), "--eng", folder]
    if opt("--budget"):
        cmd += ["--budget", opt("--budget")]
    r = subprocess.run(cmd)
    print(f"\n결과: {os.path.join(folder, '_회계사')}  (A·B·D·DSD 회계사본, 작업기록.md, _API비용.json)"
          if r.returncode == 0 else f"\n회계사 단계가 오류로 끝났습니다(코드 {r.returncode}). {folder}\\_회계사\\_실행로그.txt 를 담당자에게 보내 주세요.")
    return r.returncode

if __name__ == "__main__":
    sys.exit(main())
