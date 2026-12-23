
""
import os, sys, json, shutil, datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
CFG = os.path.join(HERE, "spc_mail_config.json")
SKIP = ("~$", "Thumbs.db", "desktop.ini", ".DS_Store")

def L(p):
    ""
    if os.name == "nt":
        p = os.path.abspath(p)
        if not p.startswith("\\\\?\\"):
            return "\\\\?\\" + p
    return p

def sync(src, dst, dry=False, ok=None):
    ""
    allow = lambda r: ok is None or any(r == a or r.startswith(a.rstrip('\\/') + os.sep) for a in ok)
    n_new = n_upd = n_dir = n_same = n_err = 0
    changed, errors = [], []
    for root, dirs, files in os.walk(L(src)):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        rel = os.path.relpath(root, L(src))
        troot = os.path.join(L(dst), rel) if rel != "." else L(dst)
        if not os.path.isdir(troot):
            n_dir += 1
            if not dry and allow(rel):
                try:
                    os.makedirs(troot, exist_ok=True)
                except OSError as e:
                    n_err += 1; errors.append(f"폴더 {rel}: {e}")
                    continue
        for f in files:
            if f.startswith(SKIP[0]) or f in SKIP[1:] or f.lower().endswith(".tmp"):
                continue
            s, t = os.path.join(root, f), os.path.join(troot, f)
            try:
                ss = os.stat(s)
                if os.path.exists(t):
                    ts = os.stat(t)
                    if ts.st_size == ss.st_size and ts.st_mtime >= ss.st_mtime - 2:
                        n_same += 1
                        continue
                    if ts.st_mtime > ss.st_mtime + 2:
                        n_same += 1
                        if len(errors) < 50:
                            errors.append(f"사본이 더 최근이라 건너뜀: {os.path.join(rel, f)}")
                        continue
                    n_upd += 1; kind = "갱신"
                else:
                    n_new += 1; kind = "새로"
                rp = os.path.join(rel, f) if rel != "." else f
                done = not dry and allow(rp)
                if done:
                    os.makedirs(troot, exist_ok=True)
                    shutil.copy2(s, t)
                changed.append(f"{kind}{'(복사함)' if done else ''} {rp}")
            except OSError as e:
                n_err += 1
                if len(errors) < 50:
                    errors.append(f"{os.path.join(rel, f)}: {e}")
    return dict(새로=n_new, 갱신=n_upd, 새폴더=n_dir, 같음=n_same, 오류=n_err), changed, errors

def approved(box):
    p = os.path.join(box or "", "_SPC사본_복사승인.txt")
    try:
        return [l.strip().strip('"').replace("/", os.sep) for l in open(p, encoding="utf-8") if l.strip() and not l.lstrip().startswith("#")]
    except OSError:
        return []

import re
PER = re.compile(r"(?<!\d)(20\d\d)[.\-_ ]?(0[1-9]|1[0-2])(?!\d)|(?<![\d.])(\d\d)\.(0[1-9]|1[0-2])(?![\d.])")

def last_cut(months, today):
    ""
    best = None
    for m in months or []:
        y = today.year if m <= today.month else today.year - 1
        if (y, m) == (today.year, today.month):
            y -= 1
        v = y * 100 + m
        best = v if best is None or v > best else best
    return best

def file_period(rp):
    ""
    best = None
    for m in PER.finditer(rp):
        y, mo = (int(m.group(1)), int(m.group(2))) if m.group(1) else (2000 + int(m.group(3)), int(m.group(4)))
        v = y * 100 + mo
        best = v if best is None or v > best else best
    return best

def make_filter(cfg, today=None):
    ""
    today = today or dt.date.today()
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(HERE), "표준화", "변환기"))
        from inputs import NON_CLOSING
    except Exception:
        NON_CLOSING = re.compile(r"(^|[\\/])연결([\\/]|$)|연결용|(^|[\\/])연결_?샘플|자금순환표")
    try:
        import scope as _scope
        sc = _scope.load(cfg)
    except Exception:
        sc = None

    def why(rp):
        if NON_CLOSING.search(rp):
            return "비결산 폴더"
        if sc:
            parts = rp.split(os.sep)
            e = next((sc.match(x) for x in parts[:3] if sc.match(x)), None)
            cut = last_cut(e.get("결산월"), today) if e else None
            fp = file_period(rp)
            if cut and fp and fp > cut:
                return "결산일 뒤 기간"
        return None
    return why

def write_request(box, changed, t0, why=None):
    ""
    from collections import defaultdict, Counter
    by = defaultdict(list)
    dropped = Counter()
    for c in changed:
        kind, rp = c.split(" ", 1)
        if "(복사함)" in kind:
            continue
        r = why(rp) if why else None
        if r:
            dropped[r] += 1
            continue
        by[rp.split(os.sep, 1)[0]].append((kind, rp))
    with open(os.path.join(box, "_SPC사본_확인요청.md"), "w", encoding="utf-8") as fh:
        fh.write(f"# 원본 → 사본 복사 확인요청 ({t0:%Y-%m-%d %H:%M})\n\n사본에 없거나(새로) 원본이 더 최근(갱신)인데 아직 복사하지 않은 것. "
                 "승인된 것만 `_SPC사본_복사승인.txt`에 상대경로를 적으면 다음 실행에서 복사.\n\n")
        for spc in sorted(by):
            L_ = by[spc]
            fh.write(f"## {spc} - 새로 {sum(k == '새로' for k, _ in L_)}, 갱신 {sum(k == '갱신' for k, _ in L_)}\n")
            for k, rp in L_[:300]:
                fh.write(f"- {k} {rp}\n")
            if len(L_) > 300:
                fh.write(f"- … 외 {len(L_) - 300}개\n")
        if dropped:
            fh.write("\n목록에서 뺀 것(결산 자료 아님): " + ", ".join(f"{k} {v:,}개" for k, v in dropped.items()) + "\n")
    return {k: len(v) for k, v in by.items()}

def main():
    dry = "--dry" in sys.argv
    cfg = json.load(open(CFG, encoding="utf-8"))
    src, dst = cfg.get("spc_root"), cfg.get("place_root")
    if not src or not dst or os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(dst)):
        print("동기화 안 함: spc_root·place_root가 없거나 같음")
        return 0
    if not os.path.isdir(src):
        print(f"동기화 안 함: 원본 없음 {src}")
        return 1
    t0 = dt.datetime.now()
    box = cfg.get("dest_root")
    ok = None if "--all" in sys.argv else approved(box)
    st, changed, errors = sync(src, dst, dry, ok)
    if box and not dry:
        req = write_request(box, changed, t0, make_filter(cfg))
        print(f"확인요청 {sum(req.values()):,}개 ({len(req)}곳) → _SPC사본_확인요청.md, 승인 줄 {len(ok or [])}개")
    sec = (dt.datetime.now() - t0).seconds
    line = f"{t0:%Y-%m-%d %H:%M} {'[모의] ' if dry else ''}원본→사본: " + ", ".join(f"{k} {v:,}" for k, v in st.items()) + f" ({sec}초)"
    print(line)
    if box and not dry:
        lp = os.path.join(box, "_SPC사본_동기화로그.md")
        new = not os.path.exists(lp)
        with open(lp, "a", encoding="utf-8") as fh:
            if new:
                fh.write("# 원본 SPC → 자동화용 사본 동기화 로그\n\n`수집/sync_spc.py` - 원본(바탕화면 SPC)은 읽기만, 사본(spc 자동화\\SPC)에만 복사. 사본에서 지우는 것 없음.\n\n")
            fh.write(f"\n## {line}\n")
            for c in [c for c in changed if "(복사함)" in c][:200]:
                fh.write(f"- {c}\n")
            for e in errors:
                fh.write(f"- 오류 {e}\n")
    return 0

if __name__ == "__main__":
    sys.exit(main())
