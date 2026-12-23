
""
import os, re, glob

def find(spc_dir, principal):
    import rd_derivative as RD
    want = f"{round(principal):,}"
    fs = [f for f in glob.glob(os.path.join(glob.escape(spc_dir), "**", "*.pdf"), recursive=True) if re.search(r"예금", os.path.basename(f))]
    for f in sorted(fs, key=os.path.getmtime, reverse=True)[:12]:
        try:
            t = RD._text(f)
            t = t[0] if isinstance(t, tuple) else t
        except Exception:
            continue
        if not t or want not in t:
            continue
        r = {float(x) for x in re.findall(r"연\s*(\d{1,2}\.\d{2,3})", t) if 0.1 <= float(x) <= 9}
        if len(r) == 1:
            return r.pop() / 100, f
    return None, "정기예금 문서 없음"
