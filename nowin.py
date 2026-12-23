""
import os
import subprocess

if os.name == "nt" and os.environ.get("SPC_NOWIN", "1") != "0" and not getattr(subprocess.Popen, "_spc_nowin", False):
    _orig_init = subprocess.Popen.__init__

    def _init(self, *a, **kw):
        if not kw.get("creationflags") and kw.get("startupinfo") is None:
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = 0
            kw["creationflags"] = subprocess.CREATE_NEW_CONSOLE
            kw["startupinfo"] = si
        _orig_init(self, *a, **kw)

    subprocess.Popen.__init__ = _init
    subprocess.Popen._spc_nowin = True
