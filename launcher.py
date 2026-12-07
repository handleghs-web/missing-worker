# -*- coding: utf-8 -*-
"""
미수검자 관리 런처
- 공유폴더에 있는 launcher.exe 를 실행하면, 최신 버전을 내 PC로 복사한 뒤 내 PC에서 프로그램을 실행합니다.
- 공유폴더에서 직접 실행해도 느리지 않습니다. (프로그램은 항상 내 PC에서 돕니다)
- 공유폴더 구성: launcher.exe / version.txt / app.zip
"""
import os, sys, shutil, zipfile, subprocess, ctypes
from pathlib import Path

APP = "MisugeomManager"


def msg(text):
    try:
        ctypes.windll.user32.MessageBoxW(0, text, "미수검자 관리", 0x10)
    except Exception:
        print(text)


def main():
    here = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
    local = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / APP / "app"
    ver_remote = here / "version.txt"
    ver_local = local / "version.txt"
    exe_local = local / "misugeom_manager" / "misugeom_manager.exe"
    remote_v = ver_remote.read_text(encoding="utf-8").strip() if ver_remote.exists() else ""
    local_v = ver_local.read_text(encoding="utf-8").strip() if ver_local.exists() else ""
    if remote_v and (remote_v != local_v or not exe_local.exists()):
        zp = here / "app.zip"
        if not zp.exists():
            if not exe_local.exists():
                return msg("app.zip 을 찾을 수 없습니다.\n공유폴더 구성을 확인해 주세요.")
        else:
            tmp = local.parent / "app_new"
            shutil.rmtree(tmp, ignore_errors=True)
            tmp.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(zp) as z:
                z.extractall(tmp)
            (tmp / "version.txt").write_text(remote_v, encoding="utf-8")
            shutil.rmtree(local, ignore_errors=True)
            os.replace(tmp, local)
    if not exe_local.exists():
        return msg("프로그램을 설치하지 못했습니다.\n원내 IT 담당자에게 문의해 주세요.")
    subprocess.Popen([str(exe_local)], cwd=str(exe_local.parent))


if __name__ == "__main__":
    main()
