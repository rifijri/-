from _thread import interrupt_main
from pathlib import Path
import os
import subprocess
import sys

import streamlit as st
from streamlit.runtime.scriptrunner import get_script_run_ctx
from streamlit.web.cli import main as streamlit_cli

from views import price_history, quote_create, quote_modification, quote_register


DATA_DIR = Path(__file__).resolve().parent / "data"
ICON_FILE = DATA_DIR / "icon_FFFIB9873JG.ico"

PAGES = {
    "과거 단가 이력 조회": price_history.render,
    "견적 등록": quote_register.render,
    "견적 수정": quote_modification.render,
    "견적 작성": quote_create.render,
}


def create_desktop_shortcut():
    if sys.platform != "win32":
        return None

    if not ICON_FILE.is_file():
        return f"바로가기 아이콘을 찾을 수 없습니다: {ICON_FILE}"

    script = r'''
$ErrorActionPreference = 'Stop'
$desktop = [Environment]::GetFolderPath('DesktopDirectory')

if (-not $desktop) {
    throw '바탕화면 경로를 찾을 수 없습니다.'
}

$link = Join-Path $desktop '견적 이력.lnk'

if (-not (Test-Path -LiteralPath $link)) {
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($link)
    $shortcut.TargetPath = $env:QUOTE_APP_PYTHON
    $shortcut.Arguments = '"' + $env:QUOTE_APP_ENTRY + '"'
    $shortcut.WorkingDirectory = $env:QUOTE_APP_DIRECTORY
    $shortcut.IconLocation = $env:QUOTE_APP_ICON + ',0'
    $shortcut.Save()
}
'''

    env = os.environ.copy()
    env.update({
        "QUOTE_APP_PYTHON": sys.executable,
        "QUOTE_APP_ENTRY": str(Path(__file__).resolve()),
        "QUOTE_APP_DIRECTORY": str(DATA_DIR.parent),
        "QUOTE_APP_ICON": str(ICON_FILE),
    })

    try:
        subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                script,
            ],
            env=env,
            capture_output=True,
            check=True,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.CalledProcessError) as error:
        return f"바탕화면 바로가기를 만들지 못했습니다. {error}"

    return None


def main():
    st.set_page_config(page_title="견적 이력", layout="wide")

    if "shortcut_checked" not in st.session_state:
        st.session_state["shortcut_checked"] = True
        if error := create_desktop_shortcut():
            st.warning(error)

    st.sidebar.header("견적 이력")
    selected = st.sidebar.radio("기능", tuple(PAGES))
    st.sidebar.button("사용 종료", on_click=interrupt_main)
    PAGES[selected](DATA_DIR)


if __name__ == "__main__":
    if get_script_run_ctx(suppress_warning=True) is None:
        streamlit_cli(
            args=[
                "run",
                str(Path(__file__).resolve()),
                "--server.address=127.0.0.1",
                "--server.port=8501",
                "--server.headless=false",
                "--server.showEmailPrompt=false",
            ],
            prog_name="streamlit",
        )
    else:
        main()
