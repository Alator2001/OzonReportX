"""
Автообновление собранного приложения (OzonReportX.app / OzonReportX.exe) из релизов GitHub.

Как работает:
1. check() — последний релиз на GitHub и архив для этой системы (macOS arm64 / x86_64, Windows).
   Архивы GitHub собирает 10–15 минут после выхода релиза: пока архива нет, обновления «нет».
2. download() — скачивает архив в папку настроек программы (не в папку с данными), сверяет размер и sha256
   с тем, что отдал GitHub, распаковывает (macOS — ditto: zipfile ломает ссылки внутри .app) и запоминает
   готовое обновление в pending.json.
3. install() — пишет маленький скрипт-установщик и запускает его отдельно от программы. Тот ждёт, пока
   программа закроется, переименовывает старую версию в резервную копию, ставит новую на её место,
   при ошибке возвращает старую и снова открывает программу.

Данные пользователя (отчёты, costs.xlsx, .env с ключами, настройки) лежат в папке с данными
(«Документы/OzonReportX» или выбранная в «Настройках») — вне приложения. Обновление заменяет только само
приложение и папку с данными не трогает никогда.
"""
from __future__ import annotations

import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Callable, Dict, Optional

import requests
from packaging import version as pkg_version

try:
    from scripts.app_paths import CODE_ROOT, DATA_ROOT, DATA_FOLDER_SETTING, FROZEN
except ModuleNotFoundError:
    from app_paths import CODE_ROOT, DATA_ROOT, DATA_FOLDER_SETTING, FROZEN

GITHUB_REPO = "Alator2001/OzonReportX"
API_LATEST = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
UPDATES_DIR = DATA_FOLDER_SETTING.parent / "updates"
PENDING_FILE = UPDATES_DIR / "pending.json"
NAME = "OzonReportX"


def current_version() -> str:
    path = CODE_ROOT / "version.txt"
    try:
        return path.read_text(encoding="utf-8").strip() or "0"
    except OSError:
        return "0"


def is_newer(candidate: str, current: Optional[str] = None) -> bool:
    try:
        return pkg_version.parse(candidate) > pkg_version.parse(current or current_version())
    except pkg_version.InvalidVersion:
        return False


def asset_suffix() -> Optional[str]:
    """Окончание имени архива для этой системы — как его называет packaging/build.py."""
    if sys.platform == "darwin":
        return f"-macOS-{platform.machine()}.zip"
    if os.name == "nt":
        return "-Windows.zip"
    return None


def install_target() -> Optional[Path]:
    """Что заменять: OzonReportX.app (macOS) или папку с OzonReportX.exe (Windows). None — не сборка."""
    if not FROZEN:
        return None
    exe = Path(sys.executable).resolve()
    if sys.platform == "darwin":
        app = exe.parents[2]  # …/OzonReportX.app/Contents/MacOS/OzonReportX
        return app if app.suffix == ".app" else None
    return exe.parent


def check(timeout: float = 15) -> Dict[str, Any]:
    """
    {"available": bool, "version", "name", "notes", "page_url", "asset": {...} | None, "message"}.
    available — есть более новая версия и архив для этой системы уже приложен к релизу.
    """
    response = requests.get(API_LATEST, timeout=timeout, headers={"Accept": "application/vnd.github+json"})
    response.raise_for_status()
    data = response.json()
    latest = str(data.get("tag_name") or "").lstrip("v")
    info = {"version": latest, "name": data.get("name") or latest, "notes": data.get("body") or "",
            "page_url": data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases/latest",
            "asset": None, "available": False}
    if not is_newer(latest):
        info["message"] = f"Установлена последняя версия {current_version()}."
        return info
    suffix = asset_suffix()
    asset = next((a for a in data.get("assets") or [] if suffix and str(a.get("name", "")).endswith(suffix)), None)
    if asset is None:
        info["message"] = f"Вышла версия {latest}, сборка для вашей системы ещё готовится — проверю позже."
        return info
    info["asset"] = {"name": asset["name"], "url": asset["browser_download_url"], "size": int(asset.get("size") or 0),
                     "sha256": str(asset.get("digest") or "").removeprefix("sha256:") or None}
    info["available"] = True
    info["message"] = f"Доступна версия {latest}."
    return info


def pending() -> Optional[Dict[str, Any]]:
    """Скачанное и проверенное обновление, если оно новее текущей версии и на месте."""
    try:
        data = json.loads(PENDING_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not is_newer(str(data.get("version") or "")) or not Path(data.get("path") or "").exists():
        return None
    return data


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def download(info: Dict[str, Any], progress: Optional[Callable[[float], None]] = None) -> Dict[str, Any]:
    """Скачивает, проверяет и распаковывает обновление. Возвращает запись pending.json."""
    asset = info["asset"]
    folder = UPDATES_DIR / info["version"]
    if folder.exists():
        shutil.rmtree(folder)
    folder.mkdir(parents=True)
    archive = folder / asset["name"]
    with requests.get(asset["url"], stream=True, timeout=60) as response:
        response.raise_for_status()
        total = int(response.headers.get("content-length") or asset["size"] or 0)
        done = 0
        with open(archive, "wb") as handle:
            for chunk in response.iter_content(chunk_size=1 << 20):
                handle.write(chunk)
                done += len(chunk)
                if progress and total:
                    progress(done / total)
    if asset["size"] and archive.stat().st_size != asset["size"]:
        raise RuntimeError("Архив скачался не полностью — попробую в следующий раз.")
    if asset.get("sha256") and _sha256(archive) != asset["sha256"]:
        raise RuntimeError("Контрольная сумма архива не совпала с GitHub — обновление не установлено.")

    unpacked = folder / "unpacked"
    if sys.platform == "darwin":
        # ditto сохраняет ссылки и права внутри .app; без них приложение не запустится.
        subprocess.run(["ditto", "-x", "-k", str(archive), str(unpacked)], check=True)
        new_app = unpacked / f"{NAME}.app"
        if not (new_app / "Contents" / "MacOS" / NAME).exists():
            raise RuntimeError("В архиве нет OzonReportX.app.")
        # Скачано не браузером — карантина нет, но снимаем на всякий случай: иначе Gatekeeper спросит снова.
        subprocess.run(["xattr", "-dr", "com.apple.quarantine", str(new_app)], check=False)
        path = new_app
    else:
        import zipfile
        with zipfile.ZipFile(archive) as zf:
            zf.extractall(unpacked)
        path = unpacked / NAME
        if not (path / f"{NAME}.exe").exists():
            raise RuntimeError("В архиве нет OzonReportX.exe.")
    archive.unlink(missing_ok=True)
    record = {"version": info["version"], "name": info["name"], "path": str(path)}
    PENDING_FILE.write_text(json.dumps(record, ensure_ascii=False), encoding="utf-8")
    # Старые скачанные версии больше не нужны.
    for other in UPDATES_DIR.iterdir():
        if other.is_dir() and other.name != info["version"] and other.name != "previous":
            shutil.rmtree(other, ignore_errors=True)
    return record


def can_install() -> Optional[str]:
    """None — можно ставить; иначе причина, почему нельзя (тогда обновление — вручную со страницы релиза)."""
    target = install_target()
    if target is None:
        return "Автообновление работает только в собранном приложении."
    if not os.access(target.parent, os.W_OK):
        return f"Нет прав на запись в {target.parent} — скачайте новую версию со страницы релиза."
    try:
        DATA_ROOT.resolve().relative_to(target.resolve())
        return "Папка с данными лежит внутри приложения — обновление её бы заменило. Выберите другую папку в «Настройках»."
    except ValueError:
        return None


def _installer_script(new: Path, target: Path, backup: Path, pid: int) -> Path:
    log = UPDATES_DIR / "install.log"
    if os.name == "nt":
        exe = target / f"{NAME}.exe"
        script = UPDATES_DIR / "install.cmd"
        script.write_text(
            "@echo off\r\nchcp 65001 >nul\r\n"
            f':wait\r\ntasklist /FI "PID eq {pid}" 2>nul | find "{pid}" >nul\r\n'
            "if not errorlevel 1 (timeout /t 1 /nobreak >nul & goto wait)\r\n"
            "timeout /t 2 /nobreak >nul\r\n"
            f'if exist "{backup}" rmdir /s /q "{backup}"\r\n'
            f'move "{target}" "{backup}" >> "{log}" 2>&1 || goto fail\r\n'
            f'move "{new}" "{target}" >> "{log}" 2>&1 || (move "{backup}" "{target}" & goto fail)\r\n'
            f'del "{PENDING_FILE}"\r\nstart "" "{exe}"\r\nexit /b 0\r\n'
            f':fail\r\necho Обновление не установлено >> "{log}"\r\nstart "" "{exe}"\r\n',
            encoding="utf-8")
        return script
    script = UPDATES_DIR / "install.sh"
    script.write_text(
        "#!/bin/bash\n"
        f'exec >>"{log}" 2>&1\necho "$(date) установка {new} -> {target}"\n'
        f"for i in $(seq 1 120); do kill -0 {pid} 2>/dev/null || break; sleep 0.5; done\n"
        "sleep 1\n"
        f'rm -rf "{backup}"\n'
        f'if mv "{target}" "{backup}"; then\n'
        f'  if mv "{new}" "{target}"; then rm -f "{PENDING_FILE}"; echo готово;\n'
        f'  else mv "{backup}" "{target}"; echo "не удалось поставить новую версию — старая возвращена"; fi\n'
        "else echo \"не удалось убрать старую версию\"; fi\n"
        f'open "{target}"\n',
        encoding="utf-8")
    script.chmod(0o755)
    return script


def install(record: Dict[str, Any]) -> None:
    """Запускает установщик отдельным процессом. После вызова программу нужно закрыть — он ждёт её выхода."""
    problem = can_install()
    if problem:
        raise RuntimeError(problem)
    target = install_target()
    new = Path(record["path"])
    backup = UPDATES_DIR / "previous" / target.name
    backup.parent.mkdir(parents=True, exist_ok=True)
    script = _installer_script(new, target, backup, os.getpid())
    if os.name == "nt":
        flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        subprocess.Popen(["cmd", "/c", str(script)], creationflags=flags, close_fds=True)
    else:
        subprocess.Popen(["/bin/bash", str(script)], start_new_session=True, close_fds=True,
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


if __name__ == "__main__":  # ручная проверка: python scripts/self_update.py
    result = check()
    print(json.dumps({k: v for k, v in result.items() if k != "notes"}, ensure_ascii=False, indent=2))
    print("Готовое обновление:", pending())
    print("Можно ставить:", can_install() or "да")
