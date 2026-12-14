# -*- coding: utf-8 -*-
"""
deploy_oracle.py
50_ScreeningHub를 오라클 서버(168.110.38.90)에 배포하고:
1. /home/ubuntu/apps/50_ScreeningHub 에 코드 및 템플릿 업로드
2. /home/ubuntu/apps/manager.py 에 포트 8550으로 등록 및 서비스 시작
3. crontab 에 평일 20:05 KST 자동 스크리닝 배치 등록 (중복 방지)
"""

import base64
import sys
import tarfile
import subprocess
import tempfile
from pathlib import Path

CURRENT_DIR = Path(__file__).resolve().parent
# d:\AI Investing\50_ScreeningHub -> d:\AI Investing
ROOT_DIR = CURRENT_DIR.parent
KEY_FILE = ROOT_DIR / "00 API Key" / "ssh-key-2026-10-24.key"
HOST_IP = "168.110.38.90"
USER = "ubuntu"
APP_NAME = "50_ScreeningHub"
REMOTE_DIR = f"/home/ubuntu/apps/{APP_NAME}"
PORT = 8550

EXCLUDE_NAMES = {
    ".git", "__pycache__", "app.log", ".pytest_cache", ".tmp", "output",
}


def tar_filter(tarinfo):
    parts = Path(tarinfo.name).parts
    if any(x in EXCLUDE_NAMES for x in parts):
        return None
    return tarinfo


def run_ssh(cmd_str: str):
    ssh_cmd = [
        "ssh", "-i", str(KEY_FILE),
        "-o", "StrictHostKeyChecking=no",
        "-o", "ConnectTimeout=15",
        f"{USER}@{HOST_IP}",
        cmd_str,
    ]
    return subprocess.run(ssh_cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")


def run_scp(local_file: Path, remote_dest: str):
    scp_cmd = [
        "scp", "-i", str(KEY_FILE),
        "-o", "StrictHostKeyChecking=no",
        "-o", "ConnectTimeout=15",
        str(local_file),
        f"{USER}@{HOST_IP}:{remote_dest}",
    ]
    return subprocess.run(scp_cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")


def main():
    print("=" * 64)
    print(f"  {APP_NAME} Deploy to Oracle Server ({HOST_IP}:{PORT})")
    print("=" * 64)

    if not KEY_FILE.exists():
        print(f"[ERROR] SSH Key not found: {KEY_FILE}")
        sys.exit(1)

    with tempfile.NamedTemporaryFile(suffix=".tar.gz", delete=False) as tmp:
        tmp_tar = Path(tmp.name)

    try:
        # 1. 패키징
        print("\n[1/5] 로컬 파일 패키징 중...")
        with tarfile.open(tmp_tar, "w:gz") as tar:
            for item in CURRENT_DIR.iterdir():
                if item.name not in EXCLUDE_NAMES and not item.name.startswith("deploy_"):
                    tar.add(item, arcname=item.name, filter=tar_filter)
        print(f"      패키지 크기: {tmp_tar.stat().st_size / 1024:.1f} KB")

        # 2. SCP 전송
        print("\n[2/5] 오라클 서버로 전송 중...")
        res = run_scp(tmp_tar, f"/home/ubuntu/tmp_{APP_NAME}.tar.gz")
        if res.returncode != 0:
            print(f"[ERROR] SCP 실패: {res.stderr}")
            sys.exit(1)

        # 3. 압축 해제 및 디렉터리 준비
        print("\n[3/5] 서버 압축 해제 및 output 디렉터리 구성 중...")
        setup_cmd = (
            f"mkdir -p {REMOTE_DIR}/output && "
            f"tar -xzf /home/ubuntu/tmp_{APP_NAME}.tar.gz -C {REMOTE_DIR} && "
            f"rm -f /home/ubuntu/tmp_{APP_NAME}.tar.gz"
        )
        res = run_ssh(setup_cmd)
        if res.returncode != 0:
            print(f"[ERROR] 서버 설정 실패: {res.stderr}")
            sys.exit(1)

        # 4. manager.py 등록 (중복 방지) 및 서비스 재시작
        print("\n[4/5] manager.py 포트 8550 등록 및 웹 앱 기동 중...")
        reg_py = (
            "from pathlib import Path\n"
            "p = Path('/home/ubuntu/apps/manager.py')\n"
            "txt = p.read_text(encoding='utf-8')\n"
            "entry = '    (\"50_ScreeningHub\", 8550, \"Daily Screening Hub\"),'\n"
            "old_entry = '    (\"90_ScreeningHub\", 8550, \"Daily Screening Hub\"),'\n"
            "if old_entry in txt:\n"
            "    txt = txt.replace(old_entry, entry, 1)\n"
            "    p.write_text(txt, encoding='utf-8')\n"
            "    print('Renamed 90_ScreeningHub -> 50_ScreeningHub in manager.py')\n"
            "elif '50_ScreeningHub' not in txt:\n"
            "    marker = '    (\"45_RealEstate\", 8545, \"Real Estate vs Stock\"),'\n"
            "    if marker in txt:\n"
            "        txt = txt.replace(marker, marker + '\\n' + entry, 1)\n"
            "        p.write_text(txt, encoding='utf-8')\n"
            "        print('Added 50_ScreeningHub to manager.py')\n"
            "    else:\n"
            "        print('WARNING: marker not found in manager.py')\n"
            "else:\n"
            "    print('50_ScreeningHub already registered in manager.py')\n"
        )
        reg_b64 = base64.b64encode(reg_py.encode("utf-8")).decode("ascii")
        res = run_ssh(
            f"echo {reg_b64} | base64 -d | /home/ubuntu/venv_apps/bin/python3 && "
            f"/home/ubuntu/venv_apps/bin/python3 /home/ubuntu/apps/manager.py restart 8550"
        )
        print(res.stdout)
        if res.returncode != 0:
            print(f"[WARN] manager.py stderr: {res.stderr}")

        # 5. crontab 평일 20:05 KST 등록 (중복 방지)
        print("\n[5/5] 평일 20:05 KST cron 자동 스케줄 등록 중...")
        cron_line = (
            f"5 20 * * 1-5 /home/ubuntu/venv_apps/bin/python3 "
            f"{REMOTE_DIR}/batch_runner.py --cron >> {REMOTE_DIR}/output/cron_batch.log 2>&1"
        )
        cron_cmd = (
            f"(crontab -l 2>/dev/null | grep -v 'ScreeningHub/batch_runner.py'; "
            f"echo '{cron_line}') | crontab - && crontab -l | grep ScreeningHub"
        )
        res = run_ssh(cron_cmd)
        print("      등록된 cron:", res.stdout.strip())
        if res.returncode != 0:
            print(f"[ERROR] cron 등록 실패: {res.stderr}")
            sys.exit(1)

        print("\n" + "=" * 64)
        print(f"  배포 완료! 웹 다운로드 페이지: http://{HOST_IP}:{PORT}/")
        print("=" * 64)
    finally:
        tmp_tar.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
