"""
DartValuation 앱 — 종목코드를 넣으면 10년 실적 + 3년 전망 EPS·BPS·ROE 엑셀(.xls)을 만든다.

  명령줄:   DartValuation 005930
            DartValuation 005930 000660 035420      (여러 종목 한 번에)
            DartValuation 005930 --out-dir D:\\결과 --api-key 발급키
  창 모드:   인자 없이 실행(더블클릭)하면 입력 창이 뜬다.

DART 인증키는 각자 https://opendart.fss.or.kr 에서 무료로 발급받아 사용한다.
처음 한 번 입력하면 사용자 폴더(~/.dart_valuation/api_key.txt)에 저장되어 다음부터는 묻지 않는다.
"""

from __future__ import annotations

import argparse
import os
import sys
import threading

import requests

import dart_valuation as core

APP_NAME = "DartValuation"
VERSION = "1.0.1"
KEY_FILE = os.path.join(core.CACHE_DIR, "api_key.txt")


def _exe_dir() -> str:
    return os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))


def load_key(cli_key: str | None = None) -> str | None:
    """인증키 찾는 순서: --api-key → 환경변수 DART_API_KEY → 실행파일 옆 dart_api_key.txt → 사용자 폴더 저장값"""
    if cli_key:
        return cli_key.strip()
    if os.environ.get("DART_API_KEY"):
        return os.environ["DART_API_KEY"].strip()
    for path in (os.path.join(_exe_dir(), "dart_api_key.txt"), KEY_FILE):
        try:
            with open(path, encoding="utf-8") as fh:
                key = fh.read().strip()
            if key:
                return key
        except OSError:
            pass
    return None


def save_key(key: str) -> None:
    os.makedirs(core.CACHE_DIR, exist_ok=True)
    with open(KEY_FILE, "w", encoding="utf-8") as fh:
        fh.write(key.strip())
    try:
        os.chmod(KEY_FILE, 0o600)
    except OSError:
        pass


def default_out_dir() -> str:
    home = os.path.expanduser("~")
    for sub in ("Desktop", "바탕 화면", "Documents"):
        d = os.path.join(home, sub)
        if os.path.isdir(d):
            return d
    return home


# ───────────────────────── 명령줄 ─────────────────────────
def cli(argv: list[str]) -> int:
    p = argparse.ArgumentParser(prog=APP_NAME,
                                description="종목코드 → 10년 실적 + 3년 전망 EPS·BPS·ROE 엑셀(.xls)")
    p.add_argument("stock_codes", nargs="+", help="6자리 종목코드 (여러 개 가능)")
    p.add_argument("--api-key", help="DART 인증키 (한 번 입력하면 저장됨)")
    p.add_argument("--out-dir", default=".", help="저장 폴더 (기본: 현재 폴더)")
    p.add_argument("--years", type=int, default=10, help="실적 연수 (기본 10)")
    p.add_argument("--forecast", type=int, default=3, help="전망 연수 (기본 3)")
    p.add_argument("--version", action="version", version=f"{APP_NAME} {VERSION}")
    args = p.parse_args(argv)

    key = load_key(args.api_key)
    if not key:
        print("DART 인증키가 없습니다. https://opendart.fss.or.kr 에서 발급받은 키를 입력하세요.")
        key = input("인증키: ").strip()
        if not key:
            return 1
        save_key(key)
        print(f"인증키를 저장했습니다: {KEY_FILE}")
    elif args.api_key:
        save_key(key)

    os.makedirs(args.out_dir, exist_ok=True)
    failed = 0
    for code in args.stock_codes:
        print(f"\n===== {code} =====")
        try:
            core.run(code, key, args.years, args.forecast, out_dir=args.out_dir)
        except (ValueError, core.DartError, requests.RequestException) as e:
            print(f"오류: {e}", file=sys.stderr)
            failed += 1
    return 1 if failed else 0


# ───────────────────────── 창 모드 ─────────────────────────
def gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    root = tk.Tk()
    root.title(f"{APP_NAME} {VERSION} — EPS·BPS·ROE 엑셀 만들기")
    root.geometry("720x520")

    frm = tk.Frame(root, padx=12, pady=10)
    frm.pack(fill="x")

    tk.Label(frm, text="종목코드").grid(row=0, column=0, sticky="w")
    code_var = tk.StringVar(value="005930")
    tk.Entry(frm, textvariable=code_var, width=40).grid(row=0, column=1, sticky="we", padx=6)
    tk.Label(frm, text="여러 개는 쉼표로 (예: 005930, 000660)", fg="gray").grid(row=0, column=2, sticky="w")

    tk.Label(frm, text="DART 인증키").grid(row=1, column=0, sticky="w", pady=4)
    key_var = tk.StringVar(value=load_key() or "")
    tk.Entry(frm, textvariable=key_var, width=40, show="*").grid(row=1, column=1, sticky="we", padx=6)
    tk.Label(frm, text="opendart.fss.or.kr 에서 무료 발급", fg="gray").grid(row=1, column=2, sticky="w")

    tk.Label(frm, text="저장 폴더").grid(row=2, column=0, sticky="w")
    dir_var = tk.StringVar(value=default_out_dir())
    tk.Entry(frm, textvariable=dir_var, width=40).grid(row=2, column=1, sticky="we", padx=6)
    tk.Button(frm, text="찾아보기",
              command=lambda: dir_var.set(filedialog.askdirectory(initialdir=dir_var.get()) or dir_var.get())
              ).grid(row=2, column=2, sticky="w")
    frm.columnconfigure(1, weight=1)

    log_box = scrolledtext.ScrolledText(root, height=20, font=("Consolas", 10))
    log_box.pack(fill="both", expand=True, padx=12, pady=(4, 0))

    status = tk.StringVar(value="종목코드와 인증키를 넣고 [엑셀 만들기]를 누르세요. (종목당 수 분 걸릴 수 있음)")
    tk.Label(root, textvariable=status, anchor="w").pack(fill="x", padx=12)

    def log(msg: str) -> None:
        root.after(0, lambda: (log_box.insert("end", msg + "\n"), log_box.see("end")))

    def work(codes, key, out_dir):
        made, errors = [], []
        for code in codes:
            log(f"===== {code} =====")
            try:
                made.append(core.run(code, key, out_dir=out_dir, log=log))
            except Exception as e:  # 창 모드에서는 모든 오류를 사용자에게 보여준다
                errors.append(f"{code}: {e}")
                log(f"오류: {e}")

        def done():
            btn.config(state="normal")
            status.set(f"완료: {len(made)}개 생성, {len(errors)}개 실패")
            if made:
                if messagebox.askyesno(APP_NAME, f"{len(made)}개 파일을 만들었습니다.\n저장 폴더를 열까요?"):
                    open_folder(out_dir)
            elif errors:
                messagebox.showerror(APP_NAME, "\n".join(errors))
        root.after(0, done)

    def start():
        codes = [c.strip() for c in code_var.get().replace(" ", ",").split(",") if c.strip()]
        key = key_var.get().strip()
        if not codes or not key:
            messagebox.showwarning(APP_NAME, "종목코드와 DART 인증키를 입력하세요.")
            return
        save_key(key)
        out_dir = dir_var.get() or default_out_dir()
        os.makedirs(out_dir, exist_ok=True)
        btn.config(state="disabled")
        status.set("수집 중… (DART 응답에 따라 종목당 1~5분)")
        threading.Thread(target=work, args=(codes, key, out_dir), daemon=True).start()

    btn = tk.Button(root, text="엑셀 만들기", width=16, command=start)
    btn.pack(pady=8)
    root.mainloop()
    return 0


def open_folder(path: str) -> None:
    import subprocess
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 - 사용자가 고른 저장 폴더를 탐색기로 연다
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def main() -> int:
    if len(sys.argv) > 1:
        return cli(sys.argv[1:])
    try:
        return gui()
    except Exception as e:  # tkinter 없음(서버 등) → 명령줄 사용법 안내
        print(f"창 모드를 열 수 없습니다 ({e}). 명령줄로 실행하세요: {APP_NAME} 005930")
        return 1


if __name__ == "__main__":
    sys.exit(main())
