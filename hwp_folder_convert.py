"""
hwp_folder_convert.py
폴더 안의 모든 HWP/HWPX 파일을 PDF로 일괄 변환합니다.

사용법:
  python hwp_folder_convert.py <폴더경로>         # 단일 폴더
  python hwp_folder_convert.py <폴더경로> -r      # 하위 폴더까지 재귀
  python hwp_folder_convert.py <폴더경로> -d      # 변환 성공 시 원본 HWP 삭제
  python hwp_folder_convert.py <폴더경로> -r -d   # 재귀 + 원본 삭제
  python hwp_folder_convert.py                    # 실행 후 경로 입력

의존성:
  pip install pywin32
"""

import sys
import os
import configparser
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent


def load_config():
    cfg = configparser.ConfigParser()
    ini_path = SCRIPT_DIR / "hwp2pdf.ini"
    cfg.read(str(ini_path), encoding="utf-8")
    return {
        "overwrite": cfg.getint("Main", "OptionOverwrite", fallback=0),
        "save_to_current": cfg.getboolean("Main", "SaveToCurrentPath", fallback=True),
        "save_path": cfg.get("Main", "SavePath", fallback="").strip(),
    }


def get_output_path(hwp_file: Path, cfg: dict) -> Path:
    if cfg["save_to_current"] or not cfg["save_path"]:
        return hwp_file.with_suffix(".pdf")
    out_dir = Path(cfg["save_path"])
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir / (hwp_file.stem + ".pdf")


def collect_hwp_files(folder: Path, recursive: bool) -> list:
    patterns = ["*.hwp", "*.hwpx", "*.HWP", "*.HWPX"]
    files = []
    for pat in patterns:
        if recursive:
            files.extend(folder.rglob(pat))
        else:
            files.extend(folder.glob(pat))
    # 중복 제거 후 정렬
    return sorted(set(files))


def convert_all(folder: Path, recursive: bool, delete_original: bool):
    cfg = load_config()
    hwp_files = collect_hwp_files(folder, recursive)

    if not hwp_files:
        print("변환할 HWP/HWPX 파일이 없습니다.")
        return

    print(f"총 {len(hwp_files)}개 파일 발견\n")

    try:
        import win32com.client
    except ImportError:
        print("[오류] pywin32가 설치되어 있지 않습니다.")
        print("  pip install pywin32  를 먼저 실행해 주세요.")
        sys.exit(1)

    try:
        hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
    except Exception:
        print("[오류] 한컴오피스(HWP)가 설치되어 있지 않거나 COM 등록이 되어 있지 않습니다.")
        sys.exit(1)

    # 보안 모듈 등록 (팝업 방지)
    module_dll = SCRIPT_DIR / "FilePathCheckerModuleExample.dll"
    if module_dll.exists():
        try:
            hwp.RegisterModule("FilePathCheckerModuleExample", "FilePathCheckerModuleExample")
        except Exception:
            pass

    # 창 숨김
    try:
        hwp.XHwpWindows.Item(0).Visible = False
    except Exception:
        pass

    success, skipped, failed = 0, 0, 0

    for hwp_file in hwp_files:
        pdf_path = get_output_path(hwp_file, cfg)
        rel = hwp_file.relative_to(folder) if hwp_file.is_relative_to(folder) else hwp_file

        if pdf_path.exists():
            print(f"  [건너뜀] {rel}  (PDF 이미 존재)")
            skipped += 1
            continue

        tmp_path = pdf_path.with_suffix(".pdf.tmp")
        print(f"  변환중  {rel} ...", end=" ", flush=True)
        try:
            hwp.Open(str(hwp_file), "HWP", "forceopen:true")
            hwp.SaveAs(str(tmp_path), "PDF", "")
            tmp_path.rename(pdf_path)
            print("완료")
            success += 1
        except Exception as e:
            print(f"실패 ({e})")
            if tmp_path.exists():
                tmp_path.unlink()
            failed += 1

    try:
        hwp.Quit()
    except Exception:
        pass

    print(f"\n변환 완료: 성공 {success}  /  건너뜀 {skipped}  /  실패 {failed}")

    # PDF가 존재하는 HWP 파일 일괄 삭제
    if delete_original:
        print("\n[원본 삭제] PDF와 같은 이름의 HWP 파일을 삭제합니다...")
        deleted = 0
        for hwp_file in collect_hwp_files(folder, recursive):
            pdf_path = get_output_path(hwp_file, cfg)
            if pdf_path.exists():
                rel = hwp_file.relative_to(folder) if hwp_file.is_relative_to(folder) else hwp_file
                hwp_file.unlink()
                print(f"  삭제  {rel}")
                deleted += 1
        print(f"\n원본 삭제 완료: {deleted}개")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    flags = [a for a in sys.argv[1:] if a.startswith("-")]
    recursive = "-r" in flags or "--recursive" in flags
    delete_original = "-d" in flags or "--delete" in flags

    if args:
        folder_str = args[0]
    else:
        folder_str = input("변환할 폴더 경로를 입력하세요: ").strip().strip('"')

    folder = Path(folder_str)
    if not folder.exists():
        print(f"[오류] 경로가 존재하지 않습니다: {folder}")
        sys.exit(1)
    if not folder.is_dir():
        print(f"[오류] 폴더가 아닙니다: {folder}")
        sys.exit(1)

    mode = "재귀" if recursive else "단일 폴더"
    del_msg = " + 원본 삭제" if delete_original else ""
    print(f"대상 폴더: {folder}  [{mode} 모드{del_msg}]\n")
    convert_all(folder, recursive, delete_original)


if __name__ == "__main__":
    main()
