"""掃描平台報表，協調解壓、Excel 解密與日誌。"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Iterator

from .archives import ARCHIVE_EXTENSIONS, ArchiveMember, configure_unrar, extract_workbooks
from .output import save_workbook
from .password_book import PasswordBook, Passwords, Shop, match_shop
from .workbooks import EXCEL_EXTENSIONS, decrypt_workbook


PLATFORM_FOLDERS = {
    "Shopee_files": "Shopee",
    "MOMO_files": "MOMO",
    "PChome_files": "PChome",
    "Yahoo_files": "Yahoo",
    "ETMall_files": "ETMall",
    "mo_store_plus_files": "mo_store_plus",
    "coupang_files": "coupang",
}


def scan_inputs(input_dir: Path) -> Iterator[tuple[Path, str]]:
    for folder, platform in [*PLATFORM_FOLDERS.items(), ("", "")]:
        directory = input_dir / folder
        if not directory.is_dir():
            continue
        for path in sorted(directory.iterdir()):
            if not path.is_file() or path.suffix.lower() not in EXCEL_EXTENSIONS | ARCHIVE_EXTENSIONS:
                continue
            if platform == "Shopee" and "Order.all" not in path.name:
                print(f"[SKIP] 蝦皮只處理檔名含 Order.all 的報表：{path.name}")
                continue
            yield path, platform


def process_workbook(
    workbook: ArchiveMember,
    workspace: Path,
    output_dir: Path,
    platform: str,
    passwords: Passwords,
    archive_name: str,
    archive_shop: Shop | None,
) -> Path:
    shop = archive_shop or match_shop(passwords.values(), workbook.filename, archive_name)
    ordered_passwords = sorted(passwords, key=lambda password: passwords[password] != shop)
    decrypted = workspace / "decrypted"
    password = decrypt_workbook(workbook.path, decrypted, ordered_passwords)
    if password is not None:
        shop = passwords[password]
    if shop is None:
        raise ValueError("無法確認店家，請檢查平台密碼本或檔名中的店家帳號")
    return save_workbook(
        decrypted if password is not None else workbook.path,
        workbook.filename,
        shop,
        platform,
        output_dir,
    )


def process_input(
    source: Path, platform: str, book: PasswordBook, workspace: Path, output_dir: Path
) -> Iterator[tuple[bool, str]]:
    is_archive = source.suffix.lower() in ARCHIVE_EXTENSIONS
    if not is_archive and "MO_Store_Plus" in source.name:
        platform = "mo_store_plus"

    passwords = book.passwords(platform)
    archive_shop = None
    if is_archive:
        archive_passwords = passwords
        if not platform:
            archive_passwords = {
                password: shop for password, (_, shop) in book.legacy_archives.items()
            }
        members, password = extract_workbooks(source, workspace, archive_passwords)
        if password is not None:
            archive_shop = archive_passwords[password]
            if not platform:
                platform = book.legacy_archives[password][0]
                passwords = {**book.passwords(platform), password: archive_shop}
        if not members:
            raise ValueError("壓縮檔內沒有 .xlsx 或 .xls")
    else:
        members = [ArchiveMember(source, source.name)]

    for workbook in members:
        member_platform = platform
        member_passwords = passwords
        if not member_platform and "MO_Store_Plus" in workbook.filename:
            member_platform = "mo_store_plus"
            member_passwords = book.passwords(member_platform)
        label = f"{source.name} / {workbook.filename}" if is_archive else source.name
        try:
            if not member_platform and archive_shop is None:
                raise ValueError("無法辨識平台，請放入對應的 input 平台資料夾")
            output = process_workbook(
                workbook, workspace, output_dir, member_platform, member_passwords,
                source.name, archive_shop,
            )
        except Exception as exc:
            yield False, f"[FAIL] {label}：{exc}"
        else:
            yield True, f"[OK] {label} → {output.name}"


def run_batch(data_root: Path, unrar: Path) -> None:
    configure_unrar(unrar)
    book = PasswordBook.load(data_root / "mapping" / "shops_master.json")
    input_dir = data_root / "input"
    output_dir = data_root / "output"
    temp_dir = data_root / "temp"
    log_dir = data_root / "log"
    for directory in (input_dir, output_dir, temp_dir, log_dir):
        directory.mkdir(exist_ok=True)

    previous_logs = list(log_dir.glob("batch_removal_log_*.txt"))
    log_path = log_dir / f"batch_removal_log_{datetime.now():%Y%m%d_%H%M%S_%f}.txt"
    succeeded = failed = 0
    with log_path.open("x", encoding="utf-8") as log:
        for source, platform in scan_inputs(input_dir):
            print(f"[PROCESS] {platform or 'input'} / {source.name}")
            try:
                with TemporaryDirectory(prefix="report-", dir=temp_dir) as work:
                    for success, message in process_input(source, platform, book, Path(work), output_dir):
                        print(message)
                        log.write(message + "\n")
                        succeeded += int(success)
                        failed += int(not success)
            except Exception as exc:
                message = f"[FAIL] {source.name}：{exc}"
                print(message)
                log.write(message + "\n")
                failed += 1

        summary = f"[STAT] 成功處理：{succeeded}，處理失敗：{failed}"
        print(summary)
        log.write(summary + "\n")

    for old_log in previous_logs:
        try:
            old_log.unlink(missing_ok=True)
        except OSError as exc:
            print(f"[WARN] 無法清除舊日誌 {old_log.name}：{exc}")
    print(f"[LOG] {log_path}")
    print("[CLEANUP] 已清理本次處理的暫存檔")
