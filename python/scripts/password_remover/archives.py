"""展開 ZIP 或 RAR 內的 Excel 報表。"""

from __future__ import annotations

import shutil
import zipfile
import zlib
from pathlib import Path, PurePosixPath
from typing import Iterable, NamedTuple

try:
    import rarfile
except ImportError:
    rarfile = None

from .workbooks import EXCEL_EXTENSIONS


ARCHIVE_EXTENSIONS = {".zip", ".rar"}


class ArchiveMember(NamedTuple):
    path: Path
    filename: str


def configure_unrar(executable: Path) -> None:
    if rarfile is not None:
        rarfile.UNRAR_TOOL = str(executable)


def member_name(filename: str) -> str:
    return PurePosixPath(filename.replace("\\", "/")).name


def copy_members(archive, entries, workspace: Path, password) -> list[ArchiveMember]:
    extracted = []
    for index, entry in enumerate(entries):
        filename = member_name(entry.filename)
        # 磁碟路徑由程式配置，原檔名只用於辨識店家及 MOMO 分類。
        target = workspace / f"{index}{Path(filename).suffix.lower()}"
        with archive.open(entry, pwd=password) as source, target.open("wb") as output:
            shutil.copyfileobj(source, output)
        extracted.append(ArchiveMember(target, filename))
    return extracted


def extract_workbooks(
    source: Path, workspace: Path, passwords: Iterable[str]
) -> tuple[list[ArchiveMember], str | None]:
    """回傳 Excel 成員及成功解開外層壓縮檔的密碼。"""
    if source.suffix.lower() == ".zip":
        return extract_zip(source, workspace, passwords)
    if rarfile is None:
        raise ValueError("處理 RAR 需要 rarfile 和 UnRAR.exe")
    return extract_rar(source, workspace, passwords)


def extract_zip(source: Path, workspace: Path, passwords: Iterable[str]):
    with zipfile.ZipFile(source) as archive:
        entries = [
            entry for entry in archive.infolist()
            if not entry.is_dir() and Path(member_name(entry.filename)).suffix.lower() in EXCEL_EXTENSIONS
        ]
        if not any(entry.flag_bits & 1 for entry in entries):
            return copy_members(archive, entries, workspace, None), None

        for password in passwords:
            try:
                extracted = copy_members(archive, entries, workspace, password.encode("utf-8"))
                return extracted, password
            except RuntimeError as exc:
                if "Bad password" not in str(exc):
                    raise
            except zipfile.BadZipFile as exc:
                # ZipCrypto 的錯誤密碼可能通過初步檢查，到讀取結尾才出現 CRC 錯誤。
                if "Bad CRC" not in str(exc):
                    raise
            except zlib.error:
                # 錯誤密碼也可能在 CRC 檢查前就讓解壓縮失敗。
                continue

    raise ValueError("密碼本沒有可用的 ZIP 解壓密碼")


def extract_rar(source: Path, workspace: Path, passwords: Iterable[str]):
    with rarfile.RarFile(source, errors="strict") as archive:
        if not archive.needs_password():
            return copy_rar_members(archive, workspace, None), None

    for password in passwords:
        try:
            # 加密標頭解析失敗後可能留下不完整的索引，下一次改用新的讀取器。
            with rarfile.RarFile(source, errors="strict") as archive:
                archive.setpassword(password)
                return copy_rar_members(archive, workspace, password), password
        except (rarfile.PasswordRequired, rarfile.RarWrongPassword, rarfile.RarCRCError, rarfile.BadRarFile):
            continue

    raise ValueError("密碼本沒有可用的 RAR 解壓密碼")


def copy_rar_members(archive, workspace: Path, password: str | None) -> list[ArchiveMember]:
    entries = [
        entry for entry in archive.infolist()
        if entry.is_file() and Path(member_name(entry.filename)).suffix.lower() in EXCEL_EXTENSIONS
    ]
    return copy_members(archive, entries, workspace, password)
