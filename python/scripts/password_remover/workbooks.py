"""處理 Excel 檔案的開啟密碼。"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable

import msoffcrypto
from msoffcrypto.exceptions import InvalidKeyError
from msoffcrypto.format.ooxml import OOXMLFile


EXCEL_EXTENSIONS = {".xlsx", ".xls"}


def decrypt_workbook(source: Path, destination: Path, passwords: Iterable[str]) -> str | None:
    """解密到暫存檔並回傳有效密碼。未加密的 Excel 可直接使用原檔。"""
    with source.open("rb") as input_file:
        workbook = msoffcrypto.OfficeFile(input_file)
        if not workbook.is_encrypted():
            return None

        for password in passwords:
            try:
                if isinstance(workbook, OOXMLFile):
                    workbook.load_key(password=password, verify_password=True)
                else:
                    workbook.load_key(password=password)

                # 只有通過密碼驗證才寫入完整檔案。
                with destination.open("wb") as output_file:
                    workbook.decrypt(output_file)
                return password
            except InvalidKeyError:
                continue

    raise ValueError("密碼本沒有可用的 Excel 開啟密碼")
