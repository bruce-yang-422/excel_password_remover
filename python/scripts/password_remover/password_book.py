"""讀取平台密碼與店家資料。"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable


@dataclass(frozen=True)
class Shop:
    name: str
    shop_id: str
    account: str

    @classmethod
    def from_record(cls, record: dict) -> "Shop":
        return cls(
            str(record.get("shop_name") or record.get("name") or ""),
            str(record.get("shop_id") or "UNKNOWN"),
            str(record.get("shop_account") or record.get("account") or ""),
        )


Passwords = dict[str, Shop]


@dataclass
class PasswordBook:
    platforms: dict[str, Passwords]
    legacy_archives: dict[str, tuple[str, Shop]]

    @classmethod
    def load(cls, path: Path) -> "PasswordBook":
        with path.open(encoding="utf-8-sig") as file:
            data = json.load(file)

        platforms: dict[str, Passwords] = {}
        for platform, records in data.get("platform_index", {}).items():
            candidates = platforms.setdefault(platform.casefold(), {})
            for password, record in records.items():
                if password:
                    candidates[password] = Shop.from_record(record)

        legacy_archives = {}
        for record in data.get("compressed_files", []):
            password = record.get("password")
            platform = str(record.get("platform") or "").casefold()
            if password and platform != "shopee":
                legacy_archives.setdefault(password, (platform, Shop.from_record(record)))

        return cls(platforms, legacy_archives)

    def passwords(self, platform: str) -> Passwords:
        return self.platforms.get(platform.casefold(), {})


def match_shop(candidates: Iterable[Shop], *filenames: str) -> Shop | None:
    """優先以帳號識別店家，其次比對店名。"""
    shops = set(candidates)
    names = tuple(filename.casefold() for filename in filenames)
    for field in ("account", "name"):
        matches = {
            shop for shop in shops
            if (value := getattr(shop, field)) and any(value.casefold() in name for name in names)
        }
        if matches:
            return next(iter(matches)) if len(matches) == 1 else None
    return next(iter(shops)) if len(shops) == 1 else None
