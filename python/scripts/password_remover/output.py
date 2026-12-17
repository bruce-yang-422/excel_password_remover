"""報表命名與輸出。"""

import re
import shutil
from datetime import datetime
from itertools import chain
from pathlib import Path

from .password_book import Shop


def momo_category(filename: str) -> str:
    first, *parts = Path(filename).stem.split("_")
    if not parts or (first.startswith("C") and first[1:].isdigit()):
        return first
    return f"{first}_{parts[0]}"


def save_workbook(source: Path, filename: str, shop: Shop, platform: str, output_dir: Path) -> Path:
    fields = [shop.name, shop.shop_id, shop.account or "UNKNOWN"]
    if platform.casefold() == "momo" and (category := momo_category(filename)):
        fields.append(category)

    base = re.sub(r'[<>:"/\\|?*\x00-\x1f ]', "_", "_".join(fields))
    suffix = Path(filename).suffix.lower()
    now = datetime.now()
    prefix = f"{base}_{now:%Y%m%d_%H%M%S}"
    sequences = chain((f"{number:02d}" for number in range(1, 100)), (f"{now:%f}",))
    for sequence in sequences:
        destination = output_dir / f"{prefix}_{sequence}{suffix}"
        try:
            output_file = destination.open("xb")
        except FileExistsError:
            continue

        try:
            with output_file, source.open("rb") as input_file:
                shutil.copyfileobj(input_file, output_file)
        except BaseException:
            destination.unlink(missing_ok=True)
            raise
        return destination

    raise FileExistsError(f"無法產生可用的輸出檔名：{filename}")
