"""THP 7/A gider -> yansıtma -> gelir tablosu hesap eşleştirmeleri."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True, slots=True)
class GroupMapping:
    gider_grup: str
    yansitma_hesap: str
    gelir_tablosu_hesap: str
    etiket: str


DEFAULT_MAPPINGS: dict[str, GroupMapping] = {
    "740": GroupMapping("740", "741.01.0001", "622.01.0001", "Hizmet Üretim Maliyeti"),
    "750": GroupMapping("750", "751.01.0001", "630.01.0001", "AR-GE Giderleri"),
    "760": GroupMapping("760", "761.01.0001", "631.01.0001", "Pazarlama Satış Dağıtım"),
    "770": GroupMapping("770", "771.01.0001", "632.01.0001", "Genel Yönetim Giderleri"),
    "780": GroupMapping("780", "781.01.0001", "660.01.0001", "Finansman Giderleri"),
}


def load_mappings(path: Path | None = None) -> dict[str, GroupMapping]:
    """Varsayılan THP 7/A eşleştirmelerini yükler; varsa kullanıcı JSON'u ile günceller."""
    mappings = dict(DEFAULT_MAPPINGS)
    if path is None:
        return mappings

    raw = json.loads(path.read_text(encoding="utf-8"))
    for grup, cfg in raw.items():
        key = str(grup).strip()[:3]
        base = mappings.get(key)
        etiket = str(cfg.get("etiket") or (base.etiket if base else f"{key} Giderleri"))
        mappings[key] = GroupMapping(
            gider_grup=key,
            yansitma_hesap=str(cfg["yansitma"]).strip(),
            gelir_tablosu_hesap=str(cfg["gelir_tablosu"]).strip(),
            etiket=etiket,
        )
    return mappings
