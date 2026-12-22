"""Car-log importers: each one recognises one car-log app's export workbook and turns its rows into
the common form shown beside the photo records (docs/data-format.md, "가져오기 방식과 공통 형태").

Only the Macarong export is known for now. Another app's export can be added as one more importer
class with the same two methods, listed in IMPORTERS.
"""
import re

import xlsx_read


class Macarong:
    """Export workbook of the Macarong (마카롱) car-log app: one sheet per kind of entry."""

    name = "macarong"
    SHEET_FUEL, SHEET_DRIVE, SHEET_REPAIR, SHEET_OTHER = "주유(충전)", "주행", "정비", "기타"
    KINDS = ((SHEET_FUEL, "fuel"), (SHEET_DRIVE, "trip"), (SHEET_REPAIR, "repair"), (SHEET_OTHER, "other"))
    DAY = re.compile(r"^\d{4}\.\d{2}\.\d{2}$")  # 2026.01.31

    @classmethod
    def detects(cls, path: str) -> bool:
        """True for a workbook with the 주유(충전) and 주행 sheets. Never raises."""
        names = xlsx_read.sheet_names(path)
        return cls.SHEET_FUEL in names and cls.SHEET_DRIVE in names

    @classmethod
    def rows(cls, path: str) -> list:
        """Rows in the common form. Rows without a 2026.01.31-style date are skipped. Raises
        zipfile.BadZipFile, KeyError, OSError or ValueError when the workbook cannot be read."""
        sheets = xlsx_read.read_sheets(path)
        num = xlsx_read.number
        out = []
        for sheet, kind in cls.KINDS:
            for i, r in enumerate(sheets.get(sheet, ([], []))[1]):
                day = str(r.get("날짜", "")).strip()
                if not cls.DAY.match(day):
                    continue
                out.append({
                    "id": f"m-{kind}-{i}", "kind": kind, "day": day.replace(".", "-"),
                    "odo": num(r.get("누적주행거리")), "type": str(r.get("구분", "")).strip(),
                    "amount": num(r.get("금액")), "price": num(r.get("단가")), "liters": num(r.get("주유량")),
                    "seg": num(r.get("구간거리")), "eff": num(r.get("구간연비")),
                    "item": str(r.get("정비항목") or r.get("지출항목") or "").strip(),
                    "place": str(r.get("장소명") or "").strip(), "memo": str(r.get("메모") or "").strip(),
                })
        return out


IMPORTERS = (Macarong,)


def importer_for(path: str):
    """The importer that recognises this workbook, or None."""
    for imp in IMPORTERS:
        if imp.detects(path):
            return imp
    return None


def read_rows(path: str) -> list:
    """Rows of a car-log export in the common form. Raises ValueError for a workbook no importer
    recognises, and the importer's read errors as they are."""
    imp = importer_for(path)
    if imp is None:
        raise ValueError("not a known car-log export")
    return imp.rows(path)
