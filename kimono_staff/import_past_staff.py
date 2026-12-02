"""過去のシフト表 (Excel) からスタッフ名簿 CSV を作成する。

使い方:
    python kimono_staff/import_past_staff.py "C:/path/to/キモノショー2024 (シフト).xlsx"

出力された CSV を、スプレッドシートの「スタッフ」シートに
[ファイル] → [インポート] → [現在のシートに追加] で取り込む。
"""

from __future__ import annotations

import argparse
import csv
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

EMAIL_PATTERN = re.compile(r"[\w.+-]+@[\w-]+(\.[\w-]+)+")
SUMMARY_SHEET = "シフト"
OUTPUT_HEADERS = ["スタッフID", "氏名", "メール", "電話", "語学", "前回会場", "備考"]
DEFAULT_OUTPUT = Path(__file__).resolve().parent.parent / "output" / "staff_master.csv"


@dataclass
class Staff:
    name: str
    emails: list[str] = field(default_factory=list)
    languages: set[str] = field(default_factory=set)
    venues: list[str] = field(default_factory=list)
    is_leader: bool = False

    def to_row(self) -> list[str]:
        note = "前回リーダー" if self.is_leader else ""
        if len(self.emails) > 1:
            note = " / ".join(filter(None, [note, "別メール: " + ", ".join(self.emails[1:])]))
        return [
            "",
            self.name,
            self.emails[0] if self.emails else "",
            "",
            "・".join(sorted(self.languages)),
            "・".join(self.venues),
            note,
        ]


def normalize_name(name: str) -> str:
    """全角・半角スペースを除いた照合用の氏名を返す。"""
    return re.sub(r"\s+", "", name.replace("\u3000", " "))


def find_column(header: tuple[object, ...], label: str) -> int | None:
    for index, value in enumerate(header):
        if isinstance(value, str) and value.strip() == label:
            return index
    return None


def collect_staff(workbook_path: Path) -> dict[str, Staff]:
    workbook = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    staff_by_key: dict[str, Staff] = {}

    for sheet in workbook.worksheets:
        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            continue
        header = rows[0]
        name_col = find_column(header, "氏名")
        lang_col = find_column(header, "語学")
        if name_col is None:
            continue
        is_venue_sheet = sheet.title != SUMMARY_SHEET

        # 1行目: 見出し、2行目: 枠名、3行目: 人数集計 のため 4行目から読む
        for row in rows[3:]:
            raw_name = row[name_col] if name_col < len(row) else None
            if not isinstance(raw_name, str) or not raw_name.strip():
                continue
            if raw_name.strip().startswith("【"):
                continue  # 会場名などの区切り行
            display_name = re.sub(r"[\s\u3000]+", " ", raw_name.strip())
            key = normalize_name(display_name)
            staff = staff_by_key.setdefault(key, Staff(name=display_name))

            for cell in row:
                if not isinstance(cell, str):
                    continue
                match = EMAIL_PATTERN.search(cell)
                if match and match.group(0).lower() not in (e.lower() for e in staff.emails):
                    staff.emails.append(match.group(0))
                if "リーダー" in cell:
                    staff.is_leader = True

            if lang_col is not None and lang_col < len(row):
                language = row[lang_col]
                if isinstance(language, str) and language.strip():
                    staff.languages.add(language.strip())

            if is_venue_sheet and sheet.title not in staff.venues:
                staff.venues.append(sheet.title)

    workbook.close()
    return staff_by_key


def write_csv(staff_list: list[Staff], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(OUTPUT_HEADERS)
        for staff in staff_list:
            writer.writerow(staff.to_row())


def main() -> None:
    parser = argparse.ArgumentParser(description="過去のシフト表からスタッフ名簿CSVを作成します")
    parser.add_argument("input", type=Path, help="過去のシフト表 (.xlsx)")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUTPUT, help="出力CSVのパス")
    args = parser.parse_args()

    staff_list = sorted(collect_staff(args.input).values(), key=lambda s: s.name)
    write_csv(staff_list, args.output)

    without_email = [s.name for s in staff_list if not s.emails]
    print(f"スタッフ {len(staff_list)} 名を書き出しました: {args.output}")
    print(f"  メールあり: {len(staff_list) - len(without_email)} 名 / メールなし: {len(without_email)} 名")
    if without_email:
        print("  ※メールなしの方は手動で連絡先を補ってください: " + "、".join(without_email))


if __name__ == "__main__":
    main()
