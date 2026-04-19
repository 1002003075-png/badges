from pathlib import Path
import json
import sys

from openpyxl import load_workbook


def normalize(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def main():
    if len(sys.argv) != 2:
        raise SystemExit("Usage: summarize_workbook.py <xlsx>")

    wb = load_workbook(Path(sys.argv[1]), data_only=True, read_only=False)

    badges = wb["Badges"]
    badge_count = 0
    categories = []
    for row in badges.iter_rows(min_row=2, values_only=True):
        badge_id = normalize(row[0])
        name = normalize(row[1])
        if not badge_id and "***" in name:
            categories.append(name.replace("*", "").strip())
        elif badge_id:
            badge_count += 1

    students = wb["Students"]
    student_count = 0
    class_markers = []
    for row in students.iter_rows(min_row=4, values_only=True):
        first = normalize(row[0])
        second = normalize(row[1])
        third = normalize(row[2])
        if first.startswith("כיתה") and not second and not third:
            class_markers.append(first)
        elif first.isdigit() and second:
            student_count += 1

    tests = wb["הגדרות_מבחנים"]
    test_configs = max((tests.max_row or 1) - 1, 0)

    teachers = wb["Teachers"]
    teacher_count = 0
    for row in teachers.iter_rows(min_row=2, values_only=True):
        if normalize(row[0]):
            teacher_count += 1

    updates = wb["עדכוני קוד"]
    update_labels = []
    for row in updates.iter_rows(min_row=3, max_row=10, values_only=True):
        label = normalize(row[0])
        if label:
            update_labels.append(label)

    print(
        json.dumps(
            {
                "badges": badge_count,
                "categories": categories,
                "students": student_count,
                "class_markers": class_markers,
                "test_configs": test_configs,
                "teachers": teacher_count,
                "code_update_rows": update_labels,
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
