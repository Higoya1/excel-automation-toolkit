"""Independent fixture oracle. Does not run Excel or execute VBA."""
import csv
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "examples"


def read(name):
    with (ROOT / name).open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        header = next(reader)
        if len(set(header)) != len(header) or "" in header:
            raise ValueError(name)
        return [dict(zip(header, row, strict=True)) for row in reader]


def check():
    index = defaultdict(list)
    for row in read("master.csv"):
        index[row["id"]].append(row["label"])
    records = [(name, i, row) for name in ("input-a.csv", "input-b.csv")
               for i, row in enumerate(read(name), start=2)]
    counts = Counter(row["id"] for _, _, row in records if row["id"].strip(" "))
    result = []
    for name, number, row in records:
        key = row["id"]
        candidates = index.get(key, [])
        if not key.strip(" "):
            status = "BLANK_KEY"
        elif not candidates:
            status = "NOT_FOUND"
        elif len(candidates) > 1:
            status = "AMBIGUOUS"
        else:
            status = "MATCH"
        result.append(dict(row, EAT_Source=name, EAT_Record=str(number),
                           EAT_Status=status, EAT_Count=str(counts[key]),
                           EAT_Value=candidates[0] if status == "MATCH" else ""))
    expected = read("expected.csv")
    if not result or result != expected or list(result[0]) != list(expected[0]):
        raise ValueError("Examples differ from the expected report")
    print(len(result), "rows verified", dict(Counter(r["EAT_Status"] for r in result)))


if __name__ == "__main__":
    check()
