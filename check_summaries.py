"""Check arithmetic in the supplementary tables using aggregate counts and means."""
import argparse
from itertools import product
from math import isclose
from statistics import mean

from openpyxl import load_workbook


def rows(book, sheet):
    records = book[sheet].iter_rows(min_row=4, values_only=True)
    header = next(records)
    return [dict(zip(header, row)) for row in records if row and row[0] is not None]


def check(actual, reference, label):
    if not isclose(actual, reference, abs_tol=1e-7, rel_tol=0):
        raise ValueError(f"{label} was {actual}, expected {reference}")


def count_halves(sizes):
    """Count subsets with half the total size by dynamic programming."""
    half, odd = divmod(sum(sizes), 2)
    if odd:
        raise ValueError("An equal split requires an even total")
    counts = [1] + [0] * half
    for size in sizes:
        for k in range(half, size - 1, -1):
            counts[k] += counts[k - size]
    return half, counts[half]


def overlap(book, studies):
    parts = rows(book, "Partitions")
    summaries = rows(book, "Table S10")
    check(len(summaries), 4, "S10 rows")
    single_study = sum(s["Study-specific entries"] for s in studies)
    for group in ("All studies", "Digestive"):
        sizes = [s["Human samples"] for s in studies
                 if group == "All studies" or s["Body site"] == "Digestive system"]
        half, subsets = count_halves(sizes)
        data = [r for r in parts if r["Sample set"] == group]
        check(2 * len(data), subsets, group)
        check(len({r["Partition"] for r in data}), len(data), "Partition IDs")
        union = data[0]["Total detected"]
        repeated = data[0]["Repeated entries A"] + data[0]["Repeated entries B"] - data[0]["Shared entries"]
        shared, coverage = [], []
        for r in data:
            check(r["Samples per half"], half, "Half size")
            check(r["Total detected"], union, "Union")
            a, b = r["Entries A"], r["Entries B"]
            j = a + b - union
            check(j, r["Shared entries"], "Intersection")
            check(r["Repeated entries A"] + r["Repeated entries B"] - j, repeated, "Repeated union")
            shared.append(j)
            coverage.append((max(a, b), min(a, b), j))
        above = sum(lo <= r["Expected per half"] < hi
                    for (hi, lo, _), r in zip(coverage, data))
        print(f"{group}, n={sum(sizes)}, half={half}, subsets={subsets}, pairs={len(data)}")
        print(f"  Mean intersection {mean(shared):.6f}, one side above expectation {above}/{len(data)}")
        print(f"  Largest half, complement, intersection {max(coverage)}")
        for row in summaries:
            label = row["Entry set"]
            if label.startswith("Digestive") != (group == "Digestive"):
                continue
            multiple = label == "Entries in multiple studies"
            k = union - single_study if multiple else repeated
            check(k, row["Eligible entries"], label)
            expected = row["Expected shared"]
            if not multiple and row["Random allocation"] == "All samples":
                check(2 * mean(r["Expected per half"] for r in data) - union, expected, label)
            observed_share = 1 - mean(shared) / k
            expected_share = 1 - expected / k
            above_mean = sum(j < expected for j in shared)
            for col, value in [("Observed shared", mean(shared)), ("Observed share", observed_share),
                               ("Expected share", expected_share), ("Partitions", len(data)),
                               ("Partitions above mean expectation", above_mean)]:
                check(value, row[col], col)
            print(f"  {label}, {row['Random allocation']}, K={k}, observed {observed_share:.3%}, "
                  f"expected {expected_share:.3%} (S10 shared mean {expected:.6f}), "
                  f"above expected one-side count {above_mean}/{len(data)}")


def contrasts(book, studies):
    samples = {r["Study code"]: r["Human samples"] for r in studies}
    metrics = rows(book, "Table S3")
    values = {(r["Study code"], r["Method"]): r for r in metrics}
    codes = sorted({code for code, _ in values})
    methods = sorted({name for _, name in values})
    references = rows(book, "Table S4")
    ref = {(r["Omitted study"], r["Weighting unit"], r["Method"]): r for r in references}
    check(len(metrics), len(codes) * len(methods), "S3 rows")
    check(len(references), len(ref), "Unique S4 rows")
    check(len(ref), (len(codes) + 1) * 3 * len(methods), "S4 rows")
    print("\nRanker minus Prevalence    AUC         AP")
    for omit, unit in product(["None"] + codes, ["Study", "Sample", "Pair"]):
        weights = {}
        for code in codes:
            if code != omit:
                pairs = values[code, "Ranker"]["Positive–negative pairs"]
                weights[code] = {"Study": 1, "Sample": samples[code], "Pair": pairs}[unit]
        total = sum(weights.values())
        for method in methods:
            row = ref[omit, unit, method]
            check(len(weights), row["Studies"], "Study count")
            differences = []
            for metric in ("AUC", "AP"):
                delta = sum(w * (values[c, "Ranker"][metric] - values[c, method][metric])
                            for c, w in weights.items()) / total
                check(delta, row["Ranker minus method " + metric], f"{omit} {unit} {method} {metric}")
                differences.append(delta)
            if method == "Prevalence":
                print(f"Omit {omit:4}   {unit:7}    {differences[0]:+.6f}   {differences[1]:+.6f}")
    print(f"Checked both contrasts for all {len(ref)} rows of Table S4.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", help="Path to Supplementary_Tables.xlsx")
    book = load_workbook(parser.parse_args().workbook, read_only=True, data_only=True)
    try:
        study_rows = rows(book, "Table S1")
        overlap(book, study_rows)
        contrasts(book, study_rows)
    finally:
        book.close()
