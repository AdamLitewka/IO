import sys
import time
from statistics import mean

from openpyxl import load_workbook


def load_matrix(path):
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    header = rows[0][1:]
    n = 0
    while n < len(header) and header[n] is not None:
        n += 1

    d = []
    for i in range(n):
        row = rows[i + 1]
        d_row = []
        for j in range(n):
            v = row[j + 1] if j + 1 < len(row) else None
            if v is None:
                if i != j:
                    raise ValueError(f"{path}: pusta komórka poza przekątną (miasta {i+1}, {j+1})")
                v = 0
            d_row.append(v)
        d.append(d_row)
    return d


def tour_length(tour, d):
    total = 0
    for k in range(len(tour)):
        total += d[tour[k]][tour[(k + 1) % len(tour)]]
    return total


def nearest_neighbor(d, start):
    n = len(d)
    tour = [start]
    unvisited = set(range(n)) - {start}
    while unvisited:
        current = tour[-1]
        nxt = min(unvisited, key=lambda j: (d[current][j], j))
        tour.append(nxt)
        unvisited.remove(nxt)
    return tour


def nn_all_starts(d):
    t0 = time.perf_counter()
    results = []
    for s in range(len(d)):
        tour = nearest_neighbor(d, s)
        results.append((s, tour, tour_length(tour, d)))
    return results, time.perf_counter() - t0


def one_based(tour):
    return [c + 1 for c in tour]


def report(path):
    d = load_matrix(path)
    n = len(d)
    print(f"=== {path}  (n = {n})")

    print(f"Kolejność 1..{n}:           {tour_length(list(range(n)), d)}")

    tour1 = nearest_neighbor(d, 0)
    print(f"NN ze startu w mieście 1:   {tour_length(tour1, d)}")

    results, elapsed = nn_all_starts(d)
    lengths = [r[2] for r in results]
    best_start, best_tour, best_len = min(results, key=lambda r: r[2])
    print(f"NN po wszystkich startach:  min {min(lengths)}, średnia {mean(lengths):.2f}, max {max(lengths)}")
    print(f"Czas (wszystkie {n} startów): {elapsed:.4f} s")
    print(f"Najlepszy start: miasto {best_start + 1}")
    print("Najlepsza trasa (od 1):", ", ".join(map(str, one_based(best_tour))))

    out = path.rsplit(".", 1)[0] + "_NN_best_tour.txt"
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(map(str, one_based(best_tour))) + "\n")
    print(f"Zapisano trasę do: {out}\n")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("python tsp_nn.py plik.xlsx [plik2.xlsx ...]")
        sys.exit(1)
    for p in sys.argv[1:]:
        report(p)
