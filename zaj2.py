import sys
import time
from statistics import mean

import csv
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
                    raise ValueError(f"{path}: pusta komorka poza przekatna (miasta {i+1}, {j+1})")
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

# zad 2
# 1.
def swap(s, i, j):
    new_s = s.copy()
    new_s[i], new_s[j] = new_s[j], new_s[i]
    return new_s

def insert(s, i, j):
    new_s = s.copy()
    city = new_s.pop(i)
    new_s.insert(j, city)
    return new_s

def invert(s, i, j):
    new_s = s.copy()
    new_s[i:j+1] = reversed(new_s[i:j+1])
    return new_s

# 2.
def neighbors(s, move):
    n = len(s)

    if move == "swap":
        for i in range(n):
            for j in range(i + 1, n):
                yield swap(s, i, j)

    elif move == "invert":
        for i in range(n):
            for j in range(i + 1, n):
                yield invert(s, i, j)

    elif move == "insert":
        for i in range(n):
            for j in range(n):
                if i != j:
                    yield insert(s, i, j)

    else:
        raise ValueError("Nieznany typ ruchu")

# 3.
def hill_climbing(s, d, move):
    current = s.copy()
    current_length = tour_length(current, d)

    while True:
        improved = False

        for neighbor in neighbors(current, move):
            neighbor_length = tour_length(neighbor, d)

            if neighbor_length < current_length:
                current = neighbor
                current_length = neighbor_length
                improved = True
                break

        if not improved:
            return current, current_length

# 4.
import random

def random_solution(n, rng):
    s = list(range(n))
    rng.shuffle(s)
    return s

def ihc(d, k, move, seed=None):
    rng = random.Random(seed)

    best_tour = None
    best_length = float("inf")

    for _ in range(k):
        start = random_solution(len(d), rng)

        tour, length = hill_climbing(start, d, move)

        if length < best_length:
            best_tour = tour
            best_length = length

    return best_tour, best_length

# 5.
def compare_moves(d, seed=42, repeats=5):

    all_results = []

    rng = random.Random(seed)

    moves = ["swap", "insert", "invert"]

    starts = [
        random_solution(len(d), rng)
        for _ in range(repeats)
    ]

    results = {move: [] for move in moves}

    for nr, start in enumerate(starts, 1):

        print(f"\n===== START {nr} =====")
        print("Trasa poczatkowa:", [x + 1 for x in start])

        for move in moves:

            t0 = time.perf_counter()

            tour, length = hill_climbing(
                start.copy(), d, move
            )

            elapsed = time.perf_counter() - t0

            results[move].append((length, elapsed))

            print(
                f"{move:8s} | "
                f"dlugosc: {length:.2f} | "
                f"czas: {elapsed:.4f} s"
            )

            all_results.append({
                "Start": start,
                "Ruch": move,
                "Dlugosc": length,
                "Czas": elapsed
            })

    # zapis do pliku wynikowego
    with open("wyniki_HC.csv", "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=["Start", "Ruch", "Dlugosc", "Czas"]
        )
        writer.writeheader()
        writer.writerows(all_results)

    # Podsumowanie wyników

    print(
        f"{'Ruch':10s} "
        f"{'Min':>12s} "
        f"{'Srednia':>12s} "
        f"{'Max':>12s} "
        f"{'Czas sr.':>12s}"
    )

    for move in moves:

        lengths = [r[0] for r in results[move]]
        times = [r[1] for r in results[move]]

        print(
            f"{move:10s} "
            f"{min(lengths):12.2f} "
            f"{mean(lengths):12.2f} "
            f"{max(lengths):12.2f} "
            f"{mean(times):12.4f}"
        )

    return results

# zad 3

import math

def random_neighbor(s, move, rng):
    n = len(s)

    i, j = rng.sample(range(1, n), 2)

    if move == "swap":
        return swap(s, i, j)

    elif move == "insert":
        return insert(s, i, j)

    elif move == "invert":
        if i > j:
            i, j = j, i
        return invert(s, i, j)

    else:
        raise ValueError("Nieznany typ ruchu")


def simulated_annealing(s, d, T0, alpha, L, Tmin,
                        move="invert", seed=None):

    rng = random.Random(seed)

    current = s.copy()
    current_length = tour_length(current, d)

    best_tour = current.copy()
    best_length = current_length

    T = T0

    while T > Tmin:

        for _ in range(L):

            neighbor = random_neighbor(current, move, rng)
            neighbor_length = tour_length(neighbor, d)

            delta = neighbor_length - current_length

            if delta <= 0 or rng.random() < math.exp(-delta / T):

                current = neighbor
                current_length = neighbor_length

            if current_length < best_length:

                best_tour = current.copy()
                best_length = current_length

        T *= alpha

    return best_tour, best_length


def test_sa_zad3(d):
    
    start = random_solution(len(d), random.Random(42))

    for seed in [1, 2, 3]:

        t0 = time.perf_counter()

        tour, length = simulated_annealing(
            start,
            d,
            T0=580,
            alpha=0.99,
            L=200,
            Tmin=0.001,
            move="invert",
            seed=seed
        )

        elapsed = time.perf_counter() - t0

        print(f"\nUruchomienie: {seed}")
        print(f"Dlugosc trasy: {length:.2f}")
        print("Najlepsza trasa:", one_based(tour))
        print(f"Czas: {elapsed:.4f} s")

# B1 - dokonczenie wyzarzania

def calculate_T0(d, samples=100, seed=42):

    rng = random.Random(seed)

    deteriorations = []

    for _ in range(samples):

        s = random_solution(len(d), rng)

        move = rng.choice(["swap", "insert", "invert"])

        neighbor = random_neighbor(s, move, rng)

        delta = tour_length(neighbor, d) - tour_length(s, d)

        if delta > 0:
            deteriorations.append(delta)

    if not deteriorations:
        raise ValueError("Nie znaleziono pogorszen.")

    average_delta = mean(deteriorations)

    T0 = -average_delta / math.log(0.8)

    print("\n========== TEMPERATURA ==========")
    print(f"Liczba pogorszen: {len(deteriorations)}")
    print(f"Srednie pogorszenie: {average_delta:.2f}")
    print(f"Temperatura poczatkowa T0: {T0:.2f}")

    return T0


# Eksperyment B1
def experiment_B1(d, instance_name, repeats=5):

    print(f"\n========== B1 - {instance_name} ==========")

    alphas = [0.9, 0.95, 0.99, 0.995]
    moves = ["swap", "insert", "invert"]

    T0 = calculate_T0(d, samples=100, seed=42)

    results = []

    for move in moves:

        for alpha in alphas:

            lengths = []
            times = []

            for seed in range(1, repeats + 1):

                start = random_solution(
                    len(d),
                    random.Random(seed)
                )

                t0 = time.perf_counter()

                tour, length = simulated_annealing(
                    start,
                    d,
                    T0=T0,
                    alpha=alpha,
                    L=200,
                    Tmin=0.001,
                    move=move,
                    seed=seed
                )

                elapsed = time.perf_counter() - t0

                lengths.append(length)
                times.append(elapsed)

            min_length = min(lengths)
            avg_length = mean(lengths)
            avg_time = mean(times)

            results.append({
                "Instancja": instance_name,
                "Ruch": move,
                "Alpha": alpha,
                "Min": min_length,
                "Srednia": avg_length,
                "Czas": avg_time
            })

            print(
                f"\nRuch: {move} | alfa: {alpha}"
            )

            print(f"Min: {min_length:.2f}")
            print(f"Srednia: {avg_length:.2f}")
            print(f"Sredni czas: {avg_time:.4f} s")

    return results


# zapis wynikow B1
def save_B1_results(results):

    with open(
        "wyniki_B1.csv",
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=[
                "Instancja",
                "Ruch",
                "Alpha",
                "Min",
                "Srednia",
                "Czas"
            ]
        )

        writer.writeheader()
        writer.writerows(results)

    print("\nWyniki zapisano do pliku wyniki_B1.csv")


if __name__ == "__main__":

    d = load_matrix("Przyklad_TSP_29.xlsx")

    print("Liczba miast:", len(d))

    results = compare_moves(
        d,
        seed=42,
        repeats=5
    )

    print("\n========== IHC ==========")

    for move in ["swap", "insert", "invert"]:

        tour, length = ihc(
            d,
            k=10,
            move=move,
            seed=42
        )

        print(f"\nRuch: {move}")
        print(f"Dlugosc: {length:.2f}")
        print("Najlepsza trasa:", [x + 1 for x in tour])

    print("\n========== B0 ==========")
    start = [0, 1, 4, 2, 3]

    result, distance = hill_climbing(
        start,
        d,
        "invert"
    )

    print("Trasa koncowa:", [x + 1 for x in result])
    print("Dlugosc:", distance)

    print("\n========== zad 3 ==========")
    test_sa_zad3(d)


    print("\n========== B1 ==========")

    # Instancja 29
    results_29 = experiment_B1(
        d,
        "29 miast",
        repeats=5
    )

    save_B1_results(results_29)

    # Instancja 48
    d48 = load_matrix("Dane_TSP_48.xlsx")

    results_48 = experiment_B1(
        d48,
        "48 miast",
        repeats=5
    )

    save_B1_results(results_29 + results_48)
