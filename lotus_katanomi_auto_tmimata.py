"""
LOTUS - Πολυκριτηριακή κατανομή μαθητών σε σχολικά τμήματα
-----------------------------------------------------------
Χρήση:
    python lotus_katanomi_75.py --input "Παραδειγμα5.xlsx" --output "katanomi_output.xlsx" --max-ana-tmima 25

Σημείωση:
    Ο αριθμός τμημάτων υπολογίζεται αυτόματα με ceil(σύνολο_μαθητών / max_ana_tmima).
    Αν δοθεί προαιρετικά --tmimata, τότε χρησιμοποιείται ως χειροκίνητη επιλογή και ελέγχεται αν χωρά τους μαθητές.

Τι κάνει:
1. Διαβάζει Excel με μαθητές.
2. Δημιουργεί πλήρως αμοιβαίες δυάδες από τη στήλη ΦΙΛΟΙ.
3. Κρατά τις δυάδες αδιαίρετες.
4. Αποφεύγει συνύπαρξη μαθητών που δηλώνονται στη στήλη ΣΥΓΚΡΟΥΣΗ.
5. Υπολογίζει αυτόματα τον αριθμό τμημάτων και τα ιδανικά μεγέθη τους, χωρίς υπέρβαση ορίου.
6. Βελτιστοποιεί με penalty score για φύλο, γλώσσα, επίδοση, ζωηρούς, ιδιαιτερότητες, παιδιά εκπαιδευτικών.
7. Εξάγει Excel με φύλλο ΚΑΤΑΝΟΜΗ και φύλλο ΣΤΑΤΙΣΤΙΚΑ.

Αναμενόμενες στήλες εισόδου, αν υπάρχουν:
    ΨΕΥΔΩΝΥΜΑ ή ΟΝΟΜΑ
    ΦΥΛΟ
    ΠΑΙΔΙ_ΕΚΠΑΙΔΕΥΤΙΚΟΥ
    ΖΩΗΡΟΣ
    ΙΔΙΑΙΤΕΡΟΤΗΤΑ
    ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ
    ΦΙΛΟΙ
    ΣΥΓΚΡΟΥΣΗ
    ΕΠΙΔΟΣΗ
"""

from __future__ import annotations

import argparse
import math
import random
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Set, Tuple, Optional, Any
import tempfile


import pandas as pd


# -----------------------------
# Βοηθητικές συναρτήσεις
# -----------------------------

def norm_text(x) -> str:
    if pd.isna(x):
        return ""
    return str(x).strip()


def norm_yes(x) -> bool:
    """Επιστρέφει True για Ν, ΝΑΙ, YES, 1, TRUE."""
    s = norm_text(x).upper()
    return s in {"Ν", "ΝΑΙ", "NAI", "YES", "Y", "TRUE", "1"}


def split_names(x) -> List[str]:
    """
    Χωρίζει λίστα ονομάτων από κελί Excel.
    Δεν χωρίζει με βάση το κενό, γιατί τα ελληνικά ονόματα έχουν κενά.
    """
    s = norm_text(x)
    if not s:
        return []
    parts = re.split(r"[;,|/\n]+", s)
    return [p.strip() for p in parts if p.strip()]


def find_column(df: pd.DataFrame, candidates: List[str], required: bool = True) -> Optional[str]:
    normalized = {str(c).strip().upper(): c for c in df.columns}
    for cand in candidates:
        key = cand.strip().upper()
        if key in normalized:
            return normalized[key]
    if required:
        raise ValueError(f"Λείπει απαραίτητη στήλη. Αναζητήθηκαν: {candidates}")
    return None


@dataclass(frozen=True)
class Group:
    members: Tuple[str, ...]

    @property
    def size(self) -> int:
        return len(self.members)


# -----------------------------
# Ανάγνωση και προετοιμασία
# -----------------------------

def load_students(input_path: str) -> Tuple[pd.DataFrame, Dict[str, str]]:
    df = pd.read_excel(input_path)
    df.columns = [str(c).strip() for c in df.columns]

    cols = {
        "name": find_column(df, ["ΨΕΥΔΩΝΥΜΑ", "ΟΝΟΜΑ", "ΟΝΟΜΑΤΕΠΩΝΥΜΟ", "ΜΑΘΗΤΗΣ"]),
        "gender": find_column(df, ["ΦΥΛΟ"], required=False),
        "teacher_child": find_column(df, ["ΠΑΙΔΙ_ΕΚΠΑΙΔΕΥΤΙΚΟΥ", "ΠΑΙΔΙ ΕΚΠΑΙΔΕΥΤΙΚΟΥ"], required=False),
        "lively": find_column(df, ["ΖΩΗΡΟΣ", "ΣΥΜΠΕΡΙΦΟΡΑ"], required=False),
        "special": find_column(df, ["ΙΔΙΑΙΤΕΡΟΤΗΤΑ", "ΕΙΔΙΚΕΣ_ΑΝΑΓΚΕΣ", "ΥΠΟΣΤΗΡΙΚΤΙΚΕΣ_ΑΝΑΓΚΕΣ"], required=False),
        "language": find_column(df, ["ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ", "ΓΛΩΣΣΑ", "ΕΛΛΗΝΙΚΑ"], required=False),
        "friends": find_column(df, ["ΦΙΛΟΙ", "ΦΙΛΙΑ"], required=False),
        "conflict": find_column(df, ["ΣΥΓΚΡΟΥΣΗ", "ΣΥΓΚΡΟΥΣΕΙΣ", "ΜΗ_ΣΥΝΥΠΑΡΞΗ"], required=False),
        "performance": find_column(df, ["ΕΠΙΔΟΣΗ", "ΜΑΘΗΣΙΑΚΗ_ΕΤΟΙΜΟΤΗΤΑ", "ΙΚΑΝΟΤΗΤΑ"], required=False),
    }

    df[cols["name"]] = df[cols["name"]].map(norm_text)
    df = df[df[cols["name"]] != ""].copy()
    if df[cols["name"]].duplicated().any():
        duplicates = df.loc[df[cols["name"]].duplicated(), cols["name"]].tolist()
        raise ValueError(f"Υπάρχουν διπλά ονόματα/ψευδώνυμα: {duplicates}")

    return df, cols


def build_mutual_pairs(df: pd.DataFrame, cols: Dict[str, str]) -> Tuple[List[Group], Set[Tuple[str, str]]]:
    name_col = cols["name"]
    friends_col = cols.get("friends")
    names = set(df[name_col].tolist())

    if not friends_col:
        return [Group((name,)) for name in sorted(names)], set()

    friend_map: Dict[str, Set[str]] = {}
    for _, row in df.iterrows():
        name = row[name_col]
        listed = {f for f in split_names(row.get(friends_col, "")) if f in names and f != name}
        friend_map[name] = listed

    mutual_pairs: Set[Tuple[str, str]] = set()
    for a in names:
        for b in friend_map.get(a, set()):
            if a in friend_map.get(b, set()):
                mutual_pairs.add(tuple(sorted((a, b))))

    # Κρατούμε μόνο αμοιβαίες ΔΥΑΔΕΣ. Αν ένας μαθητής εμφανίζεται σε πολλές δυάδες,
    # επιλέγεται η πρώτη με σταθερή ταξινόμηση και οι υπόλοιπες αφήνονται εκτός.
    used: Set[str] = set()
    groups: List[Group] = []
    chosen_pairs: Set[Tuple[str, str]] = set()
    for a, b in sorted(mutual_pairs):
        if a not in used and b not in used:
            groups.append(Group((a, b)))
            chosen_pairs.add((a, b))
            used.add(a)
            used.add(b)

    for name in sorted(names - used):
        groups.append(Group((name,)))

    return groups, chosen_pairs


def build_conflicts(df: pd.DataFrame, cols: Dict[str, str]) -> Set[Tuple[str, str]]:
    name_col = cols["name"]
    conflict_col = cols.get("conflict")
    names = set(df[name_col].tolist())
    conflicts: Set[Tuple[str, str]] = set()

    if not conflict_col:
        return conflicts

    for _, row in df.iterrows():
        a = row[name_col]
        for b in split_names(row.get(conflict_col, "")):
            if b in names and b != a:
                conflicts.add(tuple(sorted((a, b))))
    return conflicts



# -----------------------------
# Υπολογισμός αριθμού τμημάτων
# -----------------------------

def calculate_class_structure(total_students: int, max_per_class: int = 25, requested_classes: Optional[int] = None) -> Tuple[int, List[int]]:
    """
    Υπολογίζει πόσα τμήματα χρειάζονται και πόσοι μαθητές αντιστοιχούν ιδανικά σε κάθε τμήμα.

    Παράδειγμα:
        75 μαθητές, max 25 -> 3 τμήματα, στόχοι [25, 25, 25]
        76 μαθητές, max 25 -> 4 τμήματα, στόχοι [19, 19, 19, 19]
        44 μαθητές, max 25 -> 2 τμήματα, στόχοι [22, 22]

    Αν δοθεί requested_classes, ο κώδικας το σέβεται, αλλά ελέγχει ότι οι μαθητές χωρούν.
    """
    if total_students <= 0:
        raise ValueError("Δεν υπάρχουν μαθητές για κατανομή.")
    if max_per_class <= 0:
        raise ValueError("Το μέγιστο ανά τμήμα πρέπει να είναι θετικός αριθμός.")

    if requested_classes is None:
        num_classes = math.ceil(total_students / max_per_class)
    else:
        num_classes = int(requested_classes)
        if num_classes <= 0:
            raise ValueError("Ο αριθμός τμημάτων πρέπει να είναι θετικός αριθμός.")
        if total_students > num_classes * max_per_class:
            raise ValueError(
                f"Οι {total_students} μαθητές δεν χωρούν σε {num_classes} τμήματα των {max_per_class}. "
                f"Χρειάζονται τουλάχιστον {math.ceil(total_students / max_per_class)} τμήματα."
            )

    base = total_students // num_classes
    remainder = total_students % num_classes
    target_sizes = [base + 1 if i < remainder else base for i in range(num_classes)]

    if max(target_sizes) > max_per_class:
        raise ValueError(
            f"Ο ιδανικός αριθμός μαθητών ανά τμήμα {max(target_sizes)} υπερβαίνει το όριο {max_per_class}."
        )

    return num_classes, target_sizes

# -----------------------------
# Στατιστικά και penalty score
# -----------------------------

def class_stats(df: pd.DataFrame, cols: Dict[str, str], assignment: Dict[str, int], num_classes: int) -> pd.DataFrame:
    name_col = cols["name"]
    rows = []
    for c in range(num_classes):
        students = [s for s, cl in assignment.items() if cl == c]
        sub = df[df[name_col].isin(students)]

        def count_yes(col_key: str) -> int:
            col = cols.get(col_key)
            return int(sub[col].map(norm_yes).sum()) if col else 0

        def count_gender(value: str) -> int:
            col = cols.get("gender")
            if not col:
                return 0
            return int((sub[col].map(lambda x: norm_text(x).upper()) == value).sum())

        def count_language_good() -> int:
            col = cols.get("language")
            return int(sub[col].map(norm_yes).sum()) if col else 0

        def count_perf(level: int) -> int:
            col = cols.get("performance")
            if not col:
                return 0
            return int((pd.to_numeric(sub[col], errors="coerce") == level).sum())

        total = len(sub)
        good_lang = count_language_good()
        rows.append({
            "ΤΜΗΜΑ": f"Τμήμα {chr(913 + c)}",
            "ΣΥΝΟΛΟ": total,
            "ΑΓΟΡΙΑ": count_gender("Α"),
            "ΚΟΡΙΤΣΙΑ": count_gender("Κ"),
            "ΠΑΙΔΙΑ_ΕΚΠΑΙΔΕΥΤΙΚΩΝ": count_yes("teacher_child"),
            "ΖΩΗΡΟΙ": count_yes("lively"),
            "ΙΔΙΑΙΤΕΡΟΤΗΤΕΣ": count_yes("special"),
            "ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ": good_lang,
            "ΟΧΙ_ΚΑΛΗ_ΓΝΩΣΗ": total - good_lang if cols.get("language") else 0,
            "ΕΠΙΔΟΣΗ_1": count_perf(1),
            "ΕΠΙΔΟΣΗ_2": count_perf(2),
            "ΕΠΙΔΟΣΗ_3": count_perf(3),
        })
    return pd.DataFrame(rows)


def spread_penalty(values: List[int], allowed: int, weight: int) -> int:
    if not values:
        return 0
    spread = max(values) - min(values)
    return max(0, spread - allowed) * weight


def total_penalty(
    df: pd.DataFrame,
    cols: Dict[str, str],
    assignment: Dict[str, int],
    conflicts: Set[Tuple[str, str]],
    pairs: Set[Tuple[str, str]],
    num_classes: int,
    max_per_class: int,
    target_sizes: Optional[List[int]] = None,
) -> int:
    stats = class_stats(df, cols, assignment, num_classes)
    score = 0

    # Σκληροί περιορισμοί
    for n in stats["ΣΥΝΟΛΟ"].tolist():
        if n > max_per_class:
            score += 100_000 * (n - max_per_class)

    # Θέλουμε τα τμήματα να πλησιάζουν τα ιδανικά μεγέθη που υπολογίστηκαν αυτόματα.
    totals = stats["ΣΥΝΟΛΟ"].tolist()
    if target_sizes:
        score += sum(abs(t - target) for t, target in zip(totals, target_sizes)) * 500
    else:
        score += spread_penalty(totals, allowed=0, weight=500)

    # Δηλωμένες συγκρούσεις στο ίδιο τμήμα: πολύ μεγάλη ποινή
    for a, b in conflicts:
        if assignment.get(a) == assignment.get(b):
            score += 50_000

    # Έλεγχος ότι οι αμοιβαίες δυάδες δεν έσπασαν
    for a, b in pairs:
        if assignment.get(a) != assignment.get(b):
            score += 50_000

    # Παιδαγωγικά κριτήρια
    score += spread_penalty(stats["ΑΓΟΡΙΑ"].tolist(), allowed=1, weight=3)
    score += spread_penalty(stats["ΚΟΡΙΤΣΙΑ"].tolist(), allowed=1, weight=3)
    score += spread_penalty(stats["ΠΑΙΔΙΑ_ΕΚΠΑΙΔΕΥΤΙΚΩΝ"].tolist(), allowed=1, weight=4)
    score += spread_penalty(stats["ΖΩΗΡΟΙ"].tolist(), allowed=1, weight=8)
    score += spread_penalty(stats["ΙΔΙΑΙΤΕΡΟΤΗΤΕΣ"].tolist(), allowed=1, weight=8)
    score += spread_penalty(stats["ΟΧΙ_ΚΑΛΗ_ΓΝΩΣΗ"].tolist(), allowed=1, weight=4)
    score += spread_penalty(stats["ΕΠΙΔΟΣΗ_1"].tolist(), allowed=1, weight=2)
    score += spread_penalty(stats["ΕΠΙΔΟΣΗ_2"].tolist(), allowed=1, weight=2)
    score += spread_penalty(stats["ΕΠΙΔΟΣΗ_3"].tolist(), allowed=1, weight=2)

    return int(score)


# -----------------------------
# Δημιουργία και βελτιστοποίηση σεναρίων
# -----------------------------

def assignment_from_group_classes(groups: List[Group], group_classes: List[int]) -> Dict[str, int]:
    assignment = {}
    for group, cl in zip(groups, group_classes):
        for member in group.members:
            assignment[member] = cl
    return assignment


def make_initial_assignment(groups: List[Group], num_classes: int, max_per_class: int, target_sizes: Optional[List[int]] = None) -> Optional[List[int]]:
    order = list(range(len(groups)))
    random.shuffle(order)
    order.sort(key=lambda i: groups[i].size, reverse=True)

    sizes = [0] * num_classes
    group_classes = [-1] * len(groups)

    for gi in order:
        possible = [c for c in range(num_classes) if sizes[c] + groups[gi].size <= max_per_class]
        if not possible:
            return None

        # Προτιμάται το τμήμα που μετά την τοποθέτηση θα είναι πιο κοντά στο ιδανικό μέγεθος.
        if target_sizes:
            min_deviation = min(abs((sizes[c] + groups[gi].size) - target_sizes[c]) for c in possible)
            best_classes = [c for c in possible if abs((sizes[c] + groups[gi].size) - target_sizes[c]) == min_deviation]
        else:
            min_size = min(sizes[c] for c in possible)
            best_classes = [c for c in possible if sizes[c] == min_size]
        c = random.choice(best_classes)
        group_classes[gi] = c
        sizes[c] += groups[gi].size

    return group_classes


def improve_assignment(
    df: pd.DataFrame,
    cols: Dict[str, str],
    groups: List[Group],
    group_classes: List[int],
    conflicts: Set[Tuple[str, str]],
    pairs: Set[Tuple[str, str]],
    num_classes: int,
    max_per_class: int,
    target_sizes: Optional[List[int]],
    iterations: int,
) -> Tuple[List[int], int]:
    current = group_classes[:]
    current_assignment = assignment_from_group_classes(groups, current)
    current_score = total_penalty(df, cols, current_assignment, conflicts, pairs, num_classes, max_per_class, target_sizes)

    best = current[:]
    best_score = current_score

    temperature = 10.0
    for step in range(iterations):
        proposal = current[:]

        if random.random() < 0.55:
            # Μετακίνηση μίας ομάδας σε άλλο τμήμα, εφόσον δεν ξεπερνά το όριο.
            i = random.randrange(len(groups))
            old_class = proposal[i]
            new_class = random.randrange(num_classes)
            if old_class == new_class:
                continue

            sizes = [0] * num_classes
            for gi, cl in enumerate(proposal):
                sizes[cl] += groups[gi].size
            if sizes[new_class] + groups[i].size > max_per_class:
                continue
            proposal[i] = new_class
        else:
            # Ανταλλαγή δύο ομάδων. Επιτρέπει διόρθωση συγκρούσεων/ισορροπιών χωρίς αλλαγή συνολικού αριθμού.
            i, j = random.sample(range(len(groups)), 2)
            if proposal[i] == proposal[j]:
                continue
            proposal[i], proposal[j] = proposal[j], proposal[i]

        proposal_assignment = assignment_from_group_classes(groups, proposal)
        proposal_score = total_penalty(df, cols, proposal_assignment, conflicts, pairs, num_classes, max_per_class, target_sizes)

        accept = proposal_score <= current_score
        if not accept:
            # μικρή πιθανότητα αποδοχής χειρότερης λύσης για αποφυγή τοπικού ελαχίστου
            delta = proposal_score - current_score
            accept_prob = math.exp(-delta / max(temperature, 0.001))
            accept = random.random() < accept_prob

        if accept:
            current = proposal
            current_score = proposal_score

        if current_score < best_score:
            best = current[:]
            best_score = current_score
            if best_score == 0:
                break

        temperature *= 0.9995

    return best, best_score


def optimize_distribution(
    df: pd.DataFrame,
    cols: Dict[str, str],
    groups: List[Group],
    conflicts: Set[Tuple[str, str]],
    pairs: Set[Tuple[str, str]],
    num_classes: int,
    max_per_class: int,
    target_sizes: Optional[List[int]],
    restarts: int,
    iterations: int,
    seed: int,
) -> Tuple[Dict[str, int], int]:
    random.seed(seed)
    best_assignment = None
    best_score = 10**18

    for _ in range(restarts):
        initial = make_initial_assignment(groups, num_classes, max_per_class, target_sizes)
        if initial is None:
            continue
        improved, score = improve_assignment(
            df, cols, groups, initial, conflicts, pairs,
            num_classes, max_per_class, target_sizes, iterations
        )
        assignment = assignment_from_group_classes(groups, improved)
        if score < best_score:
            best_score = score
            best_assignment = assignment
            if score == 0:
                break

    if best_assignment is None:
        raise RuntimeError("Δεν βρέθηκε εφικτή αρχική κατανομή. Ελέγξτε το όριο μαθητών ή τις δυάδες.")

    return best_assignment, best_score


# -----------------------------
# Εξαγωγή αποτελεσμάτων
# -----------------------------

def conflict_count(assignment: Dict[str, int], conflicts: Set[Tuple[str, str]]) -> int:
    return sum(1 for a, b in conflicts if assignment.get(a) == assignment.get(b))


def broken_pair_count(assignment: Dict[str, int], pairs: Set[Tuple[str, str]]) -> int:
    return sum(1 for a, b in pairs if assignment.get(a) != assignment.get(b))


def class_label(index: int) -> str:
    """Επιστρέφει ετικέτα τμήματος στη μορφή Α1, Α2, Α3..."""
    return f"Α{index + 1}"


def make_allocation_output(df: pd.DataFrame, cols: Dict[str, str], assignment: Dict[str, int]) -> pd.DataFrame:
    """Δημιουργεί το φύλλο 'Συνολική κατανομή' στη μορφή που ζητήθηκε."""
    name_col = cols["name"]
    output_cols = []
    rename_map = {}

    output_cols.append(name_col)
    rename_map[name_col] = "ΟΝΟΜΑ"

    standard = [
        ("gender", "ΦΥΛΟ"),
        ("teacher_child", "ΠΑΙΔΙ_ΕΚΠΑΙΔΕΥΤΙΚΟΥ"),
        ("lively", "ΖΩΗΡΟΣ"),
        ("special", "ΙΔΙΑΙΤΕΡΟΤΗΤΑ"),
        ("language", "ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ"),
        ("friends", "ΦΙΛΟΙ"),
        ("conflict", "ΣΥΓΚΡΟΥΣΗ"),
        ("performance", "ΕΠΙΔΟΣΗ"),
    ]
    for key, final_name in standard:
        col = cols.get(key)
        if col and col in df.columns:
            output_cols.append(col)
            rename_map[col] = final_name
        else:
            df[final_name] = ""
            output_cols.append(final_name)
            rename_map[final_name] = final_name

    out = df.copy()
    out.insert(0, "ΤΜΗΜΑ", out[name_col].map(lambda n: class_label(assignment[n])))
    out = out[["ΤΜΗΜΑ"] + output_cols].rename(columns=rename_map)
    out = out.sort_values(["ΤΜΗΜΑ", "ΟΝΟΜΑ"]).reset_index(drop=True)
    return out


def make_stats_output(df: pd.DataFrame, cols: Dict[str, str], assignment: Dict[str, int], num_classes: int) -> pd.DataFrame:
    """Δημιουργεί το φύλλο 'Στατιστικά' όπως στο δείγμα."""
    raw_stats = class_stats(df, cols, assignment, num_classes)
    rows = []
    for i, row in raw_stats.iterrows():
        rows.append({
            "Τμήμα": class_label(i),
            "Σύνολο": int(row["ΣΥΝΟΛΟ"]),
            "Αγόρια": int(row["ΑΓΟΡΙΑ"]),
            "Κορίτσια": int(row["ΚΟΡΙΤΣΙΑ"]),
            "Καλή γνώση Ν": int(row["ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ"]),
            "Όχι καλή Ο": int(row["ΟΧΙ_ΚΑΛΗ_ΓΝΩΣΗ"]),
            "Επίδοση 1": int(row["ΕΠΙΔΟΣΗ_1"]),
            "Επίδοση 2": int(row["ΕΠΙΔΟΣΗ_2"]),
            "Επίδοση 3": int(row["ΕΠΙΔΟΣΗ_3"]),
            "Παιδί εκπαιδευτικού": int(row["ΠΑΙΔΙΑ_ΕΚΠΑΙΔΕΥΤΙΚΩΝ"]),
            "Ζωηρός": int(row["ΖΩΗΡΟΙ"]),
            "Ιδιαιτερότητα": int(row["ΙΔΙΑΙΤΕΡΟΤΗΤΕΣ"]),
        })
    stats_df = pd.DataFrame(rows)

    metric_rows = []
    metric_columns = [
        "Σύνολο", "Αγόρια", "Κορίτσια", "Καλή γνώση Ν", "Όχι καλή Ο",
        "Επίδοση 1", "Επίδοση 2", "Επίδοση 3", "Παιδί εκπαιδευτικού", "Ζωηρός", "Ιδιαιτερότητα"
    ]
    for metric in metric_columns:
        values = stats_df[metric].tolist()
        metric_rows.append({
            "Μετρική": metric,
            "Spread": max(values) - min(values),
            "Ελάχιστο": min(values),
            "Μέγιστο": max(values),
        })
    spread_df = pd.DataFrame(metric_rows)
    return stats_df, spread_df


def make_friendship_checks(assignment: Dict[str, int], pairs: Set[Tuple[str, str]]) -> pd.DataFrame:
    rows = []
    for a, b in sorted(pairs):
        ta = class_label(assignment[a]) if a in assignment else ""
        tb = class_label(assignment[b]) if b in assignment else ""
        rows.append({
            "Μαθητής Α": a,
            "Μαθητής Β": b,
            "Τμήμα Α": ta,
            "Τμήμα Β": tb,
            "Έλεγχος": "✅ Μαζί" if ta == tb else "❌ Σπασμένη φιλία",
        })
    return pd.DataFrame(rows, columns=["Μαθητής Α", "Μαθητής Β", "Τμήμα Α", "Τμήμα Β", "Έλεγχος"])


def make_conflict_checks(assignment: Dict[str, int], conflicts: Set[Tuple[str, str]]) -> pd.DataFrame:
    rows = []
    for a, b in sorted(conflicts):
        ta = class_label(assignment[a]) if a in assignment else ""
        tb = class_label(assignment[b]) if b in assignment else ""
        rows.append({
            "Μαθητής Α": a,
            "Μαθητής Β": b,
            "Τμήμα Α": ta,
            "Τμήμα Β": tb,
            "Έλεγχος": "✅ Χωριστά" if ta != tb else "❌ Ίδιο τμήμα",
        })
    return pd.DataFrame(rows, columns=["Μαθητής Α", "Μαθητής Β", "Τμήμα Α", "Τμήμα Β", "Έλεγχος"])


def export_results(
    df: pd.DataFrame,
    cols: Dict[str, str],
    assignment: Dict[str, int],
    conflicts: Set[Tuple[str, str]],
    pairs: Set[Tuple[str, str]],
    score: int,
    output_path: str,
    num_classes: int,
    target_sizes: Optional[List[int]] = None,
):
    """
    Εξάγει Excel στη μορφή:
        1. Συνολική κατανομή
        2. Στατιστικά
        3. Έλεγχος φιλιών
        4. Έλεγχος συγκρούσεων
        5. Α1, Α2, Α3... ξεχωριστό φύλλο ανά τμήμα
    """
    allocation_df = make_allocation_output(df, cols, assignment)
    stats_df, spread_df = make_stats_output(df, cols, assignment, num_classes)
    friendship_df = make_friendship_checks(assignment, pairs)
    conflict_df = make_conflict_checks(assignment, conflicts)

    class_columns = [
        "ΟΝΟΜΑ", "ΦΥΛΟ", "ΠΑΙΔΙ_ΕΚΠΑΙΔΕΥΤΙΚΟΥ", "ΖΩΗΡΟΣ", "ΙΔΙΑΙΤΕΡΟΤΗΤΑ",
        "ΚΑΛΗ_ΓΝΩΣΗ_ΕΛΛΗΝΙΚΩΝ", "ΦΙΛΟΙ", "ΣΥΓΚΡΟΥΣΗ", "ΕΠΙΔΟΣΗ"
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        allocation_df.to_excel(writer, sheet_name="Συνολική κατανομή", index=False)

        stats_df.to_excel(writer, sheet_name="Στατιστικά", index=False, startrow=0)
        spread_df.to_excel(writer, sheet_name="Στατιστικά", index=False, startrow=len(stats_df) + 2)

        friendship_df.to_excel(writer, sheet_name="Έλεγχος φιλιών", index=False)
        conflict_df.to_excel(writer, sheet_name="Έλεγχος συγκρούσεων", index=False)

        for c in range(num_classes):
            label = class_label(c)
            sub = allocation_df[allocation_df["ΤΜΗΜΑ"] == label][class_columns].reset_index(drop=True)
            sub.to_excel(writer, sheet_name=label, index=False)

        # Μορφοποίηση για να μοιάζει με το δείγμα
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        header_fill = PatternFill("solid", fgColor="D9EAD3")
        subheader_fill = PatternFill("solid", fgColor="D9E2F3")
        thin = Side(style="thin", color="B7B7B7")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for sheet_name in writer.book.sheetnames:
            ws = writer.book[sheet_name]
            ws.freeze_panes = "A2"
            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    cell.border = border
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            if sheet_name == "Στατιστικά":
                second_header_row = len(stats_df) + 3
                for cell in ws[second_header_row]:
                    cell.font = Font(bold=True)
                    cell.fill = subheader_fill
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for col_cells in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col_cells[0].column)
                for cell in col_cells:
                    value = "" if cell.value is None else str(cell.value)
                    max_len = max(max_len, len(value))
                ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 35)

            ws.row_dimensions[1].height = 24

    return allocation_df, stats_df, friendship_df, conflict_df



# -----------------------------
# Συνάρτηση για Streamlit / Web App
# -----------------------------

def run_allocation(
    input_file,
    max_per_class: int = 25,
    requested_classes: Optional[int] = None,
    restarts: int = 10,
    iterations: int = 200,
    seed: int = 42,
) -> Dict[str, Any]:
    """
    Εκτελεί την κατανομή και επιστρέφει αποτέλεσμα κατάλληλο για Streamlit.

    Δέχεται είτε path αρχείου είτε file-like αντικείμενο από st.file_uploader.
    Επιστρέφει:
        - excel_bytes: το τελικό Excel ως bytes για download
        - allocation_df: DataFrame κατανομής
        - stats_df: DataFrame στατιστικών ανά τμήμα
        - checks_df: DataFrame ελέγχων
        - score, num_classes, target_sizes
    """
    df, cols = load_students(input_file)
    n = len(df)
    num_classes, target_sizes = calculate_class_structure(
        total_students=n,
        max_per_class=max_per_class,
        requested_classes=requested_classes,
    )

    groups, pairs = build_mutual_pairs(df, cols)
    conflicts = build_conflicts(df, cols)

    assignment, score = optimize_distribution(
        df=df,
        cols=cols,
        groups=groups,
        conflicts=conflicts,
        pairs=pairs,
        num_classes=num_classes,
        max_per_class=max_per_class,
        target_sizes=target_sizes,
        restarts=restarts,
        iterations=iterations,
        seed=seed,
    )

    # Δημιουργία DataFrames για εμφάνιση στο Streamlit
    out = df.copy()
    name_col = cols["name"]
    out["ΤΜΗΜΑ_ΚΑΤΑΝΟΜΗΣ"] = out[name_col].map(lambda x: class_label(assignment[x]))
    out = out.sort_values(["ΤΜΗΜΑ_ΚΑΤΑΝΟΜΗΣ", name_col])

    stats = class_stats(df, cols, assignment, num_classes)
    checks = pd.DataFrame([
        {"ΕΛΕΓΧΟΣ": "Σύνολο μαθητών", "ΤΙΜΗ": n},
        {"ΕΛΕΓΧΟΣ": "Αριθμός τμημάτων", "ΤΙΜΗ": num_classes},
        {"ΕΛΕΓΧΟΣ": "Ιδανικά μεγέθη τμημάτων", "ΤΙΜΗ": ", ".join(map(str, target_sizes))},
        {"ΕΛΕΓΧΟΣ": "Penalty score", "ΤΙΜΗ": score},
        {"ΕΛΕΓΧΟΣ": "Σπασμένες αμοιβαίες δυάδες", "ΤΙΜΗ": broken_pair_count(assignment, pairs)},
        {"ΕΛΕΓΧΟΣ": "Συγκρούσεις στο ίδιο τμήμα", "ΤΙΜΗ": conflict_count(assignment, conflicts)},
        {"ΕΛΕΓΧΟΣ": "Αριθμός αμοιβαίων δυάδων", "ΤΙΜΗ": len(pairs)},
        {"ΕΛΕΓΧΟΣ": "Αριθμός δηλωμένων συγκρούσεων", "ΤΙΜΗ": len(conflicts)},
    ])

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_path = tmp.name

    export_results(
        df=df,
        cols=cols,
        assignment=assignment,
        conflicts=conflicts,
        pairs=pairs,
        score=score,
        output_path=tmp_path,
        num_classes=num_classes,
        target_sizes=target_sizes,
    )

    excel_bytes = Path(tmp_path).read_bytes()
    try:
        Path(tmp_path).unlink()
    except OSError:
        pass

    return {
        "excel_bytes": excel_bytes,
        "allocation_df": out,
        "stats_df": stats,
        "checks_df": checks,
        "score": score,
        "num_classes": num_classes,
        "target_sizes": target_sizes,
        "broken_pairs": broken_pair_count(assignment, pairs),
        "conflicts_same_class": conflict_count(assignment, conflicts),
        "mutual_pairs": len(pairs),
        "declared_conflicts": len(conflicts),
    }


def main():
    parser = argparse.ArgumentParser(description="Πολυκριτηριακή κατανομή μαθητών σε τμήματα.")
    parser.add_argument("--input", required=True, help="Αρχείο Excel εισόδου")
    parser.add_argument("--output", default="katanomi_output.xlsx", help="Αρχείο Excel εξόδου")
    parser.add_argument("--tmimata", type=int, default=None, help="Προαιρετικός αριθμός τμημάτων. Αν δεν δοθεί, υπολογίζεται αυτόματα.")
    parser.add_argument("--max-ana-tmima", type=int, default=25, help="Μέγιστος αριθμός μαθητών ανά τμήμα")
    parser.add_argument("--restarts", type=int, default=10, help="Πόσα διαφορετικά αρχικά σενάρια θα δοκιμαστούν")
    parser.add_argument("--iterations", type=int, default=200, help="Πόσες ανταλλαγές θα δοκιμαστούν ανά σενάριο")
    parser.add_argument("--seed", type=int, default=42, help="Τυχαίος σπόρος για αναπαραγωγιμότητα")
    args = parser.parse_args()

    df, cols = load_students(args.input)
    n = len(df)
    num_classes, target_sizes = calculate_class_structure(
        total_students=n,
        max_per_class=args.max_ana_tmima,
        requested_classes=args.tmimata,
    )

    groups, pairs = build_mutual_pairs(df, cols)
    conflicts = build_conflicts(df, cols)

    assignment, score = optimize_distribution(
        df=df,
        cols=cols,
        groups=groups,
        conflicts=conflicts,
        pairs=pairs,
        num_classes=num_classes,
        max_per_class=args.max_ana_tmima,
        target_sizes=target_sizes,
        restarts=args.restarts,
        iterations=args.iterations,
        seed=args.seed,
    )

    export_results(
        df=df,
        cols=cols,
        assignment=assignment,
        conflicts=conflicts,
        pairs=pairs,
        score=score,
        output_path=args.output,
        num_classes=num_classes,
        target_sizes=target_sizes,
    )

    print("Ολοκληρώθηκε η κατανομή.")
    print(f"Σύνολο μαθητών: {n}")
    print(f"Αριθμός τμημάτων: {num_classes}")
    print(f"Ιδανικά μεγέθη τμημάτων: {target_sizes}")
    print(f"Αρχείο εξόδου: {Path(args.output).resolve()}")
    print(f"Penalty score: {score}")
    print(f"Σπασμένες αμοιβαίες δυάδες: {broken_pair_count(assignment, pairs)}")
    print(f"Συγκρούσεις στο ίδιο τμήμα: {conflict_count(assignment, conflicts)}")


if __name__ == "__main__":
    main()
