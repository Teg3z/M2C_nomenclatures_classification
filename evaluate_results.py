import json
import difflib
from collections import Counter, defaultdict
import pandas as pd

# ==========================================
# KONFIGURACE
# ==========================================
EXPECTED_PATH = "expected_result.json"
PREDICTED_PATH = "result.json"
EXPORT_EXCEL = "vyhodnoceni_icr.xlsx"  # Nastav na None, pokud nechceš ukládat Excel


def load_items(path):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data.get("items", [])


def normalize(text):
    return " ".join(str(text or "").strip().split()).lower()


def align_items(expected, predicted):
    """Spáruje položky 1:1 podle pořadí; pokud ICR řádek vynechal/sloučil, zarovná podle textu."""
    if len(expected) == len(predicted):
        return [(i + 1, exp, pred) for i, (exp, pred) in enumerate(zip(expected, predicted))]

    exp_texts = [normalize(x.get("item")) for x in expected]
    pred_texts = [normalize(x.get("item")) for x in predicted]
    matcher = difflib.SequenceMatcher(None, exp_texts, pred_texts)

    aligned = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for i, j in zip(range(i1, i2), range(j1, j2)):
                aligned.append((i + 1, expected[i], predicted[j]))
        elif tag == "replace":
            span = max(i2 - i1, j2 - j1)
            for k in range(span):
                exp = expected[i1 + k] if (i1 + k) < i2 else None
                pred = predicted[j1 + k] if (j1 + k) < j2 else None
                idx = (i1 + k + 1) if exp else "-"
                aligned.append((idx, exp, pred))
        elif tag == "delete":
            for i in range(i1, i2):
                aligned.append((i + 1, expected[i], None))
        elif tag == "insert":
            for j in range(j1, j2):
                aligned.append(("-", None, predicted[j]))
    return aligned


def main():
    expected = load_items(EXPECTED_PATH)
    predicted = load_items(PREDICTED_PATH)
    aligned = align_items(expected, predicted)

    rows = []
    stats_by_expected = defaultdict(lambda: {"total": 0, "correct": 0, "wrong": 0})
    wrong_by_expected = Counter()
    wrong_by_predicted = Counter()
    confusion_pairs = Counter()

    correct_count = 0
    wrong_count = 0

    for row_num, exp, pred in aligned:
        exp_item = exp.get("item", "") if exp else "<CHYBÍ V EXPECTED>"
        exp_nom = str(exp.get("nomenclature", "")).strip() if exp else "<NONE>"
        pred_item = pred.get("item", "") if pred else "<NEVYČTENO Z PDF>"
        pred_nom = str(pred.get("nomenclature", "")).strip() if pred else "<MISSING>"

        is_correct = (exp is not None) and (pred is not None) and (exp_nom == pred_nom)

        if is_correct:
            correct_count += 1
        else:
            wrong_count += 1
            wrong_by_expected[exp_nom] += 1
            wrong_by_predicted[pred_nom] += 1
            confusion_pairs[(exp_nom, pred_nom)] += 1

        if exp is not None:
            stats_by_expected[exp_nom]["total"] += 1
            if is_correct:
                stats_by_expected[exp_nom]["correct"] += 1
            else:
                stats_by_expected[exp_nom]["wrong"] += 1

        rows.append({
            "Řádek": row_num,
            "Položka (Expected)": exp_item,
            "Položka (ICR)": pred_item,
            "Správná nomenklatura": exp_nom,
            "Predikce ICR": pred_nom,
            "Výsledek": "OK" if is_correct else "CHYBA",
        })

    total = len(aligned)
    acc = (correct_count / total * 100) if total else 0.0

    print("=" * 72)
    print("CELKOVÁ STATISTIKA KLASIFIKACE ICR")
    print("=" * 72)
    print(f"Položek v expected_result.json : {len(expected)}")
    print(f"Položek vyčtených v result.json: {len(predicted)}")
    print(f"Správně klasifikováno          : {correct_count} / {total} ({acc:.2f} %)")
    print(f"Špatně klasifikováno           : {wrong_count} / {total} ({100 - acc:.2f} %)")

    print("\n" + "=" * 72)
    print("ÚSPĚŠNOST A POČET CHYB PODLE SPRÁVNÉ (OČEKÁVANÉ) NOMENKLATURY")
    print("=" * 72)
    print(f"{'Nomenklatura':<15} | {'Celkem':>6} | {'Správně':>7} | {'Špatně':>6} | {'Úspěšnost':>9}")
    print("-" * 56)
    for nom, s in sorted(stats_by_expected.items(), key=lambda x: (-x[1]["wrong"], -x[1]["total"])):
        nom_acc = (s["correct"] / s["total"] * 100) if s["total"] else 0.0
        print(f"{nom:<15} | {s['total']:>6} | {s['correct']:>7} | {s['wrong']:>6} | {nom_acc:>8.1f} %")

    if wrong_count > 0:
        print("\n" + "=" * 72)
        print("NEJČASTĚJŠÍ ZÁMĚNY (SPRÁVNÁ -> PREDIKCE ICR)")
        print("=" * 72)
        for (exp_nom, pred_nom), cnt in confusion_pairs.most_common():
            print(f"  {exp_nom:<12} -> {pred_nom:<12} : {cnt}x")

        print("\n" + "=" * 72)
        print("DETAIL VŠECH CHYBNÝCH POLOŽEK")
        print("=" * 72)
        for r in rows:
            if r["Výsledek"] == "CHYBA":
                print(f"[Řádek {r['Řádek']}] Očekáváno: {r['Správná nomenklatura']} | ICR dalo: {r['Predikce ICR']}")
                print(f"   Text: {r['Položka (Expected)']}")
                if normalize(r["Položka (Expected)"]) != normalize(r["Položka (ICR)"]):
                    print(f"   ICR přečetlo: {r['Položka (ICR)']}")

    if EXPORT_EXCEL:
        df_all = pd.DataFrame(rows)
        df_summary = pd.DataFrame([
            {
                "Nomenklatura": nom,
                "Celkem": s["total"],
                "Správně": s["correct"],
                "Špatně": s["wrong"],
                "Úspěšnost (%)": round(s["correct"] / s["total"] * 100, 2) if s["total"] else 0.0,
            }
            for nom, s in sorted(stats_by_expected.items(), key=lambda x: (-x[1]["wrong"], -x[1]["total"]))
        ])
        with pd.ExcelWriter(EXPORT_EXCEL, engine="openpyxl") as writer:
            df_summary.to_excel(writer, sheet_name="Souhrn_nomenklatur", index=False)
            df_all.to_excel(writer, sheet_name="Detail_polozek", index=False)
        print(f"\nPodrobný report uložen do: {EXPORT_EXCEL}")


if __name__ == "__main__":
    main()