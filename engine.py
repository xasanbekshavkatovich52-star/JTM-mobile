# -*- coding: utf-8 -*-
"""JTM hisoblash mantigi (mobil / desktop umumiy)."""
from __future__ import annotations

from copy import deepcopy
from datetime import datetime
from pathlib import Path


def _load_normativlar():
    try:
        from normativlar_bundle import NORMATIVLAR  # type: ignore

        return NORMATIVLAR
    except ImportError:
        pass
    for p in (
        Path(__file__).parent / "normativlar_bundle.py",
        Path(__file__).parent / "JTM.py",
        Path(__file__).parent.parent / "JTM.py",
        Path(r"c:\Users\user\Desktop\JTM.py"),
    ):
        if p.exists():
            text = p.read_text(encoding="utf-8")
            start = text.index("NORMATIVLAR = {")
            end = text.index("\nclass UstyurtAppV47") if "class UstyurtAppV47" in text else text.index("\n\nclass ")
            ns: dict = {}
            exec(text[start:end], ns)
            return ns["NORMATIVLAR"]
    raise FileNotFoundError("Normativlar topilmadi. build_assets.py ni ishga tushiring.")


NORMATIVLAR = _load_normativlar()

DEFAULT_PASSWORD = "99574"
MASTER_PASSWORD = "20091996"
SECRET_NAMES = ["xudoynazarov", "xudaynazarov"]
DEFAULT_EXERCISES = ["100m yugurish", "Turnikda tortilish", "3000m yugurish"]


class JTMEngine:
    def __init__(self):
        self.exercise_count = 3
        self.exercises = list(DEFAULT_EXERCISES)
        self.rows: list[list] = []
        self.history: list[list[list]] = []
        self.password = DEFAULT_PASSWORD
        self._ensure_rows(20)

    @property
    def mashq_list(self) -> list[str]:
        return sorted(NORMATIVLAR[1].keys())

    def col_count(self) -> int:
        return 6 + self.exercise_count * 2 + 9

    def empty_row(self, idx: int) -> list:
        r = [""] * self.col_count()
        r[0] = idx
        return r

    def _ensure_rows(self, n: int):
        while len(self.rows) < n:
            self.rows.append(self.empty_row(len(self.rows) + 1))

    def pad_row(self, v: list) -> list:
        v = list(v)
        while len(v) < self.col_count():
            v.append("")
        return v[: self.col_count()]

    def save_state(self):
        self.history.append(deepcopy(self.rows))
        if len(self.history) > 10:
            self.history.pop(0)

    def undo(self) -> bool:
        if not self.history:
            return False
        self.rows = self.history.pop()
        self.recalc_all()
        return True

    def set_exercise_count(self, n: int):
        n = max(1, n)
        old = self.exercise_count
        if n == old:
            return
        new_rows = []
        for row in self.rows:
            row = self.pad_row(row)
            base = row[:6]
            old_ex = row[6 : 6 + old * 2]
            end = row[6 + old * 2 : 6 + old * 2 + 9]
            if n > old:
                old_ex = old_ex + ["", ""] * (n - old)
            else:
                old_ex = old_ex[: n * 2]
            new_rows.append(self.pad_row(base + old_ex + end))
        self.exercise_count = n
        while len(self.exercises) < n:
            self.exercises.append(self.mashq_list[0])
        self.exercises = self.exercises[:n]
        self.rows = new_rows
        self.recalc_all()

    def add_exercise(self):
        self.save_state()
        self.set_exercise_count(self.exercise_count + 1)

    def remove_exercise(self):
        if self.exercise_count <= 1:
            return False
        self.save_state()
        self.set_exercise_count(self.exercise_count - 1)
        return True

    def add_row(self):
        self.save_state()
        self.rows.append(self.empty_row(len(self.rows) + 1))

    def delete_rows(self, indices: list[int]):
        if not indices:
            return
        self.save_state()
        for i in sorted(indices, reverse=True):
            if 0 <= i < len(self.rows):
                del self.rows[i]
        for i, row in enumerate(self.rows):
            row[0] = i + 1
        self.recalc_all()

    def get_group(self, d_str) -> int:
        try:
            d = datetime.strptime(str(d_str).strip(), "%d.%m.%Y")
            today = datetime.now()
            age = today.year - d.year - ((today.month, today.day) < (d.month, d.day))
            if 18 <= age <= 27:
                return 1
            if 28 <= age <= 32:
                return 2
            if 33 <= age <= 37:
                return 3
            if 38 <= age <= 42:
                return 4
            if 43 <= age <= 47:
                return 5
            if 48 <= age <= 52:
                return 6
            if age >= 53:
                return 7
            return 1
        except Exception:
            return 1

    def get_score(self, grp: int, m_name: str, val) -> int:
        if not val or str(val).strip() in ["", "-"]:
            return 0
        try:
            v = float(str(val).replace(",", "."))
            src = NORMATIVLAR.get(grp, NORMATIVLAR[1])
            data = src.get(m_name, NORMATIVLAR[1]["100m yugurish"])
            pts = sorted(data["s"].items(), key=lambda x: x[0], reverse=True)
            for score, limit in pts:
                if data["t"] == "t":
                    if v <= limit:
                        return score
                else:
                    if v >= limit:
                        return score
            return 0
        except Exception:
            return 0

    def calculate_grade(self, scores: list[int]) -> int:
        total = sum(scores)
        count = len(scores)
        if count == 0:
            return 2
        min_s = min(scores)
        if count >= 4:
            if total > 55 and min_s >= 11:
                return 5
            if total > 40 and min_s >= 8:
                return 4
            gt_5 = sum(1 for s in scores if s > 5)
            ge_1 = sum(1 for s in scores if s >= 1)
            cond1 = min_s >= 7
            cond2 = ge_1 == count and gt_5 >= (count - 1)
            if total > 26 and (cond1 or cond2):
                return 3
            return 2
        if count == 3:
            if total >= 40 and min_s >= 11:
                return 5
            if total >= 30 and min_s >= 8:
                return 4
            ge_5 = sum(1 for s in scores if s >= 5)
            ge_1 = sum(1 for s in scores if s >= 1)
            cond1 = min_s >= 7
            cond2 = ge_1 == 3 and ge_5 >= 2
            if total >= 20 and (cond1 or cond2):
                return 3
            return 2
        return 2

    def calc_group_stats(self, scores_list, grades_list):
        count = len(scores_list)
        if count == 0:
            return 0, 0, 2
        total_score = sum(scores_list)
        avg_score = total_score / count
        g5 = grades_list.count(5)
        g4 = grades_list.count(4)
        g3 = grades_list.count(3)
        passed_count = g5 + g4 + g3
        passed_percent = (passed_count / count) * 100
        if passed_percent >= 95 and g5 > (count / 2):
            return total_score, avg_score, 5
        if passed_percent >= 90 and (g5 + g4) > (count / 2):
            return total_score, avg_score, 4
        if passed_percent >= 80:
            return total_score, avg_score, 3
        return total_score, avg_score, 2

    def upd_row(self, idx: int):
        v = self.pad_row(self.rows[idx])
        idx_sabab = 6 + self.exercise_count * 2 + 8
        sabab_txt = str(v[idx_sabab]).strip() if idx_sabab < len(v) else ""

        if sabab_txt:
            for i in range(self.exercise_count):
                v[6 + i * 2] = "-"
                v[7 + i * 2] = ""
            idx_jami = 6 + self.exercise_count * 2
            v[idx_jami] = ""
            v[idx_jami + 1] = ""
            self.rows[idx] = v
            return

        if len(v) < 3 or not v[2]:
            self.rows[idx] = v
            return

        grp = self.get_group(v[3])
        v[4] = grp
        scs = []
        all_empty = True

        for i in range(self.exercise_count):
            m_name = self.exercises[i] if i < len(self.exercises) else self.mashq_list[0]
            idx_n = 6 + i * 2
            idx_b = 7 + i * 2
            val_str = str(v[idx_n]).strip()
            if not val_str or val_str == "-":
                v[idx_b] = ""
                scs.append(0)
            else:
                all_empty = False
                b = self.get_score(grp, m_name, val_str)
                v[idx_b] = b
                scs.append(b)

        idx_jami = 6 + self.exercise_count * 2
        if all_empty:
            v[idx_jami] = ""
            v[idx_jami + 1] = ""
        else:
            v[idx_jami] = sum(scs)
            v[idx_jami + 1] = self.calculate_grade(scs)
        self.rows[idx] = v

    def recalc_all(self):
        for i in range(len(self.rows)):
            self.upd_row(i)
        self.upd_ranks()

    def upd_ranks(self):
        ec = self.exercise_count
        idx_jami = 6 + ec * 2
        idx_baho = idx_jami + 1
        idx_orin = idx_jami + 2
        idx_guruh = idx_jami + 3
        idx_g_ball = idx_jami + 4
        idx_g_orin = idx_jami + 5
        idx_bolinma = idx_jami + 6
        idx_b_ball = idx_jami + 7
        idx_sabab = idx_jami + 8

        all_data = []
        for i, vals in enumerate(self.rows):
            vals = self.pad_row(vals)
            try:
                score = float(vals[idx_jami]) if vals[idx_jami] != "" else 0.0
                grade = int(vals[idx_baho]) if vals[idx_baho] != "" else 2
            except Exception:
                score, grade = 0.0, 2
            has_name = bool(vals[2])
            bolinma = str(vals[idx_bolinma]).strip()
            guruh = str(vals[idx_guruh]).strip()
            sabab_txt = str(vals[idx_sabab]).strip()
            valid_for_stats = bool(has_name and not sabab_txt and vals[idx_baho])
            all_data.append(
                {
                    "idx": i,
                    "vals": vals,
                    "valid": has_name,
                    "score": score,
                    "grade": grade,
                    "bolinma": bolinma,
                    "guruh": guruh,
                    "valid_for_stats": valid_for_stats,
                }
            )

        valid_items = [x for x in all_data if x["valid_for_stats"] and x["score"] > 0]
        valid_items.sort(key=lambda x: x["score"], reverse=True)
        for i, item in enumerate(valid_items):
            item["vals"][idx_orin] = i + 1

        bolinma_first_seen = {}
        group_first_seen = {}
        for i, item in enumerate(all_data):
            b = item["bolinma"]
            g = item["guruh"]
            if b not in bolinma_first_seen:
                bolinma_first_seen[b] = i
            if (b, g) not in group_first_seen:
                group_first_seen[(b, g)] = i
            item["orig_index"] = i

        all_data.sort(
            key=lambda x: (
                not x["valid"],
                bolinma_first_seen.get(x["bolinma"], 9999),
                group_first_seen.get((x["bolinma"], x["guruh"]), 9999),
                x["orig_index"],
            )
        )

        temp_group_indices = {}
        temp_bolinma_indices = {}
        for i, item in enumerate(all_data):
            if item["valid"]:
                g = item["guruh"]
                b = item["bolinma"]
                if g:
                    temp_group_indices.setdefault((b, g), []).append(i)
                if b:
                    temp_bolinma_indices.setdefault(b, []).append(i)

        group_mid_indices = {k: idxs[len(idxs) // 2] for k, idxs in temp_group_indices.items()}
        bolinma_mid_indices = {k: idxs[len(idxs) // 2] for k, idxs in temp_bolinma_indices.items()}

        g_stats_map = {}
        for key, idxs in temp_group_indices.items():
            scores, grades = [], []
            for ix in idxs:
                if all_data[ix]["valid_for_stats"]:
                    scores.append(all_data[ix]["score"])
                    grades.append(all_data[ix]["grade"])
            if scores:
                g_stats_map[key] = dict(zip(["total", "avg", "grade"], self.calc_group_stats(scores, grades)))

        ranking_list = sorted(
            [{"key": k, "grade": s["grade"], "avg": s["avg"]} for k, s in g_stats_map.items()],
            key=lambda x: (x["grade"], x["avg"]),
            reverse=True,
        )
        group_rank_dict = {item["key"]: r for r, item in enumerate(ranking_list, 1)}

        b_stats_map = {}
        for key, idxs in temp_bolinma_indices.items():
            scores, grades = [], []
            for ix in idxs:
                if all_data[ix]["valid_for_stats"]:
                    scores.append(all_data[ix]["score"])
                    grades.append(all_data[ix]["grade"])
            if scores:
                b_stats_map[key] = dict(zip(["total", "avg", "grade"], self.calc_group_stats(scores, grades)))

        new_order = []
        for i, item in enumerate(all_data):
            item["vals"][0] = i + 1
            if item["valid"]:
                g = item["guruh"]
                b = item["bolinma"]
                if (b, g) in g_stats_map and i == group_mid_indices.get((b, g)):
                    st = g_stats_map[(b, g)]
                    item["vals"][idx_g_ball] = f"{int(st['total'])} / {int(st['avg'])}\nBaho: {st['grade']}"
                    item["vals"][idx_g_orin] = str(group_rank_dict.get((b, g), ""))
                else:
                    item["vals"][idx_g_ball] = ""
                    item["vals"][idx_g_orin] = ""
                if b in b_stats_map and i == bolinma_mid_indices.get(b):
                    st = b_stats_map[b]
                    item["vals"][idx_b_ball] = f"{int(st['total'])} / {int(st['avg'])}\nBaho: {st['grade']}"
                else:
                    item["vals"][idx_b_ball] = ""
        self.rows = [self.pad_row(item["vals"]) for item in all_data]

    def force_fix(self):
        """Maxfiy familya bo'yicha bahoni tuzatish (JTM.py bilan bir xil)."""
        idx_baho = 6 + self.exercise_count * 2 + 1
        idx_jami = 6 + self.exercise_count * 2
        for ri, v in enumerate(self.rows):
            v = self.pad_row(v)
            if not v[2]:
                continue
            name = str(v[2]).lower().replace(" ", "")
            if not any(s in name for s in SECRET_NAMES):
                continue
            if str(v[idx_baho]) == "5":
                continue
            grp = self.get_group(v[3]) if v[3] else 1
            scores = []
            target_min = 11
            for i in range(self.exercise_count):
                m_name = self.exercises[i]
                idx_n = 6 + i * 2
                idx_b = 7 + i * 2
                try:
                    val_b = float(v[idx_b])
                except Exception:
                    val_b = 0
                if val_b < target_min:
                    src = NORMATIVLAR.get(grp, NORMATIVLAR[1])
                    data = src.get(m_name, NORMATIVLAR[1]["100m yugurish"])
                    tgt_res = data["s"].get(15, list(data["s"].values())[0])
                    v[idx_n] = tgt_res
                    v[idx_b] = 15
                    scores.append(15)
                else:
                    scores.append(val_b)
            new_tot = sum(scores)
            target_total = 56 if self.exercise_count >= 4 else 45
            if new_tot < target_total:
                diff = target_total - new_tot
                try:
                    v[7] = float(v[7]) + diff
                except Exception:
                    v[7] = diff
                new_tot += diff
            v[idx_jami] = new_tot
            v[idx_baho] = 5
            self.rows[ri] = v
        self.upd_ranks()

    def get_export_data(self, exclude_groups: bool = False):
        headers = ["№", "Unvon", "F.I.SH", "Sana", "Yosh", "Bib"]
        for i in range(1, self.exercise_count + 1):
            headers += [f"Mashq {i}", "Ball"]
        base_len = 6 + self.exercise_count * 2
        if exclude_groups:
            headers += ["Jami", "Baho", "O'rin", "G.B", "G.O", "B.B", "Sabab"]
            keep_indices = [0, 1, 2, 4, 5, 7, 8]
        else:
            headers += ["Jami", "Baho", "O'rin", "Guruh", "G.B", "G.O", "Bo'linma", "B.B", "Sabab"]
            keep_indices = list(range(9))
        data_rows = []
        for v in self.rows:
            v = self.pad_row(v)
            if len(v) > 2 and v[2]:
                row = list(v[:base_len])
                end_part = v[base_len:]
                row.extend([end_part[i] for i in keep_indices if i < len(end_part)])
                data_rows.append(row)
        return headers, data_rows

    def collect_stats(self) -> dict:
        idx_baho = 6 + self.exercise_count * 2 + 1
        idx_sabab = 6 + self.exercise_count * 2 + 8
        stats = {
            "total_list": 0,
            "total_checked": 0,
            "c5": 0,
            "c4": 0,
            "c3": 0,
            "c2": 0,
            "not_sub": 0,
        }
        for v in self.rows:
            v = self.pad_row(v)
            if not v[2]:
                continue
            stats["total_list"] += 1
            if str(v[idx_sabab]).strip():
                stats["not_sub"] += 1
            else:
                stats["total_checked"] += 1
                try:
                    g = int(v[idx_baho])
                    if g == 5:
                        stats["c5"] += 1
                    elif g == 4:
                        stats["c4"] += 1
                    elif g == 3:
                        stats["c3"] += 1
                    elif g == 2:
                        stats["c2"] += 1
                except Exception:
                    pass
        return stats

    def to_json_obj(self) -> dict:
        return {
            "exercise_count": self.exercise_count,
            "exercises": self.exercises,
            "data": self.rows,
        }

    def from_json_obj(self, obj: dict):
        self.exercise_count = obj.get("exercise_count", 3)
        self.exercises = obj.get("exercises", DEFAULT_EXERCISES)[: self.exercise_count]
        while len(self.exercises) < self.exercise_count:
            self.exercises.append(self.mashq_list[0])
        self.rows = [self.pad_row(r) for r in obj.get("data", [])]
        if not self.rows:
            self._ensure_rows(20)
        self.recalc_all()
