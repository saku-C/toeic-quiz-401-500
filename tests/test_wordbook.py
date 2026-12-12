"""Comprehensive multi-round verification tests for saku-C/wordbook."""

from __future__ import annotations

import json
import pathlib
import re
import subprocess
import sys
import unittest

ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import quiz_data  # noqa: E402
import words_401_500  # noqa: E402


class WordbookDataTests(unittest.TestCase):
    def test_word_counts_and_required_fields(self) -> None:
        self.assertEqual(len(words_401_500.words_data_401_500), 100)
        self.assertEqual(len(quiz_data.words_data), 100)
        required = ("no", "word", "pos", "meaning", "example_en", "example_ja", "notes")
        for dataset in (words_401_500.words_data_401_500, quiz_data.words_data):
            for item in dataset:
                for key in required:
                    self.assertTrue(str(item.get(key, "")).strip(), f"Missing {key} in {item}")

    def test_quiz_en_ja_has_no_duplicate_choices(self) -> None:
        self.assertEqual(len(quiz_data.quiz_en_ja), 100)
        for q in quiz_data.quiz_en_ja:
            self.assertEqual(len(q["choices"]), 10)
            self.assertEqual(len(set(q["choices"])), 10, f"Duplicate choices in Q{q['q_no']} ({q['word']}): {q['choices']}")
            self.assertIn(q["meaning"], q["choices"])
            expected_key = quiz_data.CHOICE_LABELS[q["choices"].index(q["meaning"])]
            self.assertEqual(q["correct_letter"], expected_key)

    def test_quiz_ja_en_has_no_same_meaning_ambiguity(self) -> None:
        meaning_by_word = {w["word"]: w["meaning"] for w in quiz_data.words_data}
        self.assertEqual(len(quiz_data.quiz_ja_en), 100)
        for q in quiz_data.quiz_ja_en:
            self.assertEqual(len(q["choices"]), 10)
            self.assertEqual(len(set(q["choices"])), 10)
            self.assertIn(q["word"], q["choices"])
            same_meaning_choices = [c for c in q["choices"] if meaning_by_word[c] == q["meaning"]]
            self.assertEqual(
                same_meaning_choices,
                [q["word"]],
                f"Ambiguous same-meaning choices for '{q['meaning']}': {same_meaning_choices}",
            )

    def test_build_all_does_not_overwrite_401_500(self) -> None:
        src = (ROOT / "build_all.py").read_text(encoding="utf-8")
        self.assertNotIn('"TOEIC_Words_401-500_100Quiz.xlsx"', src)
        self.assertNotIn('"TOEIC単語401-500_100問10択クイズ.xlsx"', src)
        self.assertNotIn('"TOEIC_Words_401-500_List.csv"', src)
        self.assertNotIn('"TOEIC単語一覧_401-500.csv"', src)


class GeneratedWebMultiRoundTests(unittest.TestCase):
    def test_generated_index_html_uses_fisher_yates_and_passes_5_rounds_in_node(self) -> None:
        html = (ROOT / "index.html").read_text(encoding="utf-8")
        self.assertNotIn("sort(() => Math.random() - 0.5)", html)
        self.assertIn("function shuffleArray(arr)", html)
        self.assertIn("function generateDynamicChoices(targetItem, mode)", html)

        m_shuffle = re.search(r"function shuffleArray\(arr\)\s*\{[\s\S]*?\n    \}", html)
        m_gen = re.search(r"function generateDynamicChoices\(targetItem, mode\)\s*\{[\s\S]*?\n    \}", html)
        self.assertIsNotNone(m_shuffle, "shuffleArray not found in index.html")
        self.assertIsNotNone(m_gen, "generateDynamicChoices not found in index.html")

        payload = {
            "u401": words_401_500.words_data_401_500,
            "u501": quiz_data.words_data,
        }
        js_harness = f"""
const CHOICE_KEYS = ["1","2","3","4","5","6","7","8","9","0"];
const DATASETS = {json.dumps(payload, ensure_ascii=False)};
let activeWords = DATASETS.u501;
function getActiveWords() {{ return activeWords; }}

{m_shuffle.group(0)}
{m_gen.group(0)}

const summary = {{ rounds: [], retry_rounds: [], duplicate_errors: 0, ambiguity_errors: 0 }};

for (let round = 1; round <= 5; round++) {{
  const counts = Object.fromEntries(CHOICE_KEYS.map(k => [k, 0]));
  const total = 10000;
  for (let t = 0; t < total; t++) {{
    const unitKey = (t % 2 === 0) ? "u501" : "u401";
    const mode = (Math.floor(t / 2) % 2 === 0) ? "en_ja" : "ja_en";
    activeWords = DATASETS[unitKey];
    const target = activeWords[t % activeWords.length];
    const res = generateDynamicChoices(target, mode);
    if (res.choices.length !== 10 || new Set(res.choices).size !== 10) {{
      summary.duplicate_errors++;
    }}
    if (mode === "ja_en") {{
      const sameMeaning = res.choices.filter(w => {{
        const found = activeWords.find(item => item.word === w);
        return found && found.meaning === target.meaning;
      }});
      if (sameMeaning.length !== 1) summary.ambiguity_errors++;
    }}
    counts[res.correctLetter]++;
  }}
  const pct = Object.fromEntries(CHOICE_KEYS.map(k => [k, +(counts[k] * 100 / total).toFixed(2)]));
  const top4 = +(["1","2","3","4"].reduce((a, k) => a + pct[k], 0)).toFixed(2);
  summary.rounds.push({{ round, top4_pct: top4, pct }});
}}

activeWords = DATASETS.u501;
let queue = [...activeWords];
for (let r = 1; r <= 5; r++) {{
  const nextWrong = [];
  for (let i = 0; i < queue.length; i++) {{
    const q = queue[i];
    const res = generateDynamicChoices(q, r % 2 === 1 ? "en_ja" : "ja_en");
    if (res.choices.length !== 10 || new Set(res.choices).size !== 10) summary.duplicate_errors++;
    if (r < 5 && (i % 5 < 2)) nextWrong.push(q);
  }}
  summary.retry_rounds.push({{ round: r, questions: queue.length, wrong_next: nextWrong.length }});
  queue = nextWrong;
}}

console.log(JSON.stringify(summary));
"""
        proc = subprocess.run(
            ["node"],
            input=js_harness,
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
            timeout=60,
        )
        result = json.loads(proc.stdout.strip())
        self.assertEqual(result["duplicate_errors"], 0)
        self.assertEqual(result["ambiguity_errors"], 0)
        for r in result["rounds"]:
            self.assertGreaterEqual(r["top4_pct"], 38.5, f"Round {r['round']} top4 bias: {r}")
            self.assertLessEqual(r["top4_pct"], 41.5, f"Round {r['round']} top4 bias: {r}")
            for key, val in r["pct"].items():
                self.assertGreaterEqual(val, 8.5, f"Round {r['round']} key {key} too low: {val}%")
                self.assertLessEqual(val, 11.5, f"Round {r['round']} key {key} too high: {val}%")
        self.assertEqual(len(result["retry_rounds"]), 5)
        self.assertEqual(result["retry_rounds"][0]["questions"], 100)
        self.assertEqual(result["retry_rounds"][-1]["wrong_next"], 0)


if __name__ == "__main__":
    unittest.main()
