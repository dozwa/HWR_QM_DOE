"""Tests fuer das CLI-Interface."""

import json
import subprocess
import sys

import pytest


def run_cli(*args):
    """Fuehrt statapult CLI als Subprocess aus."""
    result = subprocess.run(
        [sys.executable, "-m", "statapult", *args],
        capture_output=True, text=True,
    )
    return result


class TestShootCommand:
    def test_basic_shoot(self):
        r = run_cli("shoot", "--seed", "42")
        assert r.returncode == 0
        assert "Wurfweite:" in r.stdout

    def test_verbose_output(self):
        r = run_cli("shoot", "--seed", "42", "--verbose")
        assert r.returncode == 0
        assert "Statapult Simulator" in r.stdout
        assert "Federenergie:" in r.stdout

    def test_json_output(self):
        r = run_cli("shoot", "--seed", "42", "--format", "json")
        assert r.returncode == 0
        data = json.loads(r.stdout)
        assert "wurfweite_cm" in data

    def test_repeat(self):
        r = run_cli("shoot", "--seed", "42", "--repeat", "5")
        assert r.returncode == 0
        assert "Mittelwert:" in r.stdout

    def test_custom_factors(self):
        r = run_cli(
            "shoot", "--abzugswinkel", "170", "--stoppwinkel", "110",
            "--seed", "42",
        )
        assert r.returncode == 0


class TestInfoCommand:
    def test_shows_factors(self):
        r = run_cli("info")
        assert r.returncode == 0
        assert "Abzugswinkel" in r.stdout
        assert "Stoppwinkel" in r.stdout


class TestMSACommand:
    def test_msa_output_crossed(self):
        """Crossed Struktur: jeder Wurf wird von allen Operatoren gemessen."""
        r = run_cli(
            "msa", "--seed", "42", "--operators", "2", "--wuerfe", "3",
        )
        assert r.returncode == 0
        header = r.stdout.strip().split("\n")[0]
        assert "Wurf_ID" in header and "Person" in header and "Messwert" in header
        lines = r.stdout.strip().split("\n")
        assert len(lines) == 7  # header + 3 Wuerfe x 2 Operatoren

    def test_msa_gleicher_wurf_aehnliche_messwerte(self):
        """Messungen desselben Wurfs streuen nur um Bias+Messrauschen,
        nicht um die volle Prozess-Streuung."""
        import csv as _csv
        import io as _io

        r = run_cli("msa", "--seed", "42", "--operators", "3", "--wuerfe", "8")
        rows = list(_csv.DictReader(_io.StringIO(r.stdout)))
        je_wurf = {}
        for row in rows:
            je_wurf.setdefault(row["Wurf_ID"], []).append(float(row["Messwert"]))
        max_spannweite = max(max(v) - min(v) for v in je_wurf.values())
        assert max_spannweite < 15.0, f"Spannweite je Wurf zu gross: {max_spannweite}"


class TestControlCommand:
    def test_control_output(self):
        r = run_cli("control", "--seed", "42", "--shots", "5")
        assert r.returncode == 0
        assert "Schuss" in r.stdout
        lines = r.stdout.strip().split("\n")
        assert len(lines) == 6  # header + 5 data rows


class TestBatchNotebookHeaders:
    """Regression: CLI-batch muss Notebook-Header verstehen (Juli 2026)."""

    def test_batch_mit_notebook_headern(self, tmp_path):
        from statapult.physics import compute_distance

        csv_file = tmp_path / "plan.csv"
        csv_file.write_text(
            "Abzugswinkel (Grad),Stoppwinkel (Grad),Gummiband-Position (cm)\n"
            "170,110,18\n"
            "130,70,8\n",
            encoding="utf-8",
        )
        r = run_cli("batch", "-i", str(csv_file), "--noise-level", "0", "--seed", "1")
        assert r.returncode == 0
        zeilen = [z for z in r.stdout.strip().splitlines() if z and not z.startswith("Abzugswinkel")]
        erwartet_high = compute_distance({"abzugswinkel": 170, "stoppwinkel": 110,
                                          "gummiband_position": 18})
        erwartet_low = compute_distance({"abzugswinkel": 130, "stoppwinkel": 70,
                                         "gummiband_position": 8})
        assert f"{erwartet_high:.1f}" in zeilen[0]
        assert f"{erwartet_low:.1f}" in zeilen[1]

    def test_batch_ohne_faktorspalten_bricht_ab(self, tmp_path):
        csv_file = tmp_path / "leer.csv"
        csv_file.write_text("Irgendwas,Anderes\n1,2\n", encoding="utf-8")
        r = run_cli("batch", "-i", str(csv_file))
        assert r.returncode != 0
        assert "Keine Faktor-Spalten" in r.stderr
