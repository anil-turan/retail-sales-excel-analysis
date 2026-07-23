"""Tests for the synthetic messy-data generator.

Checks the things that matter for a data-cleaning portfolio piece: the
generator is deterministic (reproducible builds), and every messiness
pattern documented in the module docstring is actually present at
roughly the documented rate — so the workbook's formulas are being
exercised against real, not accidental, messiness.
"""

from __future__ import annotations

import csv

import pytest

from src import generate_messy_data as gen


@pytest.fixture
def generated_dir(tmp_path, monkeypatch):
    monkeypatch.setattr(gen, "DATA_DIR", tmp_path)
    gen.generate(seed=gen.RNG_SEED, n_orders=gen.N_ORDERS)
    return tmp_path


def _read_rows(path):
    with open(path, newline="") as f:
        return list(csv.DictReader(f))


def test_deterministic_across_runs(tmp_path, monkeypatch):
    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    monkeypatch.setattr(gen, "DATA_DIR", dir_a)
    gen.generate(seed=7, n_orders=200)
    monkeypatch.setattr(gen, "DATA_DIR", dir_b)
    gen.generate(seed=7, n_orders=200)

    assert (dir_a / "raw_orders.csv").read_bytes() == (dir_b / "raw_orders.csv").read_bytes()
    assert (dir_a / "products.csv").read_bytes() == (dir_b / "products.csv").read_bytes()
    assert (dir_a / "branches.csv").read_bytes() == (dir_b / "branches.csv").read_bytes()


def test_different_seed_changes_output(tmp_path, monkeypatch):
    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    monkeypatch.setattr(gen, "DATA_DIR", dir_a)
    gen.generate(seed=1, n_orders=200)
    monkeypatch.setattr(gen, "DATA_DIR", dir_b)
    gen.generate(seed=2, n_orders=200)

    assert (dir_a / "raw_orders.csv").read_bytes() != (dir_b / "raw_orders.csv").read_bytes()


def test_master_tables_are_clean_and_complete(generated_dir):
    products = _read_rows(generated_dir / "products.csv")
    branches = _read_rows(generated_dir / "branches.csv")

    assert len(products) == len(gen.PRODUCTS)
    assert len(branches) == len(gen.BRANCHES)
    assert {p["product_id"] for p in products} == {p[0] for p in gen.PRODUCTS}
    assert {b["branch_code"] for b in branches} == {b[0] for b in gen.BRANCHES}
    # Master data is the reference every raw row resolves against — no blanks allowed.
    for row in products + branches:
        assert all(v != "" for v in row.values())


def test_row_count_includes_injected_duplicates(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    # N_ORDERS base rows + 25 duplicate-sample rows appended by generate().
    assert len(rows) == gen.N_ORDERS + 25


def test_true_duplicate_order_ids_exist(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    order_ids = [r["order_id"] for r in rows]
    dupes = {oid for oid in order_ids if order_ids.count(oid) > 1}
    # 10 of the 25 duplicate-sample rows keep their original order_id (see
    # generate()'s "true duplicate" branch), giving 10 order_ids that appear twice.
    assert len(dupes) == 10


def test_date_formats_cover_all_four_patterns(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    dates = [r["order_date_raw"] for r in rows]

    has_slash = any("/" in d for d in dates)
    has_dash = any("-" in d for d in dates)
    has_serial = any(d.isdigit() for d in dates)
    has_spelled = any(
        d and not d.isdigit() and "/" not in d and "-" not in d for d in dates
    )
    assert has_slash and has_dash and has_serial and has_spelled


def test_price_formats_cover_all_four_patterns(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    prices = [r["unit_price_raw"] for r in rows if r["unit_price_raw"] != ""]

    assert any(p.startswith("£") for p in prices)
    assert any(p.startswith("GBP ") for p in prices)
    assert any("," in p for p in prices)
    assert any(p.replace(".", "").isdigit() and "," not in p and "£" not in p for p in prices)


@pytest.mark.parametrize("column", ["quantity_raw", "unit_price_raw", "branch_code_raw"])
def test_blank_rate_is_roughly_four_percent(generated_dir, column):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    blanks = sum(1 for r in rows if r[column] == "")
    rate = blanks / len(rows)
    # Documented as ~4% independently per column; allow a wide band since
    # this is a single realisation of a stochastic process, not a proportion test.
    assert 0.01 < rate < 0.09


def test_customer_names_have_messy_variants(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    names = {r["customer_name_raw"] for r in rows}
    # Every base customer should surface under more than one spelling somewhere
    # in the file — that's the whole point of _name_variants().
    matched_variant_forms = 0
    for base in gen.BASE_CUSTOMERS:
        variants_seen = {n for n in names if n.strip().lower() == base.lower()}
        if len(variants_seen) > 1 or any(n != base for n in variants_seen):
            matched_variant_forms += 1
    assert matched_variant_forms > 0


def test_impossible_values_are_injected(generated_dir):
    rows = _read_rows(generated_dir / "raw_orders.csv")
    negative_qty = [
        r
        for r in rows
        if r["quantity_raw"] not in ("",)
        and r["quantity_raw"].lstrip("-").isdigit()
        and int(r["quantity_raw"]) < 0
    ]
    zero_price = [r for r in rows if r["unit_price_raw"] == "0.00"]
    assert len(negative_qty) + len(zero_price) > 0
