import pytest

from scripts.promote_workbook import promote_workbook


def test_promotes_highest_number_once(tmp_path):
    canonical = tmp_path / 'OPFL Scoring 2026.xlsx'
    lower = tmp_path / 'OPFL Scoring 2026 (9).xlsx'
    higher = tmp_path / 'OPFL Scoring 2026 (11).xlsx'
    unrelated = tmp_path / 'OPFL Scoring 2025 (20).xlsx'
    canonical.write_bytes(b'old canonical workbook')
    lower.write_bytes(b'older download')
    higher.write_bytes(b'latest download')
    unrelated.touch()

    assert promote_workbook(canonical) == higher
    assert canonical.read_bytes() == b'latest download'
    assert not lower.exists()
    assert not higher.exists()
    assert unrelated.is_file()

    assert promote_workbook(canonical) is None
    assert canonical.read_bytes() == b'latest download'


def test_promotes_even_without_a_canonical_workbook(tmp_path):
    canonical = tmp_path / 'OPFL Scoring 2026.xlsx'
    download = tmp_path / 'OPFL Scoring 2026 (1).xlsx'

    with pytest.raises(FileNotFoundError, match='Workbook not found'):
        promote_workbook(canonical)

    download.touch()
    assert promote_workbook(canonical) == download
    assert canonical.is_file()
    assert not download.exists()
