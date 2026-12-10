"""Static checks for the QPFL-inspired OPFL public site shell."""

import json
from pathlib import Path


ROOT = Path(__file__).parent.parent
INDEX_HTML = (ROOT / 'web' / 'index.html').read_text()
APP_JS = (ROOT / 'web' / 'app.js').read_text()
STYLES_CSS = (ROOT / 'web' / 'styles.css').read_text()


def test_site_has_home_dashboard_and_hash_routes():
    assert '<section id="home"' in INDEX_HTML
    assert 'href="#matchups/week"' in INDEX_HTML
    assert 'href="#teams/compare"' in INDEX_HTML
    assert 'href="#league/records"' in INDEX_HTML
    assert 'function applyRoute(hash)' in APP_JS


def test_site_exposes_data_backed_feature_views():
    for element_id in (
        'matchups-preview-container',
        'all-rosters-container',
        'compare-container',
        'lineups-container',
        'playoff-machine-container',
        'drafts-container',
        'team-history-container',
    ):
        assert f'id="{element_id}"' in INDEX_HTML

    for renderer in (
        'renderMatchupPreview',
        'renderAllRosters',
        'renderCompareTeams',
        'renderLineups',
        'renderPlayoffMachine',
        'renderDrafts',
        'renderTeamHistory',
    ):
        assert f'function {renderer}(' in APP_JS


def test_history_is_exported_as_a_data_source():
    history = json.loads((ROOT / 'data' / 'history.json').read_text())
    assert history['championships']
    assert history['owner_records']
    assert "data['history'] = json.load(f)" in (ROOT / 'scripts' / 'export_for_web.py').read_text()


def test_shell_uses_dark_flat_cards_with_opfl_accents():
    assert '--bg-deep: #0f1114' in STYLES_CSS
    assert '--accent-primary: #5a93e8' in STYLES_CSS
    assert '--accent-gold: #c9a227' in STYLES_CSS
    assert '.home-card {' in STYLES_CSS


def test_home_standings_use_table_like_columns():
    assert '#home-standings .home-standing-row' in STYLES_CSS
    assert 'grid-template-columns: 1.5rem minmax(0, 1fr) auto;' in STYLES_CSS
