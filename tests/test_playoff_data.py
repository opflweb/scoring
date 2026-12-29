"""Playoff winners are only named once their week is final."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / 'scripts'))

from export_for_web import compute_playoff_data  # noqa: E402

STANDINGS = [{'abbrev': code, 'name': code} for code in ('A', 'B', 'C', 'D', 'E', 'F')]


def _week(number, final, **scores):
    teams = [{'abbrev': code, 'total_score': score} for code, score in scores.items()]
    return {'week': number, 'final': final, 'teams': teams}


WEEK_16 = {'A': 35.0, 'D': 49.0, 'B': 43.0, 'C': 23.0, 'E': 10.0, 'F': 20.0}
WEEK_17 = {'D': 30.0, 'B': 40.0, 'A': 50.0, 'C': 20.0, 'E': 25.0, 'F': 5.0}


def test_in_progress_semifinals_show_scores_but_no_winner():
    playoffs = compute_playoff_data([_week(16, False, **WEEK_16)], STANDINGS)

    semifinal = playoffs['week_16']['semifinal_1']
    assert (semifinal['higher_score'], semifinal['lower_score']) == (35.0, 49.0)
    for game in playoffs['week_16'].values():
        assert game['winner'] is None and game['loser'] is None
    for game in playoffs['week_17'].values():
        assert game['team1'] is None and game['team2'] is None


def test_final_semifinals_fill_in_the_week_17_games():
    playoffs = compute_playoff_data([_week(16, True, **WEEK_16)], STANDINGS)

    championship = playoffs['week_17']['championship']
    third_place = playoffs['week_17']['third_place']
    assert (championship['team1'], championship['team2']) == ('D', 'B')
    assert (third_place['team1'], third_place['team2']) == ('A', 'C')
    assert championship['winner'] is None
    assert playoffs['jamboree']['winner'] is None


def test_week_17_champions_wait_for_the_week_to_be_final():
    semifinals = _week(16, True, **WEEK_16)
    live = compute_playoff_data([semifinals, _week(17, False, **WEEK_17)], STANDINGS)
    done = compute_playoff_data([semifinals, _week(17, True, **WEEK_17)], STANDINGS)

    assert live['week_17']['championship']['score2'] == 40.0
    assert live['week_17']['championship']['winner'] is None
    assert live['week_17']['third_place']['winner'] is None
    assert live['jamboree']['winner'] is None

    assert done['week_17']['championship']['winner'] == 'B'
    assert done['week_17']['third_place']['winner'] == 'A'
    assert done['jamboree']['winner'] == 'E'
