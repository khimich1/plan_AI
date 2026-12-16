"""T2: допись в сохранённый хвост. Нарезка остатка — задача T3, её здесь нет."""

from __future__ import annotations

import copy

import pytest

from core.config.constants import TRACK_LENGTH_M
from core.track_top_up import recalc_track, top_up_saved_tail, top_up_tracks_from_following


def _solid(
    length: float,
    *,
    reinforcement: float = 30.0,
    width: float = 1.2,
    concrete_grade: str = "М400",
    layout_uid: str,
) -> dict:
    return {
        "length": length,
        "mode": "solid",
        "width": width,
        "load_code": 8,
        "reinforcement": reinforcement,
        "concrete_grade": concrete_grade,
        "layout_uid": layout_uid,
        "is_separator": False,
    }


def _track(*items: dict) -> dict:
    track = {"items": list(items)}
    recalc_track(track)
    return track


def _uids(tail: dict, tracks: list[dict]) -> list[str]:
    found: list[str] = []
    for track in [tail, *tracks]:
        for item in track.get("items") or []:
            found.append(item["layout_uid"])
            for cut in item.get("secondary_cuts") or []:
                if isinstance(cut, dict) and cut.get("layout_uid"):
                    found.append(cut["layout_uid"])
    return sorted(found)


def _length_sum(tail: dict, tracks: list[dict]) -> float:
    return float(tail["length"]) + sum(float(track["length"]) for track in tracks)


def test_nothing_eligible_leaves_the_tail_unchanged(monkeypatch: pytest.MonkeyPatch) -> None:
    def forbidden(*_args, **_kwargs):
        raise AssertionError("хвост не вызывает top_up_tracks_from_following")

    monkeypatch.setattr(
        "core.track_top_up.top_up_tracks_from_following",
        forbidden,
    )
    tail = _track(_solid(90.0, reinforcement=30.0, concrete_grade="М400", layout_uid="old"))
    transverse = _solid(4.0, layout_uid="cross")
    transverse["mode"] = "transverse"
    new_tracks = [_track(transverse)]
    before_tail = copy.deepcopy(tail)
    before_new = copy.deepcopy(new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 0
    assert result.moved_m == pytest.approx(0.0)
    assert tail == before_tail
    assert new_tracks == before_new
    assert top_up_tracks_from_following is not None


def test_reinforcement_above_receiver_is_not_moved() -> None:
    tail = _track(_solid(90.0, reinforcement=30.0, concrete_grade="М500", layout_uid="old"))
    donor = _solid(4.0, reinforcement=50.0, concrete_grade="М400", layout_uid="thick")
    new_tracks = [_track(donor)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 0
    assert new_tracks[0]["items"][0]["layout_uid"] == "thick"


def test_higher_grade_does_not_move_onto_lower_grade() -> None:
    tail = _track(_solid(90.0, reinforcement=40.0, concrete_grade="М400", layout_uid="old"))
    donor = _solid(4.0, reinforcement=30.0, concrete_grade="М500", layout_uid="strong")
    new_tracks = [_track(donor)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 0
    assert [item["layout_uid"] for item in tail["items"]] == ["old"]
    assert new_tracks[0]["items"][0]["layout_uid"] == "strong"


def test_lower_grade_moves_onto_higher_grade() -> None:
    old = _solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    donor = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="soft")
    new_tracks = [_track(donor)]
    before = _uids(tail, new_tracks)
    before_len = _length_sum(tail, new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    assert result.moved_m == pytest.approx(4.0)
    assert tail["items"][0] is old
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "soft"]
    assert new_tracks == []
    assert tail["length"] <= TRACK_LENGTH_M + 0.01
    assert _uids(tail, new_tracks) == before
    assert _length_sum(tail, new_tracks) == pytest.approx(before_len)


def test_plate_longer_than_the_gap_stays() -> None:
    tail = _track(_solid(95.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    donor = _solid(8.0, reinforcement=30.0, concrete_grade="М400", layout_uid="long")
    new_tracks = [_track(donor)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 0
    assert new_tracks[0]["items"][0] is donor


def test_first_plate_of_a_non_last_new_track_stays() -> None:
    old = _solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    first = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="first")
    later = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="later")
    new_tracks = [
        _track(first),
        _track(_solid(30.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"), later),
    ]
    before = _uids(tail, new_tracks)
    before_len = _length_sum(tail, new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    assert tail["items"][0] is old
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "later"]
    assert [item["layout_uid"] for item in new_tracks[0]["items"]] == ["first"]
    assert _uids(tail, new_tracks) == before
    assert _length_sum(tail, new_tracks) == pytest.approx(before_len)
    assert tail["length"] <= TRACK_LENGTH_M + 0.01


def test_whole_last_remainder_moves_and_that_track_is_not_created() -> None:
    old = _solid(85.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    first = _solid(6.0, reinforcement=30.0, concrete_grade="М400", layout_uid="a")
    second = _solid(8.0, reinforcement=30.0, concrete_grade="М400", layout_uid="b")
    new_tracks = [_track(first, second)]
    before = _uids(tail, new_tracks)
    before_len = _length_sum(tail, new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 2
    assert result.moved_m == pytest.approx(14.0)
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "a", "b"]
    assert tail["items"][0] is old
    assert tail["items"][1] is first
    assert tail["items"][2] is second
    assert new_tracks == []
    assert _uids(tail, new_tracks) == before
    assert _length_sum(tail, new_tracks) == pytest.approx(before_len)


def test_first_plate_of_last_track_stays_when_the_remainder_does_not_fit() -> None:
    old = _solid(92.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    first = _solid(6.0, reinforcement=30.0, concrete_grade="М400", layout_uid="first")
    later = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="later")
    new_tracks = [_track(first, later)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "later"]
    assert [item["layout_uid"] for item in new_tracks[0]["items"]] == ["first"]
    assert tail["items"][0] is old


def test_longer_then_wider_then_more_wires() -> None:
    tail = _track(_solid(80.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    lead = _solid(40.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead")
    short = _solid(6.0, width=1.0, reinforcement=20.0, concrete_grade="М400", layout_uid="short")
    long = _solid(10.0, width=1.0, reinforcement=20.0, concrete_grade="М400", layout_uid="long")
    new_tracks = [_track(lead, short, long)]

    top_up_saved_tail(tail, new_tracks)

    assert [item["layout_uid"] for item in tail["items"]] == ["old", "long", "short"]

    tail = _track(_solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    narrow = _solid(6.0, width=1.0, reinforcement=20.0, concrete_grade="М400", layout_uid="narrow")
    wide = _solid(6.0, width=1.5, reinforcement=20.0, concrete_grade="М400", layout_uid="wide")
    new_tracks = [
        _track(
            _solid(30.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"),
            narrow,
            wide,
        )
    ]

    top_up_saved_tail(tail, new_tracks)

    assert [item["layout_uid"] for item in tail["items"]] == ["old", "wide"]
    assert "narrow" in [item["layout_uid"] for item in new_tracks[0]["items"]]

    tail = _track(_solid(93.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    light = _solid(6.0, width=1.2, reinforcement=20.0, concrete_grade="М400", layout_uid="light")
    heavy = _solid(6.0, width=1.2, reinforcement=35.0, concrete_grade="М400", layout_uid="heavy")
    new_tracks = [
        _track(
            _solid(30.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"),
            light,
            heavy,
        )
    ]

    top_up_saved_tail(tail, new_tracks)

    assert [item["layout_uid"] for item in tail["items"]] == ["old", "heavy"]


def test_secondary_cuts_move_only_as_the_whole_item() -> None:
    old = _solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    root = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="root")
    cut = _solid(2.0, reinforcement=28.0, concrete_grade="М400", layout_uid="cut")
    root["mode"] = "split"
    root["secondary_cuts"] = [cut]
    new_tracks = [
        _track(_solid(30.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"), root)
    ]
    before = _uids(tail, new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    moved = tail["items"][-1]
    assert moved is root
    assert moved["secondary_cuts"][0] is cut
    assert _uids(tail, new_tracks) == before
    assert "cut" not in [item["layout_uid"] for item in tail["items"]]


def test_transverse_item_stays() -> None:
    tail = _track(_solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    item = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="cross")
    item["mode"] = "transverse"
    new_tracks = [
        _track(_solid(8.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"), item)
    ]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 0
    assert new_tracks[0]["items"][-1]["layout_uid"] == "cross"


def test_split_without_pair_stays_unless_the_whole_last_remainder_moves() -> None:
    tail = _track(_solid(96.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    split = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="split")
    split["mode"] = "split"
    solid = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="solid")
    new_tracks = [_track(split, solid)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "solid"]
    assert [item["layout_uid"] for item in new_tracks[0]["items"]] == ["split"]

    tail = _track(_solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    split = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="split")
    split["mode"] = "split"
    solid = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="solid")
    earlier = _track(
        _solid(8.0, reinforcement=30.0, concrete_grade="М400", layout_uid="lead"),
        split,
    )
    new_tracks = [earlier, _track(solid)]

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 1
    assert [item["layout_uid"] for track in new_tracks for item in track["items"]] == [
        "lead",
        "split",
    ]
    assert tail["items"][-1]["layout_uid"] == "solid"

    tail = _track(_solid(90.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    split = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="split")
    split["mode"] = "split"
    solid = _solid(4.0, reinforcement=30.0, concrete_grade="М400", layout_uid="solid")
    new_tracks = [_track(solid, split)]
    before_len = _length_sum(tail, new_tracks)

    result = top_up_saved_tail(tail, new_tracks)

    assert result.moved_plates == 2
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "solid", "split"]
    assert tail["items"][-1]["mode"] == "split"
    assert new_tracks == []
    assert _length_sum(tail, new_tracks) == pytest.approx(before_len)


def test_resplit_keeps_layout_uid_and_skips_a_moved_remainder() -> None:
    from core.production.tail_append import apply_saved_tail

    old = _solid(80.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    stay = _solid(40.0, reinforcement=30.0, concrete_grade="М400", layout_uid="stay")
    moved_a = _solid(6.0, reinforcement=30.0, concrete_grade="М400", layout_uid="moved-a")
    moved_b = _solid(8.0, reinforcement=30.0, concrete_grade="М400", layout_uid="moved-b")
    new_tracks = [_track(stay), _track(moved_a, moved_b)]
    before = _uids(tail, new_tracks)

    result = apply_saved_tail(tail, new_tracks, top_up_from_following=False)

    assert result.top_up_skipped_reason is None
    assert result.moved_plates == 2
    assert [item["layout_uid"] for item in tail["items"]] == ["old", "moved-a", "moved-b"]
    produced = [
        item["layout_uid"]
        for track in result.new_tracks
        for item in track["items"]
    ]
    assert "moved-a" not in produced
    assert "moved-b" not in produced
    assert "stay" in produced
    assert _uids(tail, result.new_tracks) == before


def test_split_error_restores_the_tail_and_names_the_reason(monkeypatch) -> None:
    from core.production.tail_append import apply_saved_tail
    from core.visualization.layout import LayoutIntegrityError, TrackLayoutInvariantError

    old = _solid(85.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old")
    tail = _track(old)
    stay = _solid(40.0, reinforcement=30.0, concrete_grade="М400", layout_uid="stay")
    plate = _solid(6.0, reinforcement=30.0, concrete_grade="М400", layout_uid="plate")
    new_tracks = [_track(stay), _track(plate)]
    before_tail = copy.deepcopy(tail)
    before_new = copy.deepcopy(new_tracks)

    def boom(*_args, **_kwargs):
        raise TrackLayoutInvariantError("нет целой")

    monkeypatch.setattr(
        "core.production.tail_append.split_sequence_into_tracks",
        boom,
    )
    result = apply_saved_tail(tail, new_tracks, top_up_from_following=False)
    assert result.moved_plates == 0
    assert result.top_up_skipped_reason
    assert "TrackLayoutInvariantError" in result.top_up_skipped_reason
    assert tail == before_tail
    assert new_tracks == before_new

    def boom_integrity(*_args, **_kwargs):
        raise LayoutIntegrityError("разрыв")

    monkeypatch.setattr(
        "core.production.tail_append.split_sequence_into_tracks",
        boom_integrity,
    )
    tail2 = _track(copy.deepcopy(old))
    tracks2 = [_track(copy.deepcopy(stay)), _track(copy.deepcopy(plate))]
    before2 = copy.deepcopy(tail2)
    result2 = apply_saved_tail(tail2, tracks2, top_up_from_following=False)
    assert result2.moved_plates == 0
    assert "LayoutIntegrityError" in (result2.top_up_skipped_reason or "")
    assert tail2 == before2


def test_following_top_up_is_not_applied_to_the_saved_tail(monkeypatch) -> None:
    from core.production.tail_append import apply_saved_tail
    from core.track_top_up import TopUpResult

    seen: list[list] = []

    def spy(tracks, **_kwargs):
        seen.append(tracks)
        return TopUpResult()

    monkeypatch.setattr(
        "core.production.tail_append.top_up_tracks_from_following",
        spy,
    )
    tail = _track(_solid(80.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    new_tracks = [
        _track(_solid(40.0, reinforcement=30.0, concrete_grade="М400", layout_uid="stay"))
    ]
    apply_saved_tail(tail, new_tracks, top_up_from_following=False)
    assert seen == []

    tail = _track(_solid(80.0, reinforcement=40.0, concrete_grade="М500", layout_uid="old"))
    new_tracks = [
        _track(_solid(40.0, reinforcement=30.0, concrete_grade="М400", layout_uid="stay"))
    ]
    apply_saved_tail(tail, new_tracks, top_up_from_following=True)
    assert len(seen) == 1
    assert all(track is not tail for track in seen[0])
