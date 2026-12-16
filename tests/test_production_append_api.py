"""API дописи. Старый /plans/build этим файлом не меняется."""

from __future__ import annotations

import json

from app.repositories.plan_errors import PlanVersionConflict
from app.repositories.plan_repository import PlanRepository
from app.schemas.errors import ERROR_CODE_PLAN_VERSION_CONFLICT
from app.services.production_planning_service import ProductionPlanningService
from tests.helpers import production_api_fixtures as paf

DAY = "2026-12-02"
PLAN_ID = "plan-append-api"


def _body(**extra) -> dict:
    payload = {
        "filter_method": "kp",
        "selected_kp_ids": [paf.KP_ID],
        "expected_version": 1,
        "fill_targets": [{"date": DAY, "tracks": 1}],
        "layout_reinforcement_order": "desc",
        "tail_top_up": False,
    }
    payload.update(extra)
    return payload


def _seed_tail(db_path: str) -> None:
    PlanRepository(db_path).create(
        {
            "id": PLAN_ID,
            "name": "План",
            "created_at": "2026-12-01 10:00:00",
            "start_date": DAY,
            "tracks_count": 3,
            "days": {
                DAY: {
                    "date": DAY,
                    "day_number": 1,
                    "tracks": [
                        {
                            "items": [
                                {
                                    "length": 90.0,
                                    "kp_id": 9,
                                    "plate_name": "хвост",
                                    "kp_plate_id": 1,
                                }
                            ]
                        }
                    ],
                    "saved_tracks_count": 1,
                    "total_tracks_count": 3,
                    "completed": False,
                }
            },
            "orders_2d": [],
            "optimization_result": {"marker": "old"},
            "completed_days": [],
        }
    )


def test_openapi_build_request_has_no_append_fields(production_api_client):
    schema = production_api_client.get("/openapi.json").json()
    props = schema["components"]["schemas"]["BuildPlanRequest"]["properties"]
    assert "tail_top_up" not in props
    assert "confirm" not in props
    assert props["layout_reinforcement_order"]["default"] == "asc"
    path = schema["paths"]["/api/v1/production/plans/{plan_id}/append"]["post"]
    assert path["operationId"]


def test_manager_cannot_append(
    production_api_client,
    production_manager_cookie,
    production_api_db,
):
    _seed_tail(production_api_db)
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(),
        cookies=production_manager_cookie,
    )
    assert response.status_code == 403


def test_needs_tail_answer_is_not_an_error(
    production_api_client,
    production_user_cookie,
    production_api_db,
):
    _seed_tail(production_api_db)
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(tail_top_up=None),
        cookies=production_user_cookie,
    )
    assert response.status_code == 200, response.text
    body = response.json()
    assert body["status"] == "needs_tail_answer"
    assert body["tail"]["date"] == DAY
    assert "token" not in response.text


def test_missing_version_and_token_field_are_422(
    production_api_client,
    production_admin_cookie,
    production_api_db,
):
    _seed_tail(production_api_db)
    missing = _body()
    missing.pop("expected_version")
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=missing,
        cookies=production_admin_cookie,
    )
    assert response.status_code == 422

    dated = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(fill_targets=[{"date": "2026-12-01", "tracks": 1}]),
        cookies=production_admin_cookie,
    )
    assert dated.status_code == 422

    token = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(
            tail_top_up=True,
            confirm={"not_fit_plates": 0, "moved_plates": 0, "token": "no"},
        ),
        cookies=production_admin_cookie,
    )
    assert token.status_code == 422


def test_stale_version_before_preview_is_409(
    production_api_client,
    production_admin_cookie,
    production_api_db,
):
    _seed_tail(production_api_db)
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(expected_version=9),
        cookies=production_admin_cookie,
    )
    assert response.status_code == 409, response.text
    assert response.json()["detail"]["code"] == ERROR_CODE_PLAN_VERSION_CONFLICT
    assert PlanRepository(production_api_db).get(PLAN_ID)["version"] == 1


def test_save_conflict_is_409(
    production_api_client,
    production_admin_cookie,
    production_api_db,
    monkeypatch,
):
    _seed_tail(production_api_db)

    def clash(*args, **kwargs):
        raise PlanVersionConflict(PLAN_ID, 1)

    monkeypatch.setattr(
        "app.planning.plan_distribution.append_preview_to_plan",
        clash,
    )
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(),
        cookies=production_admin_cookie,
    )
    assert response.status_code == 409, response.text
    assert PlanRepository(production_api_db).get(PLAN_ID)["version"] == 1


def test_confirm_version_drift_returns_new_preview_without_writing(
    production_api_client,
    production_admin_cookie,
    production_api_db,
    monkeypatch,
):
    _seed_tail(production_api_db)
    calls = {"n": 0}

    def tracks(self, orders_2d, layout_reinforcement_order="asc"):
        calls["n"] += 1
        name = paf.PLATE_NAME if calls["n"] == 1 else "Другая"
        return [
            {
                "items": [
                    {
                        "kp_id": paf.KP_ID,
                        "plate_name": name,
                        "length": 20.0,
                        "width": 1200,
                        "mode": "solid",
                        "load_code": 8,
                    }
                ]
            }
        ]

    monkeypatch.setattr(ProductionPlanningService, "_append_new_tracks", tracks)
    preview = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(tail_top_up=True),
        cookies=production_admin_cookie,
    )
    assert preview.status_code == 200, preview.text
    assert preview.json()["status"] == "needs_confirm"
    assert calls["n"] == 1

    stored = PlanRepository(production_api_db).get(PLAN_ID)
    payload = stored["payload"]
    payload["days"][DAY]["tracks"][0]["items"][0]["length"] = 95
    with __import__("sqlite3").connect(production_api_db) as conn:
        conn.execute(
            "UPDATE production_plans SET payload_json = ? WHERE id = ?",
            (json.dumps(payload, ensure_ascii=False), PLAN_ID),
        )
        conn.commit()

    again = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(
            tail_top_up=True,
            confirm={"not_fit_plates": 0, "moved_plates": 0},
        ),
        cookies=production_admin_cookie,
    )
    assert again.status_code == 200, again.text
    assert again.json()["status"] == "needs_confirm"
    assert calls["n"] == 2
    saved = PlanRepository(production_api_db).get(PLAN_ID)
    assert saved["version"] == 1
    assert len(saved["payload"]["days"][DAY]["tracks"]) == 1


def test_confirm_writes_the_shown_track(
    production_api_client,
    production_admin_cookie,
    production_api_db,
    monkeypatch,
):
    _seed_tail(production_api_db)
    calls = {"n": 0}

    def tracks(self, orders_2d, layout_reinforcement_order="asc"):
        calls["n"] += 1
        assert layout_reinforcement_order == "desc"
        return [
            {
                "items": [
                    {
                        "kp_id": paf.KP_ID,
                        "plate_name": paf.PLATE_NAME,
                        "length": 20.0,
                        "width": 1200,
                        "mode": "solid",
                        "load_code": 8,
                        "concrete_grade": "М400",
                    }
                ]
            }
        ]

    monkeypatch.setattr(ProductionPlanningService, "_append_new_tracks", tracks)
    preview = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(tail_top_up=True),
        cookies=production_admin_cookie,
    )
    assert preview.status_code == 200, preview.text
    assert preview.json()["status"] == "needs_confirm"

    written = production_api_client.post(
        f"{paf.API_PREFIX}/plans/{PLAN_ID}/append",
        json=_body(
            tail_top_up=True,
            confirm={"not_fit_plates": 0, "moved_plates": 0},
        ),
        cookies=production_admin_cookie,
    )
    assert written.status_code == 200, written.text
    assert written.json()["status"] == "written"
    assert calls["n"] == 1
    saved = PlanRepository(production_api_db).get(PLAN_ID)
    assert saved["version"] == 2
    assert saved["payload"]["days"][DAY]["tracks"][1]["items"][0]["plate_name"] == paf.PLATE_NAME
    assert saved["payload"]["optimization_result"] == {"marker": "old"}


def _start_body(**extra) -> dict:
    payload = {
        "filter_method": "kp",
        "selected_kp_ids": [paf.KP_ID],
        "fill_targets": [{"date": "2026-12-03", "tracks": 1}],
        "layout_reinforcement_order": "desc",
        "tail_top_up": False,
    }
    payload.update(extra)
    return payload


def test_manager_cannot_start(
    production_api_client,
    production_manager_cookie,
):
    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/start",
        json=_start_body(),
        cookies=production_manager_cookie,
    )
    assert response.status_code == 403


def test_start_route_writes_the_first_plan_and_does_not_open_a_second(
    production_api_client,
    production_user_cookie,
    production_api_db,
    monkeypatch,
):
    schema = production_api_client.get("/openapi.json").json()
    assert "/api/v1/production/plans/start" in schema["paths"]
    assert "/api/v1/production/plans/{plan_id}" not in schema["paths"] or (
        "post" not in schema["paths"].get("/api/v1/production/plans/{plan_id}", {})
    )

    def tracks(self, orders_2d, layout_reinforcement_order="asc"):
        return [
            {
                "items": [
                    {
                        "kp_id": paf.KP_ID,
                        "plate_name": paf.PLATE_NAME,
                        "length": 20.0,
                        "width": 1200,
                        "mode": "solid",
                        "load_code": 8,
                        "concrete_grade": "М400",
                    }
                ]
            }
        ]

    monkeypatch.setattr(ProductionPlanningService, "_append_new_tracks", tracks)
    rejected = production_api_client.post(
        f"{paf.API_PREFIX}/plans/start",
        json=_start_body(expected_version=1),
        cookies=production_user_cookie,
    )
    assert rejected.status_code == 422

    response = production_api_client.post(
        f"{paf.API_PREFIX}/plans/start",
        json=_start_body(),
        cookies=production_user_cookie,
    )
    assert response.status_code == 200, response.text
    body = response.json()
    assert body["status"] == "written"
    assert body["plan_id"]
    assert body["version"] == 2
    plans = PlanRepository(production_api_db).list_all_plans()
    assert len(plans) == 1
    assert set(plans[0]["days"]) == {"2026-12-03"}

    again = production_api_client.post(
        f"{paf.API_PREFIX}/plans/start",
        json=_start_body(),
        cookies=production_user_cookie,
    )
    assert again.status_code == 200, again.text
    assert again.json()["plan_id"] == body["plan_id"]
    assert len(PlanRepository(production_api_db).list_all_plans()) == 1
