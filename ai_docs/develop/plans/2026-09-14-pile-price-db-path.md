# Plan: Align commercial pile price DB path

**Created:** 2026-09-14
**Orchestration:** orch-2026-09-14-13-37-pile-price-db
**Status:** ⏳ Waiting for spec approval (SDD SPECIFY)
**Spec:** [`ai_docs/specs/2026-09-14-pile-price-db-path-commercial-piles-500.md`](../../specs/2026-09-14-pile-price-db-path-commercial-piles-500.md)

## Goal

Production 500 on pile (сваи) commercial draft after successful OCR: `sqlite3.OperationalError: unable to open database file` because `commercial_offer_xlsx.DB_PATH` is hardcoded `PROJECT_ROOT/pb.db` (`/app/pb.db`) while Docker serves prices at `PB_DB_PATH=/data/pb.db`. Smallest fix: bind commercial `DB_PATH` / `price_db.DEFAULT_DB` to existing `core.project_paths.PRICE_DB_PATH`. Do not copy `pb.db` into `/app`, do not touch OCR/GigaChat.

## Tasks

- [ ] PILE-001: Align DB_PATH / DEFAULT_DB to PRICE_DB_PATH `(type: feat-be)` (⏳ Pending)
- [ ] PILE-002: Regression tests for env-resolved pile (and sibling) preview `(type: feat-be, dependsOn: PILE-001)` (⏳ Pending)

## Dependencies

- PILE-002 requires PILE-001

## Architecture Decisions

- Reuse `PRICE_DB_PATH` (`PRICE_DB_PATH` env || `PB_DB_PATH` || repo-root `pb.db`). No new config.
- Fix the shared constant so piles, bridge piles, FBS, marches, steps, calculate, and export all follow plates.
- `MSG_INTERNAL` swallowing of `OperationalError` is documented, not in scope to redesign.

## Implementation Notes

Execute only after human approval of the spec. Inject `plan-web-context` into workers. Do not deploy. Do not commit unless asked.
