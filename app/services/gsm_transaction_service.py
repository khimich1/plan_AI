"""Import fuel-card transaction .xls files and GPN .xlsx reports into gsm_* tables."""

from __future__ import annotations

import sqlite3
from dataclasses import dataclass
from datetime import date, datetime
from typing import Any, Callable, Sequence

from app.repositories.gsm_repository import GsmRepository
from app.schemas.gsm import (
    FileImportReport,
    ImportPreviewCard,
    ImportPreviewFile,
    ImportPreviewReport,
    TransactionImportReport,
    TransactionListResponse,
    TransactionOut,
)
from core.gsm.gpn_report import GpnParseError, parse_gpn_xlsx
from core.gsm.transactions import ParsedTxFile, parse_transactions_content

CardResolver = Callable[[str, datetime], tuple[int, bool]]


class GsmTransactionError(Exception):
    """Domain error for transaction listing and GPN commit validation."""

    def __init__(
        self,
        message: str,
        *,
        code: str,
        details: dict[str, object] | None = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.details: dict[str, object] = dict(details or {})


@dataclass(frozen=True, slots=True)
class _LoadedFile:
    filename: str
    kind: str
    parsed: ParsedTxFile | None
    error: str | None


class GsmTransactionService:
    """Multi-file transaction import with dedup and unmatched-card accept."""

    def __init__(self, *, repo: GsmRepository) -> None:
        self._repo = repo

    def import_files(
        self,
        files: Sequence[tuple[str, bytes]],
        *,
        uploaded_by: str | None = None,
    ) -> TransactionImportReport:
        file_reports: list[FileImportReport] = []
        total_inserted = 0
        total_duplicate = 0

        for filename, content in files:
            parsed = parse_transactions_content(content, filename=filename)
            report = self._import_parsed(parsed, uploaded_by=uploaded_by)
            file_reports.append(report)
            total_inserted += report.rows_inserted
            total_duplicate += report.rows_duplicate

        return TransactionImportReport(
            files=file_reports,
            rows_inserted=total_inserted,
            rows_duplicate=total_duplicate,
        )

    def preview_files(
        self,
        files: Sequence[tuple[str, bytes]],
    ) -> ImportPreviewReport:
        """Parse and classify cards. Does not insert or update anything."""
        reports = [self._preview_one(item) for item in self._load_files(files)]
        return ImportPreviewReport(files=reports)

    def commit_files(
        self,
        files: Sequence[tuple[str, bytes]],
        bindings: dict[str, int | None] | None = None,
        *,
        uploaded_by: str | None = None,
    ) -> TransactionImportReport:
        """Write a batch after GPN new-card bindings are valid.

        An unknown card that came only from the old ``.xls`` parser does not
        need a key: it is created with ``vehicle_id = NULL`` and listed in
        ``unmatched_cards``. A new card from a successfully parsed GPN
        ``.xlsx`` without a key, or with an unknown vehicle id, rejects the
        whole request before any write. Known cards ignore ``bindings``.
        """
        chosen = dict(bindings or {})
        loaded = self._load_files(files)
        gpn_new, xls_only = self._new_cards_by_kind(loaded)
        self._require_bindings(gpn_new, xls_only, chosen)
        first_ts = self._first_timestamps(loaded)
        resolve = self._commit_resolver(chosen, gpn_new, first_ts)

        file_reports: list[FileImportReport] = []
        total_inserted = 0
        total_duplicate = 0
        for item in loaded:
            if item.parsed is None:
                file_reports.append(_failed_import(item))
                continue
            report = self._write_parsed(
                item.parsed,
                uploaded_by=uploaded_by,
                resolve_card=resolve,
            )
            file_reports.append(report)
            total_inserted += report.rows_inserted
            total_duplicate += report.rows_duplicate

        return TransactionImportReport(
            files=file_reports,
            rows_inserted=total_inserted,
            rows_duplicate=total_duplicate,
        )

    def _import_parsed(
        self,
        parsed: ParsedTxFile,
        *,
        uploaded_by: str | None,
    ) -> FileImportReport:
        return self._write_parsed(
            parsed,
            uploaded_by=uploaded_by,
            resolve_card=self._resolve_card,
        )

    def _write_parsed(
        self,
        parsed: ParsedTxFile,
        *,
        uploaded_by: str | None,
        resolve_card: CardResolver,
    ) -> FileImportReport:
        period_from: str | None = None
        period_to: str | None = None
        if parsed.rows:
            timestamps = [row.ts for row in parsed.rows]
            period_from = min(timestamps).date().isoformat()
            period_to = max(timestamps).date().isoformat()

        batch_id = self._repo.create_import_batch(
            filename=parsed.filename,
            uploaded_at=datetime.now().isoformat(timespec="seconds"),
            uploaded_by=uploaded_by,
            period_from=period_from,
            period_to=period_to,
            rows_total=len(parsed.rows),
            sum_liters=parsed.sum_liters,
            sum_amount=parsed.sum_amount,
        )

        inserted = 0
        duplicate = 0
        unmatched: list[str] = []
        unmatched_seen: set[str] = set()
        card_cache: dict[str, int] = {}

        for row in parsed.rows:
            card_id = card_cache.get(row.card_number)
            if card_id is None:
                card_id, was_unmatched = resolve_card(row.card_number, row.ts)
                card_cache[row.card_number] = card_id
                if was_unmatched and row.card_number not in unmatched_seen:
                    unmatched_seen.add(row.card_number)
                    unmatched.append(row.card_number)

            station_id: int | None = None
            if row.raw_address:
                station_id = self._repo.get_or_create_station(
                    address=row.raw_address,
                    brand=row.brand or None,
                )
                if (
                    station_id is not None
                    and row.lat is not None
                    and row.lon is not None
                ):
                    self._repo.fill_station_coords_if_empty(
                        station_id,
                        row.lat,
                        row.lon,
                    )

            ts_iso = row.ts.isoformat(sep=" ", timespec="seconds")
            qty_liters = None if row.service_type == "wash" else row.qty_liters
            try:
                self._repo.insert_transaction(
                    card_id=card_id,
                    ts=ts_iso,
                    service_type=row.service_type,
                    amount=row.amount,
                    raw_address=row.raw_address,
                    batch_id=batch_id,
                    qty_liters=qty_liters,
                    fuel_grade=row.fuel_grade,
                    station_id=station_id,
                )
                inserted += 1
            except sqlite3.IntegrityError:
                duplicate += 1

        return FileImportReport(
            filename=parsed.filename,
            rows_total=len(parsed.rows),
            rows_inserted=inserted,
            rows_duplicate=duplicate,
            sum_liters=parsed.sum_liters,
            sum_amount=parsed.sum_amount,
            footer_liters=parsed.footer_liters,
            footer_amount=parsed.footer_amount,
            warnings=list(parsed.warnings),
            unmatched_cards=unmatched,
        )

    def _resolve_card(self, card_number: str, ts: datetime) -> tuple[int, bool]:
        """Old import path: an unknown card is created unbound. Commit does not use this."""
        existing = self._repo.get_card_by_number(card_number)
        if existing is not None:
            return int(existing["id"]), False

        assigned_at = ts.date().isoformat() if isinstance(ts, datetime) else date.today().isoformat()
        card_id = self._repo.create_card(
            card_number=card_number,
            vehicle_id=None,
            assigned_at=assigned_at,
        )
        return card_id, True

    def _load_files(self, files: Sequence[tuple[str, bytes]]) -> list[_LoadedFile]:
        return [self._load_file(filename, content) for filename, content in files]

    def _load_file(self, filename: str, content: bytes) -> _LoadedFile:
        lowered = filename.strip().lower()
        try:
            if lowered.endswith(".xlsx"):
                return _LoadedFile(
                    filename,
                    "gpn",
                    parse_gpn_xlsx(content, filename=filename),
                    None,
                )
            if lowered.endswith(".xls"):
                return _LoadedFile(
                    filename,
                    "xls",
                    parse_transactions_content(content, filename=filename),
                    None,
                )
            return _LoadedFile(
                filename,
                "unknown",
                None,
                f"{filename}: ожидается .xls или .xlsx",
            )
        except GpnParseError as exc:
            return _LoadedFile(filename, "gpn", None, str(exc))
        except Exception as exc:
            kind = "xls" if lowered.endswith(".xls") else "unknown"
            return _LoadedFile(
                filename,
                kind,
                None,
                f"{filename}: не удалось прочитать файл ({type(exc).__name__})",
            )

    def _preview_one(self, item: _LoadedFile) -> ImportPreviewFile:
        if item.parsed is None:
            return ImportPreviewFile(
                filename=item.filename,
                ok=False,
                error=item.error or f"{item.filename}: файл не разобран",
                rows_total=0,
                sum_liters=0.0,
                sum_amount=0.0,
            )
        parsed = item.parsed
        return ImportPreviewFile(
            filename=parsed.filename,
            ok=True,
            error=None,
            rows_total=len(parsed.rows),
            sum_liters=parsed.sum_liters,
            sum_amount=parsed.sum_amount,
            footer_liters=parsed.footer_liters,
            footer_amount=parsed.footer_amount,
            warnings=list(parsed.warnings),
            cards=self._preview_cards(parsed),
        )

    def _preview_cards(self, parsed: ParsedTxFile) -> list[ImportPreviewCard]:
        order: list[str] = []
        buckets: dict[str, dict[str, float]] = {}
        for row in parsed.rows:
            bucket = buckets.get(row.card_number)
            if bucket is None:
                bucket = {"tx": 0.0, "liters": 0.0, "amount": 0.0}
                buckets[row.card_number] = bucket
                order.append(row.card_number)
            bucket["tx"] += 1
            bucket["amount"] += row.amount
            if row.service_type == "fuel":
                bucket["liters"] += row.qty_liters or 0.0

        cards: list[ImportPreviewCard] = []
        for number in order:
            bucket = buckets[number]
            existing = self._repo.get_card_by_number(number)
            known = existing is not None
            vehicle_raw = existing.get("vehicle_id") if existing else None
            cards.append(
                ImportPreviewCard(
                    card_number=number,
                    tx_count=int(bucket["tx"]),
                    liters=round(bucket["liters"], 2),
                    amount=round(bucket["amount"], 2),
                    known=known,
                    vehicle_id=None if vehicle_raw is None else int(vehicle_raw),
                    archived=bool(existing.get("archived_at")) if existing else False,
                )
            )
        return cards

    def _new_cards_by_kind(
        self,
        loaded: Sequence[_LoadedFile],
    ) -> tuple[set[str], set[str]]:
        gpn_new: set[str] = set()
        xls_new: set[str] = set()
        for item in loaded:
            if item.parsed is None:
                continue
            target = gpn_new if item.kind == "gpn" else xls_new
            for row in item.parsed.rows:
                if not row.card_number:
                    continue
                if self._repo.get_card_by_number(row.card_number) is not None:
                    continue
                target.add(row.card_number)
        return gpn_new, xls_new - gpn_new

    def _require_bindings(
        self,
        gpn_new: set[str],
        xls_only: set[str],
        bindings: dict[str, int | None],
    ) -> None:
        missing = sorted(card for card in gpn_new if card not in bindings)
        if missing:
            raise GsmTransactionError(
                "Нужна привязка для новых карт ГПН: " + ", ".join(missing),
                code="gsm_card_binding_required",
                details={"card_numbers": missing},
            )
        vehicle_ids: set[int] = set()
        for card in gpn_new:
            vehicle_id = bindings[card]
            if vehicle_id is not None:
                vehicle_ids.add(vehicle_id)
        for card in xls_only:
            if card not in bindings:
                continue
            vehicle_id = bindings[card]
            if vehicle_id is not None:
                vehicle_ids.add(vehicle_id)
        for vehicle_id in sorted(vehicle_ids):
            if self._repo.get_vehicle(vehicle_id) is None:
                raise GsmTransactionError(
                    f"Машина {vehicle_id} не найдена",
                    code="gsm_vehicle_not_found",
                    details={"vehicle_id": vehicle_id},
                )

    def _first_timestamps(self, loaded: Sequence[_LoadedFile]) -> dict[str, datetime]:
        first: dict[str, datetime] = {}
        for item in loaded:
            if item.parsed is None:
                continue
            for row in item.parsed.rows:
                current = first.get(row.card_number)
                if current is None or row.ts < current:
                    first[row.card_number] = row.ts
        return first

    def _commit_resolver(
        self,
        bindings: dict[str, int | None],
        gpn_new: set[str],
        first_ts: dict[str, datetime],
    ) -> CardResolver:
        """Create new cards from bindings. Never calls ``_resolve_card``."""

        def resolve(card_number: str, ts: datetime) -> tuple[int, bool]:
            existing = self._repo.get_card_by_number(card_number)
            if existing is not None:
                return int(existing["id"]), False
            if card_number in gpn_new:
                vehicle_id = bindings[card_number]
            elif card_number in bindings:
                vehicle_id = bindings[card_number]
            else:
                vehicle_id = None
            anchor = first_ts.get(card_number, ts)
            card_id = self._repo.create_card(
                card_number=card_number,
                vehicle_id=vehicle_id,
                assigned_at=anchor.date().isoformat(),
            )
            return card_id, vehicle_id is None

        return resolve

    def list_transactions(
        self,
        *,
        period_from: date,
        period_to: date,
        vehicle_id: int | None = None,
        service_type: str | None = None,
    ) -> TransactionListResponse:
        if period_to < period_from:
            raise GsmTransactionError(
                "period_to must be >= period_from",
                code="gsm_invalid_period",
            )
        rows = self._repo.list_transactions(
            vehicle_id=vehicle_id,
            period_from=period_from,
            period_to=period_to,
            service_type=service_type,
        )
        items = [_transaction_out(row) for row in rows]
        sum_liters = round(sum((item.qty_liters or 0.0) for item in items), 2)
        sum_amount = round(sum(item.amount for item in items), 2)
        return TransactionListResponse(
            rows=items,
            total_count=len(items),
            sum_liters=sum_liters,
            sum_amount=sum_amount,
        )


def _failed_import(item: _LoadedFile) -> FileImportReport:
    return FileImportReport(
        filename=item.filename,
        ok=False,
        error=item.error or f"{item.filename}: файл не разобран",
        rows_total=0,
        rows_inserted=0,
        rows_duplicate=0,
        sum_liters=0.0,
        sum_amount=0.0,
    )


def _transaction_out(row: dict[str, Any]) -> TransactionOut:
    qty = row.get("qty_liters")
    return TransactionOut(
        ts=str(row["ts"]),
        card_number=str(row["card_number"]),
        vehicle_id=row.get("vehicle_id"),
        service_type=str(row["service_type"]),
        fuel_grade=row.get("fuel_grade"),
        qty_liters=None if qty is None else round(float(qty), 2),
        amount=round(float(row["amount"]), 2),
        station_id=row.get("station_id"),
        address=row.get("raw_address"),
    )
