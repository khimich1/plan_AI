#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""SQLite schema initialization for plita.db (A1 / A4)."""

from __future__ import annotations

import os
import sqlite3
import threading

from core.kp_db_common import DEFAULT_DB, _connect

_schema_ready: set[str] = set()
_schema_lock = threading.Lock()

def _init_schema_impl(db_path: str = DEFAULT_DB) -> None:
    """
    Создаёт таблицы в базе данных, если их ещё нет.
    
    Простыми словами:
    - Проверяет, есть ли таблицы в БД
    - Если нет — создаёт их с нужными колонками
    - Это как создать пустую таблицу Excel с заголовками
    """
    conn = _connect(db_path)
    try:
        cur = conn.cursor()
        
        # Таблица 1: KP_offers - Основная информация о КП
        # PRIMARY KEY - порядковый номер КП (auto increment)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS KP_offers (
                kp_id INTEGER PRIMARY KEY AUTOINCREMENT,
                creation_date TEXT NOT NULL,
                customer_name TEXT,
                manager_name TEXT,
                discount_percent REAL DEFAULT 0,
                subtotal REAL,
                vat_amount REAL,
                total_amount REAL,
                delivery_conditions TEXT,
                payment_conditions TEXT,
                execution_terms TEXT
            )
        ''')
        
        # Таблица 2: kp_plates - Позиции (плиты) в каждом КП
        # kp_id - связь с KP_offers
        # status - статус плиты: "в производстве" (доступна для планирования) или "в плане" (уже добавлена в план)
        # plan_id - ID плана, в который добавлена плита (для связи и отката при удалении плана)
        # nomenclature_id - уникальный идентификатор из prays_plity
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_plates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER,
                plate_name TEXT NOT NULL,
                length_m REAL,
                width_m REAL,
                load_class INTEGER,
                qty INTEGER NOT NULL,
                unit_weight REAL,
                total_weight REAL,
                discounted_price REAL,
                discount_percent REAL,
                status TEXT DEFAULT 'в производстве',
                plan_id TEXT,
                length_dm_raw TEXT,
                nomenclature_id TEXT,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        
        # Миграция: колонка unit_price для пересчёта скидки и генерации документов из архива
        try:
            cur.execute("ALTER TABLE kp_plates ADD COLUMN unit_price REAL")
            conn.commit()
        except sqlite3.OperationalError:
            pass  # колонка уже существует

        try:
            cur.execute("ALTER TABLE kp_plates ADD COLUMN concrete_grade TEXT")
            conn.commit()
        except sqlite3.OperationalError:
            pass

        # Стоимость одного рейса (логистика), как в draft metadata logistics_cost / PDF/XLSX
        try:
            cur.execute("ALTER TABLE KP_offers ADD COLUMN logistics_cost REAL DEFAULT 0")
            conn.commit()
        except sqlite3.OperationalError:
            pass

        try:
            cur.execute(
                "ALTER TABLE KP_offers ADD COLUMN pile_logistics_cost REAL DEFAULT 0"
            )
            conn.commit()
        except sqlite3.OperationalError:
            pass
        
        # Таблица 3: kp_files - Файлы XLSX
        # kp_id - связь с KP_offers
        # xlsx_file - сам файл как BLOB (двоичные данные)
        # file_path - путь к файлу
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_files (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                xlsx_file BLOB,
                file_path TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE,
                UNIQUE(kp_id)
            )
        ''')
        
        # Таблица 4: kp_meta - Метаданные
        # kp_id - связь с KP_offers
        # status - статус КП: выполнено, отклонено, в работе, в ожидании, На СГП
        # ordered_qty - снимок заказного qty (M для бейджа N/M); freeze при уходе в производство
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_meta (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                status TEXT DEFAULT 'в работе',
                ordered_qty INTEGER,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE,
                UNIQUE(kp_id)
            )
        ''')
        
        # Таблица 5: completed_plates — склад готовой продукции (СГП)
        # kp_id NULLABLE: отвязанные плиты остаются на складе без КП
        # plan_id — план, с которого плита пришла; при удалении плана обнуляется
        cur.execute('''
            CREATE TABLE IF NOT EXISTS completed_plates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER,
                plate_name TEXT NOT NULL,
                length_m REAL,
                width_m REAL,
                load_class INTEGER,
                qty INTEGER NOT NULL,
                completed_date TEXT NOT NULL,
                production_day INTEGER,
                nomenclature_id TEXT,
                plan_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE SET NULL
            )
        ''')
        
        # Таблица 6: plate_rests - Остатки от резки плит
        # Хранит информацию об остатках, которые образуются при продольном резе
        # Статусы: available (доступен), used (использован), completed (выполнен), discarded (списан)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS plate_rests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                source_plate_name TEXT NOT NULL,
                rest_width_mm INTEGER NOT NULL,
                length_m REAL NOT NULL,
                qty INTEGER NOT NULL DEFAULT 1,
                status TEXT DEFAULT 'available',
                created_date TEXT NOT NULL,
                used_date TEXT,
                production_day INTEGER,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        
        # Таблица 7: managers - Менеджеры
        # Хранит информацию о менеджерах: ФИО, контактный номер, email
        cur.execute('''
            CREATE TABLE IF NOT EXISTS managers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fio TEXT NOT NULL,
                contact_number TEXT NOT NULL,
                email TEXT NOT NULL,
                UNIQUE(email)
            )
        ''')

        # Таблица 8: plate_status_log — журнал переходов статусов плит.
        # Каждая запись — это отдельный переход (planned / completed / rejected /
        # plan_rollback). Используется для диагностики «куда делась плита» и
        # независима от kp_plates: даже если строка в kp_plates удалена, история
        # переходов остаётся.
        cur.execute('''
            CREATE TABLE IF NOT EXISTS plate_status_log (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                plate_id     INTEGER,
                kp_id        INTEGER NOT NULL,
                plate_name   TEXT,
                plan_id      TEXT,
                day_number   INTEGER,
                from_status  TEXT,
                to_status    TEXT NOT NULL,
                qty          INTEGER NOT NULL,
                reason       TEXT,
                actor        TEXT,
                created_at   TEXT NOT NULL DEFAULT (datetime('now'))
            )
        ''')

        # Создаём индексы для быстрого поиска
        # Это как закладки в книге — помогают быстро найти нужную информацию
        cur.execute('CREATE INDEX IF NOT EXISTS idx_kp_id_plates ON kp_plates(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_kp_id_files ON kp_files(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_kp_id_meta ON kp_meta(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_meta_status ON kp_meta(status)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_completed_kp_id ON completed_plates(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_completed_date ON completed_plates(completed_date)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_rests_kp_id ON plate_rests(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_rests_status ON plate_rests(status)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_managers_email ON managers(email)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_status_log_kp ON plate_status_log(kp_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_status_log_plan ON plate_status_log(plan_id)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_status_log_status ON plate_status_log(to_status)')
        # Индексы для status и plan_id создаются в блоке миграции ниже
        
        # === МИГРАЦИЯ: Добавляем колонки status и plan_id если их нет ===
        # Это нужно для существующих баз данных, где таблица уже создана без этих полей
        cur.execute("PRAGMA table_info(kp_plates)")
        columns = [col[1] for col in cur.fetchall()]
        
        if 'status' not in columns:
            print("[DB] Миграция: добавляем колонку status в kp_plates...")
            cur.execute("ALTER TABLE kp_plates ADD COLUMN status TEXT DEFAULT 'в производстве'")
            # Устанавливаем статус для всех существующих записей
            cur.execute("UPDATE kp_plates SET status = 'в производстве' WHERE status IS NULL")
            print("[DB] ✅ Колонка status добавлена")
        
        # Создаём индекс для status (после того, как колонка точно существует)
        cur.execute('CREATE INDEX IF NOT EXISTS idx_plates_status ON kp_plates(status)')
        
        if 'plan_id' not in columns:
            print("[DB] Миграция: добавляем колонку plan_id в kp_plates...")
            cur.execute("ALTER TABLE kp_plates ADD COLUMN plan_id TEXT")
            print("[DB] ✅ Колонка plan_id добавлена")
        
        # Создаём индекс для plan_id (после того, как колонка точно существует)
        cur.execute('CREATE INDEX IF NOT EXISTS idx_plates_plan_id ON kp_plates(plan_id)')

        # Ложная подпись «в производстве» у плит без плана, пока КП ещё у менеджера.
        # Вне блока «колонки status ещё нет»: старый NULL → «в производстве» не повторяем.
        cur.execute(
            """
            UPDATE kp_plates
            SET status = NULL
            WHERE status = 'в производстве'
              AND (plan_id IS NULL OR TRIM(plan_id) = '')
              AND kp_id IN (
                  SELECT kp_id FROM kp_meta
                  WHERE status IN ('в архиве', 'на согласовании')
              )
            """
        )

        # P5: day_number — день производства, в который попала плита.
        # Записывается mark_plates_as_planned. Нужен, чтобы day_view мог читать
        # plates_info напрямую из БД и держать инвариант с complete_day.
        if 'day_number' not in columns:
            print("[DB] Миграция: добавляем колонку day_number в kp_plates...")
            cur.execute("ALTER TABLE kp_plates ADD COLUMN day_number INTEGER")
            print("[DB] ✅ Колонка day_number добавлена")

        if 'length_dm_raw' not in columns:
            print("[DB] Миграция: добавляем колонку length_dm_raw в kp_plates...")
            cur.execute("ALTER TABLE kp_plates ADD COLUMN length_dm_raw TEXT")
            print("[DB] ✅ Колонка length_dm_raw добавлена")

        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_plates_plan_day '
            'ON kp_plates(plan_id, day_number)'
        )
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_plates_kp_length_dm '
            'ON kp_plates(kp_id, length_dm_raw)'
        )
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_plates_kp_plate_name '
            'ON kp_plates(kp_id, plate_name)'
        )

        # Таблица 9: production_plans — производственные планы (A2 / WP3).
        # План хранится как JSON в payload_json; version — optimistic concurrency.
        cur.execute('''
            CREATE TABLE IF NOT EXISTS production_plans (
                id TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                version INTEGER NOT NULL DEFAULT 1,
                is_active INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL DEFAULT (datetime('now')),
                updated_at TEXT NOT NULL DEFAULT (datetime('now'))
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_production_plans_active '
            'ON production_plans(is_active)'
        )
        
        # Обратная засылка length_dm_raw из plate_name для существующих строк (один раз после ADD COLUMN)
        # length_m may be absent on very old shapes — use NULL fallback then.
        length_m_expr = "length_m" if "length_m" in columns else "NULL"
        cur.execute(
            f"SELECT id, plate_name, {length_m_expr} FROM kp_plates "
            "WHERE length_dm_raw IS NULL OR length_dm_raw = ''"
        )
        rows = cur.fetchall()
        if rows:
            from core.config_and_data import extract_length_dm_raw_from_plate_name
            for row in rows:
                rid, plate_name, length_m = row
                raw = extract_length_dm_raw_from_plate_name(plate_name or "")
                if raw:
                    cur.execute("UPDATE kp_plates SET length_dm_raw = ? WHERE id = ?", (raw, rid))
                elif length_m is not None:
                    # Fallback: из length_m (5.98 -> "59,8", 6.12 -> "61,2")
                    dm = float(length_m) * 10
                    if abs(dm - round(dm)) < 0.01:
                        raw_fb = str(int(round(dm)))
                    else:
                        raw_fb = f"{dm:.1f}".rstrip('0').rstrip('.').replace('.', ',')
                    cur.execute("UPDATE kp_plates SET length_dm_raw = ? WHERE id = ?", (raw_fb, rid))
            if rows:
                print(f"[DB] ✅ Обратная засылка length_dm_raw: обновлено {len(rows)} строк")
        
        # === МИГРАЦИЯ: Добавляем колонку status в kp_meta если её нет ===
        # Это нужно для существующих баз данных, где таблица уже создана без этого поля
        cur.execute("PRAGMA table_info(kp_meta)")
        meta_columns = [col[1] for col in cur.fetchall()]
        
        if 'status' not in meta_columns:
            print("[DB] Миграция: добавляем колонку status в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN status TEXT DEFAULT 'в работе'")
            # Устанавливаем статус для всех существующих записей
            cur.execute("UPDATE kp_meta SET status = 'в работе' WHERE status IS NULL")
            print("[DB] ✅ Колонка status добавлена в kp_meta")

        if "owner_user_id" not in meta_columns:
            print("[DB] Миграция: добавляем колонку owner_user_id в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN owner_user_id INTEGER")
            print("[DB] ✅ Колонка owner_user_id добавлена в kp_meta")

        if "ordered_qty" not in meta_columns:
            print("[DB] Миграция: добавляем колонку ordered_qty в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN ordered_qty INTEGER")
            print("[DB] ✅ Колонка ordered_qty добавлена в kp_meta")

        if "product_type" not in meta_columns:
            print("[DB] Миграция: добавляем колонку product_type в kp_meta...")
            cur.execute(
                "ALTER TABLE kp_meta ADD COLUMN product_type TEXT DEFAULT 'plates'"
            )
            cur.execute(
                "UPDATE kp_meta SET product_type = 'plates' WHERE product_type IS NULL"
            )
            print("[DB] ✅ Колонка product_type добавлена в kp_meta")

        if "pile_trip_overrides_json" not in meta_columns:
            print("[DB] Миграция: добавляем колонку pile_trip_overrides_json в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN pile_trip_overrides_json TEXT")
            print("[DB] ✅ Колонка pile_trip_overrides_json добавлена в kp_meta")

        if "fbs_lm_delivery_enabled" not in meta_columns:
            print("[DB] Миграция: добавляем колонку fbs_lm_delivery_enabled в kp_meta...")
            cur.execute(
                "ALTER TABLE kp_meta ADD COLUMN fbs_lm_delivery_enabled INTEGER DEFAULT 0"
            )
            print("[DB] ✅ Колонка fbs_lm_delivery_enabled добавлена в kp_meta")

        if "long_pile_delivery_enabled" not in meta_columns:
            print("[DB] Миграция: добавляем колонку long_pile_delivery_enabled в kp_meta...")
            cur.execute(
                "ALTER TABLE kp_meta ADD COLUMN long_pile_delivery_enabled INTEGER DEFAULT 0"
            )
            print("[DB] ✅ Колонка long_pile_delivery_enabled добавлена в kp_meta")

        if "long_pile_delivery_json" not in meta_columns:
            print("[DB] Миграция: добавляем колонку long_pile_delivery_json в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN long_pile_delivery_json TEXT")
            print("[DB] ✅ Колонка long_pile_delivery_json добавлена в kp_meta")

        if "delivery_sum_enabled" not in meta_columns:
            print("[DB] Миграция: добавляем колонку delivery_sum_enabled в kp_meta...")
            cur.execute(
                "ALTER TABLE kp_meta ADD COLUMN delivery_sum_enabled INTEGER NOT NULL DEFAULT 0"
            )
            print("[DB] ✅ Колонка delivery_sum_enabled добавлена в kp_meta")

        if "delivery_sum_rub" not in meta_columns:
            print("[DB] Миграция: добавляем колонку delivery_sum_rub в kp_meta...")
            cur.execute(
                "ALTER TABLE kp_meta ADD COLUMN delivery_sum_rub REAL NOT NULL DEFAULT 0"
            )
            print("[DB] ✅ Колонка delivery_sum_rub добавлена в kp_meta")

        if "paid_at" not in meta_columns:
            print("[DB] Миграция: добавляем колонку paid_at в kp_meta...")
            cur.execute("ALTER TABLE kp_meta ADD COLUMN paid_at TEXT")
            print("[DB] ✅ Колонка paid_at добавлена в kp_meta")

        # Таблица kp_piles — позиции КП на сваи (отдельно от kp_plates)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_piles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                concrete_grade TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_piles ON kp_piles(kp_id)'
        )

        # Таблица kp_steps — позиции КП на лестничные ступени (без класса бетона)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_steps (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_steps ON kp_steps(kp_id)'
        )

        # Таблица kp_marches — позиции КП на лестничные марши (с классом бетона)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_marches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                concrete_grade TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_marches ON kp_marches(kp_id)'
        )

        # Таблица kp_bridge_piles — позиции КП на мостовые сваи (отдельно от kp_piles)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_bridge_piles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                concrete_grade TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_bridge_piles ON kp_bridge_piles(kp_id)'
        )

        # Таблица kp_composite_piles — позиции КП на составные сваи
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_composite_piles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                concrete_grade TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_composite_piles ON kp_composite_piles(kp_id)'
        )

        # Таблица kp_fbs — позиции КП на ФБС (отдельно от kp_piles / kp_bridge_piles)
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_fbs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                position_number INTEGER NOT NULL,
                mark TEXT NOT NULL,
                concrete_grade TEXT NOT NULL,
                qty INTEGER NOT NULL,
                unit_price REAL NOT NULL,
                discounted_price REAL NOT NULL,
                discount_percent REAL,
                line_id TEXT,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_id_fbs ON kp_fbs(kp_id)'
        )

        # История смены марки строки КП (D-history). Аддитивно для старых баз.
        cur.execute('''
            CREATE TABLE IF NOT EXISTS kp_mark_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                line_id TEXT NOT NULL,
                product_kind TEXT,
                mark_old TEXT,
                mark_new TEXT,
                unit_price_old REAL,
                unit_price_new REAL,
                changed_by TEXT,
                changed_at TEXT NOT NULL,
                source TEXT NOT NULL,
                FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
            )
        ''')
        cur.execute(
            'CREATE INDEX IF NOT EXISTS idx_kp_mark_history_kp ON kp_mark_history(kp_id)'
        )

        # MNA-301: line_id на всех kp_* line-таблицах (idempotent ALTER для legacy БД).
        # kp_plates уже мигрирована выше (try/except рядом с unit_price); остальные — здесь.
        _ensure_line_id_columns(cur)
        _ensure_concrete_spec_columns(cur)
        _ensure_line_discount_columns(cur)

        # === МИГРАЦИЯ: Добавляем nomenclature_id ===
        if 'nomenclature_id' not in columns:
            print("[DB] Миграция: добавляем колонку nomenclature_id в kp_plates...")
            cur.execute("ALTER TABLE kp_plates ADD COLUMN nomenclature_id TEXT")
            print("[DB] Колонка nomenclature_id добавлена в kp_plates")

        _migrate_completed_plates_for_sgp(cur)
        cur.execute(
            "CREATE INDEX IF NOT EXISTS idx_completed_plan_id ON completed_plates(plan_id)"
        )

        _init_shipment_logistics_schema(cur)

        _init_delivery_schedule_schema(cur)

        _init_day_capacity_override_schema(cur)

        _init_gsm_schema(cur)

        _init_promise_schema(cur)

        _init_counterparties_schema(cur)

        _init_supply_contract_schema(cur)
        _remember_kp31_order_ids(conn)

        conn.commit()
    finally:
        conn.close()


def _ensure_line_discount_columns(cur: sqlite3.Cursor) -> None:
    """Nullable ``discount_percent`` on every kp_* line table. NULL means the header.

    No DEFAULT and no UPDATE: existing rows stay empty and keep the header percent.
    """
    line_tables = (
        "kp_plates",
        "kp_piles",
        "kp_steps",
        "kp_marches",
        "kp_bridge_piles",
        "kp_composite_piles",
        "kp_fbs",
    )
    for table in line_tables:
        cur.execute(f"PRAGMA table_info({table})")
        columns = {row[1] for row in cur.fetchall()}
        if "discount_percent" in columns:
            continue
        print(f"[DB] Миграция: добавляем колонку discount_percent в {table}...")
        cur.execute(f"ALTER TABLE {table} ADD COLUMN discount_percent REAL")
        print(f"[DB] ✅ Колонка discount_percent добавлена в {table}")


def _ensure_line_id_columns(cur: sqlite3.Cursor) -> None:
    """MNA-301: add nullable ``line_id TEXT`` to every kp_* line table (idempotent).

    Fresh CREATE already includes the column; this covers legacy DBs where
    ``CREATE TABLE IF NOT EXISTS`` left the old shape unchanged.
    ``kp_meta.product_type`` remains unconstrained TEXT (accepts ``mixed``).
    """
    line_tables = (
        "kp_plates",
        "kp_piles",
        "kp_steps",
        "kp_marches",
        "kp_bridge_piles",
        "kp_composite_piles",
        "kp_fbs",
    )
    for table in line_tables:
        cur.execute(f"PRAGMA table_info({table})")
        columns = {row[1] for row in cur.fetchall()}
        if "line_id" in columns:
            continue
        print(f"[DB] Миграция: добавляем колонку line_id в {table}...")
        cur.execute(f"ALTER TABLE {table} ADD COLUMN line_id TEXT")
        print(f"[DB] ✅ Колонка line_id добавлена в {table}")


def _ensure_concrete_spec_columns(cur: sqlite3.Cursor) -> None:
    """Nullable F/W snapshot. kp_steps stays without these columns."""
    tables = (
        "kp_plates",
        "kp_piles",
        "kp_marches",
        "kp_bridge_piles",
        "kp_fbs",
    )
    columns_to_add = (
        "frost_resistance",
        "waterproofness",
        "concrete_aggregate",
        "concrete_spec_source",
    )
    for table in tables:
        cur.execute(f"PRAGMA table_info({table})")
        existing = {row[1] for row in cur.fetchall()}
        for column in columns_to_add:
            if column in existing:
                continue
            print(f"[DB] Миграция: добавляем колонку {column} в {table}...")
            cur.execute(f"ALTER TABLE {table} ADD COLUMN {column} TEXT")
            print(f"[DB] ✅ Колонка {column} добавлена в {table}")


def _init_counterparties_schema(cur: sqlite3.Cursor) -> None:
    """Справочник контрагентов 1С + снапшот-колонки KP_offers.

    Ключ синхронизации — ``code_1c`` (UNIQUE). Физическое удаление запрещено
    (D8): вместо него ``is_active``. Колонки КП nullable — старые записи
    без привязки продолжают читаться.
    """
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS counterparties (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code_1c TEXT NOT NULL UNIQUE,
            guid_1c TEXT UNIQUE,
            name TEXT NOT NULL,
            name_normalized TEXT NOT NULL,
            inn TEXT,
            kpp TEXT,
            is_client INTEGER NOT NULL DEFAULT 1,
            is_active INTEGER NOT NULL DEFAULT 1,
            source TEXT NOT NULL DEFAULT 'import',
            created_at TEXT NOT NULL DEFAULT (datetime('now')),
            updated_at TEXT NOT NULL DEFAULT (datetime('now'))
        )
        """
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_counterparties_name_norm "
        "ON counterparties(name_normalized)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_counterparties_inn ON counterparties(inn)"
    )

    for sql in (
        "ALTER TABLE KP_offers ADD COLUMN counterparty_id "
        "INTEGER REFERENCES counterparties(id)",
        "ALTER TABLE KP_offers ADD COLUMN customer_inn TEXT",
        "ALTER TABLE KP_offers ADD COLUMN customer_kpp TEXT",
    ):
        try:
            cur.execute(sql)
        except sqlite3.OperationalError:
            pass


# Дата и реквизиты бланка пустые, пока блок договора не сохранён (CDC-002).
# number, status, created_at и created_by_user_id остаются обязательными.
_SUPPLY_CONTRACT_NULLABLE_COLUMNS = frozenset(
    {
        "contract_date",
        "manager_name",
        "legal_form",
        "full_name",
        "short_name",
        "signatory_name",
        "signatory_verb",
        "authority_basis",
        "inn",
        "ogrn",
        "legal_address",
        "email",
        "bank_name",
        "account",
        "corr_account",
        "bik",
    }
)
_SUPPLY_CONTRACT_REBUILD_IF_NOTNULL = ("contract_date", "legal_form")
_SUPPLY_CONTRACT_ONE_ACTIVE_INDEX = """
    CREATE UNIQUE INDEX IF NOT EXISTS idx_supply_contract_one_active
    ON supply_contract(counterparty_id)
    WHERE status != 'отмена не будем работать' AND counterparty_id IS NOT NULL
"""


def _init_supply_contract_schema(cur: sqlite3.Cursor) -> None:
    """Договор поставки на контрагента. КП хранит только место под ответ 1С.

    Один действующий договор на ``counterparty_id``: частичный уникальный
    индекс не включает «отмена не будем работать» и строки без связи.
    Дата и реквизиты бланка могут быть пустыми, пока блок договора не сохранён.
    """
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS supply_contract (
            id INTEGER PRIMARY KEY,
            counterparty_id INTEGER NULL REFERENCES counterparties(id),
            imported_name TEXT,
            number TEXT NOT NULL UNIQUE,
            contract_date TEXT,
            manager_name TEXT,
            status TEXT NOT NULL DEFAULT 'нет',
            scan_note TEXT,
            scan_path TEXT,
            legal_form TEXT,
            full_name TEXT,
            short_name TEXT,
            signatory_position TEXT,
            signatory_name TEXT,
            signatory_verb TEXT,
            authority_basis TEXT,
            poa_number TEXT,
            poa_date TEXT,
            inn TEXT,
            kpp TEXT,
            ogrn TEXT,
            legal_address TEXT,
            postal_address TEXT,
            phone TEXT,
            email TEXT,
            bank_name TEXT,
            account TEXT,
            corr_account TEXT,
            bik TEXT,
            edo_operator TEXT,
            edo_id TEXT,
            okved TEXT,
            created_at TEXT NOT NULL,
            created_by_user_id INTEGER NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS supply_contract_event (
            id INTEGER PRIMARY KEY,
            contract_id INTEGER NOT NULL REFERENCES supply_contract(id),
            field TEXT NOT NULL,
            old_value TEXT,
            new_value TEXT,
            user_id INTEGER NOT NULL,
            created_at TEXT NOT NULL
        )
        """
    )
    _migrate_supply_contract_nullable_requisites(cur)
    cur.execute(_SUPPLY_CONTRACT_ONE_ACTIVE_INDEX)
    for sql in (
        "ALTER TABLE KP_offers ADD COLUMN order_number_1c TEXT",
        "ALTER TABLE KP_offers ADD COLUMN order_status_1c TEXT",
        "ALTER TABLE KP_offers ADD COLUMN uid_order_1c TEXT",
        "ALTER TABLE KP_offers ADD COLUMN uid_kp_1c TEXT",
        "ALTER TABLE KP_offers ADD COLUMN invoice_snapshot_hash TEXT",
        "ALTER TABLE KP_offers ADD COLUMN invoice_sent_counterparty_id INTEGER",
        "ALTER TABLE KP_offers ADD COLUMN invoice_warehouse TEXT",
        "ALTER TABLE KP_offers ADD COLUMN specification_json TEXT",
        "ALTER TABLE supply_contract ADD COLUMN okved TEXT",
    ):
        try:
            cur.execute(sql)
        except sqlite3.OperationalError:
            pass


def _sql_ident(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def _supply_contract_columns(cur: sqlite3.Cursor) -> list[tuple]:
    cur.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'supply_contract'"
    )
    if cur.fetchone() is None:
        return []
    cur.execute("PRAGMA table_info(supply_contract)")
    return list(cur.fetchall())


def _supply_contract_needs_nullable_rebuild(columns: list[tuple]) -> bool:
    by_name = {str(row[1]): row for row in columns}
    return any(
        int(by_name[name][3] or 0) == 1
        for name in _SUPPLY_CONTRACT_REBUILD_IF_NOTNULL
        if name in by_name
    )


def _supply_contract_foreign_keys(cur: sqlite3.Cursor) -> dict[str, str]:
    cur.execute("PRAGMA foreign_key_list(supply_contract)")
    clauses: dict[str, str] = {}
    for row in cur.fetchall():
        from_col = str(row[3])
        clause = (
            f"REFERENCES {_sql_ident(str(row[2]))}({_sql_ident(str(row[4]))})"
        )
        on_update = str(row[5] or "")
        on_delete = str(row[6] or "")
        if on_update.upper() not in {"", "NO ACTION"}:
            clause += f" ON UPDATE {on_update}"
        if on_delete.upper() not in {"", "NO ACTION"}:
            clause += f" ON DELETE {on_delete}"
        clauses[from_col] = clause
    return clauses


def _rebuilt_supply_contract_column(row: tuple, foreign_keys: dict[str, str]) -> str:
    name = str(row[1])
    col_type = str(row[2] or "").strip()
    notnull = int(row[3] or 0) == 1
    default = row[4]
    parts = [_sql_ident(name)]
    if col_type:
        parts.append(col_type)
    if int(row[5] or 0) == 1:
        parts.append("PRIMARY KEY")
    elif notnull and name not in _SUPPLY_CONTRACT_NULLABLE_COLUMNS:
        parts.append("NOT NULL")
    if name == "number":
        parts.append("UNIQUE")
    if default is not None:
        parts.append(f"DEFAULT {default}")
    reference = foreign_keys.get(name)
    if reference:
        parts.append(reference)
    return " ".join(parts)


def _rebuild_supply_contract_nullable(
    cur: sqlite3.Cursor,
    columns: list[tuple],
    foreign_keys: dict[str, str],
) -> None:
    body = ",\n".join(
        _rebuilt_supply_contract_column(row, foreign_keys) for row in columns
    )
    cur.execute("DROP TABLE IF EXISTS supply_contract_nullable")
    cur.execute(f"CREATE TABLE supply_contract_nullable (\n{body}\n)")
    names = ", ".join(_sql_ident(str(row[1])) for row in columns)
    cur.execute(
        f"INSERT INTO supply_contract_nullable ({names}) "
        f"SELECT {names} FROM supply_contract"
    )
    cur.execute("DROP TABLE supply_contract")
    cur.execute("ALTER TABLE supply_contract_nullable RENAME TO supply_contract")
    cur.execute(_SUPPLY_CONTRACT_ONE_ACTIVE_INDEX)


def _migrate_supply_contract_nullable_requisites(cur: sqlite3.Cursor) -> None:
    """Снимает NOT NULL с даты и реквизитов, если таблица ещё старая.

    SQLite не ослабляет NOT NULL через ALTER COLUMN. Пока ``contract_date``
    или ``legal_form`` обязательны, таблица пересоздаётся: те же колонки,
    копия по именам, прежний частичный уникальный индекс.
    """
    columns = _supply_contract_columns(cur)
    if not _supply_contract_needs_nullable_rebuild(columns):
        return
    foreign_keys = _supply_contract_foreign_keys(cur)
    print("[DB] Миграция: пересоздаём supply_contract (пустые реквизиты и дата)...")
    # PRAGMA foreign_keys внутри открытой транзакции молча не действует.
    cur.connection.commit()
    cur.execute("PRAGMA foreign_keys = OFF")
    try:
        _rebuild_supply_contract_nullable(cur, columns, foreign_keys)
        cur.connection.commit()
    except Exception:
        cur.connection.rollback()
        raise
    finally:
        cur.execute("PRAGMA foreign_keys = ON")
    print("[DB] ✅ supply_contract: реквизиты и дата допускают пустое значение")


def _init_gsm_schema(cur: sqlite3.Cursor) -> None:
    """GSM module tables (fuel cards, transactions, waybills).

    FK order: ``gsm_driver`` before ``gsm_vehicle`` (``primary_driver_id``).
    Physical DELETE of cards is forbidden — archive via ``archived_at``.
    Drivers/vehicles are deactivated via ``is_active`` (not ``archived_at``).
    """
    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_driver (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            license_number TEXT NOT NULL,
            license_issued_at TEXT,
            personnel_number TEXT,
            snils TEXT,
            is_active INTEGER NOT NULL DEFAULT 1
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_vehicle (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            plate_number TEXT NOT NULL,
            tank_volume_liters REAL NOT NULL,
            norm_summer REAL NOT NULL,
            norm_winter REAL NOT NULL,
            primary_driver_id INTEGER REFERENCES gsm_driver(id),
            is_active INTEGER NOT NULL DEFAULT 1
        )
    ''')

    # vehicle_id NULL: unmatched cards from transaction import (link later).
    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_fuel_card (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            card_number TEXT NOT NULL UNIQUE,
            vehicle_id INTEGER REFERENCES gsm_vehicle(id),
            assigned_at TEXT NOT NULL,
            archived_at TEXT
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_station (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            address TEXT NOT NULL UNIQUE,
            brand TEXT,
            lat REAL,
            lon REAL,
            geocode_source TEXT
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_import_batch (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT NOT NULL,
            period_from TEXT,
            period_to TEXT,
            rows_total INTEGER,
            sum_liters REAL,
            sum_amount REAL,
            uploaded_by TEXT,
            uploaded_at TEXT NOT NULL
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_transaction (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            card_id INTEGER NOT NULL REFERENCES gsm_fuel_card(id),
            ts TEXT NOT NULL,
            service_type TEXT NOT NULL,
            fuel_grade TEXT,
            qty_liters REAL,
            amount REAL NOT NULL,
            station_id INTEGER REFERENCES gsm_station(id),
            raw_address TEXT NOT NULL,
            batch_id INTEGER NOT NULL REFERENCES gsm_import_batch(id)
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_route (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vehicle_id INTEGER NOT NULL REFERENCES gsm_vehicle(id),
            addr_a TEXT NOT NULL,
            addr_b TEXT NOT NULL,
            km INTEGER NOT NULL,
            frequency INTEGER NOT NULL DEFAULT 1,
            typical_station_ids TEXT
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_waybill (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vehicle_id INTEGER NOT NULL REFERENCES gsm_vehicle(id),
            date TEXT NOT NULL,
            driver_id INTEGER NOT NULL REFERENCES gsm_driver(id),
            status TEXT NOT NULL DEFAULT 'draft',
            source TEXT NOT NULL DEFAULT 'auto',
            odometer_start INTEGER,
            odometer_end INTEGER,
            fuel_start REAL,
            fuel_issued REAL,
            fuel_end REAL,
            route_json TEXT NOT NULL,
            warnings_json TEXT,
            accepted_by TEXT,
            accepted_at TEXT,
            UNIQUE(vehicle_id, date)
        )
    ''')

    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_setting (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        )
    ''')

    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_gsm_transaction_card_ts '
        'ON gsm_transaction(card_id, ts)'
    )
    # Spec D14: UNIQUE(card_id, ts, qty_liters, amount). SQLite treats NULLs as
    # distinct in UNIQUE, so washes (qty_liters NULL) need COALESCE in the index.
    cur.execute(
        'CREATE UNIQUE INDEX IF NOT EXISTS idx_gsm_transaction_dedup '
        'ON gsm_transaction(card_id, ts, COALESCE(qty_liters, 0), amount)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_gsm_waybill_vehicle_date '
        'ON gsm_waybill(vehicle_id, date)'
    )
    cur.execute("PRAGMA table_info(gsm_waybill)")
    waybill_columns = {row[1] for row in cur.fetchall()}
    if "accepted_by" not in waybill_columns:
        cur.execute("ALTER TABLE gsm_waybill ADD COLUMN accepted_by TEXT")
    if "accepted_at" not in waybill_columns:
        cur.execute("ALTER TABLE gsm_waybill ADD COLUMN accepted_at TEXT")

    # Timesheet history is append-only; days of a period are replaced on reimport.
    # No UNIQUE(driver_id, date): the 30.06 anchor still has one person on two cars.
    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_timesheet_batch (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT NOT NULL,
            period_from TEXT NOT NULL,
            period_to TEXT NOT NULL,
            rows_total INTEGER,
            matched INTEGER,
            uploaded_by TEXT,
            uploaded_at TEXT NOT NULL
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS gsm_timesheet_day (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            batch_id INTEGER NOT NULL REFERENCES gsm_timesheet_batch(id),
            driver_id INTEGER NOT NULL REFERENCES gsm_driver(id),
            date TEXT NOT NULL,
            code TEXT NOT NULL
        )
    ''')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_gsm_timesheet_day_driver_date '
        'ON gsm_timesheet_day(driver_id, date)'
    )


def _init_day_capacity_override_schema(cur: sqlite3.Cursor) -> None:
    """Per-day production capacity overrides (tracks/day).

    Fallback when no row exists: ``TRACKS_PER_DAY_DEFAULT`` from
    ``core.production_capacity`` (read by ``DayCapacityRepository``).
    """
    cur.execute('''
        CREATE TABLE IF NOT EXISTS day_capacity_override (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL UNIQUE,
            max_tracks INTEGER NOT NULL CHECK (max_tracks >= 0),
            updated_at TEXT NOT NULL,
            updated_by TEXT
        )
    ''')


def _ensure_promise_exact_date_columns(cur: sqlite3.Cursor) -> None:
    """ADD COLUMN only. Existing rows keep their status and week_start."""
    cur.execute("PRAGMA table_info(kp_promise)")
    promise_cols = {row[1] for row in cur.fetchall()}
    if "risk_state" not in promise_cols:
        cur.execute("ALTER TABLE kp_promise ADD COLUMN risk_state TEXT")
    if "needs_review" not in promise_cols:
        cur.execute(
            "ALTER TABLE kp_promise ADD COLUMN needs_review INTEGER NOT NULL DEFAULT 0"
        )
    cur.execute("PRAGMA table_info(kp_promise_alloc)")
    alloc_cols = {row[1] for row in cur.fetchall()}
    if "due_date" not in alloc_cols:
        cur.execute("ALTER TABLE kp_promise_alloc ADD COLUMN due_date TEXT")


def _init_promise_schema(cur: sqlite3.Cursor) -> None:
    """Promise journal, in-web notifications, and KP settings (knob + buffer).

    ``kp_setting`` follows ``gsm_setting`` (key/value) plus audit columns
    from ``day_capacity_override``. Defaults are inserted once (OR IGNORE).
    ``notifications.user_id`` is a soft reference (no FK across DBs).
    """
    cur.execute('''
        CREATE TABLE IF NOT EXISTS kp_promise (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kp_id INTEGER NOT NULL,
            tracks_total INTEGER NOT NULL,
            promised_date TEXT NOT NULL,
            kind TEXT NOT NULL CHECK (kind IN ('hold', 'promise')),
            status TEXT NOT NULL CHECK (
                status IN ('active', 'consumed', 'released', 'expired')
            ),
            created_by TEXT,
            created_at TEXT NOT NULL,
            expires_at TEXT,
            risk_state TEXT,
            needs_review INTEGER NOT NULL DEFAULT 0,
            FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
        )
    ''')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_kp_promise_kp_id ON kp_promise(kp_id)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_kp_promise_status ON kp_promise(status)'
    )

    cur.execute('''
        CREATE TABLE IF NOT EXISTS kp_promise_alloc (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            promise_id INTEGER NOT NULL,
            week_start TEXT NOT NULL,
            tracks INTEGER NOT NULL,
            status TEXT NOT NULL CHECK (
                status IN ('active', 'consumed', 'overdue')
            ),
            due_date TEXT,
            FOREIGN KEY (promise_id) REFERENCES kp_promise(id) ON DELETE CASCADE
        )
    ''')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_kp_promise_alloc_promise '
        'ON kp_promise_alloc(promise_id)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_kp_promise_alloc_week '
        'ON kp_promise_alloc(week_start, status)'
    )
    _ensure_promise_exact_date_columns(cur)

    cur.execute('''
        CREATE TABLE IF NOT EXISTS kp_promise_exclusion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kp_id INTEGER NOT NULL,
            plan_id TEXT NOT NULL,
            week_start TEXT NOT NULL,
            reason TEXT NOT NULL,
            excluded_by TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
        )
    ''')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_kp_promise_exclusion_kp '
        'ON kp_promise_exclusion(kp_id)'
    )

    cur.execute('''
        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            kind TEXT NOT NULL,
            payload_json TEXT,
            read_at TEXT,
            created_at TEXT NOT NULL
        )
    ''')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_notifications_user '
        'ON notifications(user_id, read_at)'
    )

    cur.execute('''
        CREATE TABLE IF NOT EXISTS kp_setting (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL,
            updated_by TEXT,
            updated_at TEXT
        )
    ''')
    cur.execute(
        """
        INSERT OR IGNORE INTO kp_setting (key, value, updated_by, updated_at)
        VALUES ('promise_tracks_per_day', '3', 'system', datetime('now'))
        """
    )
    cur.execute(
        """
        INSERT OR IGNORE INTO kp_setting (key, value, updated_by, updated_at)
        VALUES ('promise_buffer', '1.0', 'system', datetime('now'))
        """
    )
    cur.execute(
        """
        INSERT OR IGNORE INTO kp_setting (key, value, updated_by, updated_at)
        VALUES ('promise_far_weeks', '4', 'system', datetime('now'))
        """
    )


def _init_delivery_schedule_schema(cur: sqlite3.Cursor) -> None:
    """Таблицы «Графика поставки»: партии с датами внутри одного заказа (КП).

    Один график на КП (``UNIQUE kp_id``): пересогласование = правка того же
    графика, истории версий нет. Удаление КП удаляет график каскадно.
    """
    # Таблица 10: delivery_schedule — график поставки, шапка (один на КП)
    # invoice_number — № счёта; NULL пока не выставлен
    # contract_number — № договора (шапка документа)
    # status — draft | active | completed
    cur.execute('''
        CREATE TABLE IF NOT EXISTS delivery_schedule (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kp_id INTEGER NOT NULL UNIQUE,
            invoice_number TEXT,
            contract_number TEXT,
            status TEXT NOT NULL DEFAULT 'draft',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE CASCADE
        )
    ''')

    # Таблица 11: delivery_batch — партия внутри графика
    # name — свободный текст («1 этаж, 2 подъезд»)
    # deliver_from / deliver_to — «поставка с/по» (ISO date)
    # produce_by — «произвести до» (ISO date, задаёт менеджер вручную)
    cur.execute('''
        CREATE TABLE IF NOT EXISTS delivery_batch (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            schedule_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            deliver_from TEXT NOT NULL,
            deliver_to TEXT NOT NULL,
            produce_by TEXT NOT NULL,
            sort_order INTEGER NOT NULL DEFAULT 0,
            FOREIGN KEY (schedule_id) REFERENCES delivery_schedule(id) ON DELETE CASCADE
        )
    ''')

    # Таблица 12: delivery_batch_item — позиция партии (плита КП + количество)
    # Инвариант Σ qty ≤ kp_plates.qty проверяется в сервисе, не в БД
    cur.execute('''
        CREATE TABLE IF NOT EXISTS delivery_batch_item (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            batch_id INTEGER NOT NULL,
            plate_id INTEGER NOT NULL,
            qty INTEGER NOT NULL CHECK (qty >= 1),
            FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE,
            FOREIGN KEY (plate_id) REFERENCES kp_plates(id) ON DELETE CASCADE
        )
    ''')

    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_delivery_batch_schedule '
        'ON delivery_batch(schedule_id)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_delivery_batch_item_batch '
        'ON delivery_batch_item(batch_id)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_delivery_batch_item_plate '
        'ON delivery_batch_item(plate_id)'
    )


def _init_shipment_logistics_schema(cur: sqlite3.Cursor) -> None:
    """Таблицы раздела «Логистика» (SHIP-000): рейсы, состав, справочники.

    ``shipment_orders.kp_id`` — NULLABLE + ON DELETE SET NULL: рейс переживает
    удаление КП (план P-H). ``shipment_items.completed_plate_id``/``kp_id`` —
    snapshot-ссылки: списанные плиты остаются в completed_plates с qty=0,
    поэтому done-рейс всегда можно показать.
    """
    cur.execute('''
        CREATE TABLE IF NOT EXISTS shipments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shipment_date TEXT NOT NULL,
            delivery_type TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'in_work',
            attention INTEGER NOT NULL DEFAULT 0,
            attention_comment TEXT,
            carrier_id INTEGER REFERENCES carriers(id),
            driver_name TEXT,
            vehicle_text TEXT,
            vehicle_class TEXT,
            proxy_no TEXT,
            upd_no TEXT,
            freight_request_no TEXT,
            planned_cost REAL,
            time_slot TEXT,
            propose_snapshot TEXT,
            completed_at TEXT,
            actor TEXT,
            created_at TEXT NOT NULL DEFAULT (datetime('now'))
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS shipment_orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shipment_id INTEGER NOT NULL REFERENCES shipments(id) ON DELETE CASCADE,
            kp_id INTEGER REFERENCES KP_offers(kp_id) ON DELETE SET NULL,
            ya_order_no TEXT,
            UNIQUE (shipment_id, kp_id)
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS shipment_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shipment_id INTEGER NOT NULL REFERENCES shipments(id) ON DELETE CASCADE,
            item_type TEXT NOT NULL,
            completed_plate_id INTEGER REFERENCES completed_plates(id),
            kp_id INTEGER,
            mark TEXT,
            qty INTEGER NOT NULL,
            unit_weight_kg REAL,
            weight_kg REAL,
            sort_order INTEGER NOT NULL DEFAULT 0,
            note TEXT
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS carriers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            name_normalized TEXT NOT NULL,
            source_sheet TEXT,
            note TEXT,
            active INTEGER NOT NULL DEFAULT 1,
            merged_into_id INTEGER REFERENCES carriers(id),
            created_at TEXT NOT NULL DEFAULT (datetime('now'))
        )
    ''')
    cur.execute('''
        CREATE TABLE IF NOT EXISTS pile_catalog (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mark TEXT NOT NULL UNIQUE,
            length_m REAL,
            section_mm INTEGER,
            volume_m3 REAL,
            weight_kg REAL NOT NULL,
            pcs_per_20t INTEGER
        )
    ''')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_shipments_date ON shipments(shipment_date)')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_shipments_status ON shipments(status)')
    cur.execute('CREATE INDEX IF NOT EXISTS idx_shipments_carrier ON shipments(carrier_id)')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_shipment_orders_shipment ON shipment_orders(shipment_id)'
    )
    cur.execute('CREATE INDEX IF NOT EXISTS idx_shipment_orders_kp ON shipment_orders(kp_id)')
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_shipment_items_shipment ON shipment_items(shipment_id)'
    )
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_shipment_items_cp ON shipment_items(completed_plate_id)'
    )
    cur.execute('CREATE INDEX IF NOT EXISTS idx_carriers_active ON carriers(active)')
    # Один активный перевозчик на нормализованное имя; слитые дубли слот освобождают.
    cur.execute(
        '''
        CREATE UNIQUE INDEX IF NOT EXISTS idx_carriers_name_normalized_active
        ON carriers(name_normalized) WHERE merged_into_id IS NULL
        '''
    )

    cur.execute("PRAGMA table_info(plate_status_log)")
    log_columns = {row[1] for row in cur.fetchall()}
    if "shipment_id" not in log_columns:
        print("[DB] Миграция: добавляем колонку shipment_id в plate_status_log...")
        cur.execute("ALTER TABLE plate_status_log ADD COLUMN shipment_id INTEGER")
        print("[DB] ✅ Колонка shipment_id добавлена в plate_status_log")
    cur.execute(
        'CREATE INDEX IF NOT EXISTS idx_status_log_shipment ON plate_status_log(shipment_id)'
    )


def _migrate_completed_plates_for_sgp(cur: sqlite3.Cursor) -> None:
    """Make ``completed_plates.kp_id`` nullable + add ``plan_id`` (SGP-000).

    SQLite cannot ALTER column nullability / FK action, so when ``kp_id`` is
    still NOT NULL we rebuild the table (copy → drop → rename).
    """
    cur.execute("PRAGMA table_info(completed_plates)")
    cp_rows = cur.fetchall()
    if not cp_rows:
        return

    cp_by_name = {row[1]: row for row in cp_rows}
    kp_notnull = int(cp_by_name.get("kp_id", (None, None, None, 1))[3] or 0)
    has_plan_id = "plan_id" in cp_by_name
    has_nomenclature = "nomenclature_id" in cp_by_name

    if not has_nomenclature:
        print("[DB] Миграция: добавляем колонку nomenclature_id в completed_plates...")
        cur.execute("ALTER TABLE completed_plates ADD COLUMN nomenclature_id TEXT")
        print("[DB] Колонка nomenclature_id добавлена в completed_plates")
        has_nomenclature = True

    if kp_notnull == 0 and has_plan_id:
        return

    if kp_notnull == 0 and not has_plan_id:
        print("[DB] Миграция: добавляем колонку plan_id в completed_plates...")
        cur.execute("ALTER TABLE completed_plates ADD COLUMN plan_id TEXT")
        print("[DB] ✅ Колонка plan_id добавлена в completed_plates")
        return

    print("[DB] Миграция СГП: пересоздаём completed_plates (kp_id NULLABLE, plan_id)...")
    cur.execute("PRAGMA foreign_keys = OFF")
    cur.execute(
        """
        CREATE TABLE completed_plates_sgp (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kp_id INTEGER,
            plate_name TEXT NOT NULL,
            length_m REAL,
            width_m REAL,
            load_class INTEGER,
            qty INTEGER NOT NULL,
            completed_date TEXT NOT NULL,
            production_day INTEGER,
            nomenclature_id TEXT,
            plan_id TEXT,
            FOREIGN KEY (kp_id) REFERENCES KP_offers(kp_id) ON DELETE SET NULL
        )
        """
    )
    nomenclature_expr = "nomenclature_id" if has_nomenclature else "NULL"
    plan_expr = "plan_id" if has_plan_id else "NULL"
    cur.execute(
        f"""
        INSERT INTO completed_plates_sgp (
            id, kp_id, plate_name, length_m, width_m, load_class,
            qty, completed_date, production_day, nomenclature_id, plan_id
        )
        SELECT
            id, kp_id, plate_name, length_m, width_m, load_class,
            qty, completed_date, production_day, {nomenclature_expr}, {plan_expr}
        FROM completed_plates
        """
    )
    cur.execute("DROP TABLE completed_plates")
    cur.execute("ALTER TABLE completed_plates_sgp RENAME TO completed_plates")
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_completed_kp_id ON completed_plates(kp_id)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_completed_date ON completed_plates(completed_date)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_completed_plan_id ON completed_plates(plan_id)"
    )
    cur.execute("PRAGMA foreign_keys = ON")
    print("[DB] ✅ completed_plates мигрирована под СГП")

class KpOrderIdConflictError(ValueError):
    """Уже записанный номер или УИД отличается от нового. Строка не меняется."""


_ORDER_ID_COLUMNS = ("order_number_1c", "uid_order_1c", "uid_kp_1c")
_KP31_ORDER_IDS = (
    "469",
    "9cfb5882-bd7e-11f1-9e1d-d8bbc1d1be1f",
    "9cfb5881-bd7e-11f1-9e1d-d8bbc1d1be1f",
)


def _clean_order_id(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def record_kp_order_ids(
    conn: sqlite3.Connection,
    kp_id: int,
    *,
    order_number: str,
    uid_order: str,
    uid_kp: str,
) -> None:
    """Заполняет пустые идентификаторы заказа.

    Совпадение с уже лежащими значениями ничего не меняет. Отличие хотя бы
    в одном непустом поле — отказ, строка остаётся как была. Нет строки КП —
    запись не создаётся.
    """
    row = conn.execute(
        f"SELECT {', '.join(_ORDER_ID_COLUMNS)} FROM KP_offers WHERE kp_id = ?",
        (int(kp_id),),
    ).fetchone()
    if row is None:
        return
    incoming = (
        _clean_order_id(order_number),
        _clean_order_id(uid_order),
        _clean_order_id(uid_kp),
    )
    stored = tuple(_clean_order_id(value) for value in row)
    if any(old and old != new for old, new in zip(stored, incoming)):
        raise KpOrderIdConflictError(
            "Идентификаторы заказа из 1С уже записаны и отличаются"
        )
    updates = {
        column: new
        for column, old, new in zip(_ORDER_ID_COLUMNS, stored, incoming)
        if not old and new
    }
    if not updates:
        return
    assignments = ", ".join(f"{column} = ?" for column in updates)
    conn.execute(
        f"UPDATE KP_offers SET {assignments} WHERE kp_id = ?",
        (*updates.values(), int(kp_id)),
    )


def _remember_kp31_order_ids(conn: sqlite3.Connection) -> None:
    """КП 31: пустые колонки получают номер и УИД из уже принятого ответа.

    Отказ на уже заполненной строке не останавливает инициализацию схемы.
    """
    number, uid_order, uid_kp = _KP31_ORDER_IDS
    try:
        record_kp_order_ids(
            conn,
            31,
            order_number=number,
            uid_order=uid_order,
            uid_kp=uid_kp,
        )
    except KpOrderIdConflictError:
        print("[DB] КП 31: идентификаторы заказа уже записаны и отличаются, строка не изменена")


def ensure_schema(db_path: str = DEFAULT_DB) -> None:
    """Idempotent schema initialization (once per absolute db path per process)."""
    abs_path = os.path.abspath(db_path)
    if abs_path in _schema_ready:
        return
    with _schema_lock:
        if abs_path in _schema_ready:
            return
        _init_schema_impl(db_path)
        _schema_ready.add(abs_path)


def init_schema(db_path: str = DEFAULT_DB) -> None:
    """Backward-compatible alias for :func:`ensure_schema`."""
    ensure_schema(db_path)
