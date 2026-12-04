import os
from pathlib import Path

import psycopg
from dotenv import load_dotenv


# Load environment variables
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env", override=True)


def get_connection():
    database_url = os.getenv("DATABASE_URL")

    if not database_url:
        raise ValueError(
            "DATABASE_URL is missing. Check your .env file."
        )

    return psycopg.connect(database_url)


# ==========================================
# CREATE DATABASE TABLES
# ==========================================

def create_tables():

    with get_connection() as conn:
        with conn.cursor() as cur:

            # PRODUCT STOCK TABLE - EXISTING
            cur.execute("""
                CREATE TABLE IF NOT EXISTS stock_entries (
                    id SERIAL PRIMARY KEY,
                    entry_date DATE NOT NULL,
                    product_name VARCHAR(255) NOT NULL,
                    gsm VARCHAR(50),
                    size VARCHAR(100),
                    color VARCHAR(100),
                    uom VARCHAR(50),

                    master_inward NUMERIC DEFAULT 0,
                    master_used NUMERIC DEFAULT 0,
                    master_stock NUMERIC DEFAULT 0,

                    printed_inward NUMERIC DEFAULT 0,
                    printed_used NUMERIC DEFAULT 0,
                    printed_stock NUMERIC DEFAULT 0,

                    finished_inward NUMERIC DEFAULT 0,
                    finished_sale NUMERIC DEFAULT 0,
                    finished_stock NUMERIC DEFAULT 0,

                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)

            # RAW MATERIAL STOCK TABLE - EXISTING
            cur.execute("""
                CREATE TABLE IF NOT EXISTS raw_material_stock (
                    id SERIAL PRIMARY KEY,
                    entry_date DATE NOT NULL,
                    system_head VARCHAR(255),
                    grade VARCHAR(255),
                    manufacturer_supplier VARCHAR(255),
                    used_at VARCHAR(255),
                    uom VARCHAR(100),

                    inward NUMERIC DEFAULT 0,
                    in_j NUMERIC DEFAULT 0,
                    tape_1 NUMERIC DEFAULT 0,
                    tape_2 NUMERIC DEFAULT 0,
                    coating NUMERIC DEFAULT 0,
                    out_quantity NUMERIC DEFAULT 0,
                    stock NUMERIC DEFAULT 0,

                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)

            # SCRIM STOCK TABLE - NEW
            cur.execute("""
                CREATE TABLE IF NOT EXISTS scrim_stock (
                    id SERIAL PRIMARY KEY,
                    entry_date DATE NOT NULL,
                    brand VARCHAR(255),
                    scrim_code VARCHAR(255),
                    gsm VARCHAR(50),
                    size VARCHAR(100),
                    color VARCHAR(100),
                    supplier VARCHAR(255),
                    uom VARCHAR(100),

                    in_a NUMERIC DEFAULT 0,
                    in_c NUMERIC DEFAULT 0,
                    in_3 NUMERIC DEFAULT 0,
                    used NUMERIC DEFAULT 0,
                    sale NUMERIC DEFAULT 0,
                    stock NUMERIC DEFAULT 0,

                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)

        conn.commit()


# ==========================================
# SAVE PRODUCT STOCK ENTRY - EXISTING
# ==========================================

def save_stock_entry(data):

    with get_connection() as conn:
        with conn.cursor() as cur:

            cur.execute("""
                SELECT
                    master_stock,
                    printed_stock,
                    finished_stock
                FROM stock_entries
                WHERE product_name = %s
                  AND gsm IS NOT DISTINCT FROM %s
                  AND size IS NOT DISTINCT FROM %s
                  AND color IS NOT DISTINCT FROM %s
                  AND uom IS NOT DISTINCT FROM %s
                  AND entry_date <= %s
                ORDER BY entry_date DESC, id DESC
                LIMIT 1
            """, (
                data["product_name"],
                data["gsm"] or None,
                data["size"] or None,
                data["color"] or None,
                data["uom"] or None,
                data["entry_date"]
            ))

            previous = cur.fetchone()

            if previous:
                master_open = float(previous[0] or 0)
                printed_open = float(previous[1] or 0)
                finished_open = float(previous[2] or 0)
            else:
                master_open = 0
                printed_open = 0
                finished_open = 0

            master_inward = float(data["master_inward"] or 0)
            master_used = float(data["master_used"] or 0)

            printed_inward = float(data["printed_inward"] or 0)
            printed_used = float(data["printed_used"] or 0)

            finished_inward = float(data["finished_inward"] or 0)
            finished_sale = float(data["finished_sale"] or 0)

            master_stock = master_open + master_inward - master_used
            printed_stock = printed_open + printed_inward - printed_used
            finished_stock = finished_open + finished_inward - finished_sale

            cur.execute("""
                INSERT INTO stock_entries (
                    entry_date,
                    product_name,
                    gsm,
                    size,
                    color,
                    uom,
                    master_inward,
                    master_used,
                    master_stock,
                    printed_inward,
                    printed_used,
                    printed_stock,
                    finished_inward,
                    finished_sale,
                    finished_stock
                )
                VALUES (
                    %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s
                )
            """, (
                data["entry_date"],
                data["product_name"],
                data["gsm"] or None,
                data["size"] or None,
                data["color"] or None,
                data["uom"] or None,
                master_inward,
                master_used,
                master_stock,
                printed_inward,
                printed_used,
                printed_stock,
                finished_inward,
                finished_sale,
                finished_stock
            ))

        conn.commit()


# ==========================================
# SAVE RAW MATERIAL STOCK ENTRY - EXISTING
# ==========================================

def save_raw_material_entry(data):

    inward = float(data.get("inward") or 0)
    in_j = float(data.get("in_j") or 0)
    tape_1 = float(data.get("tape_1") or 0)
    tape_2 = float(data.get("tape_2") or 0)
    coating = float(data.get("coating") or 0)
    out_quantity = float(data.get("out_quantity") or 0)

    with get_connection() as conn:
        with conn.cursor() as cur:

            cur.execute("""
                SELECT stock
                FROM raw_material_stock
                WHERE system_head = %s
                  AND grade IS NOT DISTINCT FROM %s
                  AND manufacturer_supplier IS NOT DISTINCT FROM %s
                  AND used_at IS NOT DISTINCT FROM %s
                  AND uom IS NOT DISTINCT FROM %s
                  AND entry_date <= %s
                ORDER BY entry_date DESC, id DESC
                LIMIT 1
            """, (
                data["system_head"],
                data.get("grade") or None,
                data.get("manufacturer_supplier") or None,
                data.get("used_at") or None,
                data.get("uom") or None,
                data["entry_date"]
            ))

            previous = cur.fetchone()

            previous_stock = (
                float(previous[0] or 0) if previous else 0
            )

            stock = (
                previous_stock
                + inward
                + in_j
                - tape_1
                - tape_2
                - coating
                - out_quantity
            )

            cur.execute("""
                INSERT INTO raw_material_stock (
                    entry_date,
                    system_head,
                    grade,
                    manufacturer_supplier,
                    used_at,
                    uom,
                    inward,
                    in_j,
                    tape_1,
                    tape_2,
                    coating,
                    out_quantity,
                    stock
                )
                VALUES (
                    %s, %s, %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s, %s
                )
            """, (
                data["entry_date"],
                data["system_head"],
                data.get("grade") or None,
                data.get("manufacturer_supplier") or None,
                data.get("used_at") or None,
                data.get("uom") or None,
                inward,
                in_j,
                tape_1,
                tape_2,
                coating,
                out_quantity,
                stock
            ))

        conn.commit()


# ==========================================
# SAVE SCRIM STOCK ENTRY - NEW
# ==========================================

def save_scrim_stock_entry(data):

    in_a = float(data.get("in_a") or 0)
    in_c = float(data.get("in_c") or 0)
    in_3 = float(data.get("in_3") or 0)
    used = float(data.get("used") or 0)
    sale = float(data.get("sale") or 0)
    stock = float(data.get("stock") or 0)

    with get_connection() as conn:
        with conn.cursor() as cur:

            cur.execute("""
                INSERT INTO scrim_stock (
                    entry_date,
                    brand,
                    scrim_code,
                    gsm,
                    size,
                    color,
                    supplier,
                    uom,
                    in_a,
                    in_c,
                    in_3,
                    used,
                    sale,
                    stock
                )
                VALUES (
                    %s, %s, %s, %s, %s, %s, %s,
                    %s, %s, %s, %s, %s, %s, %s
                )
            """, (
                data["entry_date"],
                data.get("brand") or None,
                data.get("scrim_code") or None,
                data.get("gsm") or None,
                data.get("size") or None,
                data.get("color") or None,
                data.get("supplier") or None,
                data.get("uom") or None,
                in_a,
                in_c,
                in_3,
                used,
                sale,
                stock
            ))

        conn.commit()