#!/usr/bin/env python3
"""Fetch Wildberries supplies and write details to Excel."""

from __future__ import annotations

import argparse
import json
import logging
import sys
import time
from pathlib import Path
from typing import Any

import requests
from openpyxl import Workbook, load_workbook

SUPPLIES_URL = "https://supplies-api.wildberries.ru/api/v1/supplies"
SUPPLY_DETAILS_URL = (
    "https://seller-supply.wildberries.ru/ns/sm-supply/supply-manager/api/v1/supply/supplyDetails"
)

SHEET_NAME = "Supplies"
COLUMN_HEADERS = [
    ("supplyID", "supplyID"),
    ("warehouseName", "Склад"),
    ("supplyDate", "Плановая Дата (supplyDate)"),
    ("factDate", "Фактическая Дата (factDate)"),
    ("passMonopalletQuantity", "Количество паллет (passMonopalletQuantity)"),
]
FIELD_KEYS = [key for key, _ in COLUMN_HEADERS]
HEADER_NAMES = [header for _, header in COLUMN_HEADERS]
SUPPLY_ID_HEADER = "supplyID"

HTTP_TIMEOUT = 30
logger = logging.getLogger(__name__)


def load_config(path: str | Path) -> dict[str, Any]:
    config_path = Path(path)
    if not config_path.is_file():
        raise FileNotFoundError(f"Config not found: {config_path}")
    with config_path.open(encoding="utf-8") as f:
        return json.load(f)


def fetch_supply_ids(config: dict[str, Any]) -> list[int]:
    headers = {
        "Authorization": config["wb_token"],
        "Content-Type": "application/json",
    }
    response = requests.post(
        SUPPLIES_URL,
        headers=headers,
        json=config["supplies_request"],
        timeout=HTTP_TIMEOUT,
    )
    response.raise_for_status()
    data = response.json()

    if not isinstance(data, list):
        raise ValueError(f"Unexpected supplies response type: {type(data).__name__}")

    supply_ids: list[int] = []
    for item in data:
        supply_id = item.get("supplyID")
        if supply_id is not None:
            supply_ids.append(int(supply_id))

    logger.info("Fetched %d supply IDs from WB API", len(supply_ids))
    return supply_ids


def build_supply_details_headers(config: dict[str, Any]) -> dict[str, str]:
    return {
        "accept": "*/*",
        "accept-language": config.get("accept_language", "ru,en;q=0.9"),
        "authorizev3": config["authorization_v3"],
        "content-type": "application/json",
        "root-version": config.get("root_version", "v1.99.2"),
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "same-site",
        "wb-seller-lk": config["wb_seller_lk"],
        "cookie": config["cookie"],
        "Referer": config.get("referer", "https://seller.wildberries.ru/"),
        "User-Agent": config.get(
            "user_agent",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36",
        ),
    }


def fetch_supply_details(supply_id: int, config: dict[str, Any]) -> dict[str, Any]:
    headers = build_supply_details_headers(config)
    payload = {
        "params": {
            "pageNumber": 1,
            "pageSize": 20,
            "search": "",
            "supplyID": supply_id,
        },
        "jsonrpc": "2.0",
        "id": "json-rpc_143",
    }
    response = requests.post(
        SUPPLY_DETAILS_URL,
        headers=headers,
        json=payload,
        timeout=HTTP_TIMEOUT,
    )
    response.raise_for_status()
    data = response.json()

    if "error" in data:
        raise ValueError(f"JSON-RPC error: {data['error']}")

    result = data.get("result")
    if not result or "supply" not in result:
        raise ValueError("Missing result.supply in response")

    supply = result["supply"]
    return {
        "supplyID": supply_id,
        "warehouseName": supply.get("warehouseName"),
        "supplyDate": supply.get("supplyDate"),
        "factDate": supply.get("factDate"),
        "passMonopalletQuantity": supply.get("passMonopalletQuantity"),
    }


def fetch_with_retry(
    supply_id: int, config: dict[str, Any]
) -> dict[str, Any] | None:
    retry_interval = config.get("error_retry_interval_seconds", 60)

    try:
        return fetch_supply_details(supply_id, config)
    except Exception as exc:
        logger.warning(
            "Supply %s: request failed (%s), retrying in %s s",
            supply_id,
            exc,
            retry_interval,
        )

    time.sleep(retry_interval)

    try:
        return fetch_supply_details(supply_id, config)
    except Exception as exc:
        logger.error("Supply %s: retry failed (%s), skipping", supply_id, exc)
        return None


def ensure_workbook(excel_path: Path) -> None:
    if excel_path.is_file():
        return

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME
    sheet.append(HEADER_NAMES)
    workbook.save(excel_path)
    logger.info("Created new Excel file: %s", excel_path)


def load_existing_ids(excel_path: Path) -> set[int]:
    ensure_workbook(excel_path)
    workbook = load_workbook(excel_path, read_only=True)
    sheet = workbook[SHEET_NAME] if SHEET_NAME in workbook.sheetnames else workbook.active

    existing: set[int] = set()
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        workbook.close()
        return existing

    try:
        supply_id_col = list(header_row).index(SUPPLY_ID_HEADER)
    except ValueError:
        workbook.close()
        return existing

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and row[supply_id_col] is not None:
            existing.add(int(row[supply_id_col]))

    workbook.close()
    logger.info("Loaded %d existing supply IDs from Excel", len(existing))
    return existing


def append_row(excel_path: Path, row: dict[str, Any]) -> None:
    workbook = load_workbook(excel_path)
    sheet = workbook[SHEET_NAME] if SHEET_NAME in workbook.sheetnames else workbook.active
    sheet.append([row.get(key) for key in FIELD_KEYS])
    workbook.save(excel_path)
    logger.info("Saved supply %s to Excel", row["supplyID"])


def process_supplies(config: dict[str, Any]) -> None:
    excel_path = Path(config["excel_filename"])
    request_interval = config.get("request_interval_seconds", 10)

    supply_ids = fetch_supply_ids(config)
    if not supply_ids:
        logger.warning("No supplies found, exiting")
        return

    existing_ids = load_existing_ids(excel_path)

    for index, supply_id in enumerate(supply_ids, start=1):
        if supply_id in existing_ids:
            logger.info(
                "[%d/%d] Supply %s already in Excel, skipping",
                index,
                len(supply_ids),
                supply_id,
            )
            continue

        logger.info("[%d/%d] Fetching details for supply %s", index, len(supply_ids), supply_id)
        row = fetch_with_retry(supply_id, config)
        if row is None:
            continue

        append_row(excel_path, row)
        existing_ids.add(supply_id)

        if index < len(supply_ids):
            logger.info("Waiting %s s before next request", request_interval)
            time.sleep(request_interval)

    logger.info("Done")


def main() -> int:
    parser = argparse.ArgumentParser(description="Export Wildberries supplies to Excel")
    parser.add_argument(
        "--config",
        default="config.json",
        help="Path to config file (default: config.json)",
    )
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    try:
        config = load_config(args.config)
        process_supplies(config)
    except FileNotFoundError as exc:
        logger.error("%s", exc)
        return 1
    except requests.HTTPError as exc:
        logger.error("HTTP error: %s", exc)
        return 1
    except Exception as exc:
        logger.error("Fatal error: %s", exc)
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
