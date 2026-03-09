from __future__ import annotations

import json
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import requests
from openpyxl import Workbook
from openpyxl.styles import Font

RANKING_URL = (
    "https://www.itftennis.com/tennis/api/PlayerRankApi/GetPlayerRankings"
    "?circuitCode=WCT&playerTypeCode=M&matchTypeCode=S&ageCategoryCode="
    "&take=600&skip=0&isOrderAscending=true"
)
OUTPUT_FILE = "ranking_output.xlsx"


@dataclass(frozen=True)
class Player:
    person_id: str
    given_name: str
    family_name: str
    priority: Any


@dataclass(frozen=True)
class EnrichedPlayer:
    given_name: str
    family_name: str
    priority: Any
    ranking: int | str


def load_players_from_json(file_path: Path) -> list[Player]:
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(f"Input file not found: {file_path}")

    try:
        data = json.loads(file_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON: {exc}") from exc

    try:
        entry_lists = data["entryLists"]
        players: list[Player] = []

        for entry_list in entry_lists:
            for section in entry_list["sections"]:
                for entry in section["entries"]:
                    player0 = entry["players"][0]
                    person = player0["person"]
                    person_id = str(person["id"])
                    given_name = str(person["givenName"])
                    family_name = str(person["familyName"])
                    priority = entry["priority"]
                    players.append(
                        Player(
                            person_id=person_id,
                            given_name=given_name,
                            family_name=family_name,
                            priority=priority,
                        )
                    )
    except (KeyError, IndexError, TypeError) as exc:
        raise ValueError(
            "Unexpected JSON structure. Expected root.entryLists[].sections[].entries[].players[0].person"
        ) from exc

    return players


def _extract_rank_value(item: dict[str, Any], fallback_rank: int) -> int:
    candidate_keys = [
        "rank",
        "ranking",
        "position",
        "rankingPosition",
        "rankPosition",
    ]
    for key in candidate_keys:
        value = item.get(key)
        if isinstance(value, int) and value > 0:
            return value
        if isinstance(value, str) and value.isdigit() and int(value) > 0:
            return int(value)
    return fallback_rank


def fetch_rankings() -> dict[str, int]:
    try:
        response = requests.get(RANKING_URL, timeout=30)
        response.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(f"HTTP failure while calling ranking API: {exc}") from exc

    try:
        payload = response.json()
    except ValueError as exc:
        raise ValueError("Invalid ranking API response: not valid JSON") from exc

    ranking_list: list[Any] | None = None
    if isinstance(payload, list):
        ranking_list = payload
    elif isinstance(payload, dict):
        for key in ["data", "results", "items", "rankings", "playerRankings"]:
            value = payload.get(key)
            if isinstance(value, list):
                ranking_list = value
                break

    if ranking_list is None:
        raise ValueError("Invalid ranking API response: expected a list of rankings")

    ranking_map: dict[str, int] = {}
    for idx, item in enumerate(ranking_list, start=1):
        if not isinstance(item, dict):
            continue

        person_id: str | None = None

        person_value = item.get("person")
        if isinstance(person_value, dict) and "id" in person_value:
            person_id = str(person_value["id"])
        elif "personId" in item:
            person_id = str(item["personId"])
        elif "id" in item:
            person_id = str(item["id"])

        if not person_id:
            continue

        rank_value = _extract_rank_value(item, idx)
        ranking_map[person_id] = rank_value

    if not ranking_map:
        raise ValueError("Invalid ranking API response: no player ids found")

    return ranking_map


def merge_players_and_rankings(
    players: list[Player], rankings: dict[str, int]
) -> list[EnrichedPlayer]:
    merged: list[EnrichedPlayer] = []
    for player in players:
        rank = rankings.get(player.person_id, "ND")
        merged.append(
            EnrichedPlayer(
                given_name=player.given_name,
                family_name=player.family_name,
                priority=player.priority,
                ranking=rank,
            )
        )
    return merged


def sort_players(players: list[EnrichedPlayer]) -> list[EnrichedPlayer]:
    return sorted(
        players,
        key=lambda p: (
            1 if p.ranking == "ND" else 0,
            p.ranking if isinstance(p.ranking, int) else 10**9,
            p.family_name.lower(),
            p.given_name.lower(),
        ),
    )


def export_excel(players: list[EnrichedPlayer], output_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "players"

    headers = ["Nome", "Cognome", "Priorita", "Classifica"]
    worksheet.append(headers)

    for col in range(1, len(headers) + 1):
        worksheet.cell(row=1, column=col).font = Font(bold=True)

    for player in players:
        worksheet.append(
            [
                player.given_name,
                player.family_name,
                player.priority,
                player.ranking,
            ]
        )

    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.freeze_panes = "A2"

    worksheet.column_dimensions["A"].width = 20
    worksheet.column_dimensions["B"].width = 20
    worksheet.column_dimensions["C"].width = 12
    worksheet.column_dimensions["D"].width = 12

    workbook.save(output_path)


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print("Usage: python3 main.py <players.json>", file=sys.stderr)
        return 1

    input_path = Path(argv[1])

    try:
        players = load_players_from_json(input_path)
        rankings = fetch_rankings()
        merged = merge_players_and_rankings(players, rankings)
        sorted_players = sort_players(merged)
        export_excel(sorted_players, Path(OUTPUT_FILE))
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print("Excel generated: ./ranking_output.xlsx")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
