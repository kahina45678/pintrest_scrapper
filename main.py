
import os
import io
import json
import secrets
import webbrowser
import threading
from pathlib import Path
from urllib.parse import urlencode, urlparse, parse_qs
from http.server import HTTPServer, BaseHTTPRequestHandler
from datetime import datetime, timedelta, timezone

import requests
import numpy as np
from PIL import Image
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================

load_dotenv()

CLIENT_ID = os.getenv("PINTEREST_CLIENT_ID")
CLIENT_SECRET = os.getenv("PINTEREST_CLIENT_SECRET")
REDIRECT_URI = os.getenv(
    "PINTEREST_REDIRECT_URI",
    "http://localhost:8080/callback"
)

BASE_URL = "https://api.pinterest.com/v5"

TOKEN_FILE = Path("pinterest_token.json")
IMAGE_DIR = Path("images")
OUTPUT_FILE = Path("creative_todo.xlsx")

IMAGE_DIR.mkdir(exist_ok=True)

SCOPES = [
    "boards:read",
    "pins:read",
    "user_accounts:read"
]

# Add boards:read_secret and pins:read_secret
# if you want to access secret boards and Pinterest grants them.


# ============================================================
# RGB COLOR RANGES
# Format: (R_min, G_min, B_min), (R_max, G_max, B_max)
# Modify these ranges according to your preferences.
# ============================================================

COLOR_RANGES = {
    "Bleu nuit": ((0, 0, 20), (45, 55, 110)),
    "Bleu": ((0, 40, 100), (80, 170, 255)),
    "Bleu ciel": ((100, 150, 190), (200, 230, 255)),

    "Rouge": ((150, 0, 0), (255, 70, 70)),
    "Rouge brique": ((110, 35, 20), (190, 100, 85)),
    "Rose": ((180, 70, 100), (255, 190, 220)),

    "Orange": ((180, 70, 0), (255, 170, 70)),
    "Jaune": ((190, 160, 0), (255, 255, 120)),

    "Vert": ((0, 80, 0), (100, 200, 120)),
    "Vert olive": ((65, 65, 15), (150, 150, 85)),

    "Violet": ((65, 0, 100), (180, 100, 220)),
    "Marron": ((65, 25, 0), (150, 95, 60)),

    "Gris": ((70, 70, 70), (185, 185, 185)),
    "Blanc": ((220, 220, 220), (255, 255, 255)),
    "Noir": ((0, 0, 0), (45, 45, 45)),
}


# ============================================================
# OAUTH
# ============================================================

def save_token(data):
    data["expires_at"] = (
        datetime.now(timezone.utc) +
        timedelta(seconds=data["expires_in"])
    ).timestamp()

    TOKEN_FILE.write_text(
        json.dumps(data, indent=4),
        encoding="utf-8"
    )


def exchange_code(code):
    response = requests.post(
        f"{BASE_URL}/oauth/token",
        auth=(CLIENT_ID, CLIENT_SECRET),
        data={
            "grant_type": "authorization_code",
            "code": code,
            "redirect_uri": REDIRECT_URI
        },
        timeout=30
    )

    response.raise_for_status()
    data = response.json()
    save_token(data)

    return data


def refresh_token(data):
    response = requests.post(
        f"{BASE_URL}/oauth/token",
        auth=(CLIENT_ID, CLIENT_SECRET),
        data={
            "grant_type": "refresh_token",
            "refresh_token": data["refresh_token"]
        },
        timeout=30
    )

    response.raise_for_status()
    new_data = response.json()

    # Preserve refresh token if Pinterest doesn't return a new one.
    if "refresh_token" not in new_data:
        new_data["refresh_token"] = data["refresh_token"]

    save_token(new_data)
    return new_data


def get_access_token():
    if not CLIENT_ID or not CLIENT_SECRET:
        raise ValueError("Missing Pinterest credentials in .env")

    if TOKEN_FILE.exists():
        data = json.loads(TOKEN_FILE.read_text(encoding="utf-8"))

        if data.get("expires_at", 0) > datetime.now(
            timezone.utc
        ).timestamp() + 300:
            return data["access_token"]

        if data.get("refresh_token"):
            print("Refreshing Pinterest token...")
            return refresh_token(data)["access_token"]

    # First authentication
    state = secrets.token_urlsafe(24)

    params = {
        "client_id": CLIENT_ID,
        "redirect_uri": REDIRECT_URI,
        "response_type": "code",
        "scope": ",".join(SCOPES),
        "state": state
    }

    auth_url = (
        "https://www.pinterest.com/oauth/?" +
        urlencode(params)
    )

    received = {}

    class CallbackHandler(BaseHTTPRequestHandler):

        def do_GET(self):
            query = parse_qs(urlparse(self.path).query)

            received["code"] = query.get("code", [None])[0]
            received["state"] = query.get("state", [None])[0]
            received["error"] = query.get("error", [None])[0]

            self.send_response(200)
            self.send_header("Content-type", "text/html")
            self.end_headers()

            self.wfile.write(
                b"<h2> Pinterest authentication received. "
                b"You can close this window.</h2>"
            )

        def log_message(self, *args):
            pass

    server = HTTPServer(("localhost", 8080), CallbackHandler)
    server.timeout = 180

    print("Opening Pinterest authentication...")
    webbrowser.open(auth_url)

    while not received:
        server.handle_request()

    server.server_close()

    if received.get("error"):
        raise RuntimeError(received["error"])

    if received.get("state") != state:
        raise RuntimeError("OAuth state mismatch.")

    if not received.get("code"):
        raise RuntimeError("No authorization code received.")

    return exchange_code(received["code"])["access_token"]


# ============================================================
# PINTEREST API
# ============================================================

def api_get(endpoint, token, params=None):
    response = requests.get(
        f"{BASE_URL}{endpoint}",
        headers={"Authorization": f"Bearer {token}"},
        params=params,
        timeout=30
    )

    response.raise_for_status()
    return response.json()


def get_boards(token):
    boards = []
    bookmark = None

    while True:
        params = {"page_size": 100}

        if bookmark:
            params["bookmark"] = bookmark

        data = api_get("/boards", token, params)

        boards.extend(data.get("items", []))
        bookmark = data.get("bookmark")

        if not bookmark:
            break

    return boards


def get_board_pins(board_id, token):
    pins = []
    bookmark = None

    while True:
        params = {"page_size": 100}

        if bookmark:
            params["bookmark"] = bookmark

        data = api_get(
            f"/boards/{board_id}/pins",
            token,
            params
        )

        pins.extend(data.get("items", []))
        bookmark = data.get("bookmark")

        if not bookmark:
            break

    return pins


# ============================================================
# IMAGE DOWNLOAD
# ============================================================

def get_image_url(pin):
    images = pin.get("media", {}).get("images", {})

    # Prefer highest available resolution
    for key in ["1200x", "600x", "400x300", "150x150"]:
        if key in images:
            return images[key].get("url")

    return None


def download_image(url, pin_id):
    if not url:
        return None

    path = IMAGE_DIR / f"{pin_id}.jpg"

    if path.exists():
        return path

    response = requests.get(url, timeout=30)
    response.raise_for_status()

    image = Image.open(io.BytesIO(response.content))
    image = image.convert("RGB")
    image.save(path, quality=95)

    return path


# ============================================================
# RGB ANALYSIS
# ============================================================

def analyze_colors(image_path):
    image = Image.open(image_path).convert("RGB")

    # Resize to speed up pixel processing
    image.thumbnail((200, 200))

    pixels = np.asarray(image, dtype=np.uint8)
    pixels = pixels.reshape(-1, 3)

    total = len(pixels)

    results = {}

    for color_name, (lower, upper) in COLOR_RANGES.items():

        lower = np.array(lower, dtype=np.uint8)
        upper = np.array(upper, dtype=np.uint8)

        mask = np.all(
            (pixels >= lower) & (pixels <= upper),
            axis=1
        )

        percentage = mask.sum() / total * 100

        if percentage > 0:
            results[color_name] = round(float(percentage), 2)

    results = dict(
        sorted(
            results.items(),
            key=lambda item: item[1],
            reverse=True
        )
    )

    dominant = (
        max(results, key=results.get)
        if results else "Non classé"
    )

    return dominant, results


# ============================================================
# EXCEL APPEND / UPDATE
# ============================================================

COLUMNS = [
    "Pin ID",
    "Title",
    "Pinterest URL",
    "Image URL",
    "Image File",
    "Dominant Color",
    "Color Distribution",
    "Priority",
    "Status",
    "Comments",
    "Date Added"
]


def load_or_create_excel():
    if OUTPUT_FILE.exists():
        wb = load_workbook(OUTPUT_FILE)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Creative To Do"

        ws.append(COLUMNS)

        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                "solid",
                fgColor="493D65"
            )
            cell.alignment = Alignment(
                horizontal="center"
            )

    # Map existing IDs to Excel rows
    existing = {}

    for row in range(2, ws.max_row + 1):
        pin_id = ws.cell(row, 1).value

        if pin_id:
            existing[str(pin_id)] = row

    return wb, ws, existing


def export_excel(pins):
    wb, ws, existing = load_or_create_excel()

    added = 0
    updated = 0

    for index, pin in enumerate(pins, 1):

        pin_id = str(pin.get("id"))
        title = pin.get("title") or pin.get("description") or "Untitled"
        image_url = get_image_url(pin)

        print(f"[{index}/{len(pins)}] {title[:55]}")

        if not image_url:
            print("  No image found, skipped.")
            continue

        try:
            image_path = download_image(image_url, pin_id)
            dominant, distribution = analyze_colors(image_path)

        except Exception as e:
            print(f"  Image processing error: {e}")
            continue

        pin_url = f"https://www.pinterest.com/pin/{pin_id}/"

        row_data = [
            pin_id,
            title,
            pin_url,
            image_url,
            str(image_path),
            dominant,
            json.dumps(distribution, ensure_ascii=False),
        ]

        if pin_id in existing:
            row = existing[pin_id]

            # Update automatic fields only.
            # Preserve Priority, Status and Comments.
            for col, value in enumerate(row_data, 1):
                ws.cell(row, col).value = value

            updated += 1

        else:
            row = ws.max_row + 1

            for col, value in enumerate(row_data, 1):
                ws.cell(row, col).value = value

            # Manual fields
            ws.cell(row, 8).value = "Medium"
            ws.cell(row, 9).value = "To do"
            ws.cell(row, 10).value = ""
            ws.cell(row, 11).value = datetime.now().strftime(
                "%Y-%m-%d"
            )

            added += 1

        # Clickable image URL
        ws.cell(row, 4).hyperlink = image_url
        ws.cell(row, 4).style = "Hyperlink"

    # Formatting
    widths = {
        1: 22,
        2: 40,
        3: 45,
        4: 45,
        5: 45,
        6: 20,
        7: 45,
        8: 15,
        9: 15,
        10: 40,
        11: 15
    }

    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(OUTPUT_FILE)

    print("\n========== EXPORT ==========")
    print(f"New pins: {added}")
    print(f"Updated pins: {updated}")
    print(f"Excel: {OUTPUT_FILE.resolve()}")


# ============================================================
# MAIN
# ============================================================

def main():

    print("\nPinterest Creative Tracker")
    print("=" * 35)

    token = get_access_token()

    print("\nRetrieving your boards...")

    boards = get_boards(token)

    if not boards:
        print("No boards found.")
        return

    for i, board in enumerate(boards, 1):
        print(
            f"{i}. {board.get('name')} "
            f"(ID: {board.get('id')})"
        )

    choice = int(input("\nSelect board number: "))

    if choice < 1 or choice > len(boards):
        raise ValueError("Invalid board selection.")

    board = boards[choice - 1]

    print(f"\nSelected: {board['name']}")
    print("Retrieving pins...")

    pins = get_board_pins(board["id"], token)

    print(f"Found {len(pins)} pins.")

    export_excel(pins)


if __name__ == "__main__":
    main()
