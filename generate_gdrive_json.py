import os
import sys
import json
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CREDENTIALS_FILE = os.path.join(BASE_DIR, "credentials.json")
TOKEN_FILE = os.path.join(BASE_DIR, "token.json")
OUTPUT_JSON = os.path.join(BASE_DIR, "gdrive_images.json")
CACHE_FILE = os.path.join(BASE_DIR, "_gdrive_tree_cache.json")

ROOT_FOLDER_ID = "1MtFixCfWes6EdAaY5t_jxjRXhTRGznI8"
FOLDER_MIME = "application/vnd.google-apps.folder"
SAVE_EVERY = 500


def get_drive_service():
    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(CREDENTIALS_FILE):
                raise FileNotFoundError(
                    f"File '{CREDENTIALS_FILE}' tidak ditemukan. "
                    "Unduh OAuth Desktop credentials dari Google Cloud Console terlebih dahulu."
                )
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)
        with open(TOKEN_FILE, "w", encoding="utf-8") as token_out:
            token_out.write(creds.to_json())
    return build("drive", "v3", credentials=creds)


def list_children(service, parent_id, tree_cache, force_full):
    if not force_full and parent_id in tree_cache:
        return tree_cache[parent_id]

    items = []
    page_token = None
    query = f"'{parent_id}' in parents and trashed = false"
    while True:
        resp = (
            service.files()
            .list(
                q=query,
                fields="nextPageToken, files(id, name, mimeType)",
                pageSize=1000,
                pageToken=page_token,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        items.extend(resp.get("files", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            break

    tree_cache[parent_id] = items
    return items


def load_existing_mapping(force_full):
    if force_full or not os.path.exists(OUTPUT_JSON):
        return {}
    try:
        with open(OUTPUT_JSON, "r", encoding="utf-8") as f_in:
            data = json.load(f_in)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def load_existing_cache(force_full):
    if force_full or not os.path.exists(CACHE_FILE):
        return {}
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f_in:
            data = json.load(f_in)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_mapping(mapping):
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f_out:
        json.dump(mapping, f_out, indent=2, ensure_ascii=False)


def save_cache(tree_cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f_cache:
        json.dump(tree_cache, f_cache, ensure_ascii=False)


def walk_and_map(service, folder_id, current_rel_path, mapping, tree_cache, force_full, new_counter):
    children = list_children(service, folder_id, tree_cache, force_full)

    for item in children:
        name = item["name"]
        mime = item["mimeType"]
        file_id = item["id"]
        rel_path = f"{current_rel_path}/{name}".strip("/") if current_rel_path else name

        if mime == FOLDER_MIME:
            walk_and_map(service, file_id, rel_path, mapping, tree_cache, force_full, new_counter)
        else:
            full_key = rel_path if rel_path.startswith("image/") else f"image/{rel_path}"
            if full_key not in mapping or force_full:
                mapping[full_key] = f"https://lh3.googleusercontent.com/d/{file_id}"
                new_counter[0] += 1

                if new_counter[0] % SAVE_EVERY == 0:
                    save_mapping(mapping)
                    print(f"   ... {new_counter[0]} foto baru ditambahkan (auto-saved)")


def main():
    force_full = "--full" in sys.argv
    mode_label = "FULL SCAN" if force_full else "INCREMENTAL"
    print(f"-> Menghubungkan ke Google Drive API (Mode: {mode_label})...")

    service = get_drive_service()
    mapping = load_existing_mapping(force_full)
    tree_cache = load_existing_cache(force_full)
    existing_count = len(mapping)

    root_children = list_children(service, ROOT_FOLDER_ID, tree_cache, force_full)
    image_subfolder = next(
        (c for c in root_children if c["mimeType"] == FOLDER_MIME and c["name"].lower() == "image"),
        None,
    )

    target_folder_id = image_subfolder["id"] if image_subfolder else ROOT_FOLDER_ID
    top_items = list_children(service, target_folder_id, tree_cache, force_full)

    new_counter = [0]
    total_top = len(top_items)

    for idx, item in enumerate(top_items, start=1):
        name = item["name"]
        mime = item["mimeType"]
        file_id = item["id"]
        rel_path = f"image/{name}"

        if mime == FOLDER_MIME:
            print(f"[{idx}/{total_top}] Cek folder: {name}")
            walk_and_map(service, file_id, rel_path, mapping, tree_cache, force_full, new_counter)
        else:
            if rel_path not in mapping or force_full:
                mapping[rel_path] = f"https://lh3.googleusercontent.com/d/{file_id}"
                new_counter[0] += 1

        save_mapping(mapping)
        save_cache(tree_cache)

    print(
        f"\n[SUKSES] Selesai ({mode_label}). Foto baru ditambahkan: {new_counter[0]} | "
        f"Total di '{OUTPUT_JSON}': {len(mapping)} (sebelumnya: {existing_count})."
    )


if __name__ == "__main__":
    main()