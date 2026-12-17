"""SharePoint/OneDrive shared-folder downloader. Auth via FedAuth cookie."""

import argparse
import os
import sys
import time
import urllib.parse
from pathlib import Path

import requests

DEFAULT_SITE = "https://mdandersonorg-my.sharepoint.com/personal/ydai6_mdanderson_org"
DEFAULT_ROOT = "/personal/ydai6_mdanderson_org/Documents/Mac data/Lung_PCA/scFFPE/SHARE"
DEFAULT_LOCAL_DEST = Path("./SHARE")
DEFAULT_COOKIE_FILE = Path("./cookie.txt")

MAX_THROTTLE_RETRIES = 8

HEADERS = {
    "Accept": "application/json;odata=verbose",
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36",
}


def make_session(cookie_file: Path, site: str) -> requests.Session:
    if not cookie_file.exists():
        sys.exit(f"Missing cookie file: {cookie_file}. Put your FedAuth (and optionally rtFa) cookie value in it.")
    raw = cookie_file.read_text().strip()
    cookies: dict[str, str] = {}
    # Accept "Name=Value; Name=Value" pairs, or a bare cookie value (e.g. base64 FedAuth).
    looks_like_pairs = ";" in raw or raw.lower().startswith(("fedauth=", "rtfa="))
    if looks_like_pairs:
        for part in raw.replace("\n", ";").split(";"):
            part = part.strip()
            if not part or "=" not in part:
                continue
            k, v = part.split("=", 1)
            cookies[k.strip()] = v.strip()
    else:
        cookies["FedAuth"] = raw

    if "FedAuth" not in cookies:
        sys.exit("cookie.txt must contain a FedAuth cookie.")

    # Auto-load rtFa.txt next to the cookie file if present.
    rtfa_file = cookie_file.parent / "rtFa.txt"
    if "rtFa" not in cookies and rtfa_file.exists():
        rtfa_raw = rtfa_file.read_text().strip()
        if rtfa_raw.lower().startswith("rtfa="):
            rtfa_raw = rtfa_raw.split("=", 1)[1]
        cookies["rtFa"] = rtfa_raw.rstrip(";").strip()

    domain = urllib.parse.urlparse(site).hostname
    s = requests.Session()
    s.headers.update(HEADERS)
    for name, val in cookies.items():
        s.cookies.set(name, val, domain=domain)
    return s


def throttled_get(s: requests.Session, url: str, **kwargs) -> requests.Response:
    """GET that waits and retries when SharePoint throttles us.

    Throttling shows up as 429/503, or as a redirect to /_layouts/15/Throttle.htm.
    """
    wait = 30
    for attempt in range(MAX_THROTTLE_RETRIES + 1):
        r = s.get(url, **kwargs)
        if r.status_code not in (429, 503) and not r.url.endswith("/Throttle.htm"):
            return r
        if attempt == MAX_THROTTLE_RETRIES:
            break
        hints = [x.headers.get("Retry-After", "") for x in [*r.history, r]]
        delay = max([wait] + [int(h) for h in hints if h.isdigit()])
        r.close()
        print(f"  throttled by SharePoint, waiting {delay}s")
        time.sleep(delay)
        wait = min(wait * 2, 600)
    r.close()
    sys.exit("SharePoint is still throttling requests. Wait a while, then re-run to resume.")


def api_get(s: requests.Session, url: str) -> dict:
    r = throttled_get(s, url, timeout=60)
    if r.status_code in (401, 403):
        sys.exit(
            f"Access denied ({r.status_code}). The cookie may have expired, rtFa may be missing, "
            "or your account may not have access to this folder itself (try a subfolder)."
        )
    r.raise_for_status()
    return r.json()


def _endpoint(site: str, kind: str, server_rel: str, tail: str) -> str:
    # Pass the path as a query-string parameter alias. With the path inline in
    # Get*ByServerRelativeUrl('...'), SharePoint cuts it at "#" (so a folder named
    # "#3" lists its parent, recursing forever) and rejects some paths with a 400.
    value = urllib.parse.quote("'" + server_rel.replace("'", "''") + "'", safe="")
    return f"{site}/_api/web/Get{kind}ByServerRelativePath(decodedurl=@p){tail}?@p={value}"


def folder_endpoint(site: str, server_rel: str, tail: str = "") -> str:
    return _endpoint(site, "Folder", server_rel, tail)


def file_endpoint(site: str, server_rel: str, tail: str = "") -> str:
    return _endpoint(site, "File", server_rel, tail)


def get_file_meta(s: requests.Session, site: str, server_rel: str) -> dict | None:
    r = throttled_get(s, file_endpoint(site, server_rel), timeout=30)
    if r.status_code == 404:
        return None
    if r.status_code in (401, 403):
        sys.exit(f"Auth failed ({r.status_code}).")
    r.raise_for_status()
    d = r.json()["d"]
    return {"name": d["Name"], "server_rel": d["ServerRelativeUrl"], "size": int(d.get("Length", 0))}


def list_folder(s: requests.Session, site: str, server_rel: str):
    subfolders, files = [], []

    page = api_get(s, folder_endpoint(site, server_rel, "/Folders"))
    while True:
        for f in page["d"]["results"]:
            if f["Name"] in ("Forms",):
                continue
            subfolders.append(f["ServerRelativeUrl"])
        nxt = page["d"].get("__next")
        if not nxt:
            break
        page = api_get(s, nxt)

    page = api_get(s, folder_endpoint(site, server_rel, "/Files"))
    while True:
        for f in page["d"]["results"]:
            files.append({
                "name": f["Name"],
                "server_rel": f["ServerRelativeUrl"],
                "size": int(f.get("Length", 0)),
            })
        nxt = page["d"].get("__next")
        if not nxt:
            break
        page = api_get(s, nxt)

    return subfolders, files


def download_file(s: requests.Session, site: str, server_rel: str, dest: Path, expected_size: int):
    if dest.exists() and dest.stat().st_size == expected_size and expected_size > 0:
        print(f"  skip (exists): {dest}")
        return
    url = file_endpoint(site, server_rel, "/$value")
    tmp = dest.with_suffix(dest.suffix + ".part")
    dest.parent.mkdir(parents=True, exist_ok=True)
    t0 = time.time()
    with throttled_get(s, url, stream=True, timeout=300) as r:
        if r.status_code in (401, 403):
            sys.exit(f"Auth failed mid-download ({r.status_code}) — cookie expired.")
        r.raise_for_status()
        with open(tmp, "wb") as fh:
            for chunk in r.iter_content(chunk_size=1024 * 1024):
                if chunk:
                    fh.write(chunk)
    tmp.rename(dest)
    mb = dest.stat().st_size / 1e6
    dt = time.time() - t0
    rate = mb / dt if dt > 0 else 0
    print(f"  ok: {dest} ({mb:.1f} MB in {dt:.1f}s, {rate:.1f} MB/s)")


def cmd_list(args):
    s = make_session(Path(args.cookie), args.site)
    root = args.path
    total_files = 0
    total_bytes = 0

    def walk(server_rel: str):
        nonlocal total_files, total_bytes
        subs, files = list_folder(s, args.site, server_rel)
        rel = server_rel[len(root):].lstrip("/") or "(root)"
        print(f"\n[{rel}]  {len(subs)} folders, {len(files)} files")
        for f in files:
            print(f"  {f['size']/1e6:>10.1f} MB  {f['name']}")
            total_files += 1
            total_bytes += f["size"]
        if args.recursive:
            for sub in subs:
                walk(sub)
        else:
            for sub in subs:
                print(f"  [DIR]      {Path(sub).name}/")

    walk(root)
    print(f"\nTotal: {total_files} files, {total_bytes/1e9:.2f} GB")


def cmd_download(args):
    s = make_session(Path(args.cookie), args.site)
    target = args.path
    dest_root = Path(args.dest)

    meta = get_file_meta(s, args.site, target)
    if meta is not None:
        dest = dest_root / meta["name"]
        dest_root.mkdir(parents=True, exist_ok=True)
        print(f"Downloading single file: {meta['name']} ({meta['size']/1e6:.1f} MB)")
        download_file(s, args.site, meta["server_rel"], dest, meta["size"])
        return

    print(f"Downloading folder tree: {target} -> {dest_root}")
    stats = {"files_ok": 0, "bytes": 0, "errors": []}
    t0 = time.time()

    def walk(server_rel: str, local_dir: Path):
        rel = server_rel[len(target):].lstrip("/")
        print(f"\n[dir] {rel or '(root)'}")
        try:
            subs, files = list_folder(s, args.site, server_rel)
        except requests.HTTPError as e:
            print(f"  ERROR listing: {e}")
            stats["errors"].append(server_rel)
            return
        for f in files:
            dest = local_dir / f["name"]
            try:
                download_file(s, args.site, f["server_rel"], dest, f["size"])
                stats["files_ok"] += 1
                stats["bytes"] += f["size"]
            except Exception as e:
                print(f"  ERROR {f['name']}: {e}")
                stats["errors"].append(f["server_rel"])
        for sub in subs:
            walk(sub, local_dir / Path(sub).name)

    walk(target, dest_root)
    dt = time.time() - t0
    print(f"\n=== Done in {dt:.1f}s ===")
    print(f"Files downloaded: {stats['files_ok']}")
    print(f"Total bytes: {stats['bytes']:,}")
    if stats["errors"]:
        print(f"\n{len(stats['errors'])} errors:")
        for e in stats["errors"]:
            print(f"  {e}")


def _add_common(p: argparse.ArgumentParser):
    p.add_argument(
        "--site",
        default=os.environ.get("ONEDRIVE_SITE", DEFAULT_SITE),
        help="SharePoint site URL (env: ONEDRIVE_SITE)",
    )
    p.add_argument(
        "--cookie",
        default=os.environ.get("ONEDRIVE_COOKIE_FILE", str(DEFAULT_COOKIE_FILE)),
        help="Path to file containing FedAuth cookie value (env: ONEDRIVE_COOKIE_FILE)",
    )


def main(argv=None):
    p = argparse.ArgumentParser(prog="onedrive-share", description=__doc__)
    sub = p.add_subparsers(dest="cmd", required=True)

    pl = sub.add_parser("list", help="List folder contents")
    _add_common(pl)
    pl.add_argument("--path", default=os.environ.get("ONEDRIVE_ROOT", DEFAULT_ROOT),
                    help="Server-relative folder path (env: ONEDRIVE_ROOT)")
    pl.add_argument("--no-recursive", dest="recursive", action="store_false", default=True)
    pl.set_defaults(func=cmd_list)

    pd = sub.add_parser("download", help="Download a file or folder tree")
    _add_common(pd)
    pd.add_argument("--path", default=os.environ.get("ONEDRIVE_ROOT", DEFAULT_ROOT),
                    help="Server-relative path; folder = recursive, file = single file")
    pd.add_argument("--dest", default=str(DEFAULT_LOCAL_DEST), help="Local destination directory")
    pd.set_defaults(func=cmd_download)

    args = p.parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
