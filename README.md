# onedrive-share-download

Download files from a SharePoint / OneDrive shared folder when you only have a
guest invitation (no OAuth app, no API credentials). Authenticates with a
`FedAuth` cookie copied from your browser session and walks the folder via
SharePoint's REST API.

Useful when:

- You've been invited as an external/guest user to a OneDrive folder.
- `rclone`, the Microsoft Graph SDK, etc. don't apply because you have no
  tenant-issued credentials and no app registration.
- You need to download a large folder programmatically (resumable, scriptable).

## How it works

The SharePoint REST API at `<site>/_api/web/...` accepts the same `FedAuth`
session cookie that your browser uses. We:

1. Read the cookie from a local file.
2. Recursively enumerate the target folder via
   `GetFolderByServerRelativePath(...)/Folders` and `/Files`.
3. Stream each file from `GetFileByServerRelativePath(...)/$value` to disk.

Re-running `download` skips any file whose local size already matches the
server, so it's safely resumable if the cookie expires mid-run.

## Install

This project uses [uv](https://docs.astral.sh/uv/) for dependency and venv
management. Requires Python 3.13+.

```sh
# From a fresh clone:
uv sync
```

That installs the package (in editable form) and its `requests` dependency
into `.venv/`, and exposes the `onedrive-share` console script.

## Setup: get your auth cookies

You need `FedAuth`. Some tenants (especially team sites and tenants with
stricter auth policies) also require `rtFa` — if `FedAuth` alone gives you
401/403, add `rtFa`.

1. In your browser, open the SharePoint folder you've been invited to and
   make sure it loads.
2. Open DevTools → Application (Chrome) or Storage (Firefox) → Cookies →
   the SharePoint hostname (e.g. `https://<tenant>-my.sharepoint.com`).
3. Copy the value of the `FedAuth` cookie (a long base64 blob), and the
   `rtFa` cookie value if present.

You can provide them to the downloader in any of these ways — pick one:

**Option A: `FedAuth` only, bare value in `cookie.txt`**

```
77u/PD94bWwgdmVyc2lvbj0iMS4wIi...
```

**Option B: both cookies as pairs in `cookie.txt`** (single line, semicolon-
separated, same format your browser shows in the `Cookie:` request header):

```
FedAuth=77u/PD94bWwg...; rtFa=0i43L2vK9...
```

**Option C: `FedAuth` in `cookie.txt`, `rtFa` in a separate `rtFa.txt`**
next to it. Each file holds just the bare value (the `FedAuth=` / `rtFa=`
prefix is optional and stripped if present). The script auto-loads
`rtFa.txt` from the same directory as the cookie file.

Both files are gitignored. Treat the values like passwords: they grant the
same access your browser session has. Cookies typically expire in
~10–24 hours; if you get a 401/403 mid-run, grab fresh values and re-run
(downloads resume).

## Configure which share to download

Defaults are set for the original use case (an MD Anderson personal share).
Override per-invocation with `--site` and `--path`, or via env vars:

| Setting     | Flag       | Env var                  | Default                                                                                |
|-------------|------------|--------------------------|----------------------------------------------------------------------------------------|
| Site URL    | `--site`   | `ONEDRIVE_SITE`          | `https://mdandersonorg-my.sharepoint.com/personal/ydai6_mdanderson_org`                |
| Folder path | `--path`   | `ONEDRIVE_ROOT`          | `/personal/ydai6_mdanderson_org/Documents/Mac data/Lung_PCA/scFFPE/SHARE`              |
| Cookie file | `--cookie` | `ONEDRIVE_COOKIE_FILE`   | `./cookie.txt`                                                                         |
| Local dest  | `--dest`   | —                        | `./SHARE`                                                                              |

`--path` is **server-relative** (starts with `/personal/...` or `/sites/...`),
not a `https://` URL. To find it: open the share in the browser, look at the
`id=` query parameter in the URL — that's it (URL-decoded).

## Usage

```sh
# List the top-level contents (no recursion)
uv run onedrive-share list --no-recursive

# List the whole tree
uv run onedrive-share list

# Download the entire shared folder to ./SHARE/
uv run onedrive-share download

# Download to a custom directory
uv run onedrive-share download --dest /data/lung_pca

# Download a single file (give its server-relative path)
uv run onedrive-share download \
    --path "/personal/.../SHARE/LUNGPCABPLASMA5.rds"

# Point at a different share entirely
ONEDRIVE_SITE="https://contoso-my.sharepoint.com/personal/alice_contoso_com" \
ONEDRIVE_ROOT="/personal/alice_contoso_com/Documents/Shared/Project" \
    uv run onedrive-share list
```

You can also invoke as a module:

```sh
uv run python -m onedrive_share_download list
```

## Resumable downloads

`download` checks each destination file before fetching:

- If it exists and its size equals the server-reported size, it's skipped.
- Otherwise it downloads to `<file>.part` and renames into place on success,
  so a partial file from a killed run won't be mistaken for complete.

Just re-run the same command after refreshing the cookie.

If SharePoint throttles the session, the tool waits (honouring `Retry-After`)
and retries. Avoid running several copies at once, which triggers throttling.

## Access denied on the folder in the link

A share link can open a folder where you only have access to some of the items
inside it. The browser shows those items, but listing the folder itself returns
403. Point `--path` at each subfolder you can see instead.

## Project layout

```
.
├── pyproject.toml                         # package metadata, deps, console script
├── src/onedrive_share_download/
│   ├── __init__.py
│   ├── __main__.py                        # `python -m onedrive_share_download`
│   └── cli.py                             # all logic + argparse entry point
├── cookie.txt                             # FedAuth value, or FedAuth=...; rtFa=...; pairs (gitignored)
├── rtFa.txt                               # optional rtFa value, auto-loaded if present (gitignored)
└── SHARE/                                 # downloads land here (gitignored)
```

## Limitations

- Cookie-based auth, so sessions expire (resume by re-running with a fresh
  cookie).
- No parallel downloads — one file at a time. SharePoint per-connection
  throughput is usually the bottleneck anyway, but this could be extended.
- Doesn't preserve modification times (only file contents and tree structure).
- Tested against a personal-site (`*-my.sharepoint.com`) guest share.
  Team-site shares (`/sites/<name>/...`) should work the same way — just set
  `--site` and `--path` accordingly.
