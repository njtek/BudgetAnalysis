"""Persist small parsed JSON to a GitHub data branch (not main: avoids redeploys/CI).

Saving needs GITHUB_TOKEN (fine-grained, contents:write on the repo). Without it the app still reads
the branch (PublicStore), so everyone gets a new Budget as soon as the yearly fetch job saves it.
"""
import base64
import json
import sys
from pathlib import Path

import requests

API = "https://api.github.com"
DIR = "data/parsed"
REPO = "njtek/BudgetAnalysis"


class Store:
    readonly = False

    def __init__(self, token, repo=REPO, branch="parsed-data", base="main", session=None):
        self.token, self.repo, self.branch, self.base = token, repo, branch, base
        self.s = session or requests.Session()
        self.s.headers.update({"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"})

    @property
    def ok(self):
        return bool(self.token)

    def _url(self, path):
        return f"{API}/repos/{self.repo}/{path}"

    def _ensure_branch(self):
        r = self.s.get(self._url(f"git/ref/heads/{self.branch}"), timeout=20)
        if r.status_code == 200:
            return
        sha = self.s.get(self._url(f"git/ref/heads/{self.base}"), timeout=20).json()["object"]["sha"]
        self.s.post(self._url("git/refs"), json={"ref": f"refs/heads/{self.branch}", "sha": sha}, timeout=20).raise_for_status()

    def list(self, prefix=""):
        r = self.s.get(self._url(f"contents/{DIR}"), params={"ref": self.branch}, timeout=20)
        if r.status_code != 200:
            return []
        return [f["name"] for f in r.json() if f["name"].startswith(prefix) and f["name"].endswith(".json")]

    def get(self, name, dir=DIR):
        r = self.s.get(self._url(f"contents/{dir}/{name}"), params={"ref": self.branch}, timeout=20)
        if r.status_code != 200:
            return None
        return base64.b64decode(r.json()["content"])

    def put(self, name, data: bytes, dir=DIR):
        """Create/update file. Skips if unchanged."""
        self._ensure_branch()
        path = self._url(f"contents/{dir}/{name}")
        cur = self.s.get(path, params={"ref": self.branch}, timeout=20)
        body = {"message": f"data: parsed {name} [skip ci]", "branch": self.branch,
                "content": base64.b64encode(data).decode()}
        if cur.status_code == 200:
            if base64.b64decode(cur.json()["content"]) == data:
                return False
            body["sha"] = cur.json()["sha"]
        self.s.put(path, json=body, timeout=30).raise_for_status()
        return True


class PublicStore:
    """Read-only view of the data branch of a public repo; no token, no API rate limit."""
    readonly = True

    def __init__(self, repo=REPO, branch="parsed-data", session=None):
        self.base = f"https://raw.githubusercontent.com/{repo}/{branch}"
        self.s = session or requests.Session()

    def list(self, prefix=""):  # raw URLs cannot be listed: offer the known names for a year
        return [f"{prefix}{x}.json" for x in ("", "_detail", "_exp", "_bonds")] if prefix else []

    def get(self, name, dir=DIR):
        r = self.s.get(f"{self.base}/{dir}/{name}", timeout=20)
        return r.content if r.status_code == 200 else None

    def put(self, name, data: bytes, dir=DIR):
        return False


def make(token):
    return Store(token) if token else None


def merge(name: str, old: bytes | None, new: bytes) -> bytes:
    """Newer data wins, but a run that got fewer documents never erases tables saved earlier."""
    if not old:
        return new
    a, b = json.loads(old), json.loads(new)
    if name.endswith("_detail.json"):
        out = {**a, **{k: v for k, v in b.items() if v or k not in a}}
        if "errors" not in b:
            out.pop("errors", None)
        return old if out == a else json.dumps(out).encode()
    if len(b.get("missing", [])) > len(a.get("missing", [])):
        return old
    return new


def merge_dirs(src: Path, dest: Path, years) -> list:
    """Yearly job: merge {year}.json and {year}_detail.json from src into dest. Returns names written."""
    done = []
    dest.mkdir(parents=True, exist_ok=True)
    for y in years:
        for n in (f"{y}.json", f"{y}_detail.json"):
            if (src / n).exists():
                old = (dest / n).read_bytes() if (dest / n).exists() else None
                (dest / n).write_bytes(merge(n, old, (src / n).read_bytes()))
                done.append(n)
    return done


def pull(store, year, dest: Path, refresh=False):
    """Copy saved {year}*.json from the data branch into dest. Returns names pulled.
    refresh=True also updates files already there (Budget week: documents arrive over several days)."""
    got = []
    try:
        for n in store.list(str(year)):
            have = (dest / n).read_bytes() if (dest / n).exists() else None
            if have is None or refresh:
                b = store.get(n)
                b = merge(n, have, b) if b else None
                if b and b != have:
                    dest.mkdir(parents=True, exist_ok=True)
                    (dest / n).write_bytes(b)
                    got.append(n)
    except Exception:
        pass
    return got


def push(store, year, src: Path):
    """Save {year}*.json from src to the data branch. Never raises. Returns names saved."""
    done = []
    try:
        for p in sorted(src.glob(f"{year}*.json")):
            json.loads(p.read_text())  # sanity
            if store.put(p.name, p.read_bytes()):
                done.append(p.name)
    except Exception:
        pass
    return done


def ready(store, year, dirs) -> bool:
    """Is this Budget's data available, locally or on the data branch?"""
    if any((Path(d) / "parsed" / f"{year}.json").exists() for d in dirs):
        return True
    try:
        return bool(store and store.get(f"{year}.json"))
    except Exception:
        return False


def pull_accounts(store, dest: Path) -> bool:
    """Fetch the monthly accounts (cga.json) saved by the monthly fetch job. Never raises."""
    try:
        b = store.get("cga.json")
        if b and "ytd" in json.loads(b):
            dest.mkdir(parents=True, exist_ok=True)
            (dest / "cga.json").write_bytes(b)
            return True
    except Exception:
        pass
    return False


def pull_speech(store, year, data: Path) -> bool:
    """Fetch speech text saved by the auto-fetch job (data/speech/<year>.txt on the data branch)."""
    dest = data / "speech" / f"{year}.txt"
    if dest.exists():
        return True
    try:
        b = store.get(f"{year}.txt", dir="data/speech")
        if b:
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(b)
            return True
    except Exception:
        pass
    return False


if __name__ == "__main__":  # python -m budget.persist SRC DEST YEAR...
    print("saved", merge_dirs(Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3:]))
