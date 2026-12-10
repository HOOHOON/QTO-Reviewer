"""
Git Releases & Branch Auto-Updater (Runs once on startup).
Developers upload the latest version to their GitHub repository (either by
pushing to main/master or tagging a Release vX.Y.Z); end-users NEVER configure
anything and NEVER need Git installed. On app launch, the program checks once
for updates and automatically pulls safe code-only files while preserving all
user caches, outputs, AI settings, and custom rule packs.
"""
import io
import json
import os
import re
import shutil
import tempfile
import threading
import urllib.error
import urllib.request
import zipfile
from typing import Any, Dict, List, Optional, Tuple

WORKSPACE_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VERSION_FILE = os.path.join(WORKSPACE_ROOT, "VERSION")
CONFIG_FILE = os.path.join(WORKSPACE_ROOT, "update_config.json")
LOCAL_SECRET_FILE = os.path.join(WORKSPACE_ROOT, ".qto_cache", "update_secret.json")
INSTALLED_COMMIT_FILE = os.path.join(WORKSPACE_ROOT, ".qto_cache", "installed_commit.txt")

# Process-level state so startup check runs strictly ONCE per app launch
_STARTUP_CHECK_DONE = False
_STARTUP_THREAD_STARTED = False
_STARTUP_EVENT = threading.Event()
_STARTUP_RESULT: Dict[str, Any] = {
    "checked": False,
    "configured": False,
    "updated": False,
    "update_available": False,
    "current_version": "",
    "latest_version": "",
    "message": "",
    "error": "",
}

# Whitelist of code files/folders updated during auto-update.
# NEVER touches .qto_cache/, output/, sample*/, update_config.json, or custom rules!
SAFE_UPDATE_FILES = (
    "QTO_Reviewer.exe",
    "run_review.py",
    "requirements.txt",
    "VERSION",
    "CHANGELOG.md",
    "README.md",
    "README_사용법.md",
)
SAFE_UPDATE_DIRS = (
    "qto_reviewer",
    "docs",
)


def get_current_version() -> str:
    if os.path.exists(VERSION_FILE):
        try:
            with open(VERSION_FILE, "r", encoding="utf-8") as fp:
                v = fp.read().strip()
                if v:
                    return v.lstrip("vV")
        except Exception:
            pass
    return "2.1.0"


def parse_semver(ver: str) -> Tuple[Tuple[int, ...], int, str]:
    """
    Parse SemVer into (core_tuple, is_release_flag, prerelease_str).
    Ensures stable releases ALWAYS rank newer than prereleases of the same core version
    (e.g., 2.7.2 > 2.7.2-rc1 > 2.7.2-beta.1 > 2.7.2-alpha.1).
    """
    s = str(ver or "").strip().lstrip("vV")
    s = s.split("+", 1)[0]  # strip build metadata
    if "-" in s:
        core_part, pre_part = s.split("-", 1)
        is_stable = 0
    else:
        core_part, pre_part = s, ""
        is_stable = 1
    nums = re.findall(r"\d+", core_part)
    core = tuple(int(x) for x in nums[:4]) if nums else (0,)
    return (core, is_stable, pre_part.lower())


def is_newer_version(latest: str, current: str) -> bool:
    a_core, a_stable, a_pre = parse_semver(latest)
    b_core, b_stable, b_pre = parse_semver(current)
    max_len = max(len(a_core), len(b_core))
    a_pad = a_core + (0,) * (max_len - len(a_core))
    b_pad = b_core + (0,) * (max_len - len(b_core))
    if a_pad != b_pad:
        return a_pad > b_pad
    if a_stable != b_stable:
        return a_stable > b_stable
    return a_pre > b_pre


def _read_installed_commit() -> str:
    if os.path.exists(INSTALLED_COMMIT_FILE):
        try:
            with open(INSTALLED_COMMIT_FILE, "r", encoding="utf-8") as fp:
                return fp.read().strip()
        except Exception:
            pass
    return ""


def _write_installed_commit(sha: str) -> None:
    if not sha:
        return
    try:
        os.makedirs(os.path.dirname(INSTALLED_COMMIT_FILE), exist_ok=True)
        with open(INSTALLED_COMMIT_FILE, "w", encoding="utf-8") as fp:
            fp.write(sha.strip())
    except Exception:
        pass


def load_update_config() -> Dict[str, Any]:
    cfg: Dict[str, Any] = {
        "github_repo": "",
        "github_branch": "",
        "manifest_url": "",
        "release_page_url": "",
        "auto_check_on_start": True,
        "auto_apply_on_start": False,
        "token": "",
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as fp:
                cfg.update(json.load(fp))
        except Exception:
            pass
    if os.path.exists(LOCAL_SECRET_FILE):
        try:
            with open(LOCAL_SECRET_FILE, "r", encoding="utf-8") as fp:
                sec = json.load(fp)
                if sec.get("token"):
                    cfg["token"] = sec["token"]
        except Exception:
            pass
    return cfg


def save_update_config(data: Dict[str, Any]) -> Dict[str, Any]:
    cur = load_update_config()
    pub_keys = (
        "github_repo",
        "github_branch",
        "manifest_url",
        "release_page_url",
        "auto_check_on_start",
        "auto_apply_on_start",
    )
    pub = {k: cur.get(k) for k in pub_keys}
    for k in pub_keys:
        if k in data:
            v = data[k]
            pub[k] = v if isinstance(v, bool) else ("" if v is None else str(v).strip())
    with open(CONFIG_FILE, "w", encoding="utf-8") as fp:
        json.dump(pub, fp, ensure_ascii=False, indent=2)

    if "token" in data:
        tok_str = "" if data["token"] is None else str(data["token"]).strip()
        if not tok_str.startswith("****"):
            os.makedirs(os.path.dirname(LOCAL_SECRET_FILE), exist_ok=True)
            with open(LOCAL_SECRET_FILE, "w", encoding="utf-8") as fp:
                json.dump({"token": tok_str}, fp, ensure_ascii=False, indent=2)
    return load_update_config()


def mask_update_config(cfg: Dict[str, Any]) -> Dict[str, Any]:
    out = dict(cfg)
    tok = out.get("token", "")
    out["token"] = ("****" + tok[-4:]) if len(tok) > 6 else ("****" if tok else "")
    out["current_version"] = get_current_version()
    return out


def _normalize_github_repo(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return ""
    s = re.sub(r"^https?://github\.com/", "", s, flags=re.I)
    s = re.sub(r"\.git$", "", s, flags=re.I)
    return s.strip("/")


def _http_get_json(url: str, token: str = "", timeout: int = 4) -> Dict[str, Any]:
    headers = {"User-Agent": "QTO-Reviewer-Updater/2.2", "Accept": "application/json"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _http_get_text(url: str, token: str = "", timeout: int = 4) -> str:
    headers = {"User-Agent": "QTO-Reviewer-Updater/2.2"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="ignore").strip()


def _check_github_release_redirect(gh_repo: str, timeout: int) -> Optional[Tuple[str, str, str]]:
    """
    Rate-limit-free check via https://github.com/{repo}/releases/latest redirect.
    Works on shared office IPs even when api.github.com returns 403 rate limit!
    Returns (version, release_url, download_url) or None.
    """
    req = urllib.request.Request(
        f"https://github.com/{gh_repo}/releases/latest",
        headers={"User-Agent": "QTO-Reviewer-Updater/2.2"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        final_url = resp.geturl()
    m = re.search(r"/releases/tag/([^/?#]+)$", final_url)
    if not m:
        return None
    raw_tag = m.group(1)
    ver = raw_tag.lstrip("vV")
    # Use lightweight tag source ZIP (~120KB) for fast 1-second in-app code updates
    # (preserves bundled runtime/ & QTO_Reviewer.exe without re-downloading 126MB!)
    dl_url = f"https://github.com/{gh_repo}/archive/refs/tags/{raw_tag}.zip"
    return ver, final_url, dl_url


def _check_github_branch(
    gh_repo: str,
    branch_hint: str,
    current: str,
    token: str,
    timeout: int,
) -> Optional[Dict[str, Any]]:
    """
    Rate-limit-free check of the branch VERSION file via raw.githubusercontent.com,
    plus optional commit SHA detection via GitHub API (gracefully ignored on 403 rate limit).
    """
    candidates = [branch_hint] if branch_hint else ["main", "master"]
    for br in candidates:
        remote_ver = ""
        try:
            raw_ver = _http_get_text(
                f"https://raw.githubusercontent.com/{gh_repo}/{br}/VERSION",
                token=token,
                timeout=timeout,
            )
            if raw_ver and len(raw_ver) < 32:
                remote_ver = raw_ver.lstrip("vV").strip()
        except urllib.error.HTTPError as he:
            if he.code == 404:
                continue
            raise

        # Optional commit SHA check (never fails the update check on 403 rate limit!)
        remote_sha = ""
        commit_msg = ""
        try:
            commit_data = _http_get_json(
                f"https://api.github.com/repos/{gh_repo}/commits/{br}",
                token=token,
                timeout=min(timeout, 3),
            )
            remote_sha = str(commit_data.get("sha") or "").strip()
            commit_msg = str(((commit_data.get("commit") or {}).get("message") or "")).splitlines()[0][:120]
        except Exception:
            pass

        if not remote_ver and not remote_sha:
            continue

        eff_ver = remote_ver or current
        local_sha = _read_installed_commit()
        ver_newer = is_newer_version(eff_ver, current)
        sha_changed = bool(local_sha and remote_sha and local_sha != remote_sha)
        if not local_sha and remote_sha and not ver_newer:
            _write_installed_commit(remote_sha)

        return {
            "latest_version": eff_ver,
            "commit_sha": remote_sha,
            "branch": br,
            "release_url": f"https://github.com/{gh_repo}/commits/{br}",
            "download_url": f"https://github.com/{gh_repo}/archive/refs/heads/{br}.zip",
            "notes": commit_msg,
            "update_available": ver_newer or sha_changed,
        }
    return None


def check_for_updates(timeout: int = 4) -> Dict[str, Any]:
    """
    Check configured GitHub repository (rate-limit-free Releases redirect + main/master VERSION)
    or custom manifest_url (HTTP or local/NAS path) for a newer version.
    Never raises; returns clean status dict even when offline or behind shared office IP.
    """
    current = get_current_version()
    cfg = load_update_config()
    gh_repo = _normalize_github_repo(cfg.get("github_repo") or "")
    gh_branch = (cfg.get("github_branch") or "").strip()
    manifest_url = (cfg.get("manifest_url") or "").strip()
    token = (cfg.get("token") or "").strip()

    base: Dict[str, Any] = {
        "configured": bool(gh_repo or manifest_url),
        "update_available": False,
        "current_version": current,
        "latest_version": current,
        "commit_sha": "",
        "release_url": cfg.get("release_page_url") or (f"https://github.com/{gh_repo}/releases" if gh_repo else ""),
        "download_url": "",
        "notes": "",
        "error": "",
    }
    if not base["configured"]:
        return base

    try:
        if manifest_url:
            if manifest_url.lower().startswith(("http://", "https://")):
                data = _http_get_json(manifest_url, token=token, timeout=timeout)
            else:
                with open(manifest_url, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
            latest = str(data.get("version", current)).lstrip("vV")
            base["latest_version"] = latest
            base["release_url"] = str(data.get("release_url") or base["release_url"])
            base["download_url"] = str(data.get("download_url") or "")
            base["notes"] = str(data.get("notes") or "")[:600]
            base["update_available"] = is_newer_version(latest, current)
            return base

        # 1) Rate-limit-free GitHub Releases redirect check
        try:
            rel = _check_github_release_redirect(gh_repo, timeout=timeout)
            if rel:
                rel_ver, rel_url, rel_dl = rel
                if is_newer_version(rel_ver, current):
                    base["latest_version"] = rel_ver
                    base["release_url"] = rel_url
                    base["download_url"] = rel_dl
                    base["update_available"] = True
                    return base
        except Exception:
            pass

        # 2) Rate-limit-free Git branch check (raw VERSION + optional commit SHA)
        br_info = _check_github_branch(gh_repo, gh_branch, current, token, timeout)
        if br_info:
            base.update(br_info)
        return base
    except Exception as exc:
        base["error"] = f"업데이트 확인 건너뜀 (오프라인 또는 저장소 연결 불가): {type(exc).__name__}"
        return base


_MAX_UPDATE_ZIP_BYTES = 250 * 1024 * 1024  # 250 MB safety cap


def _is_allowed_update_url(url: str, cfg: Dict[str, Any]) -> Tuple[bool, bool]:
    """
    Validate that update download_url comes strictly from configured github_repo or manifest_url.
    Returns (is_allowed, allow_auth_token).
    """
    u = (url or "").strip()
    if not u:
        return (False, False)
    gh_repo = _normalize_github_repo(cfg.get("github_repo") or "")
    manifest_url = (cfg.get("manifest_url") or "").strip()

    if u.lower().startswith(("http://", "https://")):
        import urllib.parse

        parsed = urllib.parse.urlparse(u)
        host = (parsed.hostname or "").lower()
        path_low = (parsed.path or "").lower()
        if gh_repo:
            repo_low = gh_repo.lower()
            if parsed.scheme == "https" and (
                (host == "github.com" and path_low.startswith(f"/{repo_low}/"))
                or (host == "api.github.com" and path_low.startswith(f"/repos/{repo_low}/"))
                or (host == "codeload.github.com" and path_low.startswith(f"/{repo_low}/"))
                or host == "objects.githubusercontent.com"
            ):
                send_tok = host in ("github.com", "api.github.com", "codeload.github.com")
                return (True, send_tok)
        if manifest_url and manifest_url.lower().startswith(("http://", "https://")):
            mp = urllib.parse.urlparse(manifest_url)
            if host == (mp.hostname or "").lower() and parsed.scheme == mp.scheme:
                return (True, True)
        return (False, False)

    # Local / NAS path is allowed ONLY when manifest_url itself is configured (e.g. internal NAS / isolated test)
    if manifest_url:
        try:
            if manifest_url.lower().startswith(("http://", "https://")):
                return (False, False)
            with open(manifest_url, "r", encoding="utf-8") as fp:
                mdata = json.load(fp)
            if str(mdata.get("download_url") or "").strip() == u:
                return (True, False)
        except Exception:
            pass
    return (False, False)


def _safe_extract_update_zip(raw_zip: bytes, tmpdir: str) -> None:
    """Extract update ZIP safely while blocking Zip-Slip and zip bombs."""
    base_abs = os.path.abspath(tmpdir)
    total_uncomp = 0
    with zipfile.ZipFile(io.BytesIO(raw_zip)) as zf:
        infos = zf.infolist()
        if len(infos) > 5000:
            raise RuntimeError("업데이트 압축 파일 항목 수가 비정상적으로 많습니다.")
        for info in infos:
            if info.is_dir():
                continue
            total_uncomp += info.file_size
            if total_uncomp > 500 * 1024 * 1024:
                raise RuntimeError("업데이트 압축 해제 용량이 허용 한도를 초과했습니다.")
            norm = os.path.normpath(info.filename).lstrip("\\/")
            if not norm or norm.startswith("..") or os.path.isabs(norm) or (os.name == "nt" and ":" in norm):
                continue
            dst = os.path.abspath(os.path.join(base_abs, norm))
            try:
                if os.path.commonpath([base_abs, dst]) != base_abs:
                    continue
            except ValueError:
                continue
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with zf.open(info, "r") as src_f, open(dst, "wb") as out_f:
                shutil.copyfileobj(src_f, out_f, length=256 * 1024)


def apply_release_zip_update(download_url: Optional[str] = None, commit_sha: str = "") -> Dict[str, Any]:
    """
    Download latest release/branch ZIP (from configured repo/manifest ONLY) and safely overwrite ONLY
    whitelisted application code files with backup/rollback. Preserves .qto_cache/, output/,
    update_config.json, and any user-created custom rule packs!
    """
    global _STARTUP_RESULT
    info = check_for_updates(timeout=10) if not download_url else {}
    url = (download_url or info.get("download_url") or "").strip()
    sha = commit_sha or info.get("commit_sha", "")
    if not url:
        raise RuntimeError("자동 업데이트 ZIP 다운로드 주소를 찾지 못했습니다.")

    cfg = load_update_config()
    allowed, allow_tok = _is_allowed_update_url(url, cfg)
    if not allowed:
        raise RuntimeError("허용되지 않은 업데이트 주소입니다. 설정된 공식 저장소에서만 업데이트할 수 있습니다.")
    token = (cfg.get("token") or "").strip() if allow_tok else ""

    if url.lower().startswith(("http://", "https://")):
        headers = {"User-Agent": "QTO-Reviewer-Updater/2.3"}
        if token:
            headers["Authorization"] = f"Bearer {token}"
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=60) as resp:
            chunks = []
            read_total = 0
            while True:
                buf = resp.read(256 * 1024)
                if not buf:
                    break
                read_total += len(buf)
                if read_total > _MAX_UPDATE_ZIP_BYTES:
                    raise RuntimeError("업데이트 파일 크기가 허용 한도를 초과했습니다.")
                chunks.append(buf)
            raw_zip = b"".join(chunks)
    else:
        if os.path.getsize(url) > _MAX_UPDATE_ZIP_BYTES:
            raise RuntimeError("업데이트 파일 크기가 허용 한도를 초과했습니다.")
        with open(url, "rb") as fp:
            raw_zip = fp.read()

    updated_files: List[str] = []
    with tempfile.TemporaryDirectory(prefix="qto_upd_") as tmpdir:
        extract_dir = os.path.join(tmpdir, "extract")
        backup_dir = os.path.join(tmpdir, "backup")
        os.makedirs(extract_dir, exist_ok=True)
        os.makedirs(backup_dir, exist_ok=True)

        _safe_extract_update_zip(raw_zip, extract_dir)
        # Handle GitHub zipball/branch-archive single root folder
        src_root = extract_dir
        entries = [e for e in os.listdir(extract_dir) if not e.startswith("__MACOSX")]
        if len(entries) == 1 and os.path.isdir(os.path.join(extract_dir, entries[0])):
            cand = os.path.join(extract_dir, entries[0])
            if os.path.exists(os.path.join(cand, "qto_reviewer")):
                src_root = cand

        # Build deterministic copy plan: SAFE_UPDATE_DIRS first, then SAFE_UPDATE_FILES, with VERSION strictly LAST!
        copy_plan: List[Tuple[str, str, str, bool]] = []  # (src, dst, rel_label, ignore_perm_err)
        for dname in SAFE_UPDATE_DIRS:
            sd = os.path.join(src_root, dname)
            if not os.path.isdir(sd):
                continue
            for root, _, files in os.walk(sd):
                rel = os.path.relpath(root, src_root)
                for fn in files:
                    sp = os.path.join(root, fn)
                    dp = os.path.join(WORKSPACE_ROOT, rel, fn)
                    copy_plan.append((sp, dp, os.path.join(rel, fn), False))

        version_item: Optional[Tuple[str, str, str, bool]] = None
        for fn in SAFE_UPDATE_FILES:
            sp = os.path.join(src_root, fn)
            if os.path.isfile(sp):
                dp = os.path.join(WORKSPACE_ROOT, fn)
                item = (sp, dp, fn, fn.lower().endswith(".exe"))
                if fn == "VERSION":
                    version_item = item
                else:
                    copy_plan.append(item)
        if version_item is not None:
            copy_plan.append(version_item)

        backed_up: List[Tuple[str, str, bool]] = []  # (dst, backup_path, existed_before)
        try:
            for sp, dp, rel_lbl, ignore_perm in copy_plan:
                os.makedirs(os.path.dirname(dp), exist_ok=True)
                existed = os.path.isfile(dp)
                bp = os.path.join(backup_dir, rel_lbl)
                if existed:
                    os.makedirs(os.path.dirname(bp), exist_ok=True)
                    shutil.copy2(dp, bp)
                try:
                    shutil.copy2(sp, dp)
                    backed_up.append((dp, bp, existed))
                    updated_files.append(rel_lbl)
                except PermissionError:
                    if ignore_perm:
                        continue
                    raise
        except Exception:
            # Roll back modified files on partial failure
            for dp, bp, existed in reversed(backed_up):
                try:
                    if existed and os.path.isfile(bp):
                        shutil.copy2(bp, dp)
                    elif not existed and os.path.isfile(dp):
                        os.remove(dp)
                except Exception:
                    pass
            raise

    if sha:
        _write_installed_commit(sha)
    else:
        # Clear stale branch commit SHA after tag-based release update so next launch doesn't loop!
        try:
            if os.path.exists(INSTALLED_COMMIT_FILE):
                os.remove(INSTALLED_COMMIT_FILE)
        except OSError:
            pass

    new_ver = get_current_version()
    if isinstance(_STARTUP_RESULT, dict):
        _STARTUP_RESULT["update_available"] = False
        _STARTUP_RESULT["updated"] = True
        _STARTUP_RESULT["current_version"] = new_ver
        _STARTUP_RESULT["latest_version"] = new_ver

    return {
        "ok": True,
        "new_version": new_ver,
        "updated_file_count": len(updated_files),
        "message": f"v{new_ver} 업데이트 완료 ({len(updated_files)}개 파일 반영). 프로그램을 닫고 다시 실행하면 새 버전이 적용됩니다.",
    }


def run_startup_auto_update_once(timeout: int = 4, force: bool = False) -> Dict[str, Any]:
    """
    Run Git update check STRICTLY ONCE on app startup (notify-only by default).
    - Never blocks offline startup (fast timeout, never raises).
    - Never overwrites files automatically unless auto_apply_on_start is explicitly True;
      users click the [⚡ 업데이트하기] button in the UI only when they want to update.
    - Protects developer working trees containing a `.git` folder from accidental overwrite.
    """
    global _STARTUP_CHECK_DONE, _STARTUP_RESULT
    if _STARTUP_CHECK_DONE and not force:
        return dict(_STARTUP_RESULT)

    _STARTUP_CHECK_DONE = True
    cur_ver = get_current_version()
    cfg = load_update_config()
    if not cfg.get("auto_check_on_start", True):
        _STARTUP_RESULT = {
            "checked": True,
            "configured": False,
            "updated": False,
            "update_available": False,
            "current_version": cur_ver,
            "latest_version": cur_ver,
            "message": "",
            "error": "",
        }
        _STARTUP_EVENT.set()
        return dict(_STARTUP_RESULT)

    info = check_for_updates(timeout=timeout)
    res: Dict[str, Any] = {
        "checked": True,
        "configured": bool(info.get("configured")),
        "updated": False,
        "update_available": bool(info.get("update_available")),
        "current_version": cur_ver,
        "latest_version": info.get("latest_version", cur_ver),
        "commit_sha": info.get("commit_sha", ""),
        "release_url": info.get("release_url", ""),
        "download_url": info.get("download_url", ""),
        "notes": info.get("notes", ""),
        "message": "",
        "error": info.get("error", ""),
    }

    is_dev_git_repo = os.path.isdir(os.path.join(WORKSPACE_ROOT, ".git"))
    if res["update_available"] and res["download_url"] and cfg.get("auto_apply_on_start", False) and not is_dev_git_repo:
        try:
            applied = apply_release_zip_update(
                download_url=res["download_url"],
                commit_sha=info.get("commit_sha", ""),
            )
            res["updated"] = True
            res["update_available"] = False
            res["current_version"] = applied["new_version"]
            res["latest_version"] = applied["new_version"]
            res["message"] = f"최신 버전 v{applied['new_version']}을(를) Git에서 자동으로 받아 적용했습니다."
        except Exception as exc:
            res["error"] = f"자동 업데이트 적용 실패: {type(exc).__name__}"

    _STARTUP_RESULT = res
    _STARTUP_EVENT.set()
    return dict(_STARTUP_RESULT)


def start_startup_update_check_async(timeout: int = 4) -> None:
    """Kick off the 1-time startup update check in a daemon thread so the GUI opens instantly."""
    global _STARTUP_THREAD_STARTED
    if _STARTUP_CHECK_DONE or _STARTUP_THREAD_STARTED:
        return
    _STARTUP_THREAD_STARTED = True

    def _worker():
        try:
            run_startup_auto_update_once(timeout=timeout)
        except Exception:
            _STARTUP_EVENT.set()

    threading.Thread(target=_worker, daemon=True).start()


def wait_for_startup_update_status(timeout: float = 5.0) -> Dict[str, Any]:
    """Wait briefly for the 1-time startup check thread if it is still running; never triggers extra network checks."""
    if _STARTUP_THREAD_STARTED and not _STARTUP_EVENT.is_set():
        _STARTUP_EVENT.wait(timeout=timeout)
    return dict(_STARTUP_RESULT)


def get_startup_update_status() -> Dict[str, Any]:
    return dict(_STARTUP_RESULT)
