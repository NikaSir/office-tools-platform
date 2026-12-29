"""Generate a channel-specific delta from two verified Office Tools Portable ZIPs."""
from __future__ import annotations
import argparse
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import tempfile
import zipfile

ROOT = "Office Tools/"
DENIED = {"config", "runtime", "logs", "updates", "backups", "portable", "libraries"}
VERSION = re.compile(r"\d+\.\d+\.\d+(?:-beta\d+)?\Z")
SHA = re.compile(r"[0-9a-f]{64}\Z")
MAX_BYTES = 128 * 1024 * 1024

def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()

def demand(ok, message):
    if not ok:
        raise ValueError(message)

def channel(version):
    demand(isinstance(version, str) and VERSION.fullmatch(version), "Invalid release version")
    return "beta" if "-beta" in version else "stable"

def version_key(version):
    channel(version)
    core, _, beta = version.partition("-beta")
    return (*map(int, core.split(".")), int(beta or 0))

LEGACY_LAYOUT = "legacy-flat-0.1.1"
LEGACY_ROOT_ITEMS = {"BUILD-MANIFEST.json", "CODE_REVIEW_beta038.md", "LICENSE", "OfficeLauncher.exe",
                     "OfficeLauncher.exe.config", "README.md", "README_ИСПЫТАНИЯ.txt", "RELEASE_NOTES.md",
                     "ROADMAP-v1.1.md", "SHA256SUMS.txt"}

def read_package(path: Path, expected_digest: str, expected_version: str, expected_head: str, layout="portable"):
    demand(layout in {"portable", LEGACY_LAYOUT}, "Unsupported archive layout")
    legacy = layout == LEGACY_LAYOUT
    demand(not legacy or expected_version == "0.1.1", "Legacy flat layout is restricted to the verified previous stable 0.1.1")

    raw = path.read_bytes()
    demand(len(raw) <= MAX_BYTES and SHA.fullmatch(expected_digest or "") and digest(raw) == expected_digest, "Portable SHA-256 mismatch")
    files, seen = {}, set()
    with zipfile.ZipFile(path) as archive:
        demand(sum(i.file_size for i in archive.infolist()) <= MAX_BYTES, "Portable expanded size exceeds limit")
        for entry in archive.infolist():
            name = entry.filename.replace("\\", "/")
            directory = name.endswith("/")
            if directory:
                demand(entry.file_size == 0, "Invalid directory in ZIP")
                name = name[:-1]
            parts = name.split("/")
            demand(not name.startswith("/") and not any(p in {"", ".", ".."} or ":" in p or p[-1:] in {" ", "."} or any(ord(c)<32 for c in p) for p in parts), "Invalid ZIP path")
            demand(name.casefold() not in seen and (entry.external_attr >> 16) & 0o170000 != 0o120000, "Duplicate or symbolic-link ZIP path")
            if legacy:
                demand(parts[0] in {"Apps","Extensions"} or (len(parts)==1 and name in LEGACY_ROOT_ITEMS), "Unexpected legacy vendor item")
                name = ROOT + name
                parts = name.split("/")
            else:
                demand(name in {"README_РУС.txt", "SHA256SUMS.txt", ROOT.rstrip("/")} or name.startswith(ROOT), "Unexpected Portable root item")
            demand(not (name.startswith(ROOT) and parts[1].casefold() in DENIED), "User/runtime paths are not release files")
            if directory:
                continue
            seen.add(name.casefold())
            files[name] = archive.read(entry)
    for prefix in ((ROOT,) if legacy else ("", ROOT)):
        index = prefix + "SHA256SUMS.txt"
        entries = {}
        for line in files[index].decode("utf-8-sig").splitlines():
            if not line.strip():
                continue
            sha, local = line.split("  ", 1)
            key = prefix + local
            demand(key not in entries and SHA.fullmatch(sha), "Invalid or duplicate manifest entry")
            entries[key] = sha
        actual = {k:digest(v) for k,v in files.items() if k.startswith(prefix) and k != index}
        demand(entries == actual, "Portable SHA256SUMS differs from actual bytes")
    manifest = json.loads(files[ROOT + "BUILD-MANIFEST.json"].decode("utf-8-sig"))
    demand(manifest["bundle"] == expected_version, "Wrong Portable base/target version")
    components = [c for c in manifest["components"] if c.get("repo") == "office-tools-platform"]
    demand(len(components) == 1 and components[0]["head"] == expected_head, "Wrong Portable source revision")
    return files

def build(base, target, out, *, base_sha, target_sha, base_version, target_version, base_head, target_head, base_layout="portable"):
    stage = channel(target_version)
    demand(channel(base_version) == stage and version_key(base_version) < version_key(target_version), "Update requires an earlier version of the same channel")
    old = read_package(base, base_sha, base_version, base_head, base_layout)
    new = read_package(target, target_sha, target_version, target_head)
    changed = {k:v for k,v in new.items() if old.get(k) != v}
    removed = sorted(old.keys() - new.keys())
    manifest = {
        "format": "OfficeToolsIncrementalUpdate/1",
        "channel": stage, "base_version": base_version, "target_version": target_version,
        "base_archive_sha256": base_sha, "base_layout": base_layout, "target_portable_sha256": target_sha,
        "base_head": base_head, "target_head": target_head,
        "base_build_manifest_sha256": digest(old[ROOT+"BUILD-MANIFEST.json"]),
        "target_build_manifest_sha256": digest(new[ROOT+"BUILD-MANIFEST.json"]),
        "changed_files": [{"path": p, "old_sha256": digest(old[p]) if p in old else None, "new_sha256": digest(v), "bytes":len(v)} for p,v in sorted(changed.items())],
        "removed_vendor_files": [{"path":p,"old_sha256":digest(old[p])} for p in removed],
        "unchanged_files": len(new)-len(changed),
    }
    if base_layout == "portable":
        manifest["base_portable_sha256"] = base_sha
    instructions = f"""Office Tools — обновление {base_version} → {target_version}
Только для точной базовой версии из UPDATE-MANIFEST.json. Если версия/хеш не совпали — остановитесь и используйте полный комплект в отдельной папке.
1. Закройте Outlook, Word, Launcher, Agenda и Mail Ticker штатно. Сохраните резервную копию папки Office Tools и настроек.
2. Распакуйте этот ZIP отдельно. Сверьте SHA-256 Office Tools/BUILD-MANIFEST.json с base_build_manifest_sha256, затем старые и новые хеши всех изменяемых файлов. Для новых файлов убедитесь, что путь не занят пользовательским файлом. При любом расхождении остановитесь; не заменяйте пользовательские WAV.
3. Скопируйте только изменённые файлы из Office Tools/ в существующую папку Office Tools в системных «Документах». Удаляйте только явно перечисленные removed_vendor_files после проверки их исходных хешей и резервирования; если список пуст, ничего не удаляйте. Config, Runtime, Logs и пользовательские данные не входят в пакет.
4. Запустите Launcher. При изменении надстройки обновите Office Tools Add-in штатно через «Расширения» при закрытых Outlook и Word. Проверьте версии и нужные функции. Для отката восстановите резервную папку и штатную предыдущую надстройку.
"""
    out.parent.mkdir(parents=True, exist_ok=True)
    demand(not out.exists(), "Refuse to replace an existing update archive")
    def write(z, name, data):
        info = zipfile.ZipInfo(name, date_time=(1980,1,1,0,0,0))
        info.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(info, data, compresslevel=9)
    with zipfile.ZipFile(out, "x") as z:
        for p,v in sorted(changed.items()):
            write(z,p,v)
        write(z, "UPDATE-MANIFEST.json", (json.dumps(manifest,ensure_ascii=False,indent=2)+"\n").encode())
        write(z, "UPDATE-README_RU.txt", instructions.encode("utf-8-sig"))
    # Independent readback: exact payload and exact transformation of verified base.
    with zipfile.ZipFile(out) as z:
        demand(z.testzip() is None, "Update ZIP CRC failure")
        m = json.loads(z.read("UPDATE-MANIFEST.json"))
        demand(m == manifest and set(z.namelist()) == set(changed)|{"UPDATE-MANIFEST.json","UPDATE-README_RU.txt"}, "Update contents mismatch")
        recreated = dict(old)
        for record in m["changed_files"]:
            p = record["path"]
            data = z.read(p)
            demand((digest(recreated[p]) if p in recreated else None) == record["old_sha256"] and digest(data) == record["new_sha256"] and recreated.get(p) != data, "Update delta hash or unchanged-file violation")
            recreated[p] = data
        for record in m["removed_vendor_files"]:
            p = record["path"]
            demand(digest(recreated[p]) == record["old_sha256"], "Removed file hash mismatch")
            del recreated[p]
        demand(recreated == new, "Delta does not reproduce target Portable")
    print(f"Verified update: {len(changed)} changed, {len(new)-len(changed)} unchanged, {len(removed)} removed; SHA-256 {digest(out.read_bytes())}")
    return manifest

def restore_baseline(inputs, parts, destination):
    demand(isinstance(parts, list) and 0 < len(parts) <= 1024, "Invalid baseline part list")
    total = 0
    with destination.open("xb") as out:
        for i, record in enumerate(parts):
            expected = f"baseline/previous-portable.part{i:02d}"
            demand(record["path"] == expected, "Unexpected baseline part name or sequence")
            raw = (inputs / expected).read_bytes()
            demand(SHA.fullmatch(record["sha256"]) and digest(raw) == record["sha256"], "Baseline part SHA-256 mismatch")
            total += len(raw)
            demand(total <= MAX_BYTES, "Baseline archive size exceeds limit")
            out.write(raw)

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--lock",type=Path,required=True)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--base",type=Path)
    group.add_argument("--inputs",type=Path)
    parser.add_argument("--target",type=Path,required=True)
    parser.add_argument("--trial-base",action="store_true",help="Use the explicitly pinned previous trial artifact, not a release")
    parser.add_argument("--target-head",required=True)
    parser.add_argument("--output",type=Path,required=True)
    args = parser.parse_args()
    lock = json.loads(args.lock.read_text(encoding="utf-8-sig"))
    base = lock["trial_update_base" if args.trial_base else "update_base"]
    demand(base["channel"] == channel(lock["bundle"]), "Update baseline channel mismatch")
    def make(path):
        build(path,args.target,args.output,base_sha=base["sha"],target_sha=digest(args.target.read_bytes()),base_version=base["version"],target_version=lock["bundle"],base_head=base["head"],target_head=args.target_head,base_layout=base.get("layout","portable"))
    if args.base:
        make(args.base)
    else:
        with tempfile.TemporaryDirectory() as work:
            path = Path(work) / "previous-portable.zip"
            restore_baseline(args.inputs, base["parts"], path)
            make(path)

if __name__ == "__main__":
    main()
