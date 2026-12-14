#!/usr/bin/env python3
"""Extract ZIP and TAR archives without allowing paths to escape the output folder.

Only regular files, directories, and carefully constrained internal links are accepted.
The archive is kept untouched; a failed extraction removes its partial output.
"""

import json
import os
import posixpath
import re
import shutil
import stat
import sys
import tarfile
import time
import zipfile
from pathlib import Path

MAX_ENTRIES = 1_000_000
MAX_LINK_TARGET_BYTES = 4096
DEFAULT_RESERVE_BYTES = 512 * 1024 * 1024


class UnsafeArchive(Exception):
    pass


class UnsupportedArchive(Exception):
    pass


def emit(value):
    print(json.dumps(value, separators=(",", ":")), flush=True)


def fail(message):
    emit({"type": "result", "status": "error", "message": str(message)})
    return 2


def safe_member_path(raw_name):
    if not isinstance(raw_name, str) or "\x00" in raw_name:
        raise UnsafeArchive("Archive contains an invalid path.")
    if "\\" in raw_name:
        raise UnsafeArchive("Archive paths containing backslashes are not accepted.")
    name = raw_name
    while name.startswith("./"):
        name = name[2:]
    name = name.rstrip("/")
    if not name or name == ".":
        return None
    if name.startswith("/") or re.match(r"^[a-zA-Z]:", name):
        raise UnsafeArchive(f"Absolute archive path rejected: {raw_name!r}")
    parts = name.split("/")
    if any(part in ("", ".", "..") for part in parts):
        raise UnsafeArchive(f"Unsafe archive path rejected: {raw_name!r}")
    return "/".join(parts)


def safe_link_target(raw_target):
    if not isinstance(raw_target, str) or not raw_target or "\x00" in raw_target:
        raise UnsafeArchive("Archive contains an invalid symbolic-link target.")
    if "\\" in raw_target or raw_target.startswith("/") or re.match(r"^[a-zA-Z]:", raw_target):
        raise UnsafeArchive("Absolute or platform-specific symbolic links are not accepted.")
    parts = raw_target.split("/")
    # Disallow '..' even when it appears to stay inside the extraction folder. This
    # makes link chains straightforward to reason about and prevents traversal via links.
    if any(part in ("", "..") for part in parts):
        raise UnsafeArchive("Symbolic-link targets containing traversal are not accepted.")
    return raw_target


def safe_destination(root, relative_name):
    target = root.joinpath(*relative_name.split("/"))
    try:
        target.relative_to(root)
    except ValueError as error:
        raise UnsafeArchive("Archive path escaped the extraction directory.") from error
    parent = root
    for component in relative_name.split("/")[:-1]:
        parent = parent / component
        if parent.is_symlink():
            raise UnsafeArchive("Archive path would traverse a symbolic link.")
        if parent.exists() and not parent.is_dir():
            raise UnsafeArchive("Archive path conflicts with a non-directory entry.")
    return target


def ensure_directory(root, relative_name):
    if relative_name is None:
        return root
    target = safe_destination(root, relative_name)
    if target.exists() and not target.is_dir():
        raise UnsafeArchive("Archive directory conflicts with a file.")
    target.mkdir(parents=True, exist_ok=True)
    return target


def make_parent(root, relative_name):
    parent = posixpath.dirname(relative_name)
    if parent:
        ensure_directory(root, parent)


def free_bytes(path):
    return shutil.disk_usage(path).free


def reserve_bytes():
    try:
        return max(0, int(os.environ.get("UPLOAD_RESERVE_BYTES", DEFAULT_RESERVE_BYTES)))
    except (TypeError, ValueError):
        return DEFAULT_RESERVE_BYTES


def check_space(root, required_bytes):
    if required_bytes < 0:
        raise UnsafeArchive("Archive reports a negative file size.")
    available = free_bytes(root)
    reserve = reserve_bytes()
    if required_bytes + reserve > available:
        raise UnsafeArchive(
            f"Not enough free disk space to extract safely: need about {required_bytes} bytes "
            f"plus a {reserve}-byte safety reserve, have {available} bytes free."
        )


def safe_mode(mode, is_directory=False):
    if is_directory:
        return 0o755
    return 0o755 if (mode & 0o111) else 0o644


def emit_progress(format_name, files_done, bytes_done, total_bytes, last_time, last_bytes, force=False):
    now = time.monotonic()
    if force or files_done == 1 or files_done % 100 == 0 or bytes_done - last_bytes >= 64 * 1024 * 1024 or now - last_time >= 1.25:
        emit({
            "type": "progress",
            "format": format_name,
            "filesDone": files_done,
            "bytesDone": bytes_done,
            "totalBytes": total_bytes,
        })
        return now, bytes_done
    return last_time, last_bytes


def validate_zip_entries(infos):
    if len(infos) > MAX_ENTRIES:
        raise UnsafeArchive(f"Archive has more than {MAX_ENTRIES} entries.")

    entries = {}
    normalized = []
    total_bytes = 0
    for info in infos:
        relative_name = safe_member_path(info.filename)
        if relative_name is None:
            continue
        mode = (info.external_attr >> 16) & 0xFFFF
        file_type = stat.S_IFMT(mode)
        is_directory = info.is_dir() or info.filename.endswith("/") or file_type == stat.S_IFDIR
        if file_type == stat.S_IFLNK:
            if info.file_size > MAX_LINK_TARGET_BYTES:
                raise UnsafeArchive("Symbolic-link target is unexpectedly large.")
            kind = "symlink"
        elif is_directory:
            kind = "directory"
        elif file_type in (0, stat.S_IFREG):
            kind = "file"
            if info.flag_bits & 0x1:
                raise UnsafeArchive("Encrypted ZIP entries are not supported.")
            total_bytes += info.file_size
        else:
            raise UnsafeArchive("ZIP contains a special file type that will not be extracted.")

        previous = entries.get(relative_name)
        if previous is not None:
            if previous == "directory" and kind == "directory":
                continue
            raise UnsafeArchive(f"Archive contains duplicate or conflicting path: {relative_name!r}")
        entries[relative_name] = kind
        normalized.append((relative_name, kind, info, mode))

    paths = sorted(entries)
    for index, relative_name in enumerate(paths):
        kind = entries[relative_name]
        if index + 1 < len(paths) and paths[index + 1].startswith(relative_name + "/") and kind != "directory":
            raise UnsafeArchive(f"A non-directory entry is used as a parent: {relative_name!r}")
        parent = posixpath.dirname(relative_name)
        while parent:
            parent_kind = entries.get(parent)
            if parent_kind in ("file", "symlink"):
                raise UnsafeArchive(f"Archive path traverses a non-directory entry: {parent!r}")
            parent = posixpath.dirname(parent)
    return normalized, total_bytes


def copy_exact(source, destination, expected_size):
    copied = 0
    with open(destination, "xb") as target:
        while True:
            chunk = source.read(1024 * 1024)
            if not chunk:
                break
            copied += len(chunk)
            if copied > expected_size:
                raise UnsafeArchive("Archive entry expanded beyond its declared size.")
            target.write(chunk)
    if copied != expected_size:
        raise UnsafeArchive(f"Archive entry ended early ({copied} of {expected_size} bytes).")
    return copied


def extract_zip(archive_path, root):
    try:
        archive = zipfile.ZipFile(archive_path, "r")
    except (OSError, zipfile.BadZipFile) as error:
        raise UnsupportedArchive("This file is not a supported ZIP or TAR archive.") from error

    with archive:
        infos = archive.infolist()
        normalized, total_bytes = validate_zip_entries(infos)
        check_space(root, total_bytes)
        emit({"type": "start", "format": "ZIP", "totalBytes": total_bytes})

        for relative_name, kind, _info, _mode in normalized:
            if kind == "directory":
                ensure_directory(root, relative_name)

        files_done = 0
        bytes_done = 0
        last_time = 0.0
        last_bytes = 0
        link_entries = []
        for relative_name, kind, info, mode in normalized:
            if kind == "directory":
                continue
            if kind == "symlink":
                target_bytes = archive.read(info)
                try:
                    target_text = target_bytes.decode("utf-8")
                except UnicodeDecodeError as error:
                    raise UnsafeArchive("ZIP symbolic-link target is not UTF-8.") from error
                link_entries.append((relative_name, safe_link_target(target_text)))
                continue

            make_parent(root, relative_name)
            destination = safe_destination(root, relative_name)
            with archive.open(info, "r") as source:
                copied = copy_exact(source, destination, info.file_size)
            os.chmod(destination, safe_mode(mode))
            files_done += 1
            bytes_done += copied
            last_time, last_bytes = emit_progress("ZIP", files_done, bytes_done, total_bytes, last_time, last_bytes)

        for relative_name, target_text in link_entries:
            make_parent(root, relative_name)
            destination = safe_destination(root, relative_name)
            os.symlink(target_text, destination)

        emit_progress("ZIP", files_done, bytes_done, total_bytes, last_time, last_bytes, force=True)
        return {"status": "complete", "format": "ZIP", "filesDone": files_done, "bytesDone": bytes_done}


def extract_tar(archive_path, root):
    try:
        archive = tarfile.open(archive_path, mode="r|*")
    except (OSError, tarfile.ReadError, tarfile.CompressionError) as error:
        raise UnsupportedArchive("This file is not a supported ZIP or TAR archive.") from error

    files_done = 0
    bytes_done = 0
    last_time = 0.0
    last_bytes = 0
    entries = {}
    links = []
    saw_header = False
    try:
        with archive:
            emit({"type": "start", "format": "TAR", "totalBytes": None})
            for member in archive:
                saw_header = True
                if len(entries) >= MAX_ENTRIES:
                    raise UnsafeArchive(f"Archive has more than {MAX_ENTRIES} entries.")
                relative_name = safe_member_path(member.name)
                if relative_name is None:
                    continue

                if member.isdir():
                    kind = "directory"
                elif member.isreg():
                    if getattr(member, "issparse", lambda: False)():
                        raise UnsafeArchive("Sparse TAR entries are not accepted.")
                    kind = "file"
                elif member.issym():
                    kind = "symlink"
                elif member.islnk():
                    kind = "hardlink"
                else:
                    raise UnsafeArchive("TAR contains a special file type that will not be extracted.")

                previous = entries.get(relative_name)
                if previous is not None:
                    if previous == "directory" and kind == "directory":
                        continue
                    raise UnsafeArchive(f"Archive contains duplicate or conflicting path: {relative_name!r}")
                parent = posixpath.dirname(relative_name)
                while parent:
                    if entries.get(parent) in ("file", "symlink", "hardlink"):
                        raise UnsafeArchive(f"Archive path traverses a non-directory entry: {parent!r}")
                    parent = posixpath.dirname(parent)
                entries[relative_name] = kind

                if kind == "directory":
                    ensure_directory(root, relative_name)
                elif kind == "file":
                    check_space(root, member.size)
                    make_parent(root, relative_name)
                    destination = safe_destination(root, relative_name)
                    source = archive.extractfile(member)
                    if source is None:
                        raise UnsafeArchive("Could not read a TAR file entry.")
                    with source:
                        copied = copy_exact(source, destination, member.size)
                    os.chmod(destination, safe_mode(member.mode))
                    files_done += 1
                    bytes_done += copied
                    last_time, last_bytes = emit_progress("TAR", files_done, bytes_done, None, last_time, last_bytes)
                elif kind == "symlink":
                    links.append((relative_name, "symlink", safe_link_target(member.linkname)))
                else:
                    link_name = safe_member_path(member.linkname)
                    if link_name is None:
                        raise UnsafeArchive("TAR hard link has an invalid target.")
                    links.append((relative_name, "hardlink", link_name))

        if not saw_header:
            raise UnsupportedArchive("This file is not a supported ZIP or TAR archive.")

        for relative_name, kind, link_target in links:
            make_parent(root, relative_name)
            destination = safe_destination(root, relative_name)
            if kind == "symlink":
                os.symlink(link_target, destination)
            else:
                source = safe_destination(root, link_target)
                if source.is_symlink() or not source.is_file():
                    raise UnsafeArchive("TAR hard links must target an extracted regular file.")
                os.link(source, destination)

        emit_progress("TAR", files_done, bytes_done, None, last_time, last_bytes, force=True)
        return {"status": "complete", "format": "TAR", "filesDone": files_done, "bytesDone": bytes_done}
    finally:
        archive.close()


def main():
    if len(sys.argv) != 3:
        return fail("Expected an archive path and an output directory.")
    archive_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    if not archive_path.is_file():
        return fail("Uploaded archive file is missing.")
    try:
        output_path.mkdir(mode=0o700, parents=False, exist_ok=False)
        root = output_path.resolve()
        if zipfile.is_zipfile(archive_path):
            result = extract_zip(archive_path, root)
        else:
            result = extract_tar(archive_path, root)
        emit({"type": "result", **result})
        return 0
    except UnsupportedArchive as error:
        shutil.rmtree(output_path, ignore_errors=True)
        emit({"type": "result", "status": "unsupported", "message": str(error)})
        return 0
    except Exception as error:
        shutil.rmtree(output_path, ignore_errors=True)
        return fail(error)


if __name__ == "__main__":
    raise SystemExit(main())
