#!/bin/sh
# macOS/Linux entry point. Dependencies stay in ignored local directories.
set -eu
skill_root=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
uv_version=$(tr -d '\r\n' < "$skill_root/bootstrap/uv-version.txt")
uv_directory="$skill_root/.tools/uv-$uv_version"
uv_executable="$uv_directory/uv"

select_archive() {
    case "$(uname -s):$(uname -m)" in
        Linux:x86_64) echo uv-x86_64-unknown-linux-musl.tar.gz ;;
        Linux:aarch64|Linux:arm64) echo uv-aarch64-unknown-linux-musl.tar.gz ;;
        Darwin:x86_64) echo uv-x86_64-apple-darwin.tar.gz ;;
        Darwin:arm64) echo uv-aarch64-apple-darwin.tar.gz ;;
        *) echo 'Unsupported platform; see README.md for manual setup.' >&2; exit 1 ;;
    esac
}

download_archive() {
    download_url=$1
    download_path=$2
    if command -v curl >/dev/null 2>&1; then
        curl --fail --location --silent --show-error "$download_url" --output "$download_path"
    else
        wget -q "$download_url" -O "$download_path"
    fi
}

verify_archive() {
    expected_hash=$(awk -v name="$archive_name" '$2 == name {print $1}' "$skill_root/bootstrap/uv-checksums.txt")
    if command -v sha256sum >/dev/null 2>&1; then
        actual_hash=$(sha256sum "$archive_path" | awk '{print $1}')
    else
        actual_hash=$(shasum -a 256 "$archive_path" | awk '{print $1}')
    fi
    if [ -z "$expected_hash" ] || [ "$actual_hash" != "$expected_hash" ]; then
        echo 'uv download checksum mismatch; the archive will not be executed.' >&2
        exit 1
    fi
}

if [ ! -x "$uv_executable" ]; then
    archive_name=$(select_archive)
    mkdir -p "$skill_root/.cache/bootstrap" "$uv_directory"
    archive_path=$(mktemp "$skill_root/.cache/bootstrap/uv.XXXXXX")
    trap 'rm -f "$archive_path"' EXIT HUP INT TERM
    echo "Preparing local uv $uv_version..." >&2
    download_archive "https://github.com/astral-sh/uv/releases/download/$uv_version/$archive_name" "$archive_path"
    verify_archive
    tar -xzf "$archive_path" -C "$uv_directory" --strip-components=1
    rm -f "$archive_path"
    trap - EXIT HUP INT TERM
fi

export UV_CACHE_DIR="$skill_root/.cache/uv"
export UV_PYTHON_INSTALL_DIR="$skill_root/.tools/python"
export UV_NO_PROGRESS=1
if [ -n "${MD_TO_WORD_PYTHON:-}" ]; then
    exec "$uv_executable" run --no-project --no-config --python "$MD_TO_WORD_PYTHON" \
        --with-requirements "$skill_root/requirements.txt" -- python -X utf8 "$skill_root/scripts/launch.py" "$@"
fi
exec "$uv_executable" run --no-project --no-config --managed-python --python 3.12 \
    --with-requirements "$skill_root/requirements.txt" -- python -X utf8 "$skill_root/scripts/launch.py" "$@"
