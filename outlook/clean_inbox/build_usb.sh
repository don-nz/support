#!/bin/bash
# Build a bootless FAT32 USB image holding Inbox Cleaner and a portable Python.
# No root needed.
#   ./build_usb.sh          client image
#   ./build_usb.sh --test   VM image, which can also fill a test mailbox with fake mail
set -euo pipefail

SRC="$(cd "$(dirname "$0")" && pwd)"
BUILD="$SRC/build"
TEST=0
IMG="$BUILD/inbox_cleaner_usb.img"
case "${1:-}" in
    "") ;;
    --test) TEST=1; IMG="$BUILD/inbox_cleaner_usb_TEST.img" ;;
    *) echo "Usage: $0 [--test]" >&2; exit 1 ;;
esac
CACHE="$BUILD/downloads"
STAGE="$BUILD/usb"
SIZE_MB=256
PYPI=https://files.pythonhosted.org/packages

mkdir -p "$CACHE"
fetch() {  # url file sha256
    [ -f "$CACHE/$2" ] || curl -fL --progress-bar -o "$CACHE/$2" "$1"
    echo "$3  $CACHE/$2" | sha256sum -c --quiet
}
fetch https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.13.18%2B20261215-x86_64-pc-windows-msvc-install_only_stripped.tar.gz \
    python.tar.gz 8eeb270d51cc9cd544cb6c314719f170b251859b61016ec7915494d016ef5932
fetch $PYPI/ba/db/36a78e3403099d31d9746d13fdcde5accc43c1155f375a34d15983a479a7/pywin32-312-cp313-cp313-win_amd64.whl \
    pywin32.whl c53e878d15a1c44788082bfe712a905433473aa38f86375b7cf8b45e3acbaaf9
fetch $PYPI/c0/da/977ded879c29cbd04de313843e76868e6e13408a94ed6b987245dc7c8506/openpyxl-3.1.5-py2.py3-none-any.whl \
    openpyxl.whl 5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2
fetch $PYPI/c1/8b/5fe2cc11fee489817272089c4203e679c63b570a5aaeb18d852ae3cbba6a/et_xmlfile-2.0.0-py3-none-any.whl \
    et_xmlfile.whl 7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa
fetch $PYPI/ec/ae/fff452ce6310e87e8b94ea9b941123320b0b1567367466afab7c9ef8d60c/xlsxwriter-3.3.7-py3-none-any.whl \
    xlsxwriter.whl 84de3a3305e003b4d5a8dfaa48af9b62dc0f3c8a216bda967d032e9e6ec738ae

rm -rf "$STAGE"
mkdir -p "$STAGE/app"
tar -xzf "$CACHE/python.tar.gz" -C "$STAGE"
mv "$STAGE/python" "$STAGE/runtime"
for wheel in pywin32 openpyxl et_xmlfile xlsxwriter; do
    python3 -I -m zipfile -e "$CACHE/$wheel.whl" "$STAGE/runtime/Lib/site-packages"
done
# pip and the C headers are not needed on the stick
rm -rf "$STAGE"/runtime/{include,libs,Scripts} "$STAGE"/runtime/Lib/{ensurepip,idlelib,test} \
    "$STAGE"/runtime/Lib/site-packages/pip*

cp "$SRC"/{outlook_common,scan_classic,clean_classic,demo_outlook,inbox_cleaner}.py "$STAGE/app/"
sed 's/$/\r/' "$SRC/README.txt" > "$STAGE/README.txt"
launcher() {  # filename extra-args
    printf '@echo off\r\nstart "" "%%~dp0runtime\\pythonw.exe" -B "%%~dp0app\\inbox_cleaner.py"%s\r\n' "$2" \
        > "$STAGE/$1"
}
launcher "Inbox Cleaner.bat" ""
launcher "Demo - pretend mail.bat" " --demo"

if [ "$TEST" = 1 ]; then
    cp "$SRC/seed_test_mail.py" "$STAGE/app/"
    printf '@echo off\r\n"%%~dp0runtime\\python.exe" -B "%%~dp0app\\seed_test_mail.py" %%*\r\npause\r\n' \
        > "$STAGE/VM ONLY - fill test mailbox.bat"
fi

# MBR disk, one FAT32 partition starting at 1 MiB
rm -f "$IMG"
truncate -s "${SIZE_MB}M" "$IMG"
echo 'start=2048, type=c' | sfdisk --quiet "$IMG"
mkfs.vfat -F 32 -n INBOXCLEAN --offset 2048 "$IMG" $(( (SIZE_MB - 1) * 1024 )) >/dev/null
MTOOLS_SKIP_CHECK=1 mcopy -s -Q -i "$IMG@@1M" "$STAGE"/* ::/

echo "Built $IMG ($(du -h "$IMG" | cut -f1) used)"
