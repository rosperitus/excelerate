#!/bin/sh
# Builds the starting inputs of the fuzz targets from the committed fixtures,
# so the fuzzer begins from real files rather than from nothing.
set -eu
cd "$(dirname "$0")"
fixtures=../tests/fixtures
mkdir -p seeds/read_bytes seeds/xls seeds/formula
# read_bytes takes a leading byte that picks the file name; 0 means none.
for f in "$fixtures"/*.xlsx "$fixtures"/*.xls "$fixtures"/sample.slk \
         "$fixtures"/sample.xml "$fixtures"/sample.gnumeric; do
    { printf '\000'; cat "$f"; } > "seeds/read_bytes/$(basename "$f")"
done
# No xlsb fixture is committed - this crate cannot write one, and the only
# ones on hand are corpus workbooks, which git ignores. Seed from those when
# the corpus is there; without it the target starts from the other packages,
# which share the container but not a single part.
for f in ../tests/corpus/*.xlsb; do
    [ -e "$f" ] || continue
    { printf '\001'; cat "$f"; } > "seeds/read_bytes/$(basename "$f")"
done

cp "$fixtures"/*.xls seeds/xls/
grep -v '^#' "$fixtures/formulas.tsv" | cut -f1 | awk '{ printf "%s", $0 > ("seeds/formula/" NR ".txt") }'

# Encrypted workbooks: the fixtures (read through PASSWORDS[2] and [0]) and,
# when the corpus is there, the msoffcrypto samples (PASSWORDS[1], byte 9 + n
# picks password 1 with name n). The standard ones are docx: the reader
# decrypts them and then finds no workbook, which is all the target needs.
{ printf '\022'; cat "$fixtures/encrypted.xlsx"; } > seeds/read_bytes/encrypted.xlsx
for f in ../tests/corpus/foreign/msoffcrypto/*password.* ../tests/corpus/foreign/pass_protected.*; do
    [ -e "$f" ] || continue
    { printf '\011'; cat "$f"; } > "seeds/read_bytes/enc-$(basename "$f")"
done
for f in ../tests/corpus/foreign/msoffcrypto/*password*.xls; do
    [ -e "$f" ] || continue
    cp "$f" seeds/xls/
done
