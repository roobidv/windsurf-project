#!/usr/bin/env python3
"""Build NEW_BUS_TIME/stops-data.json from Israel MOT GTFS stops.txt.

busnearby.co.il uses the official Israel MOT GTFS stop_id at:
    https://busnearby.co.il/stop/1:<stop_id>

Usage:
    python3 build_stops_data.py                 # fetch latest stops.txt from gtfs.mot.gov.il
    python3 build_stops_data.py /tmp/stops.txt  # build from a local stops.txt
"""
import csv
import datetime
import io
import json
import os
import re
import struct
import sys
import urllib.request
import zlib

GTFS_URL = "https://gtfs.mot.gov.il/gtfsfiles/israel-public-transportation.zip"
CITY_RE = re.compile(r"עיר:[ \t]*(.*?)[ \t]*(?:רציף:|קומה:|$)")
STREET_RE = re.compile(r"רחוב:[ \t]*(.*?)[ \t]*(?:עיר:|רציף:|קומה:|$)")
PLATFORM_RE = re.compile(r"רציף:[ \t]*(.*?)[ \t]*(?:קומה:|$)")


def fetch_range(url: str, start: int, end: int) -> bytes:
    req = urllib.request.Request(url, headers={"Range": f"bytes={start}-{end}"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.read()


def download_stops_txt(url: str = GTFS_URL) -> bytes:
    req = urllib.request.Request(url, method="HEAD")
    with urllib.request.urlopen(req, timeout=30) as resp:
        size = int(resp.headers["Content-Length"])

    tail = fetch_range(url, max(0, size - 65536), size - 1)
    eocd_pos = tail.rfind(b"PK\x05\x06")
    if eocd_pos == -1:
        raise RuntimeError("ZIP EOCD signature not found")
    cd_size, cd_offset = struct.unpack_from("<II", tail, eocd_pos + 12)
    cd = fetch_range(url, cd_offset, cd_offset + cd_size - 1)

    pos = 0
    target = None
    while pos < len(cd):
        if cd[pos : pos + 4] != b"PK\x01\x02":
            break
        (
            comp_method,
            _,
            _,
            _,
            comp_size,
            _,
            fname_len,
            extra_len,
            comment_len,
            _,
            _,
            _,
            local_off,
        ) = struct.unpack_from("<HHHIIIHHHHHII", cd, pos + 10)
        fname = cd[pos + 46 : pos + 46 + fname_len].decode("utf-8", errors="replace")
        if fname == "stops.txt":
            target = (comp_method, comp_size, local_off)
            break
        pos += 46 + fname_len + extra_len + comment_len

    if target is None:
        raise RuntimeError("stops.txt not found inside GTFS archive")

    comp_method, comp_size, local_off = target
    local_hdr = fetch_range(url, local_off, local_off + 30 + 256)
    lf_fname_len, lf_extra_len = struct.unpack_from("<HH", local_hdr, 26)
    data_start = local_off + 30 + lf_fname_len + lf_extra_len
    end = size - 1 if comp_size == 0xFFFFFFFF else min(size - 1, data_start + comp_size - 1)
    comp_data = fetch_range(url, data_start, end)
    return zlib.decompress(comp_data, -15) if comp_method == 8 else comp_data


def build_data(raw_bytes: bytes) -> dict:
    text = raw_bytes.decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(text))

    city_map = {"": 0}
    cities = [""]
    stops = []

    for r in reader:
        sid_str = (r.get("stop_id") or "").strip()
        code = (r.get("stop_code") or "").strip()
        name = (r.get("stop_name") or "").strip()
        desc = (r.get("stop_desc") or "").strip()
        if not sid_str or not name:
            continue

        city_m = CITY_RE.search(desc)
        city = " ".join(city_m.group(1).split()) if city_m else ""
        street_m = STREET_RE.search(desc)
        street = " ".join(street_m.group(1).split()) if street_m else ""
        plat_m = PLATFORM_RE.search(desc)
        platform = " ".join(plat_m.group(1).split()) if plat_m else ""

        if city not in city_map:
            city_map[city] = len(cities)
            cities.append(city)

        sid = int(sid_str) if sid_str.isdigit() else sid_str
        entry = [sid, code, name, city_map[city], street]
        if platform:
            entry.append(platform)
        stops.append(entry)

    stops.sort(key=lambda s: (int(s[1]) if s[1].isdigit() else 999999999, str(s[0])))

    return {
        "updated": datetime.date.today().isoformat(),
        "source": "Israel MOT GTFS (busnearby 1:<stop_id>)",
        "count": len(stops),
        "cities": cities,
        "stops": stops,
    }


def main():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_path = os.path.join(script_dir, "stops-data.json")

    if len(sys.argv) > 1:
        with open(sys.argv[1], "rb") as f:
            raw = f.read()
    else:
        raw = download_stops_txt()

    data = build_data(raw)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))

    size_kb = os.path.getsize(out_path) / 1024
    print(f"Wrote {out_path}: {data['count']} stops, {len(data['cities'])} cities ({size_kb:.1f} KB)")


if __name__ == "__main__":
    main()
