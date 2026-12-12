"""Fake DDS participants that multicast SPDP announcements (test fixture for Lv1).

Sends two participants to 239.255.0.1:7400 (domain 0):
  A: Fast DDS-like, little-endian, lease 20s, announces for --seconds, then disposes (leaves).
  B: Cyclone-like, big-endian, lease 2s, announces only for the first 2s (so it goes "lost").
"""
import argparse
import os
import socket
import struct
import time

GROUP = "239.255.0.1"


def param(e, pid, value):
    pad = (-len(value)) % 4
    return struct.pack(e + "HH", pid, len(value) + pad) + value + b"\0" * pad


def sentinel(e):
    return struct.pack(e + "HH", 1, 0)


def cdr_string(e, s):
    b = s.encode("utf-8") + b"\0"
    return struct.pack(e + "I", len(b)) + b + b"\0" * ((-len(b)) % 4)


def locator_v4(e, ip, port):
    return struct.pack(e + "iI", 1, port) + b"\0" * 12 + socket.inet_aton(ip)


def message(e, vendor, prefix, seq, name, lease, dispose=False):
    eflag = 0x01 if e == "<" else 0x00
    hdr = b"RTPS" + bytes([2, 3]) + vendor + prefix
    now = time.time()
    ts = bytes([0x09, eflag]) + struct.pack(e + "H", 8)                 # INFO_TS
    ts += struct.pack(e + "iI", int(now), int((now % 1) * 2**32))
    guid = prefix + bytes([0, 0, 1, 0xC1])
    scheme = b"\x00\x03\x00\x00" if e == "<" else b"\x00\x02\x00\x00"
    if not dispose:
        props = struct.pack(e + "I", 3)
        for k, v in [("fastdds.physical_data.host", socket.gethostname()),
                     ("fastdds.physical_data.user", "turtle"),
                     ("fastdds.physical_data.process", str(os.getpid()))]:
            props += cdr_string(e, k) + cdr_string(e, v)
        pl = b"".join([
            param(e, 0x0015, bytes([2, 3])),
            param(e, 0x0016, vendor),
            param(e, 0x0050, guid),
            param(e, 0x0032, locator_v4(e, "127.0.0.1", 7410)),
            param(e, 0x0033, locator_v4(e, GROUP, 7400)),
            param(e, 0x0031, locator_v4(e, "127.0.0.1", 7411)),
            param(e, 0x0002, struct.pack(e + "iI", lease, 0)),
            param(e, 0x0058, struct.pack(e + "I", 0x0C3F)),
            param(e, 0x002C, struct.pack(e + "I", 10) + b"enclave=/;"),
            param(e, 0x0062, cdr_string(e, name)),
            param(e, 0x0059, props),
            param(e, 0x8007, b"\xde\xad\xbe\xef"),   # vendor-specific: must be skipped
            sentinel(e),
        ])
        inline, flags, payload = b"", eflag | 0x04, scheme + pl
    else:
        inline = param(e, 0x0070, guid) + param(e, 0x0071, bytes([0, 0, 0, 3])) + sentinel(e)
        flags = eflag | 0x02 | 0x08
        payload = scheme + param(e, 0x0050, guid) + sentinel(e)
    body = struct.pack(e + "HH", 0, 16) + bytes([0, 1, 0, 0xC7]) + bytes([0, 1, 0, 0xC2])
    body += struct.pack(e + "iI", 0, seq) + inline + payload
    data = bytes([0x15, flags]) + struct.pack(e + "H", len(body)) + body
    return hdr + ts + data


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seconds", type=float, default=6.0)
    ap.add_argument("--port", type=int, default=7400)
    a = ap.parse_args()

    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM, socket.IPPROTO_UDP)
    s.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_TTL, 1)
    s.setsockopt(socket.IPPROTO_IP, socket.IP_MULTICAST_LOOP, 1)

    pa = bytes([0x01, 0x0F]) + os.urandom(10)
    pb = bytes([0x01, 0x10]) + os.urandom(10)
    t0, seq = time.time(), 1
    while time.time() - t0 < a.seconds:
        s.sendto(message("<", b"\x01\x0f", pa, seq, "fake_fastdds", 20), (GROUP, a.port))
        if time.time() - t0 < 2.0:
            s.sendto(message(">", b"\x01\x10", pb, seq, "fake_cyclone", 2), (GROUP, a.port))
        seq += 1
        time.sleep(0.5)
    s.sendto(message("<", b"\x01\x0f", pa, seq, "fake_fastdds", 20, dispose=True), (GROUP, a.port))
    print(f"sent {seq} rounds; A={pa.hex('.')} B={pb.hex('.')}")


if __name__ == "__main__":
    main()
