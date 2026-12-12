"""A real DDS participant (Eclipse Cyclone DDS via `pip install cyclonedds`).

Joins domain 0, publishes a ROS 2-style topic `rt/chatter` for --seconds, then exits cleanly
(so it sends a real SPDP dispose). Used to check ROS2Excel against a real implementation
without installing ROS 2.
"""
import argparse
import time
from dataclasses import dataclass

from cyclonedds.domain import DomainParticipant
from cyclonedds.idl import IdlStruct
from cyclonedds.pub import DataWriter
from cyclonedds.topic import Topic


@dataclass
class String(IdlStruct, typename="std_msgs::msg::dds_::String_"):
    data: str


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seconds", type=float, default=6.0)
    a = ap.parse_args()
    dp = DomainParticipant(0)
    w = DataWriter(dp, Topic(dp, "rt/chatter", String))
    t0, i = time.time(), 0
    while time.time() - t0 < a.seconds:
        w.write(String(data=f"hello from cyclone {i}"))
        i += 1
        time.sleep(0.5)
    print(f"published {i} samples, exiting")


if __name__ == "__main__":
    main()
