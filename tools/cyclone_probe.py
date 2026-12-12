"""Lv2 check from the other side: does a real Cyclone DDS participant see Excel?

Creates a participant on domain 0 that
  - publishes rt/turtle1/cmd_vel (geometry_msgs/msg/Twist, as ROS 2 names it on DDS),
  - watches the built-in discovery topics (DCPSParticipant / DCPSSubscription),
and prints what it discovers, plus how many subscribers its writer is matched with.
If Excel's SPDP and SEDP are correct, you see the "EXCEL" GUID prefix (45.58.43.45.4c...)
and the writer reports a matched subscription.
"""
import argparse
import time
from dataclasses import dataclass

from cyclonedds.builtin import (BuiltinDataReader, BuiltinTopicDcpsParticipant,
                                BuiltinTopicDcpsPublication, BuiltinTopicDcpsSubscription)
from cyclonedds.core import Listener, Policy, Qos
from cyclonedds.domain import DomainParticipant
from cyclonedds.idl import IdlStruct
from cyclonedds.idl.types import float32, float64
from cyclonedds.pub import DataWriter
from cyclonedds.sub import DataReader
from cyclonedds.topic import Topic
from cyclonedds.util import duration


@dataclass
class Vector3(IdlStruct, typename="geometry_msgs::msg::dds_::Vector3_"):
    x: float64
    y: float64
    z: float64


@dataclass
class Twist(IdlStruct, typename="geometry_msgs::msg::dds_::Twist_"):
    linear: Vector3
    angular: Vector3


@dataclass
class Pose(IdlStruct, typename="turtlesim_msgs::msg::dds_::Pose_"):
    x: float32
    y: float32
    theta: float32
    linear_velocity: float32
    angular_velocity: float32


def prefix_of(key):
    b = key.bytes if hasattr(key, "bytes") else bytes(key)
    return b[:12].hex(".")


class Matched(Listener):
    def __init__(self):
        super().__init__()
        self.current = 0

    def on_publication_matched(self, writer, status):
        self.current = status.current_count
        print(f"[match] publication matched: current={status.current_count} total={status.total_count}",
              flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seconds", type=float, default=12.0)
    ap.add_argument("--pattern", choices=["circle", "square"], default="circle",
                    help="circle: (2.0, 1.8) constant / square: 1s forward, 1s turn 90deg")
    a = ap.parse_args()

    dp = DomainParticipant(0)
    rp = BuiltinDataReader(dp, BuiltinTopicDcpsParticipant)
    rs = BuiltinDataReader(dp, BuiltinTopicDcpsSubscription)
    rw = BuiltinDataReader(dp, BuiltinTopicDcpsPublication)
    lis = Matched()
    w = DataWriter(dp, Topic(dp, "rt/turtle1/cmd_vel", Twist), listener=lis)
    # ROS 2 の既定と同じ RELIABLE / KEEP_LAST(10) で pose を購読する (Excel の再送制御の試験)
    qos = Qos(Policy.Reliability.Reliable(duration(seconds=1)), Policy.History.KeepLast(10))
    pr = DataReader(dp, Topic(dp, "rt/turtle1/pose", Pose), qos=qos)
    poses, last = 0, None

    t0, i = time.time(), 0
    while time.time() - t0 < a.seconds:
        for s in rw.take(N=50):
            p = prefix_of(s.participant_key)
            if p.startswith("45.58.43.45.4c"):
                print(f"[sedp] EXCEL publication: topic={s.topic_name} type={s.type_name}", flush=True)
        for s in pr.take(N=100):
            if isinstance(s, Pose):
                poses += 1
                last = s
                if poses == 1:
                    print(f"[pose] first pose from Excel: {s}", flush=True)
        for s in rp.take(N=50):
            p = prefix_of(s.key)
            if p.startswith("45.58.43.45.4c"):
                print(f"[spdp] EXCEL participant seen: {p}", flush=True)
        for s in rs.take(N=50):
            p = prefix_of(s.participant_key)
            if p.startswith("45.58.43.45.4c"):
                print(f"[sedp] EXCEL subscription: topic={s.topic_name} type={s.type_name}", flush=True)
        if a.pattern == "circle":
            lin, ang = 2.0, 1.8
        else:
            phase = int((time.time() - t0) / 1.0) % 2
            lin, ang = (2.0, 0.0) if phase == 0 else (0.0, 1.5707963)
        w.write(Twist(Vector3(lin, 0.0, 0.0), Vector3(0.0, 0.0, ang)))
        i += 1
        time.sleep(0.25 if a.pattern == "square" else 0.5)
    time.sleep(0.3)
    for s in pr.take(N=100):
        if isinstance(s, Pose):
            poses += 1
            last = s
    print(f"published {i} Twist samples; matched subscribers at end = {lis.current}", flush=True)
    print(f"[pose] received {poses} poses from Excel; last = {last}", flush=True)


if __name__ == "__main__":
    main()
