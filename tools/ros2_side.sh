#!/bin/bash
# Real ROS 2 side of the end-to-end test (runs inside WSL, mirrored networking).
#   bash ros2_side.sh SECONDS
# Drives the Excel turtle in a circle over /turtle1/cmd_vel, echoes /turtle1/pose,
# then prints what the ROS 2 graph tools see.
SEC=${1:-12}
source /opt/ros/*/setup.bash
export RMW_IMPLEMENTATION=${RMW_IMPLEMENTATION:-rmw_fastrtps_cpp}
# WSL <-> Windows multicast does not pass even in mirrored mode: find Excel by unicast instead
export ROS_STATIC_PEERS=${ROS_STATIC_PEERS:-127.0.0.1}
echo "[ros2] $ROS_DISTRO $RMW_IMPLEMENTATION"
sleep 2
timeout $((SEC - 2)) ros2 topic pub -r 10 /turtle1/cmd_vel geometry_msgs/msg/Twist \
  '{linear: {x: 1.0}, angular: {z: 0.9}}' >/dev/null 2>&1 &
timeout $((SEC - 2)) ros2 topic echo --csv /turtle1/pose turtlesim/msg/Pose > /tmp/pose.csv 2>/tmp/pose.err &
sleep $((SEC - 5))
echo "--- ros2 node list"
ros2 node list --no-daemon --spin-time 2
echo "--- ros2 topic list -t"
ros2 topic list -t --no-daemon --spin-time 2
wait
echo "--- pose samples: $(wc -l < /tmp/pose.csv)"
head -2 /tmp/pose.csv; tail -2 /tmp/pose.csv
cat /tmp/pose.err | head -5
