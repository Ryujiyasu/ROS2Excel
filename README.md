# ROS2Excel — Excel as a ROS 2 node, in pure VBA

English | [日本語](README.ja.md)

This project implements DDS (the RTPS protocol) from scratch in Excel VBA, so that an Excel workbook joins ROS 2 as a node.

- No Python, no add-ins, no external DLLs. The only things it calls are the Windows system DLLs `ws2_32.dll` / `kernel32.dll` / `user32.dll`
- Everything is in a single `.xlsm` file

![Real ROS 2 sends cmd_vel and the turtle draws a circle on the grid sheet](docs/excel_turtle.gif)

```
$ ros2 node list
/excel
$ ros2 node info /excel
/excel
  Subscribers:
    /turtle1/cmd_vel: geometry_msgs/msg/Twist
  Publishers:
    /turtle1/pose: turtlesim/msg/Pose
```

> The workbook's user interface (sheet names, buttons, labels) is in Japanese. This README gives the English meaning where it matters.

## Quick start

Requirements:

- Windows 10 / 11
- **64-bit** Excel (Microsoft 365 / Excel 2016 or later). The code uses `PtrSafe` / `LongPtr` and does not run on 32-bit Office
- A ROS 2 system to talk to (another PC on the same LAN, or WSL2 on the same PC — see below)

Steps:

1. Download [`ROS2Excel.xlsm`](ROS2Excel.xlsm) (open it on GitHub and click "Download raw file")
2. Files downloaded from the internet have their macros blocked. In Explorer, right-click the file → Properties → tick "Unblock" at the bottom → OK
3. Open the workbook and click "Enable Content" in the yellow bar
4. On the `方眼紙` (grid) sheet, press `受信開始` (start). The first time, Windows Firewall may ask for permission; allow it to receive packets from other PCs
5. On the ROS 2 side, run the following and press the arrow keys:

```bash
ros2 run turtlesim turtle_teleop_key
```

The turtle (🐢) moves on the grid sheet. The other nodes on the network appear on the `参加者` (participants) and `エンドポイント` (endpoints) sheets.

From the ROS 2 side:

```bash
ros2 node list                    # shows /excel
ros2 node info /excel
ros2 topic echo /turtle1/pose     # the position of Excel's turtle
```

Press `停止` (stop) to stop. Do **not** edit the VBA while it is receiving: the timer callback would disappear and Excel would crash.

The `設定` (settings) sheet holds the domain ID (`ROS_DOMAIN_ID`), the network interfaces to use (default `auto` = every multicast-capable interface), and the topic and type names. Against ROS 2 Humble, set the pose type to `turtlesim::msg::dds_::Pose_` (Jazzy and later use `turtlesim_msgs::msg::dds_::Pose_`).

### Talking to ROS 2 in WSL2

Multicast did not pass between Windows and WSL2 here, even in mirrored networking mode (WSL 2.x / 3.0). Use unicast discovery instead:

1. Put the following in `%USERPROFILE%\.wslconfig` and restart WSL with `wsl --shutdown`. Without `hostAddressLoopback`, packets that WSL sends to the host's own IP (`192.168.x.x`) loop back into Linux and never reach Excel

```ini
[wsl2]
networkingMode=mirrored

[experimental]
hostAddressLoopback=true
```

2. In WSL, run `export ROS_STATIC_PEERS=127.0.0.1` before starting ROS 2. ROS 2 then sends SPDP straight to `127.0.0.1:7410` etc., and Excel answers directly

Other observations:

- In this WSL, Fast DDS processes could not find each other over UDP either (they did with shared memory only). This does not affect Excel
- `ros2 topic echo` hung waiting for the ROS 2 daemon, so the tests use a small rclpy script (`tools/pose_listener.py`) instead

## What it does

| Lv | Feature |
|---|---|
| 1 | **Discovery:** receive SPDP and list the DDS participants on the network on a sheet |
| 2 | **Announce:** Excel sends its own SPDP / SEDP |
| 3 | **Subscribe:** receive `rt/turtle1/cmd_vel` and move the turtle on the grid sheet |
| 4 | **Publish:** send `rt/turtle1/pose` |
| 5 | **Be a node:** show up as `/excel` in `ros2 node list` (reliable communication) |
| 6 | **Type hash:** compute RIHS01 type hashes with a SHA-256 written in VBA |

### Lv1: Discovery

Excel receives the SPDP packets sent to `239.255.0.1:7400` (for domain 0) and shows one row per participant on the `参加者` (participants) sheet:

- DDS implementation (from the vendor ID: Fast DDS / Cyclone DDS / Connext, ...)
- GUID prefix, RTPS version, domain ID, lease duration
- USER_DATA (`enclave=/;` for ROS 2)
- Properties (host name, user name and PID for Fast DDS; executable, PID and host name for Cyclone DDS)
- Locators (the IP:port the participant listens on)
- State: `生存` (alive) / `退出` (left: the participant announced it was leaving) / `途絶` (lost: no announcement within the lease duration)

The `ログ` (log) sheet records each packet received, with its sequence of submessages (`INFO_DST INFO_TS DATA(SPDP)` etc.).

### Lv2: Announce

Excel announces itself as a DDS participant.

- **SPDP:** the first 5 bytes of the GUID prefix are `45 58 43 45 4c` (= "EXCEL"); the vendor ID is unregistered (00.00). Every 3 seconds it announces to `239.255.0.1:7400` from every multicast-capable interface, and it announces its departure when stopped
- **Ports:** it tries participantId from 0 upwards and binds the unicast ports for metatraffic (7410+2p) and user data (7411+2p)
- **SEDP:** "subscribes to `rt/turtle1/cmd_vel` as `geometry_msgs::msg::dds_::Twist_` (BEST_EFFORT / VOLATILE)", with the parameter list built by hand and sent to each peer
- **Reliable communication:** sends HEARTBEATs and resends on the peer's ACKNACK; answers the peer's HEARTBEAT with an ACKNACK for missing sequence numbers
- **Peers' SEDP:** lists the peers' publications and subscriptions on the `エンドポイント` (endpoints) sheet (topic, type, reliability, durability, ROS 2 name)

Checked against real Cyclone DDS (`tools/cyclone_probe.py`):

```
[match] publication matched: current=1 total=1
[spdp] EXCEL participant seen: 45.58.43.45.4c.30.e5.0d.2e.b1.6a.a7
[sedp] EXCEL subscription: topic=rt/turtle1/cmd_vel type=geometry_msgs::msg::dds_::Twist_
```

### Lv3: Subscribe — turtlesim on a grid sheet

The `方眼紙` (grid) sheet, 44 × 44 cells, becomes turtlesim.

![Cyclone DDS sends a square pattern](docs/lv3_square.png)

- **Filtering:** accepts only DATA from writers of the same topic and type (learned through SEDP) or addressed to Excel's own reader
- **CDR:** reads `geometry_msgs/msg/Twist` (6 × float64). Bytes are copied into a `Double` with `kernel32`'s `RtlMoveMemory`. Both XCDR1 (8-byte alignment) and XCDR2 (4-byte alignment, DHEADER for appendable types) are handled
- **Motion model:** the same as the real turtlesim. The field is 11.088889 units square; the turtle starts in the middle facing 0; it moves at the commanded velocity, stops if no command arrives for 1 second, and stops at the walls. Integration step is 16 ms
- **Drawing:** cells only, no shapes. The turtle's cell holds 🐢 (U+1F422, written in VBA as the surrogate pair `ChrW$(&HD83D) & ChrW$(&HDC22)`); visited cells hold the number 1. All colors come from conditional formatting. When the turtle skips cells, the gap is filled with a Bresenham line

Check: sending (2.0, 1.8) 24 times should draw a circle of radius 1.111 around (5.544, 6.655). Excel's turtle ended 1.119 from the center, heading -2.62 rad (theory: -2.60).

### Lv4: Publish

The turtle's pose is published as `rt/turtle1/pose` (`turtlesim_msgs::msg::dds_::Pose_`, 5 × float32). Excel becomes a DataWriter.

- **SEDP:** "publishes `rt/turtle1/pose` as RELIABLE / VOLATILE", announced alongside the subscription
- **Matching:** finds subscribers of the same topic and type in the peers' SEDP and sends to their endpoint locator (`PID_UNICAST_LOCATOR`), or to the participant's default unicast locator
- **Reliable writer** (ROS 2 subscribers ask for RELIABLE by default):
  - keeps a history of the last 32 samples
  - piggybacks a HEARTBEAT on every DATA, and also sends one every second
  - resends the sequence numbers requested by ACKNACK, and reports numbers no longer in the history as a GAP
- **Rate:** 10 Hz by default; nothing is sent when there is no reader

Checked with Cyclone DDS (`tools/cyclone_probe.py`, a RELIABLE / KEEP_LAST(10) reader):

```
[sedp] EXCEL publication: topic=rt/turtle1/pose type=turtlesim::msg::dds_::Pose_
[pose] first pose from Excel: Pose(x=5.62, y=5.55, theta=0.07, linear_velocity=2.0, angular_velocity=1.8)
[pose] received 101 poses from Excel
```

To test resending, the settings sheet's drop rate was set to 30% so that 30% of new samples were not sent. All 26 dropped samples were resent on Cyclone DDS's ACKNACKs (`dropped=26 resent=26`).

### Lv5: Be a node

Being a DDS participant is not enough to be a ROS 2 node. `ros2 node list` reads the `ros_discovery_info` topic, where each participant publishes a table: "this participant hosts these nodes, with these readers and writers". Excel publishes it too.

- **Type:** `rmw_dds_common::msg::dds_::ParticipantEntitiesInfo_`. The participant GID (16 bytes = GUID), the node namespace `/` and name `excel`, the reader GID (`cmd_vel`) and the writer GID (`pose`), serialized as CDR
- **QoS:** RELIABLE / TRANSIENT_LOCAL. A `ros2 node list` started later still receives the one sample (SN=1). It is sent as soon as a new reader matches, and resent on ACKNACK
- **SEDP:** two publications are announced: `pose` (SN=1) and `ros_discovery_info` (SN=2)

With an rclpy node (`tools/pose_listener.py`) on real ROS 2 (Lyrical / Fast DDS, WSL2) driving the turtle in a circle, Excel received 350 commands, and all 152 `pose` samples it sent arrived on the ROS 2 side.

![Real ROS 2 drives the turtle in a circle](docs/lv5_ros2.png)

### Lv6: Type hash

ROS 2 (Iron and later) puts `typehash=RIHS01_<64 hex digits>;` in the SEDP USER_DATA. It is the SHA-256 of the type description (field names and type IDs, including nested types) rendered as JSON in a fixed format. Excel computes and sends its own.

- **SHA-256 (`Sha256.bas`):** written in VBA following FIPS 180-4, without CryptoAPI / CNG. VBA has no unsigned 32-bit integers and no shift operators, so 32-bit values live in a 64-bit `LongLong`: addition is masked with `And &HFFFFFFFF`, right shift is division by a power of two, and rotate-right is a right shift `Or` a masked left shift
- **Type description JSON (`TypeHash.bas`):** each `.msg` is transcribed as a table of "name : type ID : capacity : string capacity : nested type", and the JSON is built byte-for-byte identical to `rosidl_generator_type_description`'s output: separators `", "` and `": "`, no `default_value`, referenced types sorted by name
- **Peers' type hashes:** shown in the type hash column of the endpoints sheet. For types Excel knows, the value is compared with Excel's own: green if equal, red if not

Verification (`tools/typehash_test.ps1`): the three official SHA-256 test vectors and the four type hashes from ROS 2's distributed `.json` files (Twist / Vector3 / turtlesim_msgs Pose / ParticipantEntitiesInfo) all match. The seven computations take about 20 ms in total.

From real ROS 2:

```
$ ros2 topic info -v /turtle1/pose
Node name: excel
Node namespace: /
Topic type hash: RIHS01_37b07ace09a0ed2c5b774b1410dec972dfd1d292de5656ebc2b075ac646e09c8
Endpoint type: PUBLISHER
GID: 45.58.43.45.4c.66.f2.d7.00.a9.31.40.00.00.01.03
```

![Type hash check: Fast DDS's Pose / Twist / ParticipantEntitiesInfo match Excel's own computation (green)](docs/lv6_typehash.png)

## Source layout

```
src/
  RtpsNet.bas       UDP over raw Winsock calls (multicast join, non-blocking receive, interface enumeration)
  RtpsBytes.bas     endian-aware integer reads, hex dumps, UTF-8 conversion, CDR strings
  RtpsParse.bas     RTPS header, submessages, SPDP/SEDP parameter lists
  RtpsNode.bas      Excel's own participant: SPDP/SEDP, HEARTBEAT/ACKNACK/GAP/resend,
                    Twist parsing (subscriber), Pose sending (reliable publisher)
  Sha256.bas        SHA-256 in VBA (unsigned 32-bit arithmetic emulated with LongLong)
  TypeHash.bas      type description JSON and RIHS01 type hashes
  Turtle.bas        turtlesim on the grid sheet: motion model and cell drawing
  ExcelView.bas     sheet output, workbook setup
  RtpsApp.bas       receive loop (3 sockets) driven by SetTimer + AddressOf, start / stop
  ThisWorkbook.cls  cleanup when the workbook opens / closes
build.ps1           builds ROS2Excel.xlsm from src
tools/
  fake_spdp.py      fake DDS participants for testing (Python standard library only)
  real_cyclone.py   a real Cyclone DDS participant (pip install cyclonedds)
  cyclone_probe.py  checks from the Cyclone DDS side that Excel is seen and matches
  ros2_graph.sh     ros2 node list / node info from real ROS 2 in WSL (use as e2e_test.ps1 -Sender)
  ros2_echo.sh      sends cmd_vel and receives pose from real ROS 2 in WSL (starts pose_listener.py)
  ros2_side.sh      sends cmd_vel with ros2 topic pub in WSL
  typehash_test.ps1 checks SHA-256 and type hashes against known values
  e2e_test.ps1      sender -> synchronous receive (ListenFor) -> dump the sheets (.sh senders run in WSL)
  timer_test.ps1    checks the same path as the buttons (StartListen / StopListen)
  make_gif.ps1      records docs/excel_turtle.gif from a real ROS 2 run
```

The source is kept in UTF-8. The VBA editor imports `.bas` files as ANSI (cp932 on Japanese Windows), so `build.ps1` converts them first; a character that cp932 cannot represent (an emoji, for example) stops the build with an error.

## Building from source

1. In Excel: File → Options → Trust Center → Trust Center Settings → Macro Settings, turn on "Trust access to the VBA project object model"
2. Run:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

## Tests

```powershell
# Two fake participants (Fast DDS-like LE / Cyclone-like BE), through "left" and "lost"
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1

# Real Cyclone DDS (pass a Python that has cyclonedds installed)
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender real_cyclone.py -Seconds 12
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 15

# Still delivered when 30% of new samples are dropped?
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 14 -DropPct 30

# Real ROS 2 in WSL
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Sender ros2_graph.sh -SenderSeconds 40 -Seconds 50   # node list / node info
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Sender ros2_echo.sh -SenderSeconds 20 -Seconds 28    # cmd_vel and pose

# The asynchronous path used by the buttons
powershell -ExecutionPolicy Bypass -File .\tools\timer_test.ps1
```

## Implementation notes

- `4 * 1024 * 1024` overflows in VBA (it is Integer × Integer). Write `&H400000`
- Joining a multicast group on `0.0.0.0` lets the OS pick the interface with the best route. On this PC that was a Wi-Fi Direct virtual adapter (169.254.x.x), so no real DDS packets arrived. The fix: enumerate the interfaces with `WSAIoctl(SIO_GET_INTERFACE_LIST)` and join on every one of them
- Real Cyclone DDS was sending its SPDP from the Tailscale interface
- Excel's `Application.OnTime` has 1-second resolution, so it cannot drive the receive loop. Instead, `user32`'s `SetTimer` gets a callback through `AddressOf` and runs every 50 ms. If VBA is reset, the orphaned timer stops itself with `KillTimer` inside the callback
- Structures (`sockaddr_in` / `ip_mreq` / `INTERFACE_INFO`) are built and read as byte arrays rather than VBA `Type`s
- RTPS timestamps (INFO_TS) come from `kernel32`'s `GetSystemTimeAsFileTime`, received into a `Currency` (a 64-bit integer scaled by 1/10000) and converted back
- In ACKNACK bitmaps, the most significant bit of each word comes first. VBA's `Long` is signed, so `&H80000000` must be handled as a negative number
- Not yet checked in Wireshark. Correctness is backed by real Cyclone DDS and Fast DDS accepting and matching Excel
- To get square cells, set the column width (in characters) first, then use that column's `Width` (in points) as the row height
- A RELIABLE reader delivers in sequence order only, so one missing sample holds up every later one. With HEARTBEATs only once a second, the peer was slow to notice samples dropped near the end. Piggybacking a HEARTBEAT on each DATA, as the reference implementations do, fixed it
- Driving a receiving Excel from outside (COM) is sometimes refused with `RPC_E_CALL_REJECTED` when it collides with the timer callback. Excel is not hung; the test scripts wait briefly and retry
- At first Fast DDS discarded the `ros_discovery_info` announcement (`RTPS_WRITER_PROXY_DATA Error: Received with error.`). The cause: a `'` comment in the middle of a line of `:`-separated VBA statements, which turned every statement after it into a comment, so `PID_HISTORY` went out with length 0. Fast DDS drops the whole announcement if it fails to parse a single QoS; Cyclone DDS does not care
- Coloring matching / mismatching type hashes with a `COUNTIFS($E:$E, ...)` conditional format made every cell write recalculate the whole column, and one row took 300 ms to write. The colors are now set directly from VBA when writing
- Multicast does not reach ROS 2 in WSL, so answering SPDP by unicast only once meant that a single lost packet left the peer unaware of Excel. The 3-second announcement now also goes by unicast to every known peer. On a busy PC, a burst of SEDP could also overflow the UDP receive buffer; any message that takes over 0.1 s is broken down in column G of the log sheet
- Read the `recvfrom` failure reason from `Err.LastDllError`, not `WSAGetLastError`: VBA saves GetLastError right after a `Declare` call, but may overwrite the live value afterwards
- Trail cells hold the number 1 and the turtle cell holds text (🐢). The number format `;;;@` hides numbers only, and conditional formats `ISTEXT` and `=1` color them


## License

[MIT](LICENSE)
