# 【ROS2/VBA】Excelで始めるROS 2

[English](README.md) | 日本語

Excel の VBA だけで DDS (RTPS プロトコル) を一から実装し、Excel を ROS 2 のノードにするプロジェクトです。

- Python・アドイン・外部 DLL は使いません。呼ぶのは Windows 標準の `ws2_32.dll` / `kernel32.dll` / `user32.dll` だけです
- `.xlsm` 1 ファイルで完結します

## 進み具合

| Lv | 内容 | 状態 |
|---|---|---|
| 1 | 気配検知: SPDP を受信して、ネットワーク上の DDS 参加者をシートに一覧表示 | ✅ |
| 2 | 参加表明: Excel 自身が SPDP / SEDP を送る | ✅ |
| 3 | 亀が動く: `rt/turtle1/cmd_vel` を購読し、方眼紙の亀を動かす | ✅ |
| 4 | 亀が喋る: `rt/turtle1/pose` を送信 | ✅ |
| 5 | 名乗る: `ros2 node list` に `/excel` を出す (信頼性ありの通信) | ✅ |
| 6 | 型ハッシュ: RIHS01 のための SHA-256 を VBA で書く | ✅ |

## Lv1 でできること

`239.255.0.1:7400` (ドメイン 0 の場合) に流れる SPDP パケットを受け取り、「参加者」シートに 1 参加者 1 行で表示します。

- DDS 実装 (ベンダー ID から判定: Fast DDS / Cyclone DDS / Connext など)
- GUID プレフィックス、RTPS バージョン、ドメイン ID、リース期間
- USER_DATA (ROS 2 なら `enclave=/;`)
- プロパティ (Fast DDS ならホスト名・ユーザー名・プロセス ID、Cyclone DDS なら実行ファイル名・PID・ホスト名)
- ロケーター (相手が待ち受けている IP:ポート)
- 状態: `生存` / `退出` (ノード終了時の通知を受信) / `途絶` (リース期間内に告知が来ない)

「ログ」シートには受信したパケットを 1 行ずつ記録し、サブメッセージの並び (`INFO_DST INFO_TS DATA(SPDP)` など) を表示します。

## Lv2 でできること

Excel 自身が DDS 参加者として名乗り出ます。

- **SPDP の送信:** GUID プレフィックスの先頭 5 バイトは `45 58 43 45 4c` (= "EXCEL")、ベンダー ID は未登録 (00.00) です。3 秒ごとに、マルチキャストを扱える各インターフェースから `239.255.0.1:7400` へ告知します。停止時には退出の通知を送ります
- **ポートの確保:** participantId を 0 から順に試し、メタトラフィック用 (7410+2p) とユーザーデータ用 (7411+2p) のユニキャストのポートを確保します
- **SEDP の送信:** 「`rt/turtle1/cmd_vel` を `geometry_msgs::msg::dds_::Twist_` 型で購読する (BEST_EFFORT / VOLATILE)」を、パラメータリストを手で組み立てて相手ごとに送ります
- **信頼性ありの通信:** HEARTBEAT を送り、相手の ACKNACK に応じて再送します。相手の HEARTBEAT には、欠けている番号を ACKNACK で要求します
- **相手の SEDP の受信:** 相手の発行・購読を「エンドポイント」シートに一覧表示します (トピック、型、信頼性、耐久性、ROS 2 名)

購読するトピック・型・参加者名は「設定」シートで変えられます。

本物の Cyclone DDS で確認した内容 (`tools/cyclone_probe.py`):

```
[match] publication matched: current=1 total=1
[spdp] EXCEL participant seen: 45.58.43.45.4c.30.e5.0d.2e.b1.6a.a7
[sedp] EXCEL subscription: topic=rt/turtle1/cmd_vel type=geometry_msgs::msg::dds_::Twist_
```

Cyclone DDS の書き手が Excel の読み手とマッチし、Twist のデータ (`DATA(user:...)`) が Excel のユーザー用ポートに届き始めます。その中身の解析が Lv3 です。

## Lv3 でできること

「方眼紙」シート (44 × 44 マス) が turtlesim になります。

![本物の ROS 2 から円を描かせたところ](docs/excel_turtle.gif)

![Cyclone DDS から四角形の指令を送ったところ](docs/lv3_square.png)

- **データの選別:** 同じトピック・同じ型の発行者 (SEDP で知ったもの) か、自分の読み手宛ての DATA だけを受け取ります
- **CDR の解析:** `geometry_msgs/msg/Twist` (float64 × 6) を取り出します。float64 はバイト列を `kernel32` の `RtlMoveMemory` で `Double` に流し込んで読みます。XCDR1 (8 バイト境界) と XCDR2 (4 バイト境界、appendable 型の DHEADER) の両方に対応しています
- **運動モデル:** 本家 turtlesim と同じです。画面は 11.088889 四方で、亀は中央・向き 0 から出発します。指令を受けたらその速度で進み、1 秒新しい指令が来なければ止まり、壁ではみ出さずに止まります。積分は 16ms 刻みです
- **描画:** 図形は使わず、セルだけで描きます。亀のいるセルには 🐢 (U+1F422、VBA ではサロゲートペア `ChrW$(&HD83D) & ChrW$(&HDC22)`) を入れ、通ったセルには数値 1 を入れます。色はすべて条件付き書式で付けます。速く動いて飛んだマスは、ブレゼンハムの線で埋めます

確認内容: 指令 (2.0, 1.8) を 24 回送ると、亀は中心 (5.544, 6.655)、半径 1.111 の円を描くはずです。Excel の亀は、中心から 1.119 の位置で、向き -2.62 rad (理論値 -2.60) になりました。

## Lv4 でできること

方眼紙の亀の姿勢を `rt/turtle1/pose` (`turtlesim_msgs::msg::dds_::Pose_`、float32 × 5) として発行します。Jazzy 以降、turtlesim のメッセージは `turtlesim_msgs` パッケージにあります。Humble が相手なら、「設定」シートの型を `turtlesim::msg::dds_::Pose_` にしてください。Excel が DataWriter になります。

- **SEDP での告知:** 「`rt/turtle1/pose` を RELIABLE / VOLATILE で発行する」を、購読の告知と並べて送ります
- **相手の把握:** 相手の SEDP から、同じトピック・同じ型の購読者を見つけて宛先にします。宛先は、エンドポイント個別のロケーター (`PID_UNICAST_LOCATOR`) があればそれを、無ければ参加者の既定のユニキャストを使います
- **RELIABLE の書き手:** ROS 2 の購読者は既定で RELIABLE を求めるので、それに応えます
  - 直近 32 件の送信履歴を持ちます
  - DATA には毎回 HEARTBEAT を相乗りさせ、加えて 1 秒ごとに HEARTBEAT を送ります
  - ACKNACK で要求された番号は履歴から再送し、履歴から消えた番号は GAP で欠番として知らせます
- **頻度:** 既定は 10Hz です。読み手がいないときは送りません

確認内容 (`tools/cyclone_probe.py`、Cyclone DDS の RELIABLE / KEEP_LAST(10) の読み手):

```
[sedp] EXCEL publication: topic=rt/turtle1/pose type=turtlesim::msg::dds_::Pose_
[pose] first pose from Excel: Pose(x=5.62, y=5.55, theta=0.07, linear_velocity=2.0, angular_velocity=1.8)
[pose] received 101 poses from Excel
```

再送の試験として、「設定」シートの「わざと落とす(%)」を 30 にして新規送信の 3 割を送らないようにしました。それでも、落とした 26 件は Cyclone DDS の ACKNACK に応じて 26 件とも再送されました (`dropped=26 resent=26`)。

```powershell
# 30% を落としても届くか
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 14 -DropPct 30
```

```powershell
# 円を描く / 四角形を描いて PNG に書き出す
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 15
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 14 -SenderArgs '--pattern square' -Snapshot C:\path\to\out.png
```

## Lv5 でできること

DDS の参加者が見えるだけでは、ROS 2 のノードにはなりません。`ros2 node list` は、各参加者が `ros_discovery_info` トピックに書く「この参加者にはこのノードがいて、この読み手・書き手を持っている」という表を読んでいます。Excel もこの表を書きます。

- **型:** `rmw_dds_common::msg::dds_::ParticipantEntitiesInfo_`。参加者の GID (16 バイト = GUID)、ノードの名前空間 `/` と名前 `excel`、読み手の GID (`cmd_vel`)、書き手の GID (`pose`) を CDR で並べます
- **QoS:** RELIABLE / TRANSIENT_LOCAL です。後から起動した `ros2 node list` にも、手持ちの 1 件 (SN=1) を渡します。新しい読み手とマッチしたらすぐに送り、ACKNACK で求められたら再送します
- **SEDP:** 発行の告知は `pose` (SN=1) と `ros_discovery_info` (SN=2) の 2 件になりました

本物の ROS 2 (Lyrical / Fast DDS、WSL2) で確認した内容:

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

rclpy のノード (`tools/pose_listener.py`) から `cmd_vel` で円を描かせると、Excel は 350 件の指令を受けて亀を動かしました。その間に送った `pose` 152 件は、152 件とも ROS 2 側に届きました。

![本物の ROS 2 から円を描かせたところ](docs/lv5_ros2.png)

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Sender ros2_graph.sh -SenderSeconds 40 -Seconds 50   # node list / node info
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Sender ros2_echo.sh -SenderSeconds 20 -Seconds 28    # cmd_vel と pose
```

## Lv6 でできること

ROS 2 (Iron 以降) は、SEDP の USER_DATA に `typehash=RIHS01_<64桁>;` を載せます。中身は、型の記述 (フィールド名と型番号の一覧、入れ子の型の記述も含む) を決まった書式の JSON にし、その SHA-256 を取ったものです。Excel もこれを自分で計算して載せます。

- **SHA-256 (`Sha256.bas`):** Windows の CryptoAPI / CNG は使わず、FIPS 180-4 のとおりに VBA で書きました。VBA には符号なし 32 ビット整数もシフト演算子もありません。そこで 64 ビットの `LongLong` に 32 ビット値を入れます。足し算は `And &HFFFFFFFF` で切り、右シフトは 2 の累乗で割り、右回転は右シフトと左シフトの `Or` で作ります
- **型記述の JSON (`TypeHash.bas`):** `.msg` を「名前:型番号:容量:文字列容量:入れ子の型」の表に書き写し、`rosidl_generator_type_description` と 1 バイトも違わない JSON を組み立てます。区切りは `", "` と `": "`、`default_value` は除き、参照する型は名前の順に並べます
- **相手の型ハッシュの表示:** 「エンドポイント」シートの「型ハッシュ」列に表示します。Excel が記述を知っている型なら、自分で計算した値と比べて、一致すれば緑、食い違えば赤にします

照合結果 (`tools/typehash_test.ps1`): SHA-256 の公式テストベクトル 3 つと、ROS 2 が配布している `.json` の型ハッシュ 4 つ (Twist / Vector3 / turtlesim_msgs の Pose / ParticipantEntitiesInfo) がすべて一致しました。7 つの計算は合わせて約 20ms です。

本物の ROS 2 からの見え方:

```
$ ros2 topic info -v /turtle1/pose
Node name: excel
Node namespace: /
Topic type hash: RIHS01_37b07ace09a0ed2c5b774b1410dec972dfd1d292de5656ebc2b075ac646e09c8
Endpoint type: PUBLISHER
GID: 45.58.43.45.4c.66.f2.d7.00.a9.31.40.00.00.01.03
```

![型ハッシュの照合: Fast DDS の Pose / Twist / ParticipantEntitiesInfo が Excel の計算と一致 (緑)](docs/lv6_typehash.png)

## 構成

```
src/
  RtpsNet.bas      Winsock を素手で呼ぶ UDP 層 (マルチキャスト参加・ノンブロッキング受信・インターフェース列挙)
  RtpsBytes.bas    エンディアン指定の整数読み取り、16進表示、UTF-8 変換、CDR 文字列
  RtpsParse.bas    RTPS ヘッダ・サブメッセージ・SPDP/SEDP パラメータリストの解析
  RtpsNode.bas     Excel 自身の参加者: SPDP/SEDP の組み立てと送信、HEARTBEAT/ACKNACK/GAP/再送、
                   Twist の解析 (購読)、Pose の送信 (RELIABLE の発行)
  Sha256.bas       SHA-256 を VBA だけで (LongLong で符号なし 32 ビット演算を再現)
  TypeHash.bas     型記述の JSON を組み立て、RIHS01 型ハッシュを求める
  Turtle.bas       方眼紙の turtlesim: 運動モデルとセルでの描画
  ExcelView.bas    シートへの表示、ブックの初期設定
  RtpsApp.bas      SetTimer + AddressOf による受信ループ (3 ソケット)、開始・停止
  ThisWorkbook.cls ブックを開く・閉じるときの後始末
build.ps1          src から ROS2Excel.xlsm を組み立てる
tools/
  fake_spdp.py     テスト用の擬似 DDS 参加者 (Python 標準ライブラリのみ)
  real_cyclone.py  本物の Cyclone DDS 参加者 (pip install cyclonedds)
  cyclone_probe.py Cyclone DDS 側から Excel が見えるか・マッチするかを確認
  ros2_graph.sh    WSL の本物の ROS 2 から ros2 node list / node info (e2e_test.ps1 の -Sender に指定)
  ros2_echo.sh     WSL の本物の ROS 2 から cmd_vel を送り pose を受ける (pose_listener.py を起動)
  ros2_side.sh     WSL の ros2 topic pub で cmd_vel を送る
  typehash_test.ps1 SHA-256 と型ハッシュを既知の値と照合
  e2e_test.ps1     送信 → 同期受信 (ListenFor) → シートの中身を表示 (.sh を指定すると WSL で動かす)
  timer_test.ps1   ボタンと同じ経路 (StartListen / StopListen) の確認
```

ソースは UTF-8 で管理しています。VBE は `.bas` を ANSI (cp932) として読み込むので、`build.ps1` が変換してから取り込みます。cp932 にない文字 (例: 波ダッシュ `〜`) を使うと、ビルドがエラーで止まります。

## ビルド

1. Excel の [ファイル] → [オプション] → [トラスト センター] → [トラスト センターの設定] → [マクロの設定] で、「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」をオンにする
2. 次を実行する

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

## 使い方

1. `ROS2Excel.xlsm` を開き、マクロを有効にする
2. 「方眼紙」シートか「参加者」シートの [受信開始] を押す
3. 同じネットワークで `ros2 run turtlesim turtle_teleop_key` を起動し、矢印キーを押すと亀が動く
4. ほかのノードも「参加者」「エンドポイント」シートに並ぶ。ノードを Ctrl+C で止めると `退出` になる

「設定」シートでドメイン ID (`ROS_DOMAIN_ID`) と受信インターフェースを変えられます。インターフェースの既定は `auto` で、マルチキャストを扱えるインターフェースすべてで受信します。

### 注意

- **受信中に VBA を編集しないでください。** タイマーのコールバック先が消え、Excel ごと落ちます。先に [停止] を押してください
- 初回の受信開始時に、Windows ファイアウォールの許可を求められることがあります。別の PC からのパケットを受け取るには許可が必要です
- 64 ビット版 Office 専用です (`PtrSafe` / `LongPtr`)

## WSL2 の ROS 2 を相手にする場合

ミラーモードにしても、Windows と WSL の間ではマルチキャストが通りませんでした (WSL 2.x / 3.0、この PC で確認)。そこで、ユニキャストで見つけ合うようにします。

1. `%USERPROFILE%\.wslconfig` に次を書き、`wsl --shutdown` で再起動します。`hostAddressLoopback` が無いと、WSL から `192.168.x.x` (ホストと同じ IP) 宛てに送ったパケットが Linux 自身に戻り、Excel に届きません

```ini
[wsl2]
networkingMode=mirrored

[experimental]
hostAddressLoopback=true
```

2. WSL 側で `export ROS_STATIC_PEERS=127.0.0.1` とします。ROS 2 は `127.0.0.1:7410` などへ SPDP を直接送り、Excel はそれに直接答えます

ほかに気づいたこと:

- この WSL では、Fast DDS のプロセス同士も UDP では見つけ合えませんでした (共有メモリだけにすると見つかります)。Excel との通信には影響しません
- `ros2 topic echo` は ROS 2 デーモンの応答を待ったまま止まりました。そのため、テストでは rclpy の小さなスクリプト (`tools/pose_listener.py`) を使います

## テスト

```powershell
# 擬似参加者 2 つ (Fast DDS 風 LE / Cyclone 風 BE) で、退出と途絶まで確認
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1

# 本物の Cyclone DDS で確認 (cyclonedds を入れた Python を指定)
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender real_cyclone.py -Seconds 12

# Lv2: Cyclone DDS から Excel が見え、マッチするか
powershell -ExecutionPolicy Bypass -File .\tools\e2e_test.ps1 -Python <venv>\Scripts\python.exe -Sender cyclone_probe.py -SenderSeconds 12 -Seconds 15

# ボタンと同じ非同期の経路で確認
powershell -ExecutionPolicy Bypass -File .\tools\timer_test.ps1
```

## 実装メモ

- `4 * 1024 * 1024` は VBA では Integer 同士の掛け算になり、オーバーフローします。`&H400000` と書きます
- `0.0.0.0` でマルチキャストに参加すると、OS は経路の優先度が一番高いインターフェースを選びます。この PC では、それが Wi-Fi Direct の仮想アダプター (169.254.x.x) でした。そのため、本物の DDS のパケットが届きませんでした。対策として `WSAIoctl(SIO_GET_INTERFACE_LIST)` でインターフェースを列挙し、すべてで参加しています
- 本物の Cyclone DDS は Tailscale のインターフェースから SPDP を送っていました
- Excel の `Application.OnTime` は 1 秒刻みなので使えません。`user32` の `SetTimer` に `AddressOf` でコールバックを渡し、50ms ごとに受信します。VBA がリセットされて迷子になったタイマーは、コールバックの中で自分を `KillTimer` して止めます
- 構造体 (`sockaddr_in` / `ip_mreq` / `INTERFACE_INFO`) は `Type` を使わず、バイト配列として組み立て、読み取ります
- RTPS のタイムスタンプ (INFO_TS) は `kernel32` の `GetSystemTimeAsFileTime` を `Currency` 型で受けて作ります。64 ビット整数を 1/10000 した値として入ってくるのを、逆算して使います
- ACKNACK のビットマップは「各ワードの最上位ビットが先頭」です。VBA の `Long` は符号付きなので、`&H80000000` は負の数として扱います
- Wireshark での表示はまだ確認していません。正しさの根拠は、本物の Cyclone DDS が受け入れてマッチしたことです
- 方眼紙のマスを正方形にするには、列幅 (文字数単位) を先に決め、その列の `Width` (ポイント) を行の高さに入れます
- RELIABLE の読み手は番号順にしか渡さないので、1 件欠けると後ろのサンプルも止まります。HEARTBEAT が 1 秒ごとだけだと、最後の方で落とした分に相手がなかなか気づきません。本家の実装と同じように、DATA に HEARTBEAT を相乗りさせて解決しました
- 受信中の Excel を外 (COM) から操作すると、タイマーのコールバックと重なったときに `RPC_E_CALL_REJECTED` で断られます。Excel が固まったわけではないので、テストスクリプトは少し待ってやり直します
- 最初は Fast DDS に `ros_discovery_info` の告知を捨てられました (`RTPS_WRITER_PROXY_DATA Error: Received with error.`)。原因は、VBA の `:` で 1 行に並べた文の途中に `'` のコメントを書いたことでした。それより後ろの文が丸ごとコメントになり、長さが 0 のままの `PID_HISTORY` を送っていました。Fast DDS は QoS を 1 つでも読み損ねると、告知ごと捨てます。Cyclone DDS は気にしません
- 型ハッシュの一致・不一致を、最初は条件付き書式の `COUNTIFS($E:$E, ...)` で色分けしました。すると、セルに 1 つ書くたびに列全体の再計算が走り、1 行書くのに 300ms かかるようになりました。色は VBA で書くときに直接付けるように直しました
- WSL の ROS 2 にはマルチキャストが届かないので、SPDP を最初の 1 通だけユニキャストで返していると、それを取りこぼしたときに相手が Excel に気づきません。3 秒ごとの告知で、知っている相手にはユニキャストでも送るようにしました。また、PC が重いと SEDP をまとめて受けたときに処理が詰まり、UDP の受信バッファがあふれます。0.1 秒以上かかったメッセージは、「ログ」シートの G 列に内訳を残します
- `recvfrom` の失敗理由は `WSAGetLastError` ではなく `Err.LastDllError` で取ります。VBA は Declare の呼び出しの直後に GetLastError を退避しますが、その後 VBA 自身が値を書き換えることがあるためです
- 軌跡のセルは数値 1、亀のセルは文字 (🐢) です。表示形式 `;;;@` で数値だけを見えなくし、条件付き書式の `ISTEXT` と `=1` で色を分けます

## ライセンス

[MIT](LICENSE)
