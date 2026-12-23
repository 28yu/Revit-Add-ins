# Tools28Render — レイトレーシングの描画プログラム

Revit の「リアルタイムレンダリング」ボタン（`Commands/RealtimeRender/`）から起動される、
別プログラム（exe）の描画エンジンです。C++ と Vulkan で書かれています。

- GPU の**光の計算専用回路**（RT コア、`VK_KHR_ray_query`）で、影・反射・間接光を計算する
- RT コアの無い GPU（Intel の内蔵 GPU、古い GTX など）では、**CPU で作った BVH をシェーダーで自分でたどる予備の方式**に
  自動で切り替える（同じ絵になるが遅いので、半分の大きさで描いて拡大する）
- **ノイズ除去**: 前のフレームの結果を今のカメラ位置に合わせて重ね（再投影）、面の境目を守りながら周りの画素と平均する
  （SVGF 方式）。動いている間もざらつかず、止まると足し合わせが進んで正確な結果に近づく
- **動いている間は 4 画素に 1 つだけ光を追う**: 2×2 画素のうち 1 つ（フレームごとに入れ替える）だけ光の通り道を計算し、残りは
  「最初に見えている面（色・位置・向き）」だけ調べて、明るさを同じ面の上の周りの画素から補う（`sparse_fill.comp`）。光の計算がおよそ 1/4 になり、
  テクスチャや輪郭は全部の画素で求めるのでぼけない。止まると全部の画素で計算する。速い GPU（1 フレームに 2 回以上計算できる）では使わない
- **止まったら AI で仕上げ**: カメラが止まると、足し合わせた結果を Intel **Open Image Denoise**（CPU で動く AI のノイズ除去）に回し、
  できたら差し替える（別のスレッドで計算するので画面は止まらない。止まってから 12・48・192・768 フレーム目に作り直す）。
  画像・360° の書き出しも最後に 1 回仕上げる（そのぶん足し合わせる回数を半分にした）。DLL が無いとき（ビューアの exe）は今まで通り
- **空・地面**: 雲のある青空と、地平線まで続くベージュの地面（モデルの一番下の高さ）。遠くは霞む（Enscape に近い見え方）
- **照明器具**: ファミリの測光の設定（明るさ・色温度・配光・光源の形）から光源を作り、影も計算する（実際の明るさの単位なので、昼は控えめ・夜はよく見える）
- **マテリアルの外観**（Revit の外観タブ）の色・イメージ（テクスチャ）・反射率・粗さ・透明度・レリーフ パターン（凹凸）・自己発光を使う。
  テクスチャは遠くほど縮小した段（ミップマップ）を使うので、遠くの模様がちらつかない
- 速い GPU では 1 フレームで複数回（1〜4 回、約 30 fps を目安に自動調整）計算して、動いている間の画質を上げる
- **ライブ同期**: Revit でモデルを変更すると、自動で描画ウィンドウに反映される（右上の「同期中」ボタンで止める / 再開）。
  視点は連動しない（描画ウィンドウと Revit のビューは別々に動かす）
- **書き出し**（ウィンドウ右上のボタン）: 画像（JPEG。背景を透明にするときは PNG）／360°画像（ブラウザで見回せる HTML 1 つ）／
  ビューア（シーンを詰めて中に入れた exe。Revit の無い PC でもダブルクリックで歩き回れる）
- 描画は Revit とは別のプログラムで行うので、ここで問題が起きても Revit は止まらない

## 仕組み

```
Revit（Tools28.dll）                       Tools28Render.exe
  RealtimeRenderCommand                      main.cpp        起動・設定
    SceneExportContext  … 3Dビューの形を集める   scene.cpp       シーンファイルの読み込み・確認用の部屋
    AppearanceReader    … マテリアルの外観を読む
    LightReader         … 照明器具の測光の設定を読む
    TextureLoader       … テクスチャ画像を探して読む
    SceneWriter         … %TEMP%\Tools28\Render\scene.t28s を書く
    → Tools28Render.exe --scene … --lang JP    vk_context.cpp  GPU の選択（NVIDIA などの独立 GPU を優先）
                                               bvh.cpp         BVH（予備の方式・マウス位置の物を調べる）
                                               renderer.cpp    加速構造の作成・1フレームの描画・案内の重ね合わせ
                                               shaders/        光の計算（GPU 上で動く）※下の表
                                               window_app.cpp  ウィンドウ・操作 / offscreen.cpp 画像の書き出し
                                               help_overlay.cpp 操作の案内・ツールバー・お知らせの絵（Windows のフォントを使う）
                                               export.cpp      書き出し（保存先の画面・PNG・360°の HTML・ビューアの exe）
```

シーンファイル（`.t28s`）の形式は `src/scene.cpp` の先頭に書いてあります（今は版 7）。

**同じ形は 1 回だけ持つ（インスタンス化）**: Revit 側（`SceneExportContext`）が、ファミリの置き場所ごとに形を集めて中身を比べ、
同じ形なら「置き場所（3 行 4 列の行列）」だけを書く。描画側は形ごとに加速構造（BLAS）を 1 つ作り、置き場所の数だけ TLAS に並べる
（予備の方式は 2 段の BVH: 上の段が置き場所、下の段が形）。1 回しか使わない形（壁・床など）は `Scene::mergeRarelyUsedMeshes` が
1 つにまとめる（加速構造の数を増やさないため）。`--no-instancing` で全部まとめて描ける（比較用）。
Revit 2023 以降は、同じファミリの形（SymbolGeometryId）の 2 回目からは Revit で形を読まずに並べる（書き出しが速くなる）。

**落ちないための工夫**: 光の計算を横長の帯に分けて GPU に送る（帯 1 本 0.3 秒以下。Windows の GPU リセット＝約 2 秒を防ぐ）、
描く大きさ・書き出す大きさを GPU のメモリに収まるまで自動で縮める、頂点を 24 バイトに詰める。
**形式を変えるときは `Commands/RealtimeRender/SceneWriter.cs` も同時に直すこと。**

## シェーダー

| ファイル | 内容 |
|--|--|
| `atmosphere.glsl` | 雲の無い空の色・太陽の色（朝夕の橙〜桃色を含む）。空を描く `sky.comp` と光の計算の両方で使う |
| `common_head.glsl` / `common_body.glsl` | 共通部分（空・太陽・材質・テクスチャ・光の通り道） |
| `pathtrace_hw.comp` | ハード版。当たり判定を RT コアで行う（Vulkan 1.2 + ray query） |
| `pathtrace_sw.comp` | ソフト版（予備）。BVH を自分でたどる（Vulkan 1.0 で動く） |
| `sparse_fill.comp` | 動いている間、光を追わなかった画素の明るさを、同じ面の上の周り 3×3 の光を追った画素から補う |
| `temporal.comp` | ノイズ除去 その1: 前のフレームを再投影して重ねる。ばらつき（分散）も求める |
| `atrous.comp` | ノイズ除去 その2: 位置・向き・明るさが近い画素だけで平均（間隔 1〜16 画素で 5 回） |
| `localexp_down.comp` | 大まかな明るさ: 8×8 画素ごとの明るさ（対数）を小さい画像に。自動露出の集計（平均と度数分布）と、まぶしい所のにじみの元の取り出しも |
| `localexp_blur.comp` | 大まかな明るさを、明るさの境目を守りながらぼかす（縦・横） |
| `bloom_blur.comp` | まぶしい所のにじみ（ブルーム）: 縦横 1/8 の画像を横・縦にぼかす |
| `composite.comp` | 仕上げ: 面の色を掛け戻し、ローカルトーンマッピング、にじみを足す、トーンマッピング、縞を散らす（ディザ） |
| `sky.comp` | 空と雲（体積の積雲・巻雲・うろこ雲）を 1 枚の画像に描く（a = 雲に隠れずに太陽が見える割合） |
| `sky_cdf.comp` | 空と地面の「明るさの地図」（方位 64 × 高さ 64）。拡散面で空・地面の光を直接狙う向きを選ぶのに使う |

**止まっている間の仕上げ（`src/oidn.cpp` と `Renderer` の「仕上げ」）**: `temporal` の後に、足し合わせた明るさ（面の色で割ったもの）・面の色・面の向きを
CPU から読めるバッファに写す → GPU が終わったら別のスレッドで Open Image Denoise（`RT` フィルタ、hdr・cleanAux・高品質）→ 次のフレームで
GPU の画像に書き戻し、`atrous` の代わりに使う（面の色で割った値に戻して渡すので、`composite` 以降はそのまま）。カメラが動いたら結果は捨てる。
DLL は exe の横の `oidn` フォルダから実行時に読む（`tbb12.dll` を先に場所を指定して読む。読まないと CPU 用の部品が見つからない）
| `overlay.comp` | 操作の案内を画面に重ねる |

**空の描き方**: 太陽・雲の量・明るさが変わったときだけ、まず粗い絵（2048×512）を描いてすぐ見せ、細かい絵（8192×2048）を小さなタイルに分けて
1 フレームに数ミリ秒ずつ描き足し、描き終わったら差し替える（ログ `Sky computed` → `Sky refined`）。歩き回っている間は絵を読むだけなので、
雲を作り込んでも操作の重さは変わらない。書き出し・画像モードは最初から細かい絵を使う（`finishSky`）。RT コア無し・GPU メモリ 3.5GB 未満は 4096。

**ローカルトーンマッピング**（屋根の下から外を見たときに外が白くとばないように）: 画面の平均と、明るい所（上位 5%）の明るさを毎フレーム測り、
明るい所が平均から大きく離れている画面だけ、平均より明るい「大まかな明るさ」を縮める（上位 5% が平均 +1.6 段あたりに来るように）。
差が小さい普通の屋外の絵は変わらない。細かい模様の明暗はそのまま残す。`--local-tonemap 0` で切れる（比較用）。

パストレースは「最初に見えている面の色」で割った明るさを出し、仕上げで掛け戻す（色の境目をぼかさないため）。
ガラスは素通りした先の物を「最初に見えている面」にする（窓の外の景色が動いたときににじまないように）。
鏡（つるつるの金属）は、映っている物の虚像（鏡の向こうにあるとみなした位置・向き）を「最初に見えている面」にする（動いたときに映り込みが残像にならないように）。
そのためガラスは毎回同じ計算（必ず通り抜け＋空の映り込み）にしている。

GPU の選び方（`vk_context.cpp`）: RT コアのある独立 GPU → RT コアのある内蔵 GPU → RT コアの無い独立 GPU → RT コアの無い内蔵 GPU。
ノートPCの「内蔵 GPU ＋ NVIDIA」の構成でも NVIDIA が選ばれる。どれを選んだかはログに出る（画面には出さない）。

## 操作（ウィンドウ）

Revit の 3D ビューと同じ操作を基本にし、Enscape のような歩き回る操作も使える。
ウィンドウの左下に、マウス・キーの絵と短い言葉で案内を出す（`help_overlay.cpp`）。
右上の「×」をクリックすると「?」の記号だけになり、「?」をクリックすると開く（H キーでも切り替え）。

| 操作 | 内容 |
|--|--|
| ホイール | ズーム（カーソルの先の物に近づく） |
| ホイールを押してドラッグ | 移動（パン） |
| Shift ＋ ホイールを押してドラッグ | 回転（オービット。ドラッグを始めた位置の物が中心） |
| ホイールをダブルクリック | 全体表示 |
| 左ドラッグ | その場で見回す |
| W A S D / 矢印キー | 前後左右に歩く（Shift で速く） |
| Q / E | 下がる / 上がる |
| + / - | 明るさ（0.5 EV ずつ） |
| F | 自動露出の切り替え |
| R | 最初の視点に戻る |
| H | 操作の案内を隠す / 出す |
| P | 今の視点を画像で保存（右上の「画像」ボタンと同じ） |
| Esc | 閉じる |

## ライブ同期

```
Revit（LiveSync.cs）                                   Tools28Render.exe（window_app.cpp）
  DocumentChanged → 0.3 秒待って Idling で書き出し       0.15 秒ごとに調べる
   要素だけの変更: 変わった要素だけ書き出して
    → 差分 scene_*.t28s.d<通し番号 8 桁> を書く        →  前の分を消して差分を足し、描き直す（通し番号の順に）
   マテリアル・タイプ・3D ビュー・フィルタ・太陽など:
    → scene_*.t28s.tmp を書いて scene_*.t28s と置き換え  →  読み直す（視点はそのまま。それより前の差分は消す）
                          scene_*.t28s.pause があれば休む ←  「同期」ボタンで作る / 消す
```

- **差分**: 置き場所と光源には、それを描いている Revit の要素の ID が付いている（シーンファイル版 7。壁・床なども要素ごとに 1 つの形）。
  Revit 側は変わった要素以外を `OnElementBegin` で飛ばすので、三角形にする手間がかからない（大きなモデルでも速い）。
  描画側は、元のシーン（`prepareScene` の前）に差分を足し（`applySceneDelta`）、写して準備し直す。使われなくなった形が 2 割を超えたら詰め直す。
  変わった要素が 3000 を超えたとき・差分を書けなかったときは全体を書き出す

- シーンファイルは描画ウィンドウごとに `%TEMP%\Tools28\Render\scene_<Revit の番号>_<連番>.t28s`（2 日たったものは次の起動時に消す）
- 大きなモデルでは書き出しに時間がかかり、その間 Revit が止まる。気になるときは「同期」ボタンで止める
- 描画ウィンドウを閉じると、Revit 側の見張りも終わる

## 書き出し

| ボタン | 保存するもの | 大きさ・回数 |
|--|--|--|
| 画像（札: JPG。透明にするときは PNG） | JPEG（品質 92。保存先で .png を選べば PNG）。背景を透明にするときは PNG | 画面と同じ縦横比で長い辺 1920〜3840 画素。RT コアあり 512 回・なし 128 回足し合わせ（Open Image Denoise で仕上げるときは半分） |
| 360°（札: HTML） | HTML 1 つ（画像入り。ブラウザで開くとドラッグで見回せる。右下の「画像を保存」で JPEG を取り出せる） | 4096×2048（GPU のメモリ 5GB 以上・RT コアあり）または 2048×1024。256 回（RT コアなし 64 回。仕上げるときは半分） |
| ビューア（札: EXE） | exe（この exe ＋ シーン） | 今の視点が最初の視点になる |

- 画像・360°は、ウィンドウの描画を一時的に書き出す大きさに切り替えて足し合わせる（進み具合を表示。Esc で中止）。
  明るさは書き出しを始めたときのまま
- ビューアの exe の形式は `src/export.h` の先頭に書いてある（exe の後ろにシーンを付け足し、最後の 16 バイトで位置を示す）。
  シーンは「詰めたシーン」（`src/scene_pack.cpp`）: 頂点・三角形を前との差にしてバイトごとに並べ替え、deflate（miniz）で圧縮、色の画像は JPEG。
  .t28s の 1/10 ほどになる（位置・三角形は元どおり、面の向きは GPU と同じ 16 ビット精度）。詰めるのは別のスレッド（その間もウィンドウは動く）。
  以前の形式（.t28s をそのまま付け足したもの）も読める。
  起動時に `--scene` が無ければ自分の exe を調べる。言語は Windows の表示言語に合わせる
- ビューアは署名の無い exe なので、受け取った PC で Windows の警告が出ることがある（「詳細情報」→「実行」）

ログ: `%LOCALAPPDATA%\Tools28\Render\render.log`（どの GPU・方式を使ったか、速さ（10 秒ごとの fps）、GPU メモリの使用量、エラーの内容が残る）。
前回の起動分は `render.prev.log` に残る（落ちたあとに開き直しても、落ちたときの記録を調べられる）

## ビルド

Windows 用の exe は **Linux 上で MinGW-w64 を使って作り**、`prebuilt/win-x64/Tools28Render.exe` に置いてリポジトリに入れる。
アドインのビルド（`Tools28.csproj`）はこの exe を出力フォルダにコピーするだけで、C++ のビルドは行わない
（ユーザーの PC に C++ の開発環境が無くても AutoBuild が動くようにするため）。

```bash
# 準備（Ubuntu）: sudo apt install cmake mingw-w64 glslc
./build-windows.sh              # → prebuilt/win-x64/Tools28Render.exe を更新

# Linux 版（動作確認用）: sudo apt install libglfw3-dev mesa-vulkan-drivers
cmake -S . -B build-linux -DT28_SYSTEM_GLFW=ON && cmake --build build-linux -j
./build-linux/Tools28Render --test-scene --output test.png --width 640 --height 360 --samples 64
```

- GPU の無い Linux でも、Mesa の **lavapipe**（CPU で Vulkan を再現する）がレイトレーシングに対応しているので、
  画像書き出しモード（`--output`）で描画結果を確かめられる（遅い）
- シェーダーは glslc があればビルド時に変換され、`shaders/generated/*.spv.inc` も更新される（これもリポジトリに入れる）
- 予備の方式は `--software` で強制できるので、RT コアのある環境でも動作確認できる
- ウィンドウ表示の確認: Xvfb ＋ xdotool でマウス操作を再現して画面を撮れる。Windows 版は Wine で動く
  （Wine には日本語フォントが無いので、`drive_c/windows/Fonts/YuGothM.ttc` に Noto CJK を置くと案内の確認ができる）
- ダウンロードは git で行う（この開発環境では GitHub の圧縮ファイルのダウンロードが通らないため）

## 性能測定（改善の前後を数値で比べる）

```bash
tools/bench/run.sh                 # small と large を測って表にする（結果は build-linux/bench/）
tools/bench/run.sh huge            # いちばん大きいモデル
tools/bench/run.sh --quality       # 画質: small を「512 回足し合わせた正解」と比べる（RMSE・まだら・白とび。明るさは決め打ち）
FRAMES=16 SIZE=1280x720 tools/bench/run.sh small   # フレーム数・画像の大きさを変える
```

- 測定用のモデルは**立体駐車場**（`src/bench_scene.cpp`）。屋根の下から外を見る構図（白とび・屋根の下のノイズが出やすい）で、
  同じ形（柱・梁・車止め・車・照明）を位置だけ変えて何度も置く（今の Revit の書き出しと同じ持ち方）
  - small 約 3 万三角形 / large 約 170 万 / huge 約 670 万。画像は 512 / 2048 / 4096 画素四方
- 測るもの（ログの `BENCH {...}`）: シーンファイルの大きさ（ビューアの exe に入る量）、準備の時間（BVH・加速構造）、
  GPU メモリ（最大）、止まっている間・動いている間の 1 フレームの時間、PNG の大きさ、白とびの割合
- lavapipe（CPU）で測るので**速さの絶対値は実機と違う**。同じ環境で変更の前と後を比べるためだけに使う
- ⚠ 仕上げ（トーンマッピングなど）を変えたら、正解の画像 `build-linux/bench/small_reference.png` を消して作り直す（古い正解と比べると RMSE が意味を持たない）
- カメラを変えて見比べる: `--camera x,y,z,前x,前y,前z`（例: 外から見る `--camera "-14,-16,5,0.72,0.68,-0.12"`）

## コマンドライン

```
Tools28Render --scene model.t28s [--lang JP|US|CN]     ウィンドウで表示
Tools28Render --test-scene                              確認用の部屋
Tools28Render --scene model.t28s --output out.png       画像を作って終わる
    [--width 1280 --height 720 --samples 256 --panorama]
その他: --view ビュー名（書き出すファイルの名前「日付_ビュー名.拡張子」に使う。無ければ --title の「 - 」より後ろ）/ --sky-size 横の画素数（空の画像。既定 8192。動作確認で速くするときは 1024）/ --live（シーンファイル・.cam の更新を見張る。Revit から起動したとき）/ --title 題名（ウィンドウと書き出すファイルの名前）/ --export-samples 回数（書き出しを短くする。動作確認用）
        --log ファイル / --gpu 番号 / --bounces 回数 / --exposure EV / --no-auto-exposure
        --render-scale 倍率（小さく描いて拡大＝速い。既定は RT コアあり 1.0・なし 0.5）
        --software（RT コアがあっても予備の方式で描く） / --exit-after フレーム数（動作確認用）
        --sky-sampling 0（空と地面の光を直接狙わない。比較用）/ --no-spatial-denoise（周りの画素と平均しない。生のノイズを測る）/
        --final-denoise 0（Open Image Denoise を使わない。比較用。画像だけ作るときは最後に 1 回使う）/
        --sparse 0|1（動いている間に 4 画素に 1 つだけ光を追う。既定は自動。性能測定の「動いている間」は使う）/
        --export-viewer 保存先.exe（ビューアを書き出して終わる）/ --output の拡張子が .jpg なら JPEG、.html なら 360°の HTML /
        --save-scene・--scene に .t28p を使うと「詰めたシーン」
        --motion-test フレーム数 / --motion-reference フレーム数（動いている間の残像の確認。DEVLOG 参照）
        --bench-scene small|large|huge（測定用のモデル）/ --bench（時間・メモリ・大きさを測る）/ --bench-frames 回数 /
        --save-scene 保存先.t28s（シーンファイルを保存する）
        --view-overrides（3D ビューの「表示/グラフィックスの上書き」の色・透過を反映する。画像だけ作るとき。ウィンドウでは「表示」の設定で切り替える）
```

## アイコン

`res/Tools28Render.ico`（28 Tools のサイトのファビコン `res/favicon_28.png` から `res/make_app_icon.py` で作る）を `res/app.rc` で exe に入れている。
エクスプローラー・ウィンドウ・タスクバーのアイコンになり、書き出したビューア exe も同じアイコンになる（28 Tools から書き出したと分かる）。

## 使っている外部の部品

| 部品 | 用途 | ライセンス | 入れ方 |
|--|--|--|--|
| Vulkan-Headers | Vulkan の定義 | Apache-2.0 / MIT | ビルド時に git で取得 |
| volk | Vulkan の読み込み | MIT | `third_party/volk` |
| GLFW | ウィンドウ | zlib | ビルド時に git で取得（Linux はシステムのもの） |
| stb_image_write | PNG 保存 | Public Domain / MIT | `third_party/stb` |
| stb_truetype | 案内の文字を描く（フォントは Windows のものを使う） | Public Domain / MIT | `third_party/stb` |
| miniz 3.0.2 | ビューアの exe に入れるシーンの圧縮（deflate） | MIT | `third_party/miniz`（deflate・inflate の部分だけ組み込む） |
| stb_image | ビューアの JPEG のテクスチャを読む | Public Domain / MIT | `third_party/stb` |
| Intel Open Image Denoise 2.3.3（CPU 版）＋ oneTBB | 止まっている間・書き出しの仕上げ（AI のノイズ除去） | Apache-2.0 | `prebuilt/win-x64/oidn`（公式のビルド済み DLL 4 つとライセンス。実行時に読む） |

Open Image Denoise の DLL は公式の `oidn-2.3.3.x64.windows.zip` から `OpenImageDenoise.dll`・`OpenImageDenoise_core.dll`（学習済みの重みを含む。約 50MB）・
`OpenImageDenoise_device_cpu.dll`・`tbb12.dll` だけを入れている（GPU 用の部品は入れない）。MSVC のランタイム（VC++ 2019 以降）が要るが、Revit と一緒に入っている。
Linux で確かめるときは Linux 版の `lib` の中身を `build-linux/liboidn/` に置く（リポジトリには入れない）。Wine でも動く
