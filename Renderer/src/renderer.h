#pragma once
// レイトレーシングで1フレームずつ描く本体。
//
// 1フレームの流れ:
//   1. パストレース（pathtrace_hw / pathtrace_sw）: 1 画素 1 本の光の通り道を計算（ざらついた明るさ＋面の情報）
//   2. ノイズ除去 その1（temporal）: 前のフレームまでの結果を今のカメラ位置に合わせて重ねる
//   3. ノイズ除去 その2（atrous ×5）: 面の境目を守りながら周りの画素と平均する
//   4. 大まかな明るさ（localexp_down → localexp_blur）: 8×8 画素ごとの明るさを、境目を守りながらぼかす（自動露出の集計・まぶしい所のにじみも）
//   5. 仕上げ（composite）: 面の色を掛け戻し、ローカルトーンマッピング（平均から大きく離れた明るさだけ縮める）と
//      トーンマッピングをして画面に出す色にする
// カメラが止まっている間は 2 で全フレームを均等に足し合わせるので、時間とともに正確な結果に近づく。
// さらに止まっている間は、足し合わせた結果を CPU の Open Image Denoise（AI のノイズ除去）で仕上げ、3 の代わりに使う
// （別のスレッドで計算し、できたら差し替える。止まってから 12・48・192・768 フレーム目に作り直す）。
#include <atomic>
#include <thread>
#include <vector>

#include "bvh.h"
#include "oidn.h"
#include "scene.h"
#include "vk_context.h"

namespace t28 {

struct ViewParams {
    Vec3 eye;
    Vec3 forward, right, up;  // 単位ベクトル
    float fovY = 60.0f;       // 縦の画角（度）
    bool panorama = false;    // 360°パノラマで描く
    float exposure = 1.0f;    // 明るさの倍率
    uint32_t maxBounces = 4;  // 光の反射を追う回数
    uint32_t samplesPerFrame = 1;  // 1 フレームで計算する回数（速い GPU ほど多くして、動いている間の画質を上げる）
};

class Renderer {
public:
    // scene は prepareScene 済み（形と置き場所・形ごとにガラスが後ろ）、bvh はその並びで作ったもの。glassStart は記録用（不透明な三角形の数）。
    // RT コアが無い GPU では bvh を GPU に送って、予備の方式で描く
    // 空と雲の画像の横の画素数（init の前に設定する。縦はその 1/4。GPU のメモリが少ないときは 4096 にとどめる）
    uint32_t skyWidth_ = 8192;
    void init(VkContext& ctx, const Scene& scene, uint32_t glassStart, const Bvh& bvh);
    void destroy();
    // モデルを入れ替える（Revit で変更があったとき）。描画の大きさ・カメラはそのまま
    void reloadScene(const Scene& scene, uint32_t glassStart, const Bvh& bvh);

    // 描画する大きさを変える（履歴も捨てる）
    void resize(uint32_t width, uint32_t height);
    // 見た目の切り替え。色は RGBA8（r が下位 8 ビット）で、a が 0 なら使わない。
    // background: 空・雲の代わりに出す背景色 / mono: 物を全部この色にする / hideGround: 地面（と地平線）を見せない
    // ground: 地面の色（a が 0 なら既定の色）
    void setLook(uint32_t background, uint32_t mono, bool hideGround, uint32_t ground = 0);
    // 太陽の向きを変える（時間帯の切り替え）。次のフレームで空を描き直す
    void setSunDirection(Vec3 dir);
    // 照明: 太陽（と空の明るさ）を使うか、照明器具を使うか（3D ビューの「照明のスキーム」と「表示」の設定）
    void setLighting(bool sun, bool artificial);
    // 雲の量（0 = なし 〜 1 = 曇り。0.5 が標準）。次のフレームで空を描き直す
    void setCloudAmount(float amount);
    // 空をまず粗く描いてすぐ出し、細かい絵は数ミリ秒ずつ描き足して差し替えるか（ウィンドウ用。false なら最初から細かく描く）
    void setProgressiveSky(bool on) { progressiveSky_ = on; }
    // 細かい空の残りをすぐ描き終える（書き出しの前に呼ぶ）
    void finishSky();
    // 太陽を消したときは、直射を 0 に、空の明るさを夜に近い暗さにする
    float effectiveSun() const { return sunOn_ ? sunIntensity_ : 0.0f; }
    float effectiveSky() const { return sunOn_ ? skyIntensity_ : skyIntensity_ * 0.04f; }
    // ローカルトーンマッピングの強さ（0 = 使わない、1 = 標準）。屋根の下から外を見たときに外が白くとばないようにする
    void setLocalToneMapping(float strength) { localStrength_ = strength; }
    // 空と地面の光を直接狙う（屋根の下のまだらを減らす。false は比較用）
    void setSkySampling(bool on) { if (on != skySampling_) { skySampling_ = on; resetHistory_ = true; } }
    // 動いている間は 2×2 画素ごとに 1 つだけ光を追い、残りは周りから補う（光の計算がおよそ 1/4 になる。止まったら全部の画素）
    void setSparseWhileMoving(bool on) { sparse_ = on; }
    bool lastFrameSparse() const { return lastSparse_; }
    // 周りの画素と平均する処理（atrous）を使うか（false はノイズの量を測るとき用）
    void setSpatialDenoise(bool on) { spatialDenoise_ = on; }
    // 背景（空・雲、地面を消したときはその分も）を透明にして描く（PNG の書き出し用）
    void setTransparentOutput(bool transparent);
    // 描く大きさ width × height のときに、描画とノイズ除去の画像が使う GPU メモリ（バイト）。書き出しの前の見積もりに使う
    static VkDeviceSize imageBytes(uint32_t width, uint32_t height);
    VkDeviceSize imageBytesNow() const { return output_.width ? imageBytes(output_.width, output_.height) : 0; }
    // 光の計算を横長の帯 n 本に分けて、帯ごとに GPU へ送る（1 回の処理を短くして、Windows の GPU リセットを防ぐ）。1 = 分けない
    void setPathTraceBands(uint32_t n) { ptBands_ = n < 1 ? 1 : n; }
    uint32_t pathTraceBands() const { return ptBands_; }
    // 止まっている間の仕上げに使う Open Image Denoise（使えないときは nullptr のまま。init の後に設定する）
    void setFinalDenoiser(OidnDenoiser* d) { oidn_ = d && d->available() ? d : nullptr; }
    bool finalDenoiserAvailable() const { return oidn_ != nullptr; }
    // 次のフレームで、足し合わせた結果を仕上げに回す（書き出しの最後に使う）
    void requestFinalDenoise() { oidnForce_ = true; }
    // 止まってから決まったフレームで自動で仕上げるか（書き出し中は切って、最後に requestFinalDenoise で 1 回だけ仕上げる）
    void setAutoFinalDenoise(bool on) { autoFinalDenoise_ = on; }
    // 直前に record したフレームが、仕上げの結果を使ったか
    bool finalDenoiseShown() const { return denoisedUsed_; }
    // 仕上げの計算が終わるまで待つ（書き出しのとき。待たない場合は計算中でも次のフレームに進んでよい）
    void waitFinalDenoise();

    // 履歴を捨てて最初からやり直す
    void resetAccumulation() { resetHistory_ = true; }
    // カメラが止まってから描いたフレーム数
    uint32_t accumulatedSamples() const { return staticFrames_; }

    // 1フレーム分の命令を記録する（カメラが動いたかは前のフレームと比べて自動で判断する）。
    // 終わると出力画像は GENERAL レイアウトのまま
    void record(VkCommandBuffer cmd, const ViewParams& view);
    // record した命令の実行が終わった後に呼ぶ（自動露出の集計を読む）
    // 戻り値: 画面全体の明るさ（対数平均）。集計がなければ負の値
    float finishFrame();

    const Image& output() const { return output_; }

    // 画面に重ねる絵（操作の案内・ツールバー・進み具合）。slot ごとに 1 枚の RGBA の画像を持ち、recordOverlay で target に重ねる。
    // target は画面と同じ大きさの画像（小さく描いて拡大するときも、文字がぼやけないように拡大後に重ねる）
    static const uint32_t kOverlaySlots = 4;
    void setOverlay(uint32_t slot, const std::vector<uint8_t>& rgba, uint32_t width, uint32_t height);
    void setOverlayTarget(const Image& target);
    void recordOverlay(VkCommandBuffer cmd, uint32_t slot, int x, int y, float opacity);

    // シェーダー1つ分（入出力の一覧・パイプライン）
    struct ComputePass {
        VkDescriptorSetLayout layout = VK_NULL_HANDLE;
        VkDescriptorPool pool = VK_NULL_HANDLE;
        std::vector<VkDescriptorSet> sets;
        VkPipelineLayout pipelineLayout = VK_NULL_HANDLE;
        VkPipeline pipeline = VK_NULL_HANDLE;
    };

private:
    void uploadScene(const Scene& scene, uint32_t glassStart, const Bvh& bvh);
    // 空の画像（描いたときの条件・タイルに分けた描き方。renderer.cpp の「空」を参照）
    struct SkyKey {
        float sunX, sunY, sunZ, sun, sky, clouds;
        bool operator==(const SkyKey& o) const {
            return sunX == o.sunX && sunY == o.sunY && sunZ == o.sunZ && sun == o.sun && sky == o.sky && clouds == o.clouds;
        }
    };
    static const uint32_t kSkyTileW = 256, kSkyTileH = 64;  // 1 度に描く四角の大きさ（画素。8 の倍数）
    static const uint32_t kSkyDraftWidth = 2048;            // すぐ出す粗い絵の横の画素数
    static constexpr float kSkyDraftStep = 2.5f;            // 粗い絵で、雲の中を進む歩幅の倍率
    SkyKey currentSkyKey() const;
    uint32_t skyTileCount(int which) const;
    double drawSkyTiles(int which, uint32_t first, uint32_t count);
    void drawSkyAll(int which, uint32_t first);
    void useSky(int which);
    void updateSky(bool cameraMoving);
    void destroyScene();
    void buildAccelerationStructures(const Scene& scene);
    void createPasses();
    void writeDescriptors();
    void writeOverlayDescriptors();
    void dispatch(VkCommandBuffer cmd, const ComputePass& pass, uint32_t set, const void* push, uint32_t pushSize,
                  uint32_t width, uint32_t height);
    // 仕上げ（Open Image Denoise）: 結果を GPU に戻す / 足し合わせた結果を CPU に写す / 写した結果で計算を始める / 片付ける
    void recordDenoiseUpload(VkCommandBuffer cmd);
    void recordDenoiseCapture(VkCommandBuffer cmd, uint32_t cur);
    void startDenoiseJob();
    void releaseDenoise();

    struct AccelStruct {
        VkAccelerationStructureKHR handle = VK_NULL_HANDLE;
        Buffer buffer;
        VkDeviceAddress address = 0;
    };
    AccelStruct buildBlas(VkDeviceSize indexOffsetBytes, uint32_t triangleCount, uint32_t vertexCount);
    void buildTlas(const std::vector<VkAccelerationStructureInstanceKHR>& instances);
    void destroyAccel(AccelStruct& a);

    VkContext* ctx_ = nullptr;
    bool hardwareRt_ = false;
    Buffer vertices_, indices_, triMaterials_, materials_, exposure_, instances_;
    Buffer sceneInstances_, meshes_;  // 置き場所（位置・向き・形の番号）と形（三角形の範囲・BVH の根）
    Buffer texInfos_, texels_;  // テクスチャ（Revit の外観の「イメージ」「レリーフ パターン」）
    Buffer lights_;             // 照明器具の光源
    uint32_t lightCount_ = 0;
    bool sunOn_ = true, lightsOn_ = true;
    float cloudAmount_ = 0.5f;
    float groundZ_ = 0.0f;      // 地面の高さ（モデルの一番下）
    Buffer bvhNodes_, bvhTris_;  // 予備の方式（RT コア無し）で使う
    std::vector<AccelStruct> blas_;  // 何度も使う形ごとに、不透明な部分とガラスの部分
    AccelStruct tlas_;
    uint32_t glassStart_ = 0;
    float skyIntensity_ = 1.0f;
    Vec3 sunDir_;
    float sunIntensity_ = 5.0f;

    // 描画とノイズ除去の画像。[2] は「今回」と「前回」を交互に使う
    Image noisy_, gpos_[2], gnormal_[2], galbedo_, history_[2], moments_[2], filtered_[2], albedoHist_[2], output_;
    Image local_[2];  // 大まかな明るさ（縦横 1/8。ぼかしの行き来に 2 枚）
    Image bloom_[2];  // まぶしい所のにじみ（縦横 1/8。ぼかしの行き来に 2 枚）
    float localStrength_ = 1.0f;
    bool skySampling_ = true;
    bool spatialDenoise_ = true;
    bool sparse_ = false, lastSparse_ = false;

    // 止まっている間の仕上げ（Open Image Denoise）
    OidnDenoiser* oidn_ = nullptr;
    Buffer oidnIn_;         // GPU → CPU: 足し合わせた明るさ（16 バイト）・面の色（16）・面の向き（8）
    Buffer oidnOut_;        // CPU → GPU: 仕上げた明るさ（面の色で割ったもの。16 バイト）
    Image denoised_;        // 仕上げた明るさ（GPU。止まっている間は atrous の結果の代わりに使う）
    std::thread oidnThread_;
    std::atomic<int> oidnState_{0};  // 0 = 空き, 1 = 写す命令を記録した, 2 = 計算中, 3 = 終わった
    std::atomic<bool> oidnOk_{false};
    uint32_t oidnGeneration_ = 0, oidnJobGeneration_ = 0;  // カメラが動くたびに増やす（古い結果を使わないため）
    uint32_t oidnNextAt_ = 12;  // 止まってから何フレーム目に仕上げるか（終わるたびに 4 倍）
    uint32_t oidnW_ = 0, oidnH_ = 0;
    bool oidnForce_ = false, autoFinalDenoise_ = true;
    bool denoisedValid_ = false, denoisedUsed_ = false;
    uint32_t ptBands_ = 1;
    float avgLog2_ = 0.0f;  // 前のフレームで測った画面の平均の明るさ（log2）
    bool hasAvgLog2_ = false;
    float brightLog2_ = 0.0f;  // 前のフレームで測った明るい所（上位 5%）の明るさ（log2）
    bool imagesFresh_ = false;  // 作り直した直後（レイアウトの切り替えが必要）
    bool resetHistory_ = true;
    uint32_t lookBackground_ = 0, lookMono_ = 0, lookFlags_ = 0, lookGround_ = 0;
    bool transparentOutput_ = false;
    bool hasLastView_ = false;
    ViewParams lastView_;
    uint32_t staticFrames_ = 0;
    uint32_t frameIndex_ = 0;

    ComputePass pathTrace_, temporal_, atrous_, localDown_, localBlur_, bloomBlur_, composite_, skyPass_, skyCdfPass_, sparseFill_, overlayPass_;
    Image sky_[2];  // 空と雲（[0] = すぐ出す粗い絵、[1] = 仕上げの細かい絵）
    Buffer skyDist_;  // 空の明るさの地図（空の光を直接狙うときに使う。空を描いたあとに作る）
    int skyActive_ = 0;             // 今使っている空の画像
    bool skyDrawn_ = false;         // 1 回でも描いたか
    bool progressiveSky_ = false;
    bool skySwapped_ = false;       // 細かい絵に差し替えた直後
    SkyKey skyKey_{};               // 描いたときの条件
    uint32_t skyNextTile_ = 0;      // 細かい絵で次に描くタイル
    uint32_t skyTilesPerFrame_ = 1;
    double skyRefineMs_ = 0;        // 描き足しにかかった時間の合計（記録用）
    uint32_t skyRefineFrames_ = 0;

    // 操作の案内
    Image overlay_[kOverlaySlots];
    VkImageView overlayTargetView_ = VK_NULL_HANDLE;
};

}  // namespace t28
