#include "scene.h"

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <numeric>

#include "log.h"

namespace t28 {

// --- シーンファイル（.t28s）の形式 ------------------------------------------
// すべてリトルエンディアン。Revit 側は Commands/RealtimeRender/SceneWriter.cs が書く。
//   char[4]  "T28S"
//   uint32   版（2）
//   float[3] カメラ位置, float[3] 前方向, float[3] 上方向, float 縦の画角（度）
//   float[3] 太陽のある方向, float 太陽の明るさ, float 空の明るさ
//   uint32   マテリアル数 → 各: float r,g,b,不透明度,粗さ,金属,発光,反射率,
//                               色の画像: int32 テクスチャ番号（-1 = 無し）, float 貼り方×6,
//                               凹凸の画像: int32 テクスチャ番号, float 貼り方×6, int32 種類（0 = 高さ, 1 = 法線）, float 深さ,
//                               uint32 名前のバイト数, 名前（UTF-8）
//   uint32   頂点数       → 各: float 位置x,y,z, 法線x,y,z, 面の上の位置 u,v（メートル）
//   uint32   三角形数     → 各: uint32 頂点番号×3, マテリアル番号
//   uint32   テクスチャ数 → 各: uint32 幅, 高さ, 種類（bit0: 1 = 色ではないデータ）, 画素（RGBA 各 1 バイト）
//   uint32   光源数       → 各: float 位置x,y,z, 大きさ, 明るさr,g,b, 種類（0 = 全方向, 1 = 半球, 2 = スポット）,
//                               向きx,y,z, cos（落ち始め）, cos（届く範囲）
// 4: 太陽の後ろに 緯度・真北・日付（年の何日目）を追加。
// 5: その後ろに 3D ビューのレンダリング設定（照明・背景・地面の色・雲の量）を追加。3・4 も読める（足りない分は既定値）
// 6: 最後（光源の後ろ）に 形と置き場所（インスタンス）を追加。同じ形は 1 回だけ持ち、位置・向きだけを何度も書く
//   uint32   形の数       → 各: uint32 最初の三角形番号, 三角形の数（三角形の並びの中の連続した一続き）
//   uint32   置き場所の数 → 各: uint32 形の番号, float 3 行 4 列（行ごと。世界の座標 = 左 3 列 × 形の座標 + 右 1 列）
//   形の数が 0 なら、版 5 までと同じ（全部の三角形がそのままの位置）。頂点はそれぞれの形の座標で書く
// 7: 最後に 置き場所ごとの要素 ID（int64。形の数が 0 なら無し）、光源ごとの要素 ID（int64）、ライブ同期の通し番号（uint32）
//   ライブ同期の差分（.d＋通し番号 8 桁）: "T28D" | uint32 版（1）| uint32 通し番号 | uint32 消す要素の数 | int64 要素 ID… | このシーンの形式
// 8: 最後に マテリアルごとの「表示/グラフィックスの上書き」（印・色 RGB・不透明度）
static const uint32_t kVersion = 8;

namespace {
class Reader {
public:
    explicit Reader(FILE* f) : f_(f) {}
    template <typename T>
    bool read(T& value) { return fread(&value, sizeof(T), 1, f_) == 1; }
    bool readFloats(float* v, size_t n) { return fread(v, sizeof(float), n, f_) == n; }
    bool readBytes(void* p, size_t n) { return n == 0 || fread(p, 1, n, f_) == n; }

private:
    FILE* f_;
};
}  // namespace

bool loadScene(const std::string& path, Scene& scene, std::string& error, long offset, bool allowEmpty) {
    FILE* f = openFile(path, "rb");
    if (!f) {
        error = "cannot open file: " + path;
        return false;
    }
    if (offset > 0 && fseek(f, offset, SEEK_SET) != 0) {
        fclose(f);
        error = "cannot seek: " + path;
        return false;
    }
    Reader r(f);
    auto fail = [&](const char* what) {
        error = what;
        fclose(f);
        return false;
    };

    char magic[4];
    uint32_t version = 0;
    if (!r.readBytes(magic, 4) || memcmp(magic, "T28S", 4) != 0) return fail("not a T28S file");
    if (!r.read(version) || version < 3 || version > kVersion) return fail("unsupported version (please update Tools28)");

    float cam[10];
    if (!r.readFloats(cam, 10)) return fail("truncated camera");
    scene.camera.eye = {cam[0], cam[1], cam[2]};
    scene.camera.forward = {cam[3], cam[4], cam[5]};
    scene.camera.up = {cam[6], cam[7], cam[8]};
    scene.camera.fovY = cam[9];

    float sun[5];
    if (!r.readFloats(sun, 5)) return fail("truncated sun");
    scene.sunDir = {sun[0], sun[1], sun[2]};
    scene.sunIntensity = sun[3];
    scene.skyIntensity = sun[4];
    if (version >= 4) {
        float site[3];
        if (!r.readFloats(site, 3)) return fail("truncated site");
        scene.latitude = site[0];
        scene.trueNorth = site[1];
        scene.dayOfYear = site[2];
    }
    if (version >= 5) {
        uint32_t lighting = 0, background = 0, bgColor = 0, groundColor = 0;
        float clouds = 0.5f;
        if (!r.read(lighting) || !r.read(background) || !r.read(bgColor) || !r.read(groundColor) || !r.read(clouds))
            return fail("truncated rendering settings");
        scene.revitLook.sun = (lighting & 1u) != 0;
        scene.revitLook.artificial = (lighting & 2u) != 0;
        scene.revitLook.background = static_cast<int>(std::min<uint32_t>(background, 2));
        scene.revitLook.backgroundColor = bgColor & 0xFFFFFF;
        scene.revitLook.groundColor = groundColor;
        scene.revitLook.cloudAmount = std::max(0.0f, std::min(1.0f, clouds));
    }

    uint32_t materialCount = 0;
    if (!r.read(materialCount) || materialCount > 1000000) return fail("bad material count");
    scene.materials.resize(materialCount);
    for (Material& m : scene.materials) {
        float v[8];
        int32_t bumpType = 0;
        uint32_t nameLen = 0;
        if (!r.readFloats(v, 8) || !r.read(m.color.texture) || !r.readFloats(m.color.xform, 6) || !r.read(m.bump.texture) ||
            !r.readFloats(m.bump.xform, 6) || !r.read(bumpType) || !r.read(m.bumpDepth) || !r.read(nameLen) || nameLen > 4096)
            return fail("truncated material");
        m.r = v[0]; m.g = v[1]; m.b = v[2];
        m.opacity = v[3]; m.roughness = v[4]; m.metallic = v[5]; m.emissive = v[6]; m.f0 = v[7];
        m.bumpType = bumpType == 1 ? BumpType::Normal : BumpType::Height;
        m.name.resize(nameLen);
        if (!r.readBytes(&m.name[0], nameLen)) return fail("truncated material name");
    }
    if (scene.materials.empty()) scene.materials.push_back(Material{});

    uint32_t vertexCount = 0;
    if (!r.read(vertexCount)) return fail("truncated vertex count");
    scene.vertices.resize(vertexCount);
    for (Vertex& v : scene.vertices) {
        float p[8];
        if (!r.readFloats(p, 8)) return fail("truncated vertices");
        v = {p[0], p[1], p[2], p[6], p[3], p[4], p[5], p[7]};
    }

    uint32_t triCount = 0;
    if (!r.read(triCount)) return fail("truncated triangle count");
    scene.indices.resize(static_cast<size_t>(triCount) * 3);
    scene.triMaterials.resize(triCount);
    for (uint32_t t = 0; t < triCount; ++t) {
        uint32_t tri[4];
        if (!r.readBytes(tri, sizeof(tri))) return fail("truncated triangles");
        for (int k = 0; k < 3; ++k) {
            if (tri[k] >= vertexCount) return fail("vertex index out of range");
            scene.indices[t * 3 + k] = tri[k];
        }
        scene.triMaterials[t] = tri[3] < scene.materials.size() ? tri[3] : 0;
    }

    uint32_t texCount = 0;
    if (!r.read(texCount) || texCount > 4096) return fail("bad texture count");
    scene.textures.resize(texCount);
    for (Texture& tex : scene.textures) {
        uint32_t flags = 0;
        if (!r.read(tex.width) || !r.read(tex.height) || !r.read(flags) || tex.width == 0 || tex.height == 0 ||
            tex.width > 8192 || tex.height > 8192)
            return fail("bad texture size");
        tex.linear = (flags & 1u) != 0;
        tex.rgba.resize(static_cast<size_t>(tex.width) * tex.height * 4);
        if (!r.readBytes(tex.rgba.data(), tex.rgba.size())) return fail("truncated texture");
    }
    for (Material& m : scene.materials) {
        if (m.color.texture >= static_cast<int32_t>(texCount)) m.color.texture = -1;
        if (m.bump.texture >= static_cast<int32_t>(texCount)) m.bump.texture = -1;
    }

    uint32_t lightCount = 0;
    if (!r.read(lightCount) || lightCount > 100000) return fail("bad light count");
    scene.lights.resize(lightCount);
    for (Light& l : scene.lights) {
        float v[13];
        if (!r.readFloats(v, 13)) return fail("truncated lights");
        l.position = {v[0], v[1], v[2]};
        l.radius = v[3];
        l.intensity = {v[4], v[5], v[6]};
        int type = static_cast<int>(v[7]);
        l.type = type == 1 ? LightType::Hemisphere : type == 2 ? LightType::Spot : LightType::Omni;
        l.direction = {v[8], v[9], v[10]};
        l.cosInner = v[11];
        l.cosOuter = v[12];
    }
    if (version >= 6) {
        uint32_t meshCount = 0, instanceCount = 0;
        if (!r.read(meshCount) || meshCount > triCount) return fail("bad mesh count");
        scene.meshes.resize(meshCount);
        for (MeshRange& m : scene.meshes) {
            if (!r.read(m.firstTri) || !r.read(m.triCount)) return fail("truncated meshes");
            if (m.firstTri > triCount || m.triCount > triCount - m.firstTri) return fail("mesh out of range");
        }
        if (!r.read(instanceCount) || instanceCount > 50000000u) return fail("bad instance count");
        scene.instances.resize(instanceCount);
        for (Instance& in : scene.instances) {
            if (!r.read(in.mesh) || !r.readFloats(in.m, 12)) return fail("truncated instances");
            if (in.mesh >= meshCount) return fail("instance mesh out of range");
        }
        if (meshCount > 0 && instanceCount == 0) return fail("no instances");
    }
    if (version >= 7) {
        for (Instance& in : scene.instances)
            if (!r.read(in.element)) return fail("truncated instance elements");
        for (Light& l : scene.lights)
            if (!r.read(l.element)) return fail("truncated light elements");
        if (!r.read(scene.syncSeq)) return fail("truncated sync number");
    }
    if (version >= 8) {
        for (Material& m : scene.materials) {
            float v[4];
            if (!r.read(m.overrideFlags) || !r.readFloats(v, 4)) return fail("truncated view overrides");
            m.overrideFlags &= 3u;
            m.overrideR = v[0]; m.overrideG = v[1]; m.overrideB = v[2];
            m.overrideOpacity = std::max(0.0f, std::min(1.0f, v[3]));
        }
    }
    fclose(f);
    if (triCount == 0 && !allowEmpty) {
        error = "the model has no triangles";
        return false;
    }
    return true;
}

namespace {
template <typename T>
void put(std::vector<uint8_t>& out, const T& v) {
    const uint8_t* p = reinterpret_cast<const uint8_t*>(&v);
    out.insert(out.end(), p, p + sizeof(T));
}
}  // namespace

void saveScene(const Scene& scene, std::vector<uint8_t>& out) {
    out.insert(out.end(), {'T', '2', '8', 'S'});
    put(out, kVersion);
    const Camera& c = scene.camera;
    for (float v : {c.eye.x, c.eye.y, c.eye.z, c.forward.x, c.forward.y, c.forward.z, c.up.x, c.up.y, c.up.z, c.fovY}) put(out, v);
    for (float v : {scene.sunDir.x, scene.sunDir.y, scene.sunDir.z, scene.sunIntensity, scene.skyIntensity}) put(out, v);
    for (float v : {scene.latitude, scene.trueNorth, scene.dayOfYear}) put(out, v);
    const RevitLook& rl = scene.revitLook;
    put(out, static_cast<uint32_t>((rl.sun ? 1u : 0u) | (rl.artificial ? 2u : 0u)));
    put(out, static_cast<uint32_t>(rl.background));
    put(out, rl.backgroundColor);
    put(out, rl.groundColor);
    put(out, rl.cloudAmount);
    put(out, static_cast<uint32_t>(scene.materials.size()));
    for (const Material& applied : scene.materials) {
        const Material m = withoutViewOverride(applied);  // 上書きは最後にまとめて書く（読むときに当てる / 外すを選べるように）
        for (float v : {m.r, m.g, m.b, m.opacity, m.roughness, m.metallic, m.emissive, m.f0}) put(out, v);
        put(out, m.color.texture);
        for (float v : m.color.xform) put(out, v);
        put(out, m.bump.texture);
        for (float v : m.bump.xform) put(out, v);
        put(out, static_cast<int32_t>(m.bumpType));
        put(out, m.bumpDepth);
        put(out, static_cast<uint32_t>(m.name.size()));
        out.insert(out.end(), m.name.begin(), m.name.end());
    }
    put(out, static_cast<uint32_t>(scene.vertices.size()));
    for (const Vertex& v : scene.vertices)
        for (float x : {v.px, v.py, v.pz, v.nx, v.ny, v.nz, v.u, v.v}) put(out, x);
    put(out, static_cast<uint32_t>(scene.triangleCount()));
    for (size_t t = 0; t < scene.triangleCount(); ++t) {
        for (int k = 0; k < 3; ++k) put(out, scene.indices[t * 3 + k]);
        put(out, scene.triMaterials[t]);
    }
    put(out, static_cast<uint32_t>(scene.textures.size()));
    for (const Texture& t : scene.textures) {
        put(out, t.width);
        put(out, t.height);
        put(out, static_cast<uint32_t>(t.linear ? 1u : 0u));
        out.insert(out.end(), t.rgba.begin(), t.rgba.end());
    }
    put(out, static_cast<uint32_t>(scene.lights.size()));
    for (const Light& l : scene.lights)
        for (float v : {l.position.x, l.position.y, l.position.z, l.radius, l.intensity.x, l.intensity.y, l.intensity.z,
                        static_cast<float>(l.type), l.direction.x, l.direction.y, l.direction.z, l.cosInner, l.cosOuter})
            put(out, v);
    put(out, static_cast<uint32_t>(scene.meshes.size()));
    for (const MeshRange& m : scene.meshes) {
        put(out, m.firstTri);
        put(out, m.triCount);
    }
    put(out, static_cast<uint32_t>(scene.meshes.empty() ? 0 : scene.instances.size()));
    if (!scene.meshes.empty())
        for (const Instance& in : scene.instances) {
            put(out, in.mesh);
            for (float v : in.m) put(out, v);
        }
    if (!scene.meshes.empty())
        for (const Instance& in : scene.instances) put(out, in.element);
    for (const Light& l : scene.lights) put(out, l.element);
    put(out, scene.syncSeq);
    for (const Material& m : scene.materials) {
        put(out, m.overrideFlags);
        for (float v : {m.overrideR, m.overrideG, m.overrideB, m.overrideOpacity}) put(out, v);
    }
}

Material withoutViewOverride(const Material& m) {
    Material b = m;
    if (b.overrideApplied) {
        b.r = b.baseR; b.g = b.baseG; b.b = b.baseB;
        b.opacity = b.baseOpacity;
        b.color.texture = b.baseTexture;
        b.overrideApplied = false;
    }
    return b;
}

bool Scene::hasViewOverrides() const {
    for (const Material& m : materials)
        if (m.overrideFlags != 0) return true;
    return false;
}

bool Scene::setViewOverrides(bool on) {
    bool changed = false;
    for (Material& m : materials) {
        if (m.overrideFlags == 0 || m.overrideApplied == on) continue;
        if (on) {
            m.baseR = m.r; m.baseG = m.g; m.baseB = m.b;
            m.baseOpacity = m.opacity;
            m.baseTexture = m.color.texture;
            // 色: Revit の「塗り潰し」と同じく、画像の模様は使わずにその色で塗る（凹凸・つや・反射はそのまま）
            if (m.overrideFlags & 1u) {
                m.r = m.overrideR; m.g = m.overrideG; m.b = m.overrideB;
                m.color.texture = -1;
            }
            if (m.overrideFlags & 2u) m.opacity = m.overrideOpacity;
            m.overrideApplied = true;
        } else {
            m = withoutViewOverride(m);
        }
        changed = true;
    }
    return changed;
}

bool loadSceneDelta(const std::string& path, Scene& delta, std::vector<int64_t>& removed, uint32_t& seq, std::string& error) {
    FILE* f = openFile(path, "rb");
    if (!f) {
        error = "cannot open file: " + path;
        return false;
    }
    char magic[4];
    uint32_t version = 0, count = 0;
    bool ok = fread(magic, 1, 4, f) == 4 && memcmp(magic, "T28D", 4) == 0 && fread(&version, 4, 1, f) == 1 && version == 1 &&
              fread(&seq, 4, 1, f) == 1 && fread(&count, 4, 1, f) == 1 && count <= 50000000u;
    if (ok) {
        removed.resize(count);
        ok = count == 0 || fread(removed.data(), sizeof(int64_t), count, f) == count;
    }
    long offset = ok ? ftell(f) : 0;
    fclose(f);
    if (!ok) {
        error = "not a delta file";
        return false;
    }
    return loadScene(path, delta, error, offset, true);
}

namespace {
bool sameMaterial(const Material& a, const Material& b) {
    auto sameMap = [](const TextureMap& x, const TextureMap& y) {
        return x.texture == y.texture && std::equal(x.xform, x.xform + 6, y.xform);
    };
    return a.r == b.r && a.g == b.g && a.b == b.b && a.opacity == b.opacity && a.roughness == b.roughness &&
           a.metallic == b.metallic && a.emissive == b.emissive && a.f0 == b.f0 && sameMap(a.color, b.color) &&
           sameMap(a.bump, b.bump) && a.bumpType == b.bumpType && a.bumpDepth == b.bumpDepth && a.name == b.name &&
           a.overrideFlags == b.overrideFlags && a.overrideR == b.overrideR && a.overrideG == b.overrideG &&
           a.overrideB == b.overrideB && a.overrideOpacity == b.overrideOpacity && a.overrideApplied == b.overrideApplied;
}
uint64_t textureHash(const Texture& t) {
    uint64_t h = 1469598103934665603ull ^ (static_cast<uint64_t>(t.width) << 32 | t.height) ^ (t.linear ? 1 : 0);
    for (uint8_t b : t.rgba) h = (h ^ b) * 1099511628211ull;
    return h;
}

// 使われていない形（置き場所が 1 つも無い形）の三角形・頂点を取り除いて詰め直す
void compactScene(Scene& s) {
    std::vector<uint8_t> used(s.meshes.size(), 0);
    for (const Instance& in : s.instances) used[in.mesh] = 1;
    std::vector<uint32_t> meshMap(s.meshes.size(), UINT32_MAX), vertexMap(s.vertices.size(), UINT32_MAX);
    std::vector<Vertex> vertices;
    std::vector<uint32_t> indices, triMaterials;
    std::vector<MeshRange> meshes;
    for (size_t mi = 0; mi < s.meshes.size(); ++mi) {
        if (!used[mi]) continue;
        const MeshRange& m = s.meshes[mi];
        MeshRange nm = m;
        nm.firstTri = static_cast<uint32_t>(triMaterials.size());
        for (uint32_t t = m.firstTri; t < m.firstTri + m.triCount; ++t) {
            for (int k = 0; k < 3; ++k) {
                uint32_t v = s.indices[t * 3 + k];
                if (vertexMap[v] == UINT32_MAX) {
                    vertexMap[v] = static_cast<uint32_t>(vertices.size());
                    vertices.push_back(s.vertices[v]);
                }
                indices.push_back(vertexMap[v]);
            }
            triMaterials.push_back(s.triMaterials[t]);
        }
        meshMap[mi] = static_cast<uint32_t>(meshes.size());
        meshes.push_back(nm);
    }
    for (Instance& in : s.instances) in.mesh = meshMap[in.mesh];
    s.vertices.swap(vertices);
    s.indices.swap(indices);
    s.triMaterials.swap(triMaterials);
    s.meshes.swap(meshes);
}
}  // namespace

void applySceneDelta(Scene& scene, const Scene& delta, const std::vector<int64_t>& removed) {
    scene.ensureInstances();
    // 1. 消す（変わった要素・消えた要素の置き場所と光源）
    if (!removed.empty()) {
        std::vector<int64_t> sorted(removed);
        std::sort(sorted.begin(), sorted.end());
        auto gone = [&](int64_t e) { return e >= 0 && std::binary_search(sorted.begin(), sorted.end(), e); };
        scene.instances.erase(std::remove_if(scene.instances.begin(), scene.instances.end(),
                                             [&](const Instance& in) { return gone(in.element); }),
                              scene.instances.end());
        scene.lights.erase(std::remove_if(scene.lights.begin(), scene.lights.end(), [&](const Light& l) { return gone(l.element); }),
                           scene.lights.end());
    }
    // 2. テクスチャ・マテリアル（同じものがあれば使い回す）
    std::vector<int32_t> texMap(delta.textures.size(), -1);
    if (!delta.textures.empty()) {
        std::vector<uint64_t> have(scene.textures.size());
        for (size_t i = 0; i < scene.textures.size(); ++i) have[i] = textureHash(scene.textures[i]);
        for (size_t i = 0; i < delta.textures.size(); ++i) {
            const Texture& t = delta.textures[i];
            uint64_t h = textureHash(t);
            for (size_t j = 0; j < have.size() && texMap[i] < 0; ++j)
                if (have[j] == h && scene.textures[j].width == t.width && scene.textures[j].height == t.height &&
                    scene.textures[j].rgba == t.rgba)
                    texMap[i] = static_cast<int32_t>(j);
            if (texMap[i] < 0) {
                texMap[i] = static_cast<int32_t>(scene.textures.size());
                scene.textures.push_back(t);
                have.push_back(h);
            }
        }
    }
    std::vector<uint32_t> matMap(delta.materials.size(), 0);
    for (size_t i = 0; i < delta.materials.size(); ++i) {
        Material m = delta.materials[i];
        if (m.color.texture >= 0) m.color.texture = texMap[m.color.texture];
        if (m.bump.texture >= 0) m.bump.texture = texMap[m.bump.texture];
        size_t j = 0;
        while (j < scene.materials.size() && !sameMaterial(scene.materials[j], m)) ++j;
        if (j == scene.materials.size()) scene.materials.push_back(m);
        matMap[i] = static_cast<uint32_t>(j);
    }
    // 3. 形と置き場所・光源を足す
    if (delta.triangleCount() > 0) {
        Scene d = delta;
        d.ensureInstances();
        const uint32_t vBase = static_cast<uint32_t>(scene.vertices.size()), tBase = static_cast<uint32_t>(scene.triangleCount()),
                       mBase = static_cast<uint32_t>(scene.meshes.size());
        scene.vertices.insert(scene.vertices.end(), d.vertices.begin(), d.vertices.end());
        for (uint32_t i : d.indices) scene.indices.push_back(i + vBase);
        for (uint32_t m : d.triMaterials) scene.triMaterials.push_back(matMap[m]);
        for (MeshRange m : d.meshes) {
            m.firstTri += tBase;
            scene.meshes.push_back(m);
        }
        for (Instance in : d.instances) {
            in.mesh += mBase;
            scene.instances.push_back(in);
        }
    }
    scene.lights.insert(scene.lights.end(), delta.lights.begin(), delta.lights.end());
    // 4. 使われていない形が多くなったら詰め直す（何度も同期するうちにメモリが増え続けないように）
    std::vector<uint8_t> used(scene.meshes.size(), 0);
    for (const Instance& in : scene.instances) used[in.mesh] = 1;
    size_t unusedTris = 0;
    for (size_t i = 0; i < scene.meshes.size(); ++i)
        if (!used[i]) unusedTris += scene.meshes[i].triCount;
    if (unusedTris > 0 && unusedTris * 4 > scene.triangleCount()) compactScene(scene);
}

void Scene::ensureInstances() {
    if (!meshes.empty() && !instances.empty()) return;
    meshes.assign(1, MeshRange{0, static_cast<uint32_t>(triangleCount()), static_cast<uint32_t>(triangleCount())});
    instances.assign(1, Instance{});
}

size_t Scene::instancedTriangleCount() const {
    if (meshes.empty()) return triangleCount();
    size_t n = 0;
    for (const Instance& in : instances) n += meshes[in.mesh].triCount;
    return n;
}

namespace {
bool isIdentity(const float m[12]) {
    static const float id[12] = {1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0};
    for (int i = 0; i < 12; ++i)
        if (std::fabs(m[i] - id[i]) > 1e-7f) return false;
    return true;
}
}  // namespace

void Scene::mergeRarelyUsedMeshes(uint32_t useLimit) {
    ensureInstances();
    std::vector<uint32_t> uses(meshes.size(), 0);
    for (const Instance& in : instances) uses[in.mesh]++;
    bool needed = false;
    for (const Instance& in : instances)
        if (uses[in.mesh] <= useLimit) needed = true;
    // すでに「まとめた形 1 つ（そのままの位置に 1 回）＋何度も使う形」になっていれば何もしない
    size_t rare = 0;
    for (const Instance& in : instances)
        if (uses[in.mesh] <= useLimit) ++rare;
    if (!needed || (rare == 1 && isIdentity(instances[0].m) && uses[instances[0].mesh] <= useLimit)) return;

    std::vector<Vertex> newV;
    std::vector<uint32_t> newI, newM;
    newV.reserve(vertices.size());
    newI.reserve(indices.size());
    newM.reserve(triMaterials.size());
    std::vector<uint32_t> remap(vertices.size(), 0), stamp(vertices.size(), 0);
    uint32_t pass = 0;
    // 形の三角形を足す。m があれば位置と向きを置き場所に合わせて動かす
    auto append = [&](const MeshRange& mr, const float* m) {
        ++pass;
        float nm[9] = {1, 0, 0, 0, 1, 0, 0, 0, 1};  // 向き（法線）を動かす行列 = 左 3 列の逆行列の転置
        if (m) {
            float a = m[0], b = m[1], c = m[2], d = m[4], e = m[5], f = m[6], g = m[8], h = m[9], k = m[10];
            float det = a * (e * k - f * h) - b * (d * k - f * g) + c * (d * h - e * g);
            float inv = std::fabs(det) > 1e-20f ? 1.0f / det : 0.0f;
            float cof[9] = {e * k - f * h, -(d * k - f * g), d * h - e * g,
                            -(b * k - c * h), a * k - c * g, -(a * h - b * g),
                            b * f - c * e, -(a * f - c * d), a * e - b * d};
            for (int i = 0; i < 9; ++i) nm[i] = cof[i] * inv;
        }
        for (uint32_t t = mr.firstTri; t < mr.firstTri + mr.triCount; ++t) {
            for (int k = 0; k < 3; ++k) {
                uint32_t vi = indices[t * 3 + k];
                if (stamp[vi] != pass) {
                    stamp[vi] = pass;
                    remap[vi] = static_cast<uint32_t>(newV.size());
                    Vertex v = vertices[vi];
                    if (m) {
                        float px = v.px, py = v.py, pz = v.pz, nx = v.nx, ny = v.ny, nz = v.nz;
                        v.px = m[0] * px + m[1] * py + m[2] * pz + m[3];
                        v.py = m[4] * px + m[5] * py + m[6] * pz + m[7];
                        v.pz = m[8] * px + m[9] * py + m[10] * pz + m[11];
                        float tx = nm[0] * nx + nm[1] * ny + nm[2] * nz;
                        float ty = nm[3] * nx + nm[4] * ny + nm[5] * nz;
                        float tz = nm[6] * nx + nm[7] * ny + nm[8] * nz;
                        float len = std::sqrt(tx * tx + ty * ty + tz * tz);
                        if (len > 1e-12f) { v.nx = tx / len; v.ny = ty / len; v.nz = tz / len; }
                    }
                    newV.push_back(v);
                }
                newI.push_back(remap[vi]);
            }
            newM.push_back(triMaterials[t]);
        }
    };
    std::vector<MeshRange> newMeshes;
    std::vector<Instance> newInstances;
    // 1) まれにしか使わない形は、置き場所の位置に動かして 1 つにまとめる（そのままの位置に 1 回置く）
    MeshRange merged;
    for (const Instance& in : instances)
        if (uses[in.mesh] <= useLimit) append(meshes[in.mesh], isIdentity(in.m) ? nullptr : in.m);
    merged.triCount = static_cast<uint32_t>(newM.size());
    if (merged.triCount > 0) {
        newMeshes.push_back(merged);
        newInstances.push_back(Instance{});
    }
    // 2) 何度も使う形は 1 回だけ持つ
    std::vector<uint32_t> newIndexOf(meshes.size(), UINT32_MAX);
    for (size_t mi = 0; mi < meshes.size(); ++mi) {
        if (uses[mi] <= useLimit) continue;
        MeshRange r;
        r.firstTri = static_cast<uint32_t>(newM.size());
        append(meshes[mi], nullptr);
        r.triCount = static_cast<uint32_t>(newM.size()) - r.firstTri;
        newIndexOf[mi] = static_cast<uint32_t>(newMeshes.size());
        newMeshes.push_back(r);
    }
    for (const Instance& in : instances)
        if (uses[in.mesh] > useLimit) {
            Instance n = in;
            n.mesh = newIndexOf[in.mesh];
            newInstances.push_back(n);
        }
    vertices.swap(newV);
    indices.swap(newI);
    triMaterials.swap(newM);
    meshes.swap(newMeshes);
    instances.swap(newInstances);
}

uint32_t Scene::sortGlassLast() {
    ensureInstances();
    auto isGlass = [&](uint32_t t) { return materials[triMaterials[t]].opacity < 0.99f; };
    std::vector<uint32_t> newIndices(indices.size());
    std::vector<uint32_t> newMats(triMaterials.size());
    // 形に入っていない三角形は、そのままの位置に残す
    for (size_t t = 0; t < triMaterials.size(); ++t) {
        for (int k = 0; k < 3; ++k) newIndices[t * 3 + k] = indices[t * 3 + k];
        newMats[t] = triMaterials[t];
    }
    uint32_t opaqueTotal = 0;
    for (MeshRange& m : meshes) {
        std::vector<uint32_t> order(m.triCount);
        std::iota(order.begin(), order.end(), m.firstTri);
        auto mid = std::stable_partition(order.begin(), order.end(), [&](uint32_t t) { return !isGlass(t); });
        m.opaqueCount = static_cast<uint32_t>(mid - order.begin());
        opaqueTotal += m.opaqueCount;
        for (uint32_t i = 0; i < m.triCount; ++i) {
            uint32_t src = order[i], dst = m.firstTri + i;
            for (int k = 0; k < 3; ++k) newIndices[dst * 3 + k] = indices[src * 3 + k];
            newMats[dst] = triMaterials[src];
        }
    }
    indices.swap(newIndices);
    triMaterials.swap(newMats);
    return opaqueTotal;
}

// --- 動作確認用の部屋 --------------------------------------------------------
namespace {
struct Builder {
    Scene& s;
    uint32_t material(const char* name, float r, float g, float b, float rough, float metal = 0, float opacity = 1) {
        Material m;
        m.name = name;
        m.r = r; m.g = g; m.b = b;
        m.roughness = rough;
        m.metallic = metal;
        m.opacity = opacity;
        s.materials.push_back(m);
        return static_cast<uint32_t>(s.materials.size() - 1);
    }
    // 四角形。テクスチャは a→b を横、a→d を縦にして 1 m で画像 1 枚分を貼る
    void quad(Vec3 a, Vec3 b, Vec3 c, Vec3 d, Vec3 n, uint32_t mat) {
        uint32_t base = static_cast<uint32_t>(s.vertices.size());
        auto sub = [](Vec3 p, Vec3 q) { return Vec3{p.x - q.x, p.y - q.y, p.z - q.z}; };
        auto len = [](Vec3 p) { return std::sqrt(p.x * p.x + p.y * p.y + p.z * p.z); };
        Vec3 eu = sub(b, a), ev = sub(d, a);
        float lu = std::max(len(eu), 1e-6f), lv = std::max(len(ev), 1e-6f);
        for (const Vec3& p : {a, b, c, d}) {
            Vec3 r = sub(p, a);
            float u = (r.x * eu.x + r.y * eu.y + r.z * eu.z) / lu, v = (r.x * ev.x + r.y * ev.y + r.z * ev.z) / lv;
            s.vertices.push_back({p.x, p.y, p.z, u, n.x, n.y, n.z, v});
        }
        uint32_t idx[6] = {0, 1, 2, 0, 2, 3};
        for (uint32_t i : idx) s.indices.push_back(base + i);
        s.triMaterials.push_back(mat);
        s.triMaterials.push_back(mat);
    }
    // 直方体（中心と大きさ）
    void box(Vec3 c, Vec3 size, uint32_t mat) {
        float x0 = c.x - size.x / 2, x1 = c.x + size.x / 2;
        float y0 = c.y - size.y / 2, y1 = c.y + size.y / 2;
        float z0 = c.z - size.z / 2, z1 = c.z + size.z / 2;
        quad({x0, y0, z1}, {x1, y0, z1}, {x1, y1, z1}, {x0, y1, z1}, {0, 0, 1}, mat);
        quad({x0, y1, z0}, {x1, y1, z0}, {x1, y0, z0}, {x0, y0, z0}, {0, 0, -1}, mat);
        quad({x0, y0, z0}, {x1, y0, z0}, {x1, y0, z1}, {x0, y0, z1}, {0, -1, 0}, mat);
        quad({x1, y1, z0}, {x0, y1, z0}, {x0, y1, z1}, {x1, y1, z1}, {0, 1, 0}, mat);
        quad({x0, y1, z0}, {x0, y0, z0}, {x0, y0, z1}, {x0, y1, z1}, {-1, 0, 0}, mat);
        quad({x1, y0, z0}, {x1, y1, z0}, {x1, y1, z1}, {x1, y0, z1}, {1, 0, 0}, mat);
    }
};
}  // namespace

namespace {
const float kPi = 3.14159265f;
// 太陽の赤緯（季節で変わる太陽の高さのずれ。夏至で +23.4°、冬至で −23.4°）
float declination(float dayOfYear) { return 23.44f * kPi / 180.0f * std::sin(2.0f * kPi * (284.0f + dayOfYear) / 365.0f); }
}  // namespace

Vec3 sunDirectionAt(const Scene& scene, float hour) {
    float lat = scene.latitude * kPi / 180.0f, dec = declination(scene.dayOfYear);
    float h = (hour - 12.0f) * 15.0f * kPi / 180.0f;  // 時角（正午で 0、1 時間で 15°）
    float sinEl = std::sin(lat) * std::sin(dec) + std::cos(lat) * std::cos(dec) * std::cos(h);
    float el = std::asin(std::max(-1.0f, std::min(1.0f, sinEl)));
    // 方位（真北から時計回り）
    float denom = std::cos(el) * std::cos(lat);
    float cosAz = std::fabs(denom) < 1e-5f ? 1.0f : (std::sin(dec) - sinEl * std::sin(lat)) / denom;
    float az = std::acos(std::max(-1.0f, std::min(1.0f, cosAz)));
    if (h > 0) az = 2.0f * kPi - az;  // 午後は西側
    // Revit 側（RealtimeRenderCommand.ApplySun）と同じ向きの取り方（真北の補正を足す。+Y がプロジェクトの北）
    float a = az + scene.trueNorth;
    return {std::sin(a) * std::cos(el), std::cos(a) * std::cos(el), std::sin(el)};
}

float hourOfSun(const Scene& scene, Vec3 dir) {
    float lat = scene.latitude * kPi / 180.0f, dec = declination(scene.dayOfYear);
    float el = std::asin(std::max(-1.0f, std::min(1.0f, dir.z)));
    float az = std::atan2(dir.x, dir.y) - scene.trueNorth;
    float denom = std::cos(lat) * std::cos(dec);
    float cosH = std::fabs(denom) < 1e-5f ? 1.0f : (std::sin(el) - std::sin(lat) * std::sin(dec)) / denom;
    float h = std::acos(std::max(-1.0f, std::min(1.0f, cosH))) * 180.0f / kPi / 15.0f;
    // 東側（方位が 0〜180°）なら午前
    bool east = std::sin(az) > 0.0f;
    return 12.0f + (east ? -h : h);
}

Scene makeTestScene() {
    Scene s;
    Builder b{s};
    uint32_t wall = b.material("Wall", 0.8f, 0.8f, 0.78f, 0.8f);
    uint32_t floor = b.material("Floor", 0.42f, 0.27f, 0.15f, 0.35f);
    // 床に木のフローリングの模様（テクスチャの確認用）: 幅 1/4 の板を 4 枚、板ごとに色を変えて木目の筋を入れる
    {
        Texture tex;
        tex.width = tex.height = 256;
        tex.rgba.resize(256 * 256 * 4);
        for (uint32_t y = 0; y < 256; ++y) {
            for (uint32_t x = 0; x < 256; ++x) {
                uint32_t plank = y / 64;
                float shade = 0.8f + 0.2f * std::sin(plank * 2.7f + 1.3f);
                float grain = 0.9f + 0.1f * std::sin(x * 0.11f + plank * 5.0f + std::sin(x * 0.03f + y * 0.2f) * 2.0f);
                float seam = (y % 64 < 2 || (x + plank * 97) % 256 < 2) ? 0.55f : 1.0f;
                float k = shade * grain * seam;
                uint8_t* p = &tex.rgba[(y * 256 + x) * 4];
                p[0] = static_cast<uint8_t>(std::min(255.0f, 176 * k));
                p[1] = static_cast<uint8_t>(std::min(255.0f, 124 * k));
                p[2] = static_cast<uint8_t>(std::min(255.0f, 78 * k));
                p[3] = 255;
            }
        }
        s.textures.push_back(std::move(tex));
        s.materials[floor].color.texture = 0;

        // 板の継ぎ目を溝にする凹凸（高さの画像。白 = 高い）
        Texture bump;
        bump.width = bump.height = 256;
        bump.linear = true;
        bump.rgba.resize(256 * 256 * 4);
        for (uint32_t y = 0; y < 256; ++y)
            for (uint32_t x = 0; x < 256; ++x) {
                uint32_t plank = y / 64;
                bool seam = y % 64 < 3 || (x + plank * 97) % 256 < 3;
                uint8_t* p = &bump.rgba[(y * 256 + x) * 4];
                p[0] = p[1] = p[2] = seam ? 0 : 255;
                p[3] = 255;
            }
        s.textures.push_back(std::move(bump));
        s.materials[floor].bump.texture = 1;
        s.materials[floor].bumpDepth = 0.003f;
    }
    uint32_t ground = b.material("Ground", 0.25f, 0.33f, 0.15f, 0.9f);
    uint32_t steel = b.material("Steel", 0.75f, 0.75f, 0.77f, 0.3f, 1.0f);
    uint32_t glass = b.material("Glass", 0.85f, 0.95f, 0.95f, 0.02f, 0.0f, 0.2f);
    uint32_t red = b.material("Red", 0.7f, 0.06f, 0.05f, 0.6f);
    uint32_t green = b.material("Green", 0.08f, 0.5f, 0.12f, 0.5f);
    uint32_t mirror = b.material("Mirror", 0.95f, 0.95f, 0.95f, 0.02f, 1.0f);

    b.box({0, 0, -0.15f}, {60, 60, 0.3f}, ground);
    b.box({0, 0, 0.05f}, {6, 8, 0.1f}, floor);
    b.box({0, 0, 2.9f}, {6.4f, 8.4f, 0.2f}, wall);
    b.box({-3.1f, 0, 1.45f}, {0.2f, 8.4f, 2.9f}, wall);
    b.box({0, -4.1f, 1.45f}, {6.4f, 0.2f, 2.9f}, wall);
    // 北の壁（大きな窓あり）
    b.box({-2.6f, 4.1f, 1.45f}, {1.2f, 0.2f, 2.9f}, wall);
    b.box({2.6f, 4.1f, 1.45f}, {1.2f, 0.2f, 2.9f}, wall);
    b.box({0, 4.1f, 0.45f}, {4, 0.2f, 0.9f}, wall);
    b.box({0, 4.1f, 2.65f}, {4, 0.2f, 0.5f}, wall);
    b.box({0, 4.1f, 1.6f}, {4, 0.02f, 1.4f}, glass);
    // 東の壁（窓あり）
    b.box({3.1f, -2.5f, 1.45f}, {0.2f, 3.4f, 2.9f}, wall);
    b.box({3.1f, 3.2f, 1.45f}, {0.2f, 2.0f, 2.9f}, wall);
    b.box({3.1f, 0.7f, 0.4f}, {0.2f, 3.0f, 0.8f}, wall);
    b.box({3.1f, 0.7f, 2.6f}, {0.2f, 3.0f, 0.6f}, wall);
    b.box({3.1f, 0.7f, 1.5f}, {0.02f, 3.0f, 1.6f}, glass);

    b.box({-2.0f, -2.0f, 1.4f}, {0.3f, 0.3f, 2.8f}, steel);
    b.box({1.8f, 1.5f, 0.45f}, {0.8f, 0.8f, 0.9f}, green);
    b.box({0, 12, 1}, {2, 2, 2}, red);
    b.box({-2.98f, 0.5f, 1.4f}, {0.02f, 1.6f, 1.6f}, mirror);

    s.camera.eye = {0.5f, -3.2f, 1.5f};
    s.camera.forward = {0.0f, 1.0f, -0.05f};
    s.camera.up = {0, 0, 1};
    s.camera.fovY = 60.0f;
    // 北東・高さ 35° の太陽（窓から日が差し込む）
    float az = 30.0f * 3.14159265f / 180.0f, el = 35.0f * 3.14159265f / 180.0f;
    s.sunDir = {std::sin(az) * std::cos(el), std::cos(az) * std::cos(el), std::sin(el)};
    return s;
}

}  // namespace t28
