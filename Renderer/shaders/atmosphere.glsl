// 雲の無い空と太陽の色。空の画像を描く sky.comp と、光の計算（common_head.glsl）の両方から取り込む
// （別々に書くと、空の色と地面を照らす光の色がずれるため、ここにまとめる）。
// sun = 太陽のある方向（単位ベクトル）, brightness = 明るさの倍率

// 朝夕の度合い（0 = 昼 〜 1 = 太陽が地平線の近く）
float duskAmount(vec3 sun) { return 1.0 - smoothstep(0.0, 0.35, sun.z); }

// 太陽の色（低いほど夕日のように赤みを帯びる）× 明るさ
vec3 sunColorAt(vec3 sun, float brightness) {
    vec3 c = mix(vec3(1.0, 0.50, 0.23), vec3(1.0, 0.9, 0.78), smoothstep(0.0, 0.45, sun.z));
    // 朝夕の低い太陽は、空気の中を長く通るので弱く赤い
    c *= mix(0.3, 1.0, smoothstep(0.0, 0.3, sun.z));
    return c * brightness;
}

// 雲の無い空: 天頂の濃い青 → 地平線の白っぽい水色（地平線から 10° くらいで青くなる）
vec3 clearSky(vec3 dir, vec3 sun, float brightness) {
    float el = max(dir.z, 0.0);
    // 朝夕（太陽が低い）ほど、天頂は紫がかった濃い青、太陽の側の地平線は橙色になる
    float dusk = duskAmount(sun);
    vec3 zenith = mix(vec3(0.20, 0.42, 1.05), vec3(0.15, 0.22, 0.55), dusk * 0.8);
    vec3 mid = mix(vec3(0.55, 0.78, 1.35), vec3(0.50, 0.55, 0.95), dusk * 0.7);
    vec3 horizon = vec3(1.45, 1.55, 1.68);
    float towardSun = dot(normalize(dir.xy + vec2(1e-5)), normalize(sun.xy + vec2(1e-5))) * 0.5 + 0.5;
    // 夕焼け: 太陽の側は橙、反対側はうっすら桃色
    vec3 glow = mix(vec3(1.02, 0.80, 0.92), vec3(2.25, 0.92, 0.30), towardSun * towardSun);
    horizon = mix(horizon, glow, dusk);
    vec3 sky = mix(mid, zenith, smoothstep(0.0, 1.0, pow(el, 0.6)));
    // 橙から青へは、黄みを帯びた帯を通って移る（いきなり紫にならないように）
    sky = mix(sky, vec3(1.45, 1.0, 0.62), dusk * towardSun * towardSun * 0.55 * exp(-el * 3.2));
    sky = mix(sky, horizon, exp(-el * mix(14.0, 7.5, dusk)));
    float cosSun = max(dot(dir, sun), 0.0);
    sky += mix(vec3(1.0, 0.85, 0.65), vec3(1.25, 0.55, 0.20), dusk) * (pow(cosSun, 8.0) * 0.45 + pow(cosSun, 64.0) * 0.6);
    // 明るさ: 昼は 1、日の出・日の入りで約 0.4、太陽が地平線の下に沈むほど暗くなる（薄明）
    float t = clamp((sun.z + 0.2) / 0.45, 0.0, 1.0);
    return sky * brightness * (0.02 + 0.98 * t * t * (3.0 - 2.0 * t));
}
