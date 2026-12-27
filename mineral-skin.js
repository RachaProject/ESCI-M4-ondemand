// Grainy metallic skin for massive galena, matched to the school's own sample:
// fine grey grains, each a tiny flat face, so a few of them glint as the view moves.
function grainySkin(material, geometry) {
  geometry.computeBoundingBox();
  const s = geometry.boundingBox.getSize(new THREE.Vector3()), n = 150 / Math.max(s.x, s.y, s.z);
  material.onBeforeCompile = (sh) => {
    sh.uniforms.grainN = { value: n };
    sh.vertexShader = sh.vertexShader.replace('#include <common>', '#include <common>\nvarying vec3 vGrain; uniform float grainN;')
      .replace('#include <begin_vertex>', '#include <begin_vertex>\nvGrain = position * grainN;');
    sh.fragmentShader = sh.fragmentShader.replace('#include <common>', `#include <common>
varying vec3 vGrain;
vec3 gHash(vec3 p) { p = fract(p * vec3(.1031, .1030, .0973)); p += dot(p, p.yxz + 33.33); return fract((p.xxy + p.yxx) * p.zyx); }
vec3 gCell(vec3 p) {   // the nearest grain centre: irregular grains, not squares
  vec3 b = floor(p - .5), best = vec3(0.); float m = 9.;
  for (int i = 0; i < 8; i++) { vec3 c = b + vec3(mod(float(i), 2.), mod(floor(float(i) / 2.), 2.), floor(float(i) / 4.)); vec3 h = gHash(c + 71.), d = c + .15 + .7 * h - p; float q = dot(d, d); if (q < m) { m = q; best = gHash(c + 13.7); } }
  return best;
}`)
      .replace('#include <map_fragment>', `#include <map_fragment>
vec3 grain = gCell(vGrain); vec3 patchy = gCell(vGrain * .16);
float tone = dot(diffuseColor.rgb, vec3(.333)); float lift = max(diffuse.r, 1.);
diffuseColor.rgb = lift * vec3(.105, .115, .148) * mix(.5, 1.5, grain.x) * mix(.85, 1.15, patchy.y) * mix(.85, 1.15, smoothstep(.02, .4, tone));`)
      .replace('#include <roughnessmap_fragment>', '#include <roughnessmap_fragment>\nroughnessFactor = grain.z > .9 ? .18 : roughness * 1.2;')
      .replace('#include <normal_fragment_maps>', '#include <normal_fragment_maps>\nnormal = normalize(normal + (grain - .5) * .95);');
  };
  material.customProgramCacheKey = () => 'grainy';
  return material;
}
