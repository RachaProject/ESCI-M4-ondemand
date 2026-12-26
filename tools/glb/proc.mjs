import { NodeIO } from '@gltf-transform/core';
import { ALL_EXTENSIONS } from '@gltf-transform/extensions';
import { weld, simplify, dedup, prune, join, flatten, textureCompress } from '@gltf-transform/functions';
import { MeshoptSimplifier } from 'meshoptimizer';
import sharp from 'sharp';
const [src, out, tris, mode] = process.argv.slice(2);
const io = new NodeIO().registerExtensions(ALL_EXTENSIONS);
const doc = await io.read(src);
const root = doc.getRoot();
for (const e of root.listExtensionsUsed()) if (e.extensionName === 'KHR_materials_unlit') e.dispose();
let n = 0; for (const m of root.listMeshes()) for (const p of m.listPrimitives()) n += p.getIndices() ? p.getIndices().getCount() / 3 : 0;
await MeshoptSimplifier.ready;
await doc.transform(dedup(), flatten(), join(), weld());
const ratio = Math.min(1, +tris / n);
if (ratio < 1) await doc.transform(simplify({ simplifier: MeshoptSimplifier, ratio, error: 0.002 }));
for (const t of root.listTextures()) {
  let img = sharp(Buffer.from(t.getImage())).resize(2048, 2048, { fit: 'inside', withoutEnlargement: true });
  if (mode === 'calcite') img = img.modulate({ hue: 155, saturation: 0.95, brightness: 1.05 });
  if (mode === 'galena') img = img.grayscale().linear(0.55, 45).modulate({ brightness: 1.0 });
  if (mode === 'hematite') img = img.modulate({ saturation: 0 }).linear(0.95, 8).tint({ r: 150, g: 72, b: 52 });
  if (mode === 'magnetite') img = img.modulate({ saturation: 0 }).linear(0.5, 6).tint({ r: 70, g: 44, b: 44 });
  if (mode === 'pyrolusite') img = img.modulate({ saturation: 0 }).linear(0.2, 6).tint({ r: 40, g: 40, b: 44 });
  t.setImage(await img.webp({ quality: 80 }).toBuffer()).setMimeType('image/webp');
}
await doc.transform(prune());
await io.write(out, doc);
let m = 0; for (const me of root.listMeshes()) for (const p of me.listPrimitives()) m += p.getIndices() ? p.getIndices().getCount() / 3 : 0;
console.log(out.split('/').pop(), Math.round(n), '->', Math.round(m));
