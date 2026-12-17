import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { Resvg } from '@resvg/resvg-js';

const logo = await readFile(new URL('./Excel_Password_Remover_logo.svg', import.meta.url));
const targets = [
  { path: '../docs/assets/icons/', sizes: [192, 512] },
  { path: '../browser-extension/assets/icons/', sizes: [16, 32, 48, 128] },
];

for (const { path, sizes } of targets) {
  const directory = new URL(path, import.meta.url);
  await mkdir(directory, { recursive: true });
  await writeFile(new URL('logo.svg', directory), logo);

  for (const size of sizes) {
    const image = new Resvg(logo, { fitTo: { mode: 'width', value: size } }).render();
    if (image.width !== size || image.height !== size) {
      throw new Error(`Expected a square ${size} px logo, got ${image.width}×${image.height}.`);
    }
    await writeFile(new URL(`icon-${size}.png`, directory), image.asPng());
  }
}
