import * as THREE from '../../vendor/three-0.180.0/three.module.min.js';

const TAU = 2 * Math.PI;
const { smoothstep } = THREE.MathUtils;

// 以底部半径为一个单位。剖面从底心沿外缘走到尖端，底面和顶部各共用一个顶点。
const profile = new THREE.CatmullRomCurve3([
  [0, 0], [.68, 0], [.86, .006], [.958, .056], [1, .19], [1.005, .33],
  [.97, .55], [.905, .76], [.789, .995], [.651, 1.215], [.498, 1.41],
  [.337, 1.558], [.213, 1.677], [.109, 1.751], [.055, 1.778], [0, 1.786],
].map(([r, y]) => new THREE.Vector3(r, y, 0)));

export function createSwirlGeometry() {
  const sides = 104;
  const rows = 144;
  const positions = [];
  const colors = [];
  const uvs = [];
  const indices = [];
  for (let row = 0; row <= rows; row++) {
    const point = profile.getPoint(row / rows);
    const y = Math.max(0, point.y);
    const tip = smoothstep(y, 1.21, 1.61);
    const depth = smoothstep(y, .065, .36) * (1 - smoothstep(y, 1.34, 1.69));
    const count = row === 0 || row === rows ? 1 : sides;
    for (let i = 0; i < count; i++) {
      const theta = TAU * i / sides;
      // 螺距随高度收紧。用同一条连续的凹槽绕过前后两面，保留软圆的卷边。
      const phase = TAU * (1.388 * y + .11 * y * y - .988) - theta;
      const seam = (1 - Math.sqrt(.01 + .99 * Math.sin(phase / 2) ** 2)) * depth;
      const folds = .036 * tip * Math.cos(8 * theta + 3 * y);
      const r = (point.x - .126 * seam) * (1 + folds + .007 * Math.cos(2 * theta + y));
      const height = y - .027 * depth * Math.sin(phase);
      positions.push(r * Math.sin(theta) - .15 * tip, height, r * Math.cos(theta));
      const shade = (1 - .72 * seam ** 2) * (.05 + .95 * smoothstep(y, -.02, .225));
      colors.push(shade, shade, shade);
      uvs.push(.78 * Math.asin(Math.sin(theta)), .89 * height);
    }
  }

  // 环首尾直接相连，法线在背面也连续。
  const top = positions.length / 3 - 1;
  for (let i = 0; i < sides; i++) {
    const next = (i + 1) % sides;
    indices.push(0, 1 + next, 1 + i);
    for (let row = 0; row < rows - 2; row++) {
      const a = 1 + row * sides + i;
      const b = 1 + row * sides + next;
      indices.push(a, b, a + sides, b, b + sides, a + sides);
    }
    indices.push(top - sides + i, top - sides + next, top);
  }
  const geometry = new THREE.BufferGeometry();
  geometry.setAttribute('position', new THREE.Float32BufferAttribute(positions, 3));
  geometry.setAttribute('color', new THREE.Float32BufferAttribute(colors, 3));
  geometry.setAttribute('uv', new THREE.Float32BufferAttribute(uvs, 2));
  geometry.setIndex(indices);
  geometry.computeVertexNormals();
  return geometry;
}

// 细密的金粉和横向层纹随模型一起转动。固定种子使每次打开的表面一致。
export function createGold() {
  const size = 256;
  const pixels = new Uint8Array(size * size * 4);
  let seed = 14;
  for (let i = 0; i < size * size; i++) {
    seed = seed * 16807 % 2147483647;
    const grain = 244 - 55 * seed / 2147483647 + 11 * Math.cos(TAU * 96 * Math.floor(i / size) / size);
    pixels.set([grain, grain, grain, 255], i * 4);
  }
  const texture = new THREE.DataTexture(pixels, size, size);
  texture.wrapS = texture.wrapT = THREE.RepeatWrapping;
  texture.generateMipmaps = true;
  texture.minFilter = THREE.LinearMipmapLinearFilter;
  texture.magFilter = THREE.LinearFilter;
  texture.needsUpdate = true;
  return new THREE.MeshPhysicalMaterial({
    color: 0xc4a926,
    map: texture,
    metalness: .56,
    roughness: .328,
    clearcoat: 1,
    clearcoatRoughness: .163,
    envMapIntensity: .84,
    vertexColors: true,
  });
}

// 固定在房间里的窗户、桌面和顶灯，转动时高光沿着螺旋移动。
export function createReflections(renderer) {
  const room = new THREE.Scene();
  room.background = new THREE.Color(.24, .248, .26);
  const plane = new THREE.PlaneGeometry();
  function panel(x, y, z, width, height, color) {
    const light = new THREE.Mesh(plane, new THREE.MeshBasicMaterial({ color }));
    light.position.set(x, y, z);
    light.scale.set(width, height, 1);
    light.lookAt(0, 0, 0);
    room.add(light);
  }
  panel(0, -3, 0, 36, 36, new THREE.Color(.406, .328, .217));
  panel(0, 4, 0, 22, 22, new THREE.Color(.397, .4, .418));
  panel(-4, 1, 1, 3, 3, new THREE.Color(.59, .62, .69));
  panel(3, 0, 3, 2, 4, new THREE.Color(.115, .1, .08));
  panel(-1, -.2, 3, 1.4, 1.45, new THREE.Color(.09, .08, .07));
  panel(-.85, 3, -1.25, 2.25, .72, new THREE.Color(19, 19, 19));
  const spot = new THREE.Color(80, 80, 80);
  panel(-2.74, 2.28, 1.9, .21, .22, spot);
  panel(-.18, 2.5, 2.82, .337, .2, spot);
  panel(2.5, 2.6, 1.87, .19, .221, spot);
  panel(3, 1, -1.4, .147, .36, spot);
  panel(-1.25, 1.4, 3, .118, .107, spot);
  panel(1.15, 1.7, 3.3, .11, .107, spot);
  const generator = new THREE.PMREMGenerator(renderer);
  const map = generator.fromScene(room);
  generator.dispose();
  plane.dispose();
  room.children.forEach(mesh => mesh.material.dispose());
  return map;
}
