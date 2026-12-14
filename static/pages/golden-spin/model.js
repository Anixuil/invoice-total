import * as THREE from '../../vendor/three-0.180.0/three.module.min.js';

const TAU = 2 * Math.PI;
const { smoothstep } = THREE.MathUtils;

// 以底部半径为一个单位。剖面从底心沿外缘走到尖端，底面和顶部各共用一个顶点。
const profile = new THREE.CatmullRomCurve3([
  [0, 0], [.68, 0], [.86, .006], [.958, .056], [1, .19], [1.005, .33],
  [.97, .55], [.905, .76], [.789, .995], [.651, 1.215], [.498, 1.41],
  [.337, 1.558], [.213, 1.677], [.109, 1.751], [.055, 1.778], [0, 1.786],
].map(([r, y]) => new THREE.Vector3(r, y, 0)));

// 灯串和积雪也沿同一条螺旋计算，使装饰在各个角度都贴合卷边。
function section(t) {
  const point = profile.getPoint(t);
  const y = Math.max(0, point.y);
  return {
    radius: point.x, y,
    tip: smoothstep(y, 1.21, 1.61),
    depth: smoothstep(y, .065, .36) * (1 - smoothstep(y, 1.34, 1.69)),
    turn: TAU * (1.388 * y + .11 * y * y - .988),
  };
}

function surface({ radius, y, tip, depth, turn }, theta, lift = 0) {
  const phase = turn - theta;
  const seam = (1 - Math.sqrt(.01 + .99 * Math.sin(phase / 2) ** 2)) * depth;
  const folds = .036 * tip * Math.cos(8 * theta + 3 * y);
  const r = (radius - .126 * seam) * (1 + folds + .007 * Math.cos(2 * theta + y)) + lift;
  const height = y - .027 * depth * Math.sin(phase);
  return { x: r * Math.sin(theta) - .15 * tip, height, z: r * Math.cos(theta), phase, seam };
}

export function garlandCurve() {
  const points = [];
  for (let i = 0; i <= 180; i++) {
    const slice = section((4.05 + 7.46 * i / 180) / 15);
    const theta = slice.turn + 2.94 + .29 * Math.sin(slice.turn * 3);
    const { x, height, z } = surface(slice, theta, .018);
    points.push(new THREE.Vector3(x, height, z));
  }
  return new THREE.CatmullRomCurve3(points);
}

export function createSwirlGeometry() {
  const sides = 104;
  const rows = 144;
  const positions = [];
  const colors = [];
  const winterColors = [];
  const winterPositions = [];
  const gold = new THREE.Color(0xc9ad2e);
  const pine = new THREE.Color(0x08734c);
  const cream = new THREE.Color(0xfff8e3);
  const tint = new THREE.Color();
  const ambient = [];
  const uvs = [];
  const indices = [];
  for (let row = 0; row <= rows; row++) {
    const slice = section(row / rows);
    const { y, depth } = slice;
    const count = row === 0 || row === rows ? 1 : sides;
    for (let i = 0; i < count; i++) {
      const theta = TAU * i / sides;
      const { x, height, z, phase, seam } = surface(slice, theta);
      positions.push(x, height, z);
      const shade = (1 - .49 * seam ** 2) * (.36 + .64 * smoothstep(y, -.03, .24));
      colors.push(gold.r * shade, gold.g * shade, gold.b * shade);
      // 同一网格变色并抬高雪边。用顶点形变保留转动中的轮廓和拾取位置。
      const scallop = .19 * Math.sin(9 * theta + 4 * y) + .09 * Math.sin(16 * theta);
      const frost = smoothstep(Math.cos(phase + 1.15 + scallop), .71, .94) * depth;
      const snow = Math.max(frost, smoothstep(y, 1.54, 1.64));
      tint.copy(pine).lerp(cream, snow).multiplyScalar(shade);
      winterColors.push(tint.r, tint.g, tint.b);
      winterPositions.push(x + .045 * frost * Math.sin(theta), height + .025 * snow, z + .045 * frost * Math.cos(theta));
      const occlusion = (1 - .51 * seam ** 2) * (.23 + .77 * smoothstep(y, 0, .22));
      ambient.push(.25 + .5 * occlusion, .5);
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
  geometry.setAttribute('uv1', new THREE.Float32BufferAttribute(ambient, 2));
  geometry.setIndex(indices);
  geometry.computeVertexNormals();
  const winter = new THREE.BufferGeometry();
  winter.setIndex(geometry.index);
  winter.setAttribute('position', new THREE.Float32BufferAttribute(winterPositions, 3));
  winter.computeVertexNormals();
  geometry.morphAttributes.position = [winter.attributes.position];
  geometry.morphAttributes.normal = [winter.attributes.normal];
  geometry.morphAttributes.color = [new THREE.Float32BufferAttribute(winterColors, 3)];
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
  // 第二套 UV 在黑白两端之间读取遮蔽量，让镀层在接缝和底缘也变暗。
  const ao = new THREE.DataTexture(new Uint8Array([0, 255]), 2, 1, THREE.RedFormat);
  ao.magFilter = ao.minFilter = THREE.LinearFilter;
  ao.channel = 1;
  ao.needsUpdate = true;
  return new THREE.MeshPhysicalMaterial({
    aoMap: ao,
    bumpMap: texture,
    bumpScale: .21,
    map: texture,
    metalness: 0.6,
    roughness: 0.322,
    clearcoat: 0.7,
    clearcoatRoughness: 0.168,
    envMapIntensity: .81,
    vertexColors: true,
  });
}

// 同一张木桌贴图投到反射环境的下半球，后方纸张落在背光侧。
export function createReflections(renderer, image) {
  const room = new THREE.Scene();
  room.background = new THREE.Color(.24, .246, .26);
  const plane = new THREE.PlaneGeometry();
  function panel(x, y, z, width, height, color) {
    const light = new THREE.Mesh(plane, new THREE.MeshBasicMaterial({ color }));
    light.position.set(x, y, z);
    light.scale.set(width, height, 1);
    light.lookAt(0, 0, 0);
    room.add(light);
  }
  const wood = new THREE.Texture(image);
  wood.colorSpace = THREE.SRGBColorSpace;
  wood.needsUpdate = true;
  const table = new THREE.Mesh(plane, new THREE.MeshBasicMaterial({ map: wood, color: new THREE.Color(.86, 1, 1.24) }));
  table.rotation.x = -Math.PI / 2;
  table.position.set(0, -1, -.45);
  table.scale.set(13, 7.3, 1);
  room.add(table);
  panel(0, 4, 0, 20, 20, new THREE.Color(.385, .42, .47));
  panel(-4, 1.8, -.65, 2.4, 2.9, new THREE.Color(1.14, 1.22, 1.32));
  panel(3.3, .75, 1.3, 2.3, 1.6, new THREE.Color(.33, .28, .2));
  panel(-.8, 3.1, -1.32, 2.23, .73, new THREE.Color(21, 21, 21));
  panel(-2.7, 2.28, 1.9, .21, .245, new THREE.Color(95, 97, 103));
  panel(-.18, 2.5, 2.82, .315, .19, new THREE.Color(83, 85, 91));
  panel(2.47, 2.36, 1.78, .172, .24, new THREE.Color(64, 65, 66));
  panel(3.15, 1.35, -1.32, .189, .48, new THREE.Color(44, 44, 45));
  panel(-1.56, 1.4, 3, .127, .107, new THREE.Color(57, 59, 64));
  const generator = new THREE.PMREMGenerator(renderer);
  const map = generator.fromScene(room);
  generator.dispose();
  wood.dispose();
  plane.dispose();
  room.children.forEach(mesh => mesh.material.dispose());
  return map;
}
