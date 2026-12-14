import * as THREE from '../../vendor/three-0.180.0/three.module.min.js';
import { createGold, createReflections, createSwirlGeometry } from './model.js';
import { createOrnaments } from './ornaments.js';

// 在与木纹背景透视一致的水平面上投影，接触处清晰，远离底座后逐渐变软。
function createShadow() {
  const material = new THREE.ShaderMaterial({
    transparent: true,
    depthWrite: false,
    uniforms: {
      base: { value: new THREE.Vector2() },
      lean: { value: new THREE.Vector2() },
      festive: { value: 0 },
    },
    vertexShader: `
      varying vec2 ground;
      void main() {
        ground = (modelMatrix * vec4(position, 1.)).xz;
        gl_Position = projectionMatrix * modelViewMatrix * vec4(position, 1.);
      }
    `,
    fragmentShader: `
      uniform vec2 base, lean;
      uniform float festive;
      varying vec2 ground;
      void main() {
        vec2 p = ground - base;
        float r = length(p);
        float contact = 1. - smoothstep(.865, 1.02, length(p - lean));
        float body = 1. - smoothstep(.79, 1.28, r);
        vec2 away = p - mix(vec2(.135, .254), vec2(-.15, .23), festive) - lean;
        float castShade = 1. - smoothstep(.72, 1.72, length(away * vec2(1.04, 1.)));
        float light = (1. - .86 * contact) * (1. - .24 * body) * (1. - .34 * castShade);
        gl_FragColor = vec4(.124, .072, .028, 1. - light);
      }
    `,
  });
  const desk = new THREE.Mesh(new THREE.PlaneGeometry(4, 4), material);
  desk.rotation.x = -Math.PI / 2;
  return desk;
}

export function createScene(canvas, context, image) {
  const renderer = new THREE.WebGLRenderer({ canvas, context, alpha: true, antialias: true });
  renderer.toneMapping = THREE.ACESFilmicToneMapping;
  const scene = new THREE.Scene();
  const distance = 12;
  const fov = THREE.MathUtils.radToDeg(2 * Math.atan(2 / distance));
  const camera = new THREE.PerspectiveCamera(fov, 1, .1, 30);
  const elevation = THREE.MathUtils.degToRad(22);
  camera.position.set(0, .88 + distance * Math.sin(elevation), distance * Math.cos(elevation));
  camera.lookAt(0, .88, 0);
  const desk = createShadow();
  const uniforms = desk.material.uniforms;
  const reflections = createReflections(renderer, image);
  scene.environment = reflections.texture;
  const toy = new THREE.Mesh(createSwirlGeometry(), createGold());
  const raycaster = new THREE.Raycaster();
  raycaster.params.Points.threshold = .03;
  const ornaments = createOrnaments();
  toy.add(ornaments.garland);
  const candle = new THREE.PointLight(0xffb750, 0);
  candle.position.set(2.85, 2.6, -.85);
  scene.add(desk, toy, ornaments.star, candle);

  // 加载遮罩仍在时先绘制全部材质，避免首次亮灯才编译星星、灯泡和挂球的着色器。
  renderer.setSize(32, 32, false);
  renderer.render(scene, camera);

  return {
    hitTest(x, y) {
      raycaster.setFromCamera({ x, y }, camera);
      if (raycaster.intersectObject(toy, false).length) return true;
      return ornaments.star.visible && (raycaster.intersectObject(ornaments.star, false).length > 0 ||
        raycaster.intersectObject(ornaments.garland, true).length > 0);
    },
    resize(size) {
      // 固定镜头只重绘摆件与桌面投影，不重复采样整张背景。
      const pixels = Math.min(1280, Math.round(size * Math.min(devicePixelRatio, 2)));
      renderer.setSize(pixels, pixels, false);
    },
    draw(angle, tilt, phase, offset, festive = 0, time = 0) {
      const x = Math.cos(phase);
      const z = Math.sin(phase);
      toy.rotation.set(tilt * z, angle, -tilt * x, 'ZXY');
      // 倾斜时以底缘为支点，把接触点留在桌面上。
      toy.position.set(offset * x, .81 * tilt, offset * z);
      uniforms.base.value.set(toy.position.x, toy.position.z);
      uniforms.lean.value.set(tilt * x, tilt * z);
      uniforms.festive.value = festive;
      toy.morphTargetInfluences[0] = festive;
      toy.material.metalness = .6 - .35 * festive;
      toy.material.clearcoat = .7 - .26 * festive;
      candle.intensity = 12 * festive;
      ornaments.update(THREE.MathUtils.smoothstep(festive, .28, 1), time, toy);
      renderer.render(scene, camera);
    },
    dispose() {
      for (const mesh of [desk, toy]) {
        mesh.geometry.dispose();
        mesh.material.dispose();
      }
      toy.material.map.dispose();
      toy.material.aoMap.dispose();
      ornaments.dispose();
      reflections.dispose();
      renderer.dispose();
    },
  };
}
