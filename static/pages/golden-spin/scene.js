import * as THREE from '../../vendor/three-0.180.0/three.module.min.js';
import { createGold, createReflections, createSwirlGeometry } from './model.js';

// 在与木纹背景透视一致的水平面上投影，接触处清晰，远离底座后逐渐变软。
function createShadow() {
  const material = new THREE.ShaderMaterial({
    transparent: true,
    depthWrite: false,
    uniforms: {
      base: { value: new THREE.Vector2() },
      lean: { value: new THREE.Vector2() },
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
      varying vec2 ground;
      void main() {
        vec2 p = ground - base;
        float contact = 1. - smoothstep(.84, 1.02, length(p + lean));
        float occlusion = 1. - smoothstep(.62, 1.25, length(p));
        vec2 shadowOffset = p - vec2(.16, .11) - lean;
        float penumbra = 1. - smoothstep(.54, 1.57, length(shadowOffset));
        float light = (1. - .73 * contact) * (1. - .28 * occlusion) * (1. - .24 * penumbra);
        gl_FragColor = vec4(.106, .04, .012, 1. - light);
      }
    `,
  });
  const desk = new THREE.Mesh(new THREE.PlaneGeometry(4, 4), material);
  desk.rotation.x = -Math.PI / 2;
  return desk;
}

export function createScene(canvas, context) {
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
  const reflections = createReflections(renderer);
  scene.environment = reflections.texture;
  const toy = new THREE.Mesh(createSwirlGeometry(), createGold());
  const raycaster = new THREE.Raycaster();
  scene.add(desk, toy);

  return {
    hitTest(x, y) {
      raycaster.setFromCamera({ x, y }, camera);
      return raycaster.intersectObject(toy, false).length > 0;
    },
    resize(size) {
      // 固定镜头只重绘摆件与桌面投影，不重复采样整张背景。
      const pixels = Math.min(1280, Math.round(size * Math.min(devicePixelRatio, 2)));
      renderer.setSize(pixels, pixels, false);
    },
    draw(angle, tilt, phase, offset) {
      const x = Math.cos(phase);
      const z = Math.sin(phase);
      toy.rotation.set(tilt * z, angle, -tilt * x, 'ZXY');
      // 倾斜时以底缘为支点，把接触点留在桌面上。
      toy.position.set(offset * x, .81 * tilt, offset * z);
      uniforms.base.value.set(toy.position.x, toy.position.z);
      uniforms.lean.value.set(tilt * x, tilt * z);
      renderer.render(scene, camera);
    },
    dispose() {
      for (const mesh of [desk, toy]) {
        mesh.geometry.dispose();
        mesh.material.dispose();
      }
      toy.material.map.dispose();
      reflections.dispose();
      renderer.dispose();
    },
  };
}
