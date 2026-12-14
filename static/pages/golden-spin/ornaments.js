import * as THREE from '../../vendor/three-0.180.0/three.module.min.js';
import { garlandCurve } from './model.js';

function starGeometry() {
  const faces = [];
  const edge = [];
  for (let i = 0; i < 10; i++) {
    const a = Math.PI * i / 5;
    const radius = i % 2 ? .12 : .245;
    edge.push([-Math.sin(a) * radius, Math.cos(a) * radius, 0]);
  }
  for (let i = 0; i < 10; i++) {
    const a = edge[i];
    const b = edge[(i + 1) % 10];
    faces.push(0, 0, .092, ...a, ...b, 0, 0, -.092, ...b, ...a);
  }
  const star = new THREE.BufferGeometry();
  star.setAttribute('position', new THREE.Float32BufferAttribute(faces, 3));
  star.computeVertexNormals();
  return star;
}

function lightTexture() {
  const canvas = document.createElement('canvas');
  canvas.width = canvas.height = 64;
  const context = canvas.getContext('2d');
  const gradient = context.createRadialGradient(32, 32, 0, 32, 32, 32);
  gradient.addColorStop(0, '#fff');
  gradient.addColorStop(.19, '#ffffffa0');
  gradient.addColorStop(.44, '#ffffff36');
  gradient.addColorStop(1, '#ffffff00');
  context.fillStyle = gradient;
  context.fillRect(0, 0, 64, 64);
  return new THREE.CanvasTexture(canvas);
}

export function createOrnaments() {
  const garland = new THREE.Group();
  const curve = garlandCurve();
  const wire = new THREE.MeshStandardMaterial({
    color: 0xffb834, metalness: .7, roughness: .28, transparent: true,
  });
  garland.add(new THREE.Mesh(new THREE.TubeGeometry(curve, 180, .012, 6), wire));

  // 灯珠和玻璃挂球各只提交一次绘制。小球向外突出，线圈仍贴在曲面上。
  const ball = new THREE.SphereGeometry(1, 20, 12);
  const enamel = new THREE.MeshPhysicalMaterial({
    metalness: .34, roughness: .2, clearcoat: 1, clearcoatRoughness: .13, transparent: true,
  });
  const light = new THREE.MeshBasicMaterial({ color: 0xfff6ce, toneMapped: false, transparent: true });
  const baubles = new THREE.InstancedMesh(ball, enamel, 14);
  const bulbs = new THREE.InstancedMesh(ball, light, 28);
  const centers = [];
  const matrix = new THREE.Matrix4();
  let bead = 0;
  for (let i = 0; i < 42; i++) {
    const position = curve.getPointAt((i + .5) / 42);
    const ornament = i % 3 === 1;
    const radius = ornament ? .08 : .03;
    const outward = new THREE.Vector3(position.x, 0, position.z).normalize();
    position.addScaledVector(outward, .44 * radius);
    matrix.makeScale(radius, radius, radius).setPosition(position);
    if (ornament) {
      const index = Math.floor(i / 3);
      baubles.setMatrixAt(index, matrix);
      baubles.setColorAt(index, new THREE.Color(index % 3 === 2 ? 0xffb515 : 0xe4121e));
    } else {
      bulbs.setMatrixAt(bead++, matrix);
      centers.push(position.addScaledVector(outward, radius));
    }
  }
  const halo = lightTexture();
  const glow = new THREE.PointsMaterial({
    map: halo, size: 1.72, color: 0xffb331, transparent: true,
    blending: THREE.AdditiveBlending, toneMapped: false, depthWrite: false,
  });
  garland.add(baubles, bulbs, new THREE.Points(new THREE.BufferGeometry().setFromPoints(centers), glow));

  const star = new THREE.Mesh(starGeometry(), new THREE.MeshStandardMaterial({
    color: 0xffc12b, metalness: .58, roughness: .22, emissive: 0xff8b0a, emissiveIntensity: .56,
  }));
  const shine = new THREE.Sprite(new THREE.SpriteMaterial({
    map: halo, color: 0xffb327, blending: THREE.AdditiveBlending, depthWrite: false, toneMapped: false,
  }));
  shine.scale.setScalar(.93);
  star.add(shine);

  return {
    garland, star,
    update(amount, time, toy) {
      garland.visible = star.visible = amount > 0;
      if (!garland.visible) return;
      wire.opacity = enamel.opacity = light.opacity = amount;
      glow.opacity = amount * (.78 + .16 * Math.sin(time * 4));
      // 星尖悬在顶部，跟随偏心位移。让正面朝向镜头，避免高速侧转造成闪烁。
      star.position.set(-.07, 1.98, 0).applyQuaternion(toy.quaternion).add(toy.position);
      star.rotation.set(-.25, .23 * Math.sin(time * 2), .08 * Math.sin(time * 3));
      star.scale.setScalar(amount);
      shine.material.opacity = .65 + .16 * Math.cos(time * 3);
    },
    dispose() {
      halo.dispose();
      ball.dispose();
      baubles.dispose();
      bulbs.dispose();
      for (const object of [...garland.children, star, shine]) {
        if (object.geometry !== ball && object !== shine) object.geometry.dispose();
        object.material.dispose();
      }
    },
  };
}
