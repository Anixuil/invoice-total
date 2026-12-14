import { createSnow } from './golden-spin/snow.js';

const TAU = 2 * Math.PI;
const REST_ANGLE = 14 * TAU / 64;
const LAUNCH_SPEED = 3.68; // 圈/秒，按视频中松手后的转速估算。

function smoothstep(value) {
  const x = Math.max(0, Math.min(1, value));
  return x * x * (3 - 2 * x);
}

// 无 WebGL 2 时才读取同一模型绕竖轴等角度渲染的 8 × 8 帧图，仍共用惯性与减速逻辑。
function createSpriteScene(canvas, poses, winter) {
  const context = canvas.getContext('2d', { willReadFrequently: true });
  const size = poses.naturalWidth / 8;
  canvas.width = canvas.height = size;
  return {
    hitTest(x, y) {
      // 阴影半透明，只有摆件本身可以拨动。
      return context.getImageData((x + 1) * size / 2, (1 - y) * size / 2, 1, 1).data[3] > 235;
    },
    draw(angle, tilt, phase, offset, festive) {
      const index = Math.round(angle / TAU * 64) % 64;
      const shift = size * (offset + tilt * .5) / 4;
      context.clearRect(0, 0, size, size);
      const args = [index % 8 * size, Math.floor(index / 8) * size, size, size,
        shift * Math.cos(phase), shift * Math.sin(phase) * .375, size, size];
      context.save();
      context.globalAlpha = 1 - festive;
      if (festive < 1) context.drawImage(poses, ...args);
      if (festive > 0) {
        context.globalCompositeOperation = 'lighter';
        context.globalAlpha = festive;
        context.drawImage(winter, ...args);
      }
      context.restore();
    },
  };
}

export function createPage(ctx) {
  const find = selector => ctx.root.querySelector(selector);
  const stage = find('.spin-stage');
  const button = find('.spin-toy');
  const canvas = find('.spin-toy canvas');
  const message = find('.spin-message');
  const retry = find('.spin-retry');
  const tools = find('.spin-tools');
  const expand = find('.spin-expand');
  const hint = find('#spinHint');
  const status = find('.spin-announcement');
  const reduced = matchMedia('(prefers-reduced-motion: reduce)');
  const image = find('.spin-desk');
  const snow = find('.spin-snow');
  const drawSnow = createSnow(snow);
  const greeting = find('.spin-wish');
  const observer = new ResizeObserver(resize);
  let scene;
  let frame;
  let lastTime;
  let angle = REST_ANGLE;
  let speed = 0;
  let phase = 0;
  let kick = 0;
  let spinTime = 0;
  let winter = 0;
  let lastWinter = -1;

  function draw() {
    const moving = Math.min(1, speed / .65);
    const wobble = moving * (.009 + .028 / (1 + speed ** 2)) + .04 * kick;
    const festive = smoothstep(winter);
    if (winter !== lastWinter) {
      // 对焦始终留在摆件上。两张桌面交叠最明显的瞬间，远景恰好最虚。
      stage.style.setProperty('--defocus', Math.sin(Math.PI * winter) ** 2);
      stage.style.setProperty('--festive', smoothstep((winter - .23) / .54));
      stage.style.setProperty('--wish', smoothstep((winter - .51) / .49));
      snow.hidden = !winter;
      if (winter === 1) status.textContent = greeting.textContent;
      lastWinter = winter;
    }
    scene.draw(angle, wobble, phase, .012 * moving + .067 * kick, festive, spinTime);
    if (winter && !reduced.matches) drawSnow(spinTime, festive);
  }

  function pause() {
    cancelAnimationFrame(frame);
    frame = null;
  }

  function animate(now) {
    let elapsed = Math.min((now - lastTime) / 1000, .25);
    lastTime = now;
    // 速度以圈/秒计。稳定时慢慢掉速，转慢后底缘晃动、摩擦加大。
    // 用小时间步积分，让 30Hz、60Hz 和高刷屏的圈数一致。
    while (elapsed > 0 && speed > 0) {
      const dt = Math.min(elapsed, 1 / 120);
      const drag = .05 + .54 / (1 + Math.exp(12 * (speed - 3.18))) + Math.max(0, speed - LAUNCH_SPEED);
      const next = Math.max(0, speed - drag * dt);
      const rotation = (speed + next) * Math.PI * dt;
      angle = (angle + rotation) % TAU;
      phase -= rotation * .72 + dt * 2;
      kick *= Math.exp(-dt * 4);
      // 先看清普通摆件，再按转速决定进退。中途补力时从当前进度平滑反向。
      spinTime += dt;
      if (spinTime > 1.15 && speed > 2.15) winter = Math.min(1, winter + dt / 1.55);
      else winter = Math.max(0, winter - dt / 1.8);
      speed = next;
      elapsed -= dt;
    }
    draw();
    frame = speed > 0 ? requestAnimationFrame(animate) : null;
    if (!speed) {
      spinTime = 0;
      status.textContent = '摆件已停下';
    }
  }

  function resume() {
    if (frame != null || !speed || !scene || !ctx.active || document.hidden) return;
    lastTime = performance.now();
    frame = requestAnimationFrame(animate);
  }

  function pick(event) {
    const bounds = canvas.getBoundingClientRect();
    const x = 2 * (event.clientX - bounds.left) / bounds.width - 1;
    const y = 1 - 2 * (event.clientY - bounds.top) / bounds.height;
    if (!scene || Math.abs(x) > .65 || Math.abs(y) > .8 || !scene.hitTest(x, y)) return null;
    return Math.min(1, Math.abs(x) * 2);
  }

  function spin(event) {
    const lever = event.detail === 0 ? 0 : pick(event);
    if (lever === null) return;
    if (reduced.matches) {
      angle = (angle + Math.PI / 2) % TAU;
      winter = 1 - winter;
      draw();
      if (!winter) status.textContent = '已回到金色摆件';
      return;
    }
    // 手指越靠近边缘，施加的力矩越大。键盘与中心点击按视频里的常规力度起转。
    status.textContent = speed ? '已加速' : '开始旋转';
    speed = Math.min(5, Math.max(LAUNCH_SPEED, speed + .85) + .13 * lever);
    kick = 1;
    resume();
  }

  function stop() {
    pause();
    speed = kick = phase = spinTime = winter = 0;
    if (scene) draw();
  }

  function updateMotion() {
    hint.textContent = reduced.matches
      ? '已开启减少动态效果，每次点击转动四分之一圈并切换圣诞场景。'
      : '点击摆件，转出圣诞惊喜。再点一下可以加速。';
    if ((reduced.matches && speed) || (!reduced.matches && !speed && winter)) stop();
  }

  function resize() {
    if (!ctx.active || !scene || !stage.clientWidth || !stage.clientHeight) return;
    const nav = document.querySelector('.top-nav');
    if (nav.scrollWidth > nav.clientWidth) nav.scrollLeft = nav.scrollWidth;
    const size = Math.round(Math.min(stage.clientWidth / .9, stage.clientHeight * .9));
    snow.width = stage.clientWidth;
    snow.height = stage.clientHeight;
    canvas.style.width = canvas.style.height = size + 'px';
    canvas.style.filter = scene.resize ? '' : 'none';
    scene.resize?.(size);
    draw();
  }

  function updateFullscreen() {
    const label = document.fullscreenElement === stage ? '退出全屏' : '全屏';
    expand.title = label;
    expand.setAttribute('aria-label', label);
  }

  function showMessage(text, canRetry = false) {
    message.hidden = !text;
    message.querySelector('span').textContent = text;
    retry.hidden = !canRetry;
    button.disabled = !message.hidden;
    tools.hidden = !message.hidden;
  }

  function dispose() {
    pause();
    scene?.dispose?.();
    scene = null;
  }

  async function load() {
    const activation = ctx.activation;
    showMessage('正在准备桌面…');
    try {
      const gl = canvas.getContext('webgl2', { antialias: true, alpha: true });
      if (gl?.isContextLost()) {
        showMessage('正在恢复 3D 画面…', true);
        return;
      }
      image.src = new URL('./golden-spin/desk.webp', import.meta.url);
      if (gl) {
        const [module] = await Promise.all([import('./golden-spin/scene.js'), image.decode()]);
        if (!ctx.isCurrentActivation(activation) || gl.isContextLost()) return;
        scene = module.createScene(canvas, gl, image);
      } else {
        const poses = new Image();
        const festivePoses = new Image();
        poses.src = new URL('./golden-spin/poses.webp', import.meta.url);
        festivePoses.src = new URL('./golden-spin/poses-winter.webp', import.meta.url);
        await Promise.all([poses.decode(), festivePoses.decode(), image.decode()]);
        if (!ctx.isCurrentActivation(activation)) return;
        scene = createSpriteScene(canvas, poses, festivePoses);
      }
      resize();
      showMessage('');
      resume();
    } catch (error) {
      if (!ctx.isCurrentActivation(activation)) return;
      dispose();
      console.error('桌面场景加载失败', error);
      showMessage('桌面加载失败，请重试。', true);
    }
  }

  const lifecycle = ctx.lifecycle(() => {
    button.addEventListener('click', spin);
    button.addEventListener('pointermove', event => {
      if (event.pointerType === 'mouse') button.style.cursor = pick(event) === null ? 'default' : 'pointer';
    });
    find('.spin-reset').addEventListener('click', () => {
      angle = REST_ANGLE;
      stop();
      status.textContent = '已复位';
    });
    retry.addEventListener('click', load);
    expand.hidden = !document.fullscreenEnabled;
    expand.addEventListener('click', async () => {
      try {
        if (document.fullscreenElement === stage) await document.exitFullscreen();
        else await stage.requestFullscreen();
      } catch {
        expand.hidden = true;
      }
    });
    canvas.addEventListener('webglcontextlost', event => {
      event.preventDefault();
      dispose();
      showMessage('正在恢复 3D 画面…', true);
    });
    canvas.addEventListener('webglcontextrestored', () => {
      if (ctx.active) load();
    });
    ctx.listenGlobal(document, 'fullscreenchange', updateFullscreen);
    ctx.listenGlobal(reduced, 'change', updateMotion);
    ctx.listenGlobal(document, 'visibilitychange', () => document.hidden ? pause() : resume());
    ctx.onDeactivate(() => {
      observer.disconnect();
      pause();
    });
    ctx.onDestroy(dispose);
  });

  return {
    ...lifecycle,
    activate(route) {
      lifecycle.activate(route);
      updateMotion();
      updateFullscreen();
      observer.observe(stage);
      if (!scene) load();
      else resume();
    },
  };
}
