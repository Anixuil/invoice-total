// 雪和星光共用旋转时钟。暂停、减速或切页时不需要另起动画循环。
export function createSnow(canvas) {
  const context = canvas.getContext('2d');
  const dot = document.createElement('canvas');
  dot.width = dot.height = 32;
  const brush = dot.getContext('2d');
  const gradient = brush.createRadialGradient(16, 16, 0, 16, 16, 16);
  gradient.addColorStop(0, '#ffffff');
  gradient.addColorStop(.29, '#fff8e7ed');
  gradient.addColorStop(.47, '#fff2ca4d');
  gradient.addColorStop(1, '#fff6d800');
  brush.fillStyle = gradient;
  brush.fillRect(0, 0, 32, 32);

  const glint = new Path2D('M0 -1 Q.1 -.1 .72 0 Q.1 .1 0 1 Q-.1 .1 -.72 0 Q-.1 -.1 0 -1');
  return (time, festive) => {
    const { width, height } = canvas;
    const span = Math.min(width, height);
    context.clearRect(0, 0, width, height);
    const count = Math.min(130, Math.max(32, Math.round(width * height / 7800)));
    for (let i = 0; i < count; i++) {
      const depth = (i * .7236) % 1;
      const size = 4 + 10 * depth;
      const x = width * (i * .618 % 1) + span * .042 * Math.sin(i * 17 + time);
      const y = ((i * .413 + time * (.118 + .17 * depth)) % 1) * (height + 20) - 10;
      context.globalAlpha = festive * (.56 + .32 * Math.sin(i * 4 + time * 2));
      context.drawImage(dot, x, y, size, size);
    }

    // 仅在换色期间让几颗暖星沿外轮廓掠过，视线留在摆件上。
    if (festive >= 1) return;
    const pulse = Math.sin(Math.PI * festive);
    context.fillStyle = '#fff4c3';
    for (let i = 0; i < 22; i++) {
      const a = i * 2.4 + festive * 1.1;
      const radius = span * (.25 + (i * .317 % 1) * .18);
      const size = span * (.006 + .014 * Math.sin(i + time * 3) ** 2) * pulse;
      context.save();
      context.translate(width / 2 + radius * Math.cos(a), height * .53 + radius * .75 * Math.sin(a));
      context.scale(size, size);
      context.globalAlpha = pulse;
      context.drawImage(dot, -2, -2, 4, 4);
      context.fill(glint);
      context.restore();
    }
  };
}
