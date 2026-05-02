(() => {
  const state = new WeakMap();

  function getConfig(canvas) {
    try {
      return JSON.parse(canvas.dataset.config || "{}");
    } catch {
      return {};
    }
  }

  function getAllPoints(config) {
    return (config.datasets || []).flatMap((dataset) => dataset.data || []);
  }

  function niceTicks(min, max, count = 5) {
    if (max <= min) return [min, max];
    const ticks = [];
    for (let i = 0; i <= count; i += 1) {
      ticks.push(min + ((max - min) * i) / count);
    }
    return ticks;
  }

  function pointToPixel(point, bounds, ranges) {
    const xSpan = ranges.xMax - ranges.xMin || 1;
    const ySpan = ranges.yMax - ranges.yMin || 1;
    return {
      x: bounds.left + ((point.x - ranges.xMin) / xSpan) * bounds.width,
      y: bounds.top + (1 - (point.y - ranges.yMin) / ySpan) * bounds.height,
    };
  }

  function drawTooltip(ctx, tooltip, width) {
    if (!tooltip) return;
    const padding = 8;
    ctx.save();
    ctx.font = "12px system-ui, sans-serif";
    const title = `${tooltip.label}: ${tooltip.value.toFixed(4)}`;
    const subtitle = `t=${tooltip.x}`;
    const boxWidth = Math.max(ctx.measureText(title).width, ctx.measureText(subtitle).width) + padding * 2;
    const boxHeight = 48;
    const x = Math.min(Math.max(tooltip.px + 12, 8), width - boxWidth - 8);
    const y = Math.max(tooltip.py - boxHeight - 10, 8);

    ctx.fillStyle = "rgba(15, 23, 42, 0.92)";
    roundRect(ctx, x, y, boxWidth, boxHeight, 8);
    ctx.fill();
    ctx.fillStyle = "#fff";
    ctx.fillText(title, x + padding, y + 19);
    ctx.fillStyle = "#cbd5e1";
    ctx.fillText(subtitle, x + padding, y + 36);
    ctx.restore();
  }

  function roundRect(ctx, x, y, width, height, radius) {
    const r = Math.min(radius, width / 2, height / 2);
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.arcTo(x + width, y, x + width, y + height, r);
    ctx.arcTo(x + width, y + height, x, y + height, r);
    ctx.arcTo(x, y + height, x, y, r);
    ctx.arcTo(x, y, x + width, y, r);
    ctx.closePath();
  }

  function render(canvas, hoverPoint = null) {
    const config = getConfig(canvas);
    const rect = canvas.getBoundingClientRect();
    const width = Math.max(Math.floor(rect.width), 320);
    const height = Math.max(Math.floor(rect.height), 260);
    const ratio = window.devicePixelRatio || 1;
    canvas.width = Math.floor(width * ratio);
    canvas.height = Math.floor(height * ratio);

    const ctx = canvas.getContext("2d");
    ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
    ctx.clearRect(0, 0, width, height);
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, width, height);

    const datasets = config.datasets || [];
    const points = getAllPoints(config);
    if (!points.length) {
      ctx.fillStyle = "#64748b";
      ctx.font = "14px system-ui, sans-serif";
      ctx.fillText("Нет данных для графика", 24, 36);
      return;
    }

    const xValues = points.map((point) => point.x);
    const yValues = points.map((point) => point.y);
    const ranges = {
      xMin: Math.min(...xValues),
      xMax: Math.max(...xValues),
      yMin: Number.isFinite(config.yMin) ? config.yMin : Math.min(...yValues),
      yMax: Number.isFinite(config.yMax) ? config.yMax : Math.max(...yValues),
    };

    const legendHeight = datasets.length > 1 ? 28 : 0;
    const bounds = {
      left: 86,
      top: 42 + legendHeight,
      width: width - 108,
      height: height - 92 - legendHeight,
    };

    ctx.fillStyle = "#0f172a";
    ctx.font = "700 14px system-ui, sans-serif";
    if (config.title) ctx.fillText(config.title, 18, 24);

    if (datasets.length > 1) {
      let cursorX = 18;
      datasets.forEach((dataset) => {
        ctx.fillStyle = dataset.color || "#2563eb";
        ctx.fillRect(cursorX, 42, 20, 3);
        ctx.fillStyle = "#475569";
        ctx.font = "12px system-ui, sans-serif";
        ctx.fillText(dataset.label || "Серия", cursorX + 26, 46);
        cursorX += Math.min(210, ctx.measureText(dataset.label || "Серия").width + 54);
      });
    }

    const yTicks = niceTicks(ranges.yMin, ranges.yMax, 5);
    ctx.strokeStyle = "rgba(148, 163, 184, 0.25)";
    ctx.lineWidth = 1;
    ctx.font = "12px system-ui, sans-serif";
    ctx.fillStyle = "#64748b";
    yTicks.forEach((tick) => {
      const p = pointToPixel({ x: ranges.xMin, y: tick }, bounds, ranges);
      ctx.beginPath();
      ctx.moveTo(bounds.left, p.y);
      ctx.lineTo(bounds.left + bounds.width, p.y);
      ctx.stroke();
      ctx.fillText(tick.toFixed(2), bounds.left - 50, p.y + 4);
    });

    const xTicks = niceTicks(ranges.xMin, ranges.xMax, Math.min(8, Math.max(1, ranges.xMax - ranges.xMin)));
    xTicks.forEach((tick) => {
      const p = pointToPixel({ x: tick, y: ranges.yMin }, bounds, ranges);
      ctx.fillStyle = "#64748b";
      ctx.fillText(Number.isInteger(tick) ? String(tick) : tick.toFixed(1), p.x - 6, bounds.top + bounds.height + 20);
    });

    ctx.strokeStyle = "#cbd5e1";
    ctx.beginPath();
    ctx.moveTo(bounds.left, bounds.top);
    ctx.lineTo(bounds.left, bounds.top + bounds.height);
    ctx.lineTo(bounds.left + bounds.width, bounds.top + bounds.height);
    ctx.stroke();

    ctx.fillStyle = "#475569";
    ctx.font = "12px system-ui, sans-serif";
    if (config.xtitle) ctx.fillText(config.xtitle, bounds.left + bounds.width / 2 - 32, height - 16);
    if (config.ytitle) {
      ctx.save();
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(config.ytitle, 20, bounds.top + bounds.height / 2);
      ctx.restore();
    }

    const hitPoints = [];
    datasets.forEach((dataset) => {
      const color = dataset.color || "#2563eb";
      const data = dataset.data || [];
      ctx.strokeStyle = color;
      ctx.lineWidth = 2.2;
      ctx.beginPath();
      data.forEach((point, index) => {
        const pixel = pointToPixel(point, bounds, ranges);
        if (index === 0) ctx.moveTo(pixel.x, pixel.y);
        else ctx.lineTo(pixel.x, pixel.y);
        hitPoints.push({ ...pixel, point, label: dataset.label || "Серия", color });
      });
      ctx.stroke();

      data.forEach((point) => {
        const pixel = pointToPixel(point, bounds, ranges);
        if (config.showPoints) {
          ctx.fillStyle = color;
          ctx.beginPath();
          ctx.arc(pixel.x, pixel.y, 3, 0, Math.PI * 2);
          ctx.fill();
        }
      });
    });

    if (hoverPoint) {
      ctx.fillStyle = hoverPoint.color;
      ctx.beginPath();
      ctx.arc(hoverPoint.x, hoverPoint.y, 4, 0, Math.PI * 2);
      ctx.fill();
      drawTooltip(
        ctx,
        {
          label: hoverPoint.label,
          value: hoverPoint.point.y,
          x: hoverPoint.point.x,
          px: hoverPoint.x,
          py: hoverPoint.y,
        },
        width,
      );
    }

    state.set(canvas, { hitPoints });
  }

  function nearestPoint(canvas, event) {
    const current = state.get(canvas);
    if (!current) return null;
    const rect = canvas.getBoundingClientRect();
    const x = event.clientX - rect.left;
    const y = event.clientY - rect.top;
    let nearest = null;
    let nearestDistance = Infinity;
    current.hitPoints.forEach((point) => {
      const distance = Math.hypot(point.x - x, point.y - y);
      if (distance < nearestDistance) {
        nearestDistance = distance;
        nearest = point;
      }
    });
    return nearestDistance < 18 ? nearest : null;
  }

  function boot() {
    document.querySelectorAll(".js-line-chart").forEach((canvas) => {
      render(canvas);
      canvas.addEventListener("mousemove", (event) => render(canvas, nearestPoint(canvas, event)));
      canvas.addEventListener("mouseleave", () => render(canvas));
      if ("ResizeObserver" in window) {
        const observer = new ResizeObserver(() => render(canvas));
        observer.observe(canvas.parentElement || canvas);
      } else {
        window.addEventListener("resize", () => render(canvas));
      }
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot, { once: true });
  } else {
    boot();
  }
})();
