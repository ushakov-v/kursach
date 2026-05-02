(() => {
  const state = new WeakMap();

  const STOPS = [
    { t: 0, color: [30, 64, 175] },
    { t: 0.28, color: [8, 145, 178] },
    { t: 0.55, color: [34, 197, 94] },
    { t: 0.78, color: [250, 204, 21] },
    { t: 1, color: [220, 38, 38] },
  ];

  function getConfig(canvas) {
    try {
      return JSON.parse(canvas.dataset.config || "{}");
    } catch {
      return {};
    }
  }

  function clamp(value, min = 0, max = 1) {
    return Math.min(Math.max(value, min), max);
  }

  function lerp(a, b, t) {
    return a + (b - a) * t;
  }

  function colorFor(value, min, max) {
    if (!Number.isFinite(value)) return "#f1f5f9";
    const span = max - min || 1;
    const ratio = clamp((value - min) / span);
    let left = STOPS[0];
    let right = STOPS[STOPS.length - 1];
    for (let i = 1; i < STOPS.length; i += 1) {
      if (ratio <= STOPS[i].t) {
        left = STOPS[i - 1];
        right = STOPS[i];
        break;
      }
    }
    const local = (ratio - left.t) / (right.t - left.t || 1);
    const rgb = left.color.map((channel, index) => Math.round(lerp(channel, right.color[index], local)));
    return `rgb(${rgb[0]}, ${rgb[1]}, ${rgb[2]})`;
  }

  function textColorFor(value, min, max) {
    const ratio = clamp((value - min) / (max - min || 1));
    return ratio > 0.48 && ratio < 0.82 ? "#111827" : "#ffffff";
  }

  function formatValue(value, config) {
    if (!Number.isFinite(value)) return "—";
    if (config.valueTitle === "M") return String(Math.round(value));
    return value >= 0.995 || value <= 0.005 ? value.toFixed(0) : value.toFixed(2);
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

  function drawTooltip(ctx, tooltip, config, width) {
    if (!tooltip) return;
    const padding = 8;
    const title = `${config.valueTitle || "P"}=${formatValue(tooltip.value, config)}`;
    const subtitle = `${config.xTitle || "x"}=${tooltip.xLabel}, ${config.yTitle || "y"}=${tooltip.yLabel}`;
    ctx.save();
    ctx.font = "12px system-ui, sans-serif";
    const boxWidth = Math.max(ctx.measureText(title).width, ctx.measureText(subtitle).width) + padding * 2;
    const boxHeight = 48;
    const x = Math.min(Math.max(tooltip.x + 12, 8), width - boxWidth - 8);
    const y = Math.max(tooltip.y - boxHeight - 10, 8);
    ctx.fillStyle = "rgba(15, 23, 42, 0.92)";
    roundRect(ctx, x, y, boxWidth, boxHeight, 8);
    ctx.fill();
    ctx.fillStyle = "#ffffff";
    ctx.fillText(title, x + padding, y + 19);
    ctx.fillStyle = "#cbd5e1";
    ctx.fillText(subtitle, x + padding, y + 36);
    ctx.restore();
  }

  function drawLegend(ctx, bounds, config) {
    const min = Number.isFinite(config.minValue) ? config.minValue : 0;
    const max = Number.isFinite(config.maxValue) ? config.maxValue : 1;
    const x = bounds.left + bounds.width + 20;
    const y = bounds.top;
    const width = 13;
    const height = bounds.height;
    const steps = Math.max(60, Math.floor(height));
    for (let i = 0; i < steps; i += 1) {
      const ratio = i / Math.max(1, steps - 1);
      const value = max - (max - min) * ratio;
      ctx.fillStyle = colorFor(value, min, max);
      ctx.fillRect(x, y + ratio * height, width, Math.ceil(height / steps) + 1);
    }
    ctx.strokeStyle = "#94a3b8";
    ctx.strokeRect(x, y, width, height);
    ctx.fillStyle = "#475569";
    ctx.font = "11px system-ui, sans-serif";
    ctx.fillText(max.toFixed(2), x + 19, y + 4);
    ctx.fillText(min.toFixed(2), x + 19, y + height);
  }

  function render(canvas, hoverCell = null) {
    const config = getConfig(canvas);
    const rect = canvas.getBoundingClientRect();
    const width = Math.max(Math.floor(rect.width), 320);
    const height = Math.max(Math.floor(rect.height), 280);
    const ratio = window.devicePixelRatio || 1;
    canvas.width = Math.floor(width * ratio);
    canvas.height = Math.floor(height * ratio);

    const ctx = canvas.getContext("2d");
    ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
    ctx.clearRect(0, 0, width, height);
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, width, height);

    const xLabels = config.xLabels || [];
    const yLabels = config.yLabels || [];
    const values = config.values || [];
    if (!xLabels.length || !yLabels.length || !values.length) {
      ctx.fillStyle = "#64748b";
      ctx.font = "14px system-ui, sans-serif";
      ctx.fillText("Нет данных для тепловой карты", 24, 36);
      return;
    }

    const bounds = {
      left: 88,
      top: 46,
      width: width - 166,
      height: height - 98,
    };
    const min = Number.isFinite(config.minValue) ? config.minValue : 0;
    const max = Number.isFinite(config.maxValue) ? config.maxValue : 1;
    const cellWidth = bounds.width / xLabels.length;
    const cellHeight = bounds.height / yLabels.length;
    const cells = [];

    ctx.fillStyle = "#0f172a";
    ctx.font = "700 14px system-ui, sans-serif";
    if (config.title) ctx.fillText(config.title, 18, 24);

    ctx.strokeStyle = "#cbd5e1";
    ctx.strokeRect(bounds.left, bounds.top, bounds.width, bounds.height);

    values.forEach((row, rowIndex) => {
      row.forEach((value, columnIndex) => {
        const x = bounds.left + columnIndex * cellWidth;
        const y = bounds.top + rowIndex * cellHeight;
        const numeric = Number(value);
        const hasValue = Number.isFinite(numeric);
        ctx.fillStyle = hasValue ? colorFor(numeric, min, max) : "#f8fafc";
        ctx.fillRect(x, y, cellWidth, cellHeight);
        ctx.strokeStyle = "rgba(255, 255, 255, 0.45)";
        ctx.strokeRect(x, y, cellWidth, cellHeight);

        if (!hasValue) {
          ctx.strokeStyle = "rgba(148, 163, 184, 0.55)";
          ctx.beginPath();
          ctx.moveTo(x + 2, y + cellHeight - 2);
          ctx.lineTo(x + cellWidth - 2, y + 2);
          ctx.stroke();
        } else if (cellWidth >= 25 && cellHeight >= 18) {
          ctx.fillStyle = textColorFor(numeric, min, max);
          ctx.font = cellWidth < 34 ? "10px system-ui, sans-serif" : "11px system-ui, sans-serif";
          ctx.textAlign = "center";
          ctx.textBaseline = "middle";
          ctx.fillText(formatValue(numeric, config), x + cellWidth / 2, y + cellHeight / 2);
        }

        cells.push({
          x,
          y,
          width: cellWidth,
          height: cellHeight,
          value: hasValue ? numeric : null,
          xLabel: xLabels[columnIndex],
          yLabel: yLabels[rowIndex],
        });
      });
    });

    (config.highlightRows || []).forEach((rowIndex) => {
      if (rowIndex < 0 || rowIndex >= yLabels.length) return;
      const y = bounds.top + rowIndex * cellHeight;
      ctx.strokeStyle = "#111827";
      ctx.lineWidth = 2;
      ctx.strokeRect(bounds.left + 1, y + 1, bounds.width - 2, cellHeight - 2);
      ctx.lineWidth = 1;
    });

    ctx.textAlign = "center";
    ctx.textBaseline = "alphabetic";
    ctx.fillStyle = "#475569";
    ctx.font = "12px system-ui, sans-serif";
    const xStep = Math.max(1, Math.ceil(xLabels.length / Math.floor(bounds.width / 28)));
    xLabels.forEach((label, index) => {
      if (index % xStep !== 0 && index !== xLabels.length - 1) return;
      const x = bounds.left + index * cellWidth + cellWidth / 2;
      ctx.fillText(label, x, bounds.top + bounds.height + 20);
    });

    ctx.textAlign = "right";
    yLabels.forEach((label, index) => {
      const y = bounds.top + index * cellHeight + cellHeight / 2 + 4;
      ctx.fillText(label, bounds.left - 8, y);
    });

    ctx.textAlign = "center";
    if (config.xTitle) ctx.fillText(config.xTitle, bounds.left + bounds.width / 2, height - 16);
    if (config.yTitle) {
      ctx.save();
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(config.yTitle, 20, bounds.top + bounds.height / 2);
      ctx.restore();
    }

    drawLegend(ctx, bounds, config);
    if (hoverCell && hoverCell.value !== null) drawTooltip(ctx, hoverCell, config, width);
    state.set(canvas, { cells });
  }

  function cellAt(canvas, event) {
    const current = state.get(canvas);
    if (!current) return null;
    const rect = canvas.getBoundingClientRect();
    const x = event.clientX - rect.left;
    const y = event.clientY - rect.top;
    return current.cells.find((cell) => (
      x >= cell.x && x <= cell.x + cell.width && y >= cell.y && y <= cell.y + cell.height
    )) || null;
  }

  function boot() {
    document.querySelectorAll(".js-heatmap-chart").forEach((canvas) => {
      render(canvas);
      canvas.addEventListener("mousemove", (event) => render(canvas, cellAt(canvas, event)));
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
