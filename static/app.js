const form = document.querySelector("#uploadForm");
const input = document.querySelector("#pptxInput");
const health = document.querySelector("#health");
const slidesEl = document.querySelector("#slides");
const timelineEl = document.querySelector("#timeline");
const emptyEl = document.querySelector("#empty");
const warningsEl = document.querySelector("#warnings");
const renderButton = document.querySelector("#renderButton");
const downloadLink = document.querySelector("#downloadLink");
const analysisProgress = document.querySelector("#analysisProgress");
const renderProgress = document.querySelector("#renderProgress");
const downloadProgress = document.querySelector("#downloadProgress");
const jobTitle = document.querySelector("#jobTitle");
const jobMeta = document.querySelector("#jobMeta");
const tabs = document.querySelectorAll(".tabs button");
const voicePreset = document.querySelector("#voicePreset");
const voiceRate = document.querySelector("#voiceRate");
const rateValue = document.querySelector("#rateValue");
const subtitleFont = document.querySelector("#subtitleFont");
const subtitleSize = document.querySelector("#subtitleSize");
const subtitleSizeValue = document.querySelector("#subtitleSizeValue");
const subtitleTextColor = document.querySelector("#subtitleTextColor");
const subtitleBg = document.querySelector("#subtitleBg");
const subtitleOpacity = document.querySelector("#subtitleOpacity");
const subtitleOpacityValue = document.querySelector("#subtitleOpacityValue");
const subtitlePreview = document.querySelector("#subtitlePreview");

let currentJob = null;

function setProgress(element, label, percent) {
  const value = Math.max(0, Math.min(100, Math.round(percent)));
  element.hidden = false;
  element.querySelector("span").textContent = `${label} ${value}%`;
  element.querySelector("i").style.width = `${value}%`;
}

function finishProgress(element, label) {
  setProgress(element, label, 100);
  setTimeout(() => {
    element.hidden = true;
    element.querySelector("i").style.width = "0%";
  }, 1200);
}

function startFakeProgress(element, label, maxPercent = 95, intervalMs = 900) {
  let percent = 3;
  setProgress(element, label, percent);
  return setInterval(() => {
    const step = percent < 35 ? 6 : percent < 70 ? 3 : 1;
    percent = Math.min(maxPercent, percent + step);
    setProgress(element, label, percent);
  }, intervalMs);
}

function escapeHtml(value) {
  return String(value || "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function rateLabel(value) {
  const rate = Number(value);
  if (rate === 0) return "标准";
  return rate > 0 ? `加快 ${rate}%` : `放慢 ${Math.abs(rate)}%`;
}

function selectedVoiceOptions() {
  return {
    voice: voicePreset.value,
    rate: Number(voiceRate.value),
  };
}

function selectedSubtitleOptions() {
  return {
    background: subtitleBg.value,
    opacity: Number(subtitleOpacity.value),
    text_color: subtitleTextColor.value,
    font_size: Number(subtitleSize.value),
    font_family: subtitleFont.value,
  };
}

function previewFontFamily(value) {
  const fonts = {
    yahei: '"Microsoft YaHei", sans-serif',
    simhei: 'SimHei, "Microsoft YaHei", sans-serif',
    simsun: 'SimSun, serif',
    kaiti: 'KaiTi, serif',
    arial: 'Arial, sans-serif',
  };
  return fonts[value] || fonts.yahei;
}

function hexToRgba(hex, opacity) {
  const value = hex.replace("#", "");
  const red = parseInt(value.slice(0, 2), 16);
  const green = parseInt(value.slice(2, 4), 16);
  const blue = parseInt(value.slice(4, 6), 16);
  return `rgba(${red}, ${green}, ${blue}, ${opacity / 100})`;
}

function updateSubtitlePreview() {
  const style = selectedSubtitleOptions();
  subtitleOpacityValue.textContent = `${style.opacity}%`;
  subtitleSizeValue.textContent = String(style.font_size);
  subtitlePreview.style.setProperty("--subtitle-color", style.text_color);
  subtitlePreview.style.setProperty("--subtitle-size", `${style.font_size}px`);
  subtitlePreview.style.setProperty("--subtitle-font", previewFontFamily(style.font_family));
  subtitlePreview.querySelector("span").style.background = hexToRgba(style.background, style.opacity);
}

function setBusy(isBusy, label = "处理中") {
  renderButton.disabled = isBusy || !currentJob;
  form.querySelector("button").disabled = isBusy;
  renderButton.textContent = isBusy ? label : "生成语音与视频";
}

function slideHeading(slide) {
  const page = `第 ${slide.index} 页`;
  const compactPage = `第${slide.index}页`;
  const title = String(slide.title || "").trim();
  if (!title || title === page || title === compactPage || title === String(slide.index)) {
    return page;
  }
  return `${page} · ${title}`;
}

async function loadHealth() {
  const response = await fetch("/api/health");
  const data = await response.json();
  const deps = data.dependencies || {};
  const rows = [
    ["ffmpeg", "FFmpeg 视频合成", Boolean(deps.ffmpeg)],
    ["render", "真实 PPT 页面渲染", Boolean(deps.exact_slide_rendering || deps.powerpoint_export || deps.libreoffice)],
    ["voice", "自然语音", Boolean(deps.azure_tts || deps.edge_tts)],
    ["subtitle", "字幕烧录", Boolean(deps.ffmpeg)],
  ];
  health.innerHTML = rows
    .map(([, label, enabled]) => `
      <div class="health-card">
        <strong>${label}</strong>
        <span class="pill ${enabled ? "" : "off"}">${enabled ? "可用" : "待配置"}</span>
      </div>
    `)
    .join("");
}

function renderJob(job) {
  currentJob = job;
  emptyEl.hidden = true;
  renderButton.disabled = false;
  jobTitle.textContent = job.source || `任务 ${job.id}`;
  jobMeta.textContent = `${job.slides.length} 页 · ${job.status} · ${Math.round(
    job.slides.reduce((sum, slide) => sum + slide.duration, 0)
  )} 秒`;

  warningsEl.hidden = !job.warnings?.length;
  warningsEl.innerHTML = (job.warnings || []).map((item) => `<div>${escapeHtml(item)}</div>`).join("");

  slidesEl.innerHTML = job.slides
    .map((slide) => `
      <article class="slide-card">
        <img src="${slide.preview}" alt="第 ${slide.index} 页预览" />
        <div>
          <h2>${escapeHtml(slideHeading(slide))}</h2>
          <p>${escapeHtml(slide.notes || "未检测到备注区演讲稿")}</p>
          ${slide.audio ? `<audio src="${slide.audio}" controls preload="metadata"></audio>` : ""}
        </div>
      </article>
    `)
    .join("");

  timelineEl.innerHTML = job.slides
    .flatMap((slide) =>
      (slide.cues || []).map((cue) => `
        <div class="timeline-row">
          <strong>第 ${slide.index} 页</strong>
          <span>${cue.start.toFixed(2)}s - ${cue.end.toFixed(2)}s</span>
          <div>${escapeHtml(cue.text)}</div>
        </div>
      `)
    )
    .join("");

  if (job.video) {
    downloadLink.hidden = false;
    downloadLink.href = job.video;
    downloadLink.download = "presentation-video.mp4";
  } else {
    downloadLink.hidden = true;
  }
}

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!input.files.length) return;

  setBusy(true, "分析中");
  const analysisTicker = startFakeProgress(analysisProgress, "分析进度", 92, 450);
  const formData = new FormData();
  formData.append("pptx", input.files[0]);
  try {
    const response = await fetch("/api/upload", { method: "POST", body: formData });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "上传失败");
    finishProgress(analysisProgress, "分析进度");
    renderJob(data);
  } catch (error) {
    analysisProgress.hidden = true;
    alert(error.message);
  } finally {
    clearInterval(analysisTicker);
    setBusy(false);
  }
});

renderButton.addEventListener("click", async () => {
  if (!currentJob) return;
  setBusy(true, "生成中");
  const renderTicker = startFakeProgress(renderProgress, "生成进度", 96, 1300);
  try {
    const response = await fetch(`/api/jobs/${currentJob.id}/render`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        voice_options: selectedVoiceOptions(),
        subtitle_options: selectedSubtitleOptions(),
      }),
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "生成失败");
    finishProgress(renderProgress, "生成进度");
    renderJob(data);
  } catch (error) {
    renderProgress.hidden = true;
    alert(error.message);
  } finally {
    clearInterval(renderTicker);
    setBusy(false);
  }
});

downloadLink.addEventListener("click", async (event) => {
  event.preventDefault();
  if (!downloadLink.href) return;
  setProgress(downloadProgress, "下载进度", 0);
  try {
    const response = await fetch(downloadLink.href);
    if (!response.ok) throw new Error("下载失败");
    const total = Number(response.headers.get("content-length") || 0);
    const reader = response.body?.getReader();
    if (!reader) throw new Error("当前浏览器不支持进度下载");
    const chunks = [];
    let received = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      chunks.push(value);
      received += value.length;
      setProgress(downloadProgress, "下载进度", total ? (received / total) * 100 : Math.min(95, received / 1024 / 1024 * 20));
    }
    const blob = new Blob(chunks, { type: "video/mp4" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = downloadLink.download || "presentation-video.mp4";
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    URL.revokeObjectURL(url);
    finishProgress(downloadProgress, "下载进度");
  } catch (error) {
    downloadProgress.hidden = true;
    alert(error.message);
  }
});

voiceRate.addEventListener("input", () => {
  rateValue.textContent = rateLabel(voiceRate.value);
});

subtitleOpacity.addEventListener("input", () => {
  updateSubtitlePreview();
});

[subtitleBg, subtitleTextColor, subtitleSize, subtitleFont].forEach((control) => {
  control.addEventListener("input", updateSubtitlePreview);
});

tabs.forEach((tab) => {
  tab.addEventListener("click", () => {
    tabs.forEach((item) => item.classList.remove("active"));
    tab.classList.add("active");
    const view = tab.dataset.view;
    slidesEl.hidden = view !== "slides";
    timelineEl.hidden = view !== "timeline";
  });
});

rateValue.textContent = rateLabel(voiceRate.value);
updateSubtitlePreview();
loadHealth();
