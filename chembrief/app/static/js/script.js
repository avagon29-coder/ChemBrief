(() => {
  "use strict";

  const dropzone = document.getElementById("dropzone");
  const fileInput = document.getElementById("fileInput");
  const browseBtn = document.getElementById("browseBtn");
  const fileChip = document.getElementById("fileChip");
  const fileChipName = document.getElementById("fileChipName");
  const clearFileBtn = document.getElementById("clearFile");
  const processBtn = document.getElementById("processBtn");
  const processBtnLabel = document.getElementById("processBtnLabel");
  const errorMsg = document.getElementById("errorMsg");

  const readoutIdle = document.getElementById("readoutIdle");
  const readoutLoading = document.getElementById("readoutLoading");
  const readoutResult = document.getElementById("readoutResult");
  const loadingLine = document.getElementById("loadingLine");

  const signalBadge = document.getElementById("signalBadge");
  const resProduto = document.getElementById("resProduto");
  const resCas = document.getElementById("resCas");
  const resData = document.getElementById("resData");
  const pictogramRow = document.getElementById("pictogramRow");
  const statH = document.getElementById("statH");
  const statP = document.getElementById("statP");
  const statPic = document.getElementById("statPic");
  const statEpi = document.getElementById("statEpi");
  const downloadBtn = document.getElementById("downloadBtn");

  let selectedFile = null;
  let currentJob = null;

  const LOADING_MESSAGES = [
    "> a interpretar secções 1–16…",
    "> a extrair frases H e P…",
    "> a identificar pictogramas…",
    "> a montar a ficha resumida…",
  ];

  function showState(state) {
    readoutIdle.classList.toggle("hidden", state !== "idle");
    readoutLoading.classList.toggle("hidden", state !== "loading");
    readoutResult.classList.toggle("hidden", state !== "result");
  }

  function setError(msg) {
    if (!msg) {
      errorMsg.classList.add("hidden");
      errorMsg.textContent = "";
      return;
    }
    errorMsg.textContent = msg;
    errorMsg.classList.remove("hidden");
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }

  function selectFile(file) {
    setError(null);
    if (!file) return;
    if (file.type !== "application/pdf" && !file.name.toLowerCase().endsWith(".pdf")) {
      setError("Por favor, selecione um ficheiro PDF.");
      return;
    }
    if (file.size > 25 * 1024 * 1024) {
      setError("O ficheiro excede o limite de 25 MB.");
      return;
    }
    selectedFile = file;
    fileChipName.textContent = `${file.name} · ${formatBytes(file.size)}`;
    fileChip.classList.remove("hidden");
    processBtn.disabled = false;
    showState("idle");
  }

  function clearFile() {
    selectedFile = null;
    fileInput.value = "";
    fileChip.classList.add("hidden");
    processBtn.disabled = true;
    setError(null);
  }

  // --- dropzone interactions ---
  dropzone.addEventListener("click", () => fileInput.click());
  dropzone.setAttribute("tabindex", "0");
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });

  browseBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) selectFile(fileInput.files[0]);
  });

  ["dragenter", "dragover"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.add("drag-over");
    });
  });

  ["dragleave", "drop"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.remove("drag-over");
    });
  });

  dropzone.addEventListener("drop", (e) => {
    const file = e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) selectFile(file);
  });

  clearFileBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    clearFile();
  });

  // --- processing ---
  let loadingInterval = null;

  function startLoadingAnimation() {
    let i = 0;
    loadingLine.textContent = LOADING_MESSAGES[0];
    loadingInterval = setInterval(() => {
      i = (i + 1) % LOADING_MESSAGES.length;
      loadingLine.textContent = LOADING_MESSAGES[i];
    }, 900);
  }

  function stopLoadingAnimation() {
    if (loadingInterval) clearInterval(loadingInterval);
    loadingInterval = null;
  }

  processBtn.addEventListener("click", async () => {
    if (!selectedFile) return;
    setError(null);
    processBtn.disabled = true;
    processBtnLabel.textContent = "A processar…";
    showState("loading");
    startLoadingAnimation();

    const formData = new FormData();
    formData.append("file", selectedFile);

    try {
      const res = await fetch("/api/process", { method: "POST", body: formData });
      const payload = await res.json();

      if (!res.ok) {
        throw new Error(payload.error || "Ocorreu um erro ao processar o ficheiro.");
      }

      currentJob = { id: payload.job_id, filename: payload.download_filename };
      renderResult(payload.preview);
      showState("result");
    } catch (err) {
      showState("idle");
      setError(err.message || "Ocorreu um erro inesperado.");
    } finally {
      stopLoadingAnimation();
      processBtn.disabled = false;
      processBtnLabel.textContent = "Gerar resumo";
    }
  });

  function renderResult(preview) {
    const palavra = (preview.palavra_sinal || "N/D").toUpperCase();
    signalBadge.textContent = palavra;
    signalBadge.classList.remove("atencao", "nd");
    if (palavra === "ATENÇÃO") signalBadge.classList.add("atencao");
    else if (palavra !== "PERIGO") signalBadge.classList.add("nd");

    resProduto.textContent = preview.nome_produto || "—";
    resProduto.title = preview.nome_produto || "";
    resCas.textContent = preview.cas_principal || "—";
    resData.textContent = preview.data_ficha || "—";

    pictogramRow.innerHTML = "";
    (preview.pictogramas || []).forEach((code) => {
      const chip = document.createElement("span");
      chip.className = "picto-chip";
      chip.textContent = code;
      pictogramRow.appendChild(chip);
    });

    statH.textContent = preview.n_frases_h ?? 0;
    statP.textContent = preview.n_frases_p ?? 0;
    statPic.textContent = preview.n_pictogramas ?? 0;
    statEpi.textContent = preview.n_epis ?? 0;
  }

  downloadBtn.addEventListener("click", () => {
    if (!currentJob) return;
    const url = `/api/download/${currentJob.id}?filename=${encodeURIComponent(currentJob.filename)}`;
    window.location.href = url;
  });
})();
