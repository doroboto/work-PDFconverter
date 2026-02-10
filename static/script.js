document.addEventListener("DOMContentLoaded", function () {
  const dropZone = document.getElementById("drop-zone");
  const fileInput = document.getElementById("file-input");
  const progressSection = document.getElementById("progress-section");
  const progressFill = document.getElementById("progress-fill");
  const statusMessage = document.getElementById("status-message");
  const resultSection = document.getElementById("result-section");
  const errorSection = document.getElementById("error-section");
  const errorMessage = document.getElementById("error-message");
  const btnRetry = document.getElementById("btn-retry");
  const pwCheck = document.getElementById("pw-check");
  const pwInput = document.getElementById("pw-input");
  const btnTogglePw = document.getElementById("btn-toggle-pw");
  const iconEye = document.getElementById("icon-eye");
  const iconEyeOff = document.getElementById("icon-eye-off");
  const pwArchiveSelect = document.getElementById("pw-archive-select");
  const btnSavePw = document.getElementById("btn-save-pw");
  const btnDeletePw = document.getElementById("btn-delete-pw");

  const PW_ARCHIVE_KEY = "pdf_converter_password_archive_v1";
  const MAX_ARCHIVE_ITEMS = 20;

  const ALLOWED_EXTENSIONS = [
    ".doc",
    ".docx",
    ".ppt",
    ".pptx",
    ".hwp",
  ];

  let currentFile = null;
  let pwArchive = loadPasswordArchive();

  renderPasswordArchive();
  setPasswordControlsEnabled(pwCheck.checked);
  if (pwCheck.checked && pwArchive.length > 0 && !pwInput.value) {
    pwArchiveSelect.value = "0";
    pwInput.value = pwArchive[0];
  }

  // Password checkbox toggle
  pwCheck.addEventListener("change", function () {
    setPasswordControlsEnabled(pwCheck.checked);
    if (pwCheck.checked) {
      if (!pwInput.value && pwArchive.length > 0) {
        pwArchiveSelect.value = "0";
        pwInput.value = pwArchive[0];
      }
      pwInput.focus();
    } else {
      pwInput.value = "";
      pwArchiveSelect.value = "";
      pwInput.type = "password";
      iconEye.hidden = false;
      iconEyeOff.hidden = true;
      updateDeleteButtonState();
    }
  });

  // Password show/hide toggle
  btnTogglePw.addEventListener("click", function () {
    if (pwInput.type === "password") {
      pwInput.type = "text";
      iconEye.hidden = true;
      iconEyeOff.hidden = false;
    } else {
      pwInput.type = "password";
      iconEye.hidden = false;
      iconEyeOff.hidden = true;
    }
  });

  pwArchiveSelect.addEventListener("change", function () {
    if (!pwArchiveSelect.value) {
      updateDeleteButtonState();
      return;
    }

    var index = Number(pwArchiveSelect.value);
    if (!Number.isInteger(index) || !pwArchive[index]) {
      updateDeleteButtonState();
      return;
    }

    pwInput.value = pwArchive[index];
    updateDeleteButtonState();
  });

  btnSavePw.addEventListener("click", function () {
    if (!pwCheck.checked) {
      pwCheck.checked = true;
      setPasswordControlsEnabled(true);
    }

    var password = pwInput.value.trim();
    if (!password) {
      alert("Enter a password first.");
      pwInput.focus();
      return;
    }

    rememberPassword(password);
    pwArchiveSelect.value = "0";
    updateDeleteButtonState();
  });

  btnDeletePw.addEventListener("click", function () {
    if (!pwArchiveSelect.value) return;
    if (!confirm("Delete selected saved password?")) return;

    var index = Number(pwArchiveSelect.value);
    if (!Number.isInteger(index) || !pwArchive[index]) return;

    var selectedPassword = pwArchive[index];
    pwArchive.splice(index, 1);
    persistPasswordArchive();
    renderPasswordArchive();

    if (pwInput.value === selectedPassword) {
      pwInput.value = "";
    }
  });

  // Drag and drop events
  dropZone.addEventListener("click", function () {
    fileInput.click();
  });

  fileInput.addEventListener("change", function () {
    if (fileInput.files.length > 0) {
      handleFile(fileInput.files[0]);
    }
  });

  dropZone.addEventListener("dragover", function (e) {
    e.preventDefault();
    e.stopPropagation();
    dropZone.classList.add("drag-over");
  });

  dropZone.addEventListener("dragleave", function (e) {
    e.preventDefault();
    e.stopPropagation();
    dropZone.classList.remove("drag-over");
  });

  dropZone.addEventListener("drop", function (e) {
    e.preventDefault();
    e.stopPropagation();
    dropZone.classList.remove("drag-over");

    if (e.dataTransfer.files.length > 0) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  // New file / Retry buttons
  btnRetry.addEventListener("click", function () {
    if (currentFile) {
      resetUI();
      handleFile(currentFile);
    } else {
      resetUI();
    }
  });

  function handleFile(file) {
    var ext = getExtension(file.name);
    if (!ALLOWED_EXTENSIONS.includes(ext)) {
      showError(
        "Unsupported file format: " +
          ext +
          "\nSupported: DOC, DOCX, PPT, PPTX, HWP"
      );
      return;
    }

    currentFile = file;
    uploadFile(file);
  }

  function uploadFile(file) {
    var formData = new FormData();
    formData.append("file", file);

    // Send password if set
    if (pwCheck.checked && pwInput.value) {
      formData.append("password", pwInput.value);
      rememberPassword(pwInput.value);
    }

    var xhr = new XMLHttpRequest();
    xhr.open("POST", "/convert");
    xhr.responseType = "blob";

    // UI state transition
    dropZone.classList.add("disabled");
    progressSection.hidden = false;
    resultSection.hidden = true;
    errorSection.hidden = true;

    // Upload progress (0~50%)
    xhr.upload.onprogress = function (e) {
      if (e.lengthComputable) {
        var percent = Math.round((e.loaded / e.total) * 50);
        updateProgress(percent, "Uploading file...");
      }
    };

    // Upload complete -> waiting for server conversion (50%~)
    xhr.upload.onloadend = function () {
      updateProgress(60, "Converting to PDF...");
      progressFill.classList.add("pulse");
    };

    // Response received
    xhr.onload = function () {
      progressFill.classList.remove("pulse");

      if (xhr.status === 200) {
        updateProgress(100, "Conversion complete!");

        var blob = xhr.response;
        var url = URL.createObjectURL(blob);
        var pdfName = file.name.replace(/\.[^.]+$/, ".pdf");
        triggerAutoDownload(url, pdfName);
        setTimeout(function () {
          URL.revokeObjectURL(url);
        }, 10000);

        progressSection.hidden = true;
        resultSection.hidden = false;
        dropZone.classList.remove("disabled");
        fileInput.value = "";
        currentFile = null;
      } else {
        // Parse error response
        var reader = new FileReader();
        reader.onload = function () {
          try {
            var result = JSON.parse(reader.result);
            showError(result.error || "An error occurred during conversion.");
          } catch (e) {
            showError("An error occurred during conversion.");
          }
        };
        reader.readAsText(xhr.response);
      }
    };

    xhr.onerror = function () {
      progressFill.classList.remove("pulse");
      showError("Failed to connect to server. Is the server running?");
    };

    xhr.send(formData);
  }

  function updateProgress(percent, message) {
    progressFill.style.width = percent + "%";
    statusMessage.textContent = message;
  }

  function showError(msg) {
    progressSection.hidden = true;
    resultSection.hidden = true;
    errorSection.hidden = false;
    errorMessage.textContent = msg;
    dropZone.classList.remove("disabled");
  }

  function resetUI() {
    currentFile = null;
    fileInput.value = "";
    progressSection.hidden = true;
    resultSection.hidden = true;
    errorSection.hidden = true;
    progressFill.style.width = "0%";
    progressFill.classList.remove("pulse");
    dropZone.classList.remove("disabled");
  }

  function setPasswordControlsEnabled(enabled) {
    pwInput.disabled = !enabled;
    btnTogglePw.disabled = !enabled;
    pwArchiveSelect.disabled = !enabled;
    btnSavePw.disabled = !enabled;
    updateDeleteButtonState();
  }

  function updateDeleteButtonState() {
    btnDeletePw.disabled = pwArchiveSelect.disabled || !pwArchiveSelect.value;
  }

  function rememberPassword(password) {
    var value = String(password || "").trim();
    if (!value) return;

    var existingIndex = pwArchive.indexOf(value);
    if (existingIndex >= 0) {
      pwArchive.splice(existingIndex, 1);
    }

    pwArchive.unshift(value);
    if (pwArchive.length > MAX_ARCHIVE_ITEMS) {
      pwArchive = pwArchive.slice(0, MAX_ARCHIVE_ITEMS);
    }

    persistPasswordArchive();
    renderPasswordArchive(0);
  }

  function renderPasswordArchive(selectedIndex) {
    pwArchiveSelect.innerHTML = "";

    var placeholder = document.createElement("option");
    placeholder.value = "";
    placeholder.textContent = pwArchive.length
      ? "Select saved password"
      : "No saved passwords";
    pwArchiveSelect.appendChild(placeholder);

    pwArchive.forEach(function (password, index) {
      var option = document.createElement("option");
      option.value = String(index);
      option.textContent = password;
      pwArchiveSelect.appendChild(option);
    });

    if (Number.isInteger(selectedIndex) && pwArchive[selectedIndex]) {
      pwArchiveSelect.value = String(selectedIndex);
    } else {
      pwArchiveSelect.value = "";
    }

    updateDeleteButtonState();
  }

  function loadPasswordArchive() {
    try {
      var raw = localStorage.getItem(PW_ARCHIVE_KEY);
      if (!raw) return [];

      var parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return [];

      var unique = [];
      parsed.forEach(function (item) {
        if (typeof item !== "string") return;
        var value = item.trim();
        if (!value || unique.includes(value)) return;
        unique.push(value);
      });

      return unique.slice(0, MAX_ARCHIVE_ITEMS);
    } catch (e) {
      return [];
    }
  }

  function persistPasswordArchive() {
    try {
      localStorage.setItem(PW_ARCHIVE_KEY, JSON.stringify(pwArchive));
    } catch (e) {}
  }

  function triggerAutoDownload(url, filename) {
    var anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = filename;
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
  }

  function getExtension(filename) {
    var idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.substring(idx).toLowerCase() : "";
  }

  // Stop Server button
  document.getElementById("btn-shutdown").addEventListener("click", function () {
    if (!confirm("Stop the server?")) return;
    fetch("/shutdown", { method: "POST" })
      .then(function () {
        document.body.innerHTML =
          '<div style="display:flex;align-items:center;justify-content:center;height:100vh;color:#808080;font-family:sans-serif">Server stopped.</div>';
      })
      .catch(function () {});
  });
});
