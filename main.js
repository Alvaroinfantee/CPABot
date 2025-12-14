/*
 * Script de interfaz para el contador virtual.
 * Maneja el chat, la subida de archivos y la generación de reportes.
 * Interpreta Markdown básico y renderiza tablas Markdown como HTML.
 * Añade feedback visual (estado + spinner) y un banner de advertencia.
 */

document.addEventListener("DOMContentLoaded", () => {
  // Elementos del DOM
  const messagesEl = document.getElementById("messages");
  const chatForm = document.getElementById("chat-form");
  const chatText = document.getElementById("chat-text");
  const fileInput = document.getElementById("file-input");
  const dropzone = document.getElementById("dropzone");
  const fileList = document.getElementById("file-list");
  const generateBtn = document.getElementById("generate-btn");
  const downloadLinks = document.getElementById("download-links");
  const excelLink = document.getElementById("excel-link");
  const pdfLink = document.getElementById("pdf-link");

  // --- Banner (inyectado sin tocar index.html) ---
  injectSlowWarningBanner();

  // --- Estado de chat (inyectado sin tocar index.html) ---
  const chatStatusEl = injectChatStatus();

  function scrollToBottom() {
    messagesEl.scrollTop = messagesEl.scrollHeight;
  }

  /**
   * Crea y agrega un mensaje al panel de chat.
   * Devuelve referencias para poder actualizar el contenido (útil para placeholders).
   */
  function createMessage(role, content) {
    const msg = document.createElement("div");
    msg.classList.add("message", role === "user" ? "message-user" : "message-assistant");

    const bubble = document.createElement("div");
    bubble.classList.add("message-bubble");

    const label = document.createElement("div");
    label.classList.add("message-label");
    label.textContent = role === "user" ? "Tu" : "Grok";

    const body = document.createElement("div");
    body.classList.add("message-body");

    if (role === "assistant") {
      body.innerHTML = renderMarkdown(content);
    } else {
      // user: texto plano
      body.textContent = content;
    }

    bubble.appendChild(label);
    bubble.appendChild(body);
    msg.appendChild(bubble);
    messagesEl.appendChild(msg);
    scrollToBottom();

    return { msg, body };
  }

  function setChatBusy(isBusy, message = "") {
    const submitBtn = chatForm.querySelector('button[type="submit"]');
    chatText.disabled = isBusy;
    if (submitBtn) submitBtn.disabled = isBusy;

    chatStatusEl.hidden = !isBusy;
    if (isBusy) {
      chatStatusEl.querySelector(".status-text").textContent =
        message || "Procesando… esto puede tardar varios minutos.";
    }
  }

  // Enviar mensaje al backend cuando se envía el formulario
  chatForm.addEventListener("submit", async (e) => {
    e.preventDefault();

    const message = chatText.value.trim();
    if (!message) return;

    createMessage("user", message);
    chatText.value = "";

    // Placeholder + estado + spinner
    setChatBusy(true, "Enviando… esto puede tardar varios minutos.");
    const placeholder = createMessage("assistant", "⏳ Procesando…");

    try {
      const res = await fetch("/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ message }),
      });

      if (!res.ok) {
        throw new Error(`HTTP ${res.status}`);
      }

      const data = await res.json();
      const reply = (data && typeof data.reply === "string") ? data.reply : "";

      // Reemplaza el contenido del placeholder por la respuesta final
      placeholder.body.innerHTML = renderMarkdown(reply || ""); // permite tablas Markdown
    } catch (err) {
      console.error(err);
      placeholder.body.innerHTML = renderMarkdown(
        "❌ Ocurrió un error al enviar tu mensaje. Revisa la consola del navegador y los logs del servidor."
      );
    } finally {
      setChatBusy(false);
    }
  });

  /**
   * Sube archivos al servidor y actualiza la lista de archivos.
   * @param {FileList|File[]} files
   */
  async function uploadFiles(files) {
    const formData = new FormData();
    for (const file of files) {
      formData.append(file.name, file);
    }

    // Feedback visual simple
    dropzone.classList.add("dropzone-busy");

    try {
      const res = await fetch("/upload", { method: "POST", body: formData });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();

      if (data && data.uploaded) {
        for (const meta of data.uploaded) {
          const li = document.createElement("li");
          li.textContent = meta.name;
          fileList.appendChild(li);
        }
      }
    } catch (err) {
      console.error("Error al subir archivos", err);
      createMessage("assistant", "⚠️ Hubo un problema subiendo archivos. Revisa la consola.");
    } finally {
      dropzone.classList.remove("dropzone-busy");
    }
  }

  fileInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files.length > 0) {
      uploadFiles(e.target.files);
    }
    e.target.value = "";
  });

  dropzone.addEventListener("click", () => fileInput.click());

  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dropzone-active");
  });

  dropzone.addEventListener("dragleave", () => {
    dropzone.classList.remove("dropzone-active");
  });

  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dropzone-active");
    if (e.dataTransfer && e.dataTransfer.files) {
      uploadFiles(e.dataTransfer.files);
    }
  });

  // Generar reportes (Excel + PDF)
  generateBtn.addEventListener("click", async () => {
    generateBtn.disabled = true;
    const originalText = generateBtn.textContent;
    generateBtn.textContent = "Generando… (puede tardar)";

    try {
      const res = await fetch("/generate_reports", { method: "POST" });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();

      if (data && data.excel_url && data.pdf_url) {
        excelLink.href = data.excel_url;
        pdfLink.href = data.pdf_url;
        downloadLinks.hidden = false;
        createMessage("assistant", "✅ Reportes generados. Puedes descargarlos en el panel derecho.");
      } else {
        createMessage("assistant", "⚠️ El servidor respondió, pero no devolvió enlaces de descarga.");
      }
    } catch (err) {
      console.error("Error al generar reportes", err);
      createMessage("assistant", "❌ Error al generar reportes. Revisa los logs del servidor.");
    } finally {
      generateBtn.disabled = false;
      generateBtn.textContent = originalText;
    }
  });

  /* ===========================
     MARKDOWN RENDERING (FIX TABLAS)
     =========================== */

  function renderMarkdown(text) {
    // 1) Escape HTML
    let escaped = (text ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");

    // 2) Code fences: separar para que no rendericemos tablas dentro de bloques de código
    const fence = "```";
    let output = "";

    while (true) {
      const start = escaped.indexOf(fence);
      if (start === -1) break;

      const end = escaped.indexOf(fence, start + fence.length);
      if (end === -1) break;

      const before = escaped.slice(0, start);
      const code = escaped.slice(start + fence.length, end);

      // Convertir tablas ANTES de convertir \n a <br>
      output += convertTablesFromMarkdown(before);
      output += `<pre><code>${code.trim()}</code></pre>`;

      escaped = escaped.slice(end + fence.length);
    }

    output += convertTablesFromMarkdown(escaped);
    return output;
  }

  function convertTablesFromMarkdown(text) {
    const lines = (text ?? "").split("\n");
    let html = "";
    let i = 0;

    while (i < lines.length) {
      if (lines[i].trim().startsWith("|")) {
        const tableLines = [];

        while (i < lines.length && lines[i].trim().startsWith("|")) {
          tableLines.push(lines[i].trim());
          i++;
        }

        if (tableLines.length >= 2) {
          const headers = tableLines[0]
            .split("|")
            .slice(1, -1)
            .map((h) => h.trim());

          let bodyStart = 1;
          if (tableLines.length > 1 && /^\|[-\s:|]+\|$/.test(tableLines[1])) {
            bodyStart = 2;
          }

          let table = `<table class="chat-table"><thead><tr>`;
          headers.forEach((h) => (table += `<th>${h}</th>`));
          table += `</tr></thead><tbody>`;

          for (let r = bodyStart; r < tableLines.length; r++) {
            const cells = tableLines[r]
              .split("|")
              .slice(1, -1)
              .map((c) => c.trim());

            table += "<tr>";
            cells.forEach((c) => (table += `<td>${c}</td>`));
            table += "</tr>";
          }

          table += "</tbody></table>";
          html += table;
        } else {
          html += convertInlineMarkdown(tableLines.join("\n"));
        }
      } else {
        html += convertInlineMarkdown(lines[i] + "\n");
        i++;
      }
    }

    return html;
  }

  function convertInlineMarkdown(text) {
    return (text ?? "")
      .replace(/\*\*(.*?)\*\*/g, "<strong>$1</strong>")
      .replace(/\*(.*?)\*/g, "<em>$1</em>")
      .replace(/`([^`]+)`/g, "<code>$1</code>")
      .replace(/\[(.*?)\]\((.*?)\)/g, '<a href="$2" target="_blank">$1</a>')
      .replace(/\n/g, "<br>");
  }

  /* ===========================
     UI HELPERS
     =========================== */

  function injectSlowWarningBanner() {
    const topBar = document.querySelector(".top-bar");
    if (!topBar) return;

    const banner = document.createElement("div");
    banner.className = "warning-banner";
    banner.innerHTML =
      `<strong>⏱️ Aviso:</strong> La respuesta puede tardar varios minutos ` +
      `dependiendo de tu consulta y del tamaño de tus archivos.`;

    // Insertar después del header/top-bar
    topBar.insertAdjacentElement("afterend", banner);
  }

  function injectChatStatus() {
    const status = document.createElement("div");
    status.className = "chat-status";
    status.hidden = true;
    status.innerHTML = `
      <span class="spinner" aria-hidden="true"></span>
      <span class="status-text">Procesando…</span>
    `;
    chatForm.insertAdjacentElement("beforebegin", status);
    return status;
  }
});
