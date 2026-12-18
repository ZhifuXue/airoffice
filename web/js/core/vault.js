/* ==========================================================================
   Atelier Office — Millisecond Local Vault, Time Machine & Luxury Dialogs
   Zero main-thread freeze · Zero C-drive cache bloat · Zero browser alert()
   ========================================================================== */

const VAULT_PREFIX = "atelier_office_v1_";
const SNAPSHOT_KEY = `${VAULT_PREFIX}snapshots`;

export const Vault = {
  saveTimer: null,

  scheduleSave(moduleName, titleOrGetter, statePayloadOrGetter, onSaved) {
    if (this.saveTimer) clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => {
      try {
        const title = typeof titleOrGetter === "function" ? titleOrGetter() : titleOrGetter;
        const statePayload = typeof statePayloadOrGetter === "function" ? statePayloadOrGetter() : statePayloadOrGetter;
        const record = {
          module: moduleName,
          title,
          updatedAt: new Date().toISOString(),
          data: statePayload
        };
        const serialized = JSON.stringify(record);
        // Avoid tripping 5MB WebKit/Chrome localStorage quota on huge JSON/config files
        if (serialized.length > 1_200_000) {
          if (onSaved) onSaved(record, { skippedLarge: true });
          return;
        }
        localStorage.setItem(`${VAULT_PREFIX}doc_${moduleName}`, serialized);
        if (onSaved) onSaved(record, { skippedLarge: false });
      } catch (e) {
        console.warn("Vault autosave skipped:", e);
        if (onSaved) onSaved(null, { skippedLarge: true, error: e });
      }
    }, 320);
  },

  loadModuleState(moduleName) {
    try {
      const raw = localStorage.getItem(`${VAULT_PREFIX}doc_${moduleName}`);
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  },

  createSnapshot(moduleName, title, statePayload, label = "手动快照") {
    const list = this.getSnapshots();
    const snap = {
      id: `snap_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      module: moduleName,
      title,
      label,
      createdAt: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
      data: statePayload
    };
    list.unshift(snap);
    const trimmed = list.slice(0, 20); // Strictly bounded: zero C-drive bloat!
    try {
      localStorage.setItem(SNAPSHOT_KEY, JSON.stringify(trimmed));
    } catch (_) {
      try {
        localStorage.setItem(SNAPSHOT_KEY, JSON.stringify(trimmed.slice(0, 5)));
      } catch (__) { /* large document: keep in-memory session only */ }
    }
    return snap;
  },

  getSnapshots() {
    try {
      const raw = localStorage.getItem(SNAPSHOT_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch (_) {
      return [];
    }
  },

  getStorageFootprintBytes() {
    let total = 0;
    try {
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (k && k.startsWith(VAULT_PREFIX)) {
          const v = localStorage.getItem(k) || "";
          total += (k.length + v.length) * 2;
        }
      }
    } catch (_) { /* ignore */ }
    return total;
  },

  clearVaultCache() {
    const keys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith(VAULT_PREFIX)) keys.push(k);
    }
    keys.forEach(k => localStorage.removeItem(k));
    return keys.length;
  }
};

/* ---------- Toast Notification Engine ---------- */
export function showToast(message, badge = "✓") {
  const stack = document.getElementById("toast-stack");
  if (!stack) return;
  while (stack.children.length >= 3) {
    stack.firstElementChild?.remove();
  }
  const el = document.createElement("div");
  el.className = "toast";
  el.innerHTML = `<span style="color:var(--accent-gold);font-weight:700;">${badge}</span><span>${message}</span>`;
  stack.appendChild(el);
  setTimeout(() => {
    el.style.opacity = "0";
    el.style.transform = "translateY(6px)";
    el.style.transition = "all 180ms ease";
    setTimeout(() => el.remove(), 200);
  }, 2600);
}

/* ---------- Custom Non-Blocking Architectural Modal Dialog ---------- */
export function openModal({
  title,
  bodyHtml,
  confirmText = "确认",
  cancelText = "取消",
  hideFooter = false,
  dismissOnBackdrop = true,
  modalClass = "",
  onConfirm,
  onMount,
  onClose
}) {
  const backdrop = document.getElementById("universal-modal");
  const card = backdrop?.querySelector(".modal-panel");
  const titleEl = document.getElementById("universal-modal-title");
  const bodyEl = document.getElementById("universal-modal-body");
  const footerEl = document.getElementById("universal-modal-footer");
  const confirmBtn = document.getElementById("universal-modal-confirm");
  const cancelBtn = document.getElementById("universal-modal-cancel");

  if (!backdrop) return;
  if (card) {
    card.className = modalClass ? `modal-panel ${modalClass}` : "modal-panel";
  }
  titleEl.textContent = title;
  bodyEl.innerHTML = bodyHtml;
  footerEl.style.display = hideFooter ? "none" : "flex";
  confirmBtn.textContent = confirmText;
  cancelBtn.textContent = cancelText;

  let closed = false;
  const close = () => {
    if (closed) return;
    closed = true;
    backdrop.classList.remove("open");
    backdrop.onclick = null;
    if (onClose) onClose();
  };

  const triggerConfirm = () => {
    const shouldClose = onConfirm ? onConfirm(bodyEl, close) : true;
    if (shouldClose !== false) close();
  };

  confirmBtn.onclick = triggerConfirm;
  cancelBtn.onclick = close;
  document.getElementById("universal-modal-close").onclick = close;
  backdrop.onclick = (e) => {
    if (dismissOnBackdrop && e.target === backdrop) close();
  };

  if (!hideFooter) {
    bodyEl.onkeydown = (e) => {
      if (e.key === "Enter" && !e.shiftKey && e.target?.tagName === "INPUT" && !["checkbox", "radio", "button", "submit"].includes(e.target.type)) {
        e.preventDefault();
        triggerConfirm();
      }
    };
  } else {
    bodyEl.onkeydown = null;
  }

  backdrop.classList.add("open");
  if (onMount) onMount(bodyEl, close);
}

export function closeModal() {
  const backdrop = document.getElementById("universal-modal");
  if (backdrop) backdrop.classList.remove("open");
}
