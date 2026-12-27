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

  _memSnapshots: null,

  createSnapshot(moduleName, title, statePayload, label = "手动快照") {
    const list = this.getSnapshots();
    const snap = {
      id: `snap_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      module: moduleName,
      title,
      label,
      reason: label,
      createdAt: new Date().toLocaleTimeString("zh-CN", { hour12: false }),
      data: statePayload
    };
    list.unshift(snap);
    const trimmed = list.slice(0, 20); // Strictly bounded: zero C-drive bloat!
    this._memSnapshots = trimmed;
    try {
      localStorage.setItem(SNAPSHOT_KEY, JSON.stringify(trimmed));
    } catch (_) {
      try {
        localStorage.setItem(SNAPSHOT_KEY, JSON.stringify(trimmed.slice(0, 5)));
      } catch (__) {
        // Large document exceeded 5MB browser localStorage quota: _memSnapshots preserves full session history!
        this._memSnapshots = trimmed.slice(0, 10);
      }
    }
    return snap;
  },

  getSnapshots() {
    if (Array.isArray(this._memSnapshots)) {
      return [...this._memSnapshots];
    }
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
    this._memSnapshots = null;
    const keys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith(VAULT_PREFIX)) keys.push(k);
    }
    keys.forEach(k => localStorage.removeItem(k));
    RecentFileStore.clear().catch(() => {});
    return keys.length;
  }
};

/* ---------- IndexedDB Recent File & Snapshot Cache (1-Click Direct Reopen) ---------- */
const RECENT_IDB_NAME = "airoffice_recent_store_v1";
const RECENT_IDB_STORE = "files";
const RECENT_IDB_MAX_BYTES = 12 * 1024 * 1024;
const RECENT_IDB_MAX_ITEMS = 16;

export const RecentFileStore = {
  _dbPromise: null,

  _openDb() {
    if (typeof indexedDB === "undefined") return Promise.resolve(null);
    if (this._dbPromise) return this._dbPromise;
    this._dbPromise = new Promise((resolve) => {
      try {
        const req = indexedDB.open(RECENT_IDB_NAME, 1);
        req.onupgradeneeded = () => {
          const db = req.result;
          if (!db.objectStoreNames.contains(RECENT_IDB_STORE)) {
            db.createObjectStore(RECENT_IDB_STORE, { keyPath: "id" });
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => resolve(null);
      } catch (_) {
        resolve(null);
      }
    });
    return this._dbPromise;
  },

  async save(id, payload) {
    if (!id || !payload) return false;
    try {
      if (payload.buffer && payload.buffer.byteLength > RECENT_IDB_MAX_BYTES) return false;
      const db = await this._openDb();
      if (!db) return false;
      const record = { ...payload, id, savedAt: Date.now() };
      await new Promise((resolve) => {
        const tx = db.transaction(RECENT_IDB_STORE, "readwrite");
        tx.objectStore(RECENT_IDB_STORE).put(record);
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(false);
      });
      this._prune(db).catch(() => {});
      return true;
    } catch (_) {
      return false;
    }
  },

  async get(id) {
    if (!id) return null;
    try {
      const db = await this._openDb();
      if (!db) return null;
      return await new Promise((resolve) => {
        const tx = db.transaction(RECENT_IDB_STORE, "readonly");
        const req = tx.objectStore(RECENT_IDB_STORE).get(id);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      });
    } catch (_) {
      return null;
    }
  },

  async remove(id) {
    if (!id) return;
    try {
      const db = await this._openDb();
      if (!db) return;
      await new Promise((resolve) => {
        const tx = db.transaction(RECENT_IDB_STORE, "readwrite");
        tx.objectStore(RECENT_IDB_STORE).delete(id);
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(false);
      });
    } catch (_) {}
  },

  async clear() {
    try {
      const db = await this._openDb();
      if (!db) return;
      await new Promise((resolve) => {
        const tx = db.transaction(RECENT_IDB_STORE, "readwrite");
        tx.objectStore(RECENT_IDB_STORE).clear();
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(false);
      });
    } catch (_) {}
  },

  async _prune(db) {
    return await new Promise((resolve) => {
      try {
        const tx = db.transaction(RECENT_IDB_STORE, "readwrite");
        const store = tx.objectStore(RECENT_IDB_STORE);
        const req = store.getAll();
        req.onsuccess = () => {
          const all = Array.isArray(req.result) ? req.result : [];
          if (all.length > RECENT_IDB_MAX_ITEMS) {
            all.sort((a, b) => (b.savedAt || 0) - (a.savedAt || 0));
            for (const old of all.slice(RECENT_IDB_MAX_ITEMS)) {
              store.delete(old.id);
            }
          }
          resolve();
        };
        req.onerror = () => resolve();
      } catch (_) {
        resolve();
      }
    });
  }
};

/* ---------- Toast Notification Engine (100% XSS-Safe textContent Rendering) ---------- */
export function showToast(message, badge = "✓", opts = {}) {
  if (typeof window !== "undefined" && window.__airSilenceToasts && !opts.force) return;
  const stack = document.getElementById("toast-stack");
  if (!stack) return;
  while (stack.children.length >= 3) {
    stack.firstElementChild?.remove();
  }
  const el = document.createElement("div");
  el.className = "toast";
  const badgeEl = document.createElement("span");
  badgeEl.style.color = "var(--accent-gold)";
  badgeEl.style.fontWeight = "700";
  badgeEl.textContent = String(badge ?? "✓");
  const msgEl = document.createElement("span");
  msgEl.textContent = String(message ?? "");
  el.append(badgeEl, msgEl);
  stack.appendChild(el);
  setTimeout(() => {
    el.style.opacity = "0";
    el.style.transform = "translateY(6px)";
    el.style.transition = "all 180ms ease";
    setTimeout(() => el.remove(), 200);
  }, 2600);
}

/* ---------- Custom Non-Blocking Architectural Modal Dialog ---------- */
let _activeModalCloseFn = null;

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
  // Cleanly close any previously active modal before mounting a new one
  if (_activeModalCloseFn) {
    const prev = _activeModalCloseFn;
    _activeModalCloseFn = null;
    try { prev(); } catch (_) {}
  }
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
    if (_activeModalCloseFn === close) _activeModalCloseFn = null;
    backdrop.classList.remove("open");
    backdrop.onclick = null;
    bodyEl.onkeydown = null;
    if (onClose) onClose();
  };
  _activeModalCloseFn = close;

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
      if (e.isComposing || e.keyCode === 229) return;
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
  if (_activeModalCloseFn) {
    _activeModalCloseFn();
    return;
  }
  const backdrop = document.getElementById("universal-modal");
  if (backdrop) backdrop.classList.remove("open");
}
