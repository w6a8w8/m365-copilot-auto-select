// ==UserScript==
// @name         M365 Copilot Auto Select
// @namespace    https://github.com/w6a8w8
// @version      1.8.8
// @description  Automatically select your preferred model and focus the prompt input in Microsoft 365 Copilot.
// @author       w6a8w8
// @license      MIT
// @homepageURL  https://github.com/w6a8w8/m365-copilot-auto-select
// @supportURL   https://github.com/w6a8w8/m365-copilot-auto-select/issues
// @updateURL    https://raw.githubusercontent.com/w6a8w8/m365-copilot-auto-select/main/m365-copilot-auto-select.user.js
// @downloadURL  https://raw.githubusercontent.com/w6a8w8/m365-copilot-auto-select/main/m365-copilot-auto-select.user.js
// @match        https://copilot.cloud.microsoft/*
// @match        https://m365.cloud.microsoft/chat*
// @noframes
// @inject-into  content
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_registerMenuCommand
// @run-at       document-idle
// ==/UserScript==

(function () {
  "use strict";
  if (window.top !== window.self) return;

  const VERSION = "1.8.8";
  const STORAGE_KEY = "m365_copilot_auto_select_cfg_v1";
  const DEFAULTS = Object.freeze({
    modelPath: ["Think deeper"],
    switcherLabel: "Think deeper",
    autoSelect: true,
    autoFocus: true,
    debug: false,
  });

  const SWITCHER_TIMEOUT_MS = 20000;
  const REVERT_GUARD_MS = 3500;
  const MAX_REVERT_RETRIES = 2;
  const SUPPORTED_URL_PREFIXES = [
    "https://copilot.cloud.microsoft/",
    "https://m365.cloud.microsoft/chat",
  ];
  const NEW_CHAT_BTN_SELECTOR =
    '[data-testid*="new-chat" i], [data-test-id*="new-chat" i], [data-testid*="newChat" i], [aria-label*="New chat" i], [title*="New chat" i], [aria-label*="Nový chat" i], [title*="Nový chat" i], [aria-label*="Nová konverzace" i], [title*="Nová konverzace" i], [aria-label*="Neuer Chat" i], [title*="Neuer Chat" i], [aria-label*="Nouveau chat" i], [aria-label*="Nouvelle conversation" i], [aria-label*="Nuevo chat" i]';
  const EXPLICIT_SWITCHER_SELECTOR =
    '#gptModeSwitcher, [id*="ModeSwitcher" i], [id*="ModelSelector" i], button[aria-label*="Model Selector" i], [role="button"][aria-label*="Model Selector" i], [data-testid*="model-selector" i], [data-testid*="modelSelector" i], [data-testid*="modeSwitcher" i]';
  const SWITCHER_SELECTOR =
    'button[aria-haspopup], [role="button"][aria-haspopup], [role="combobox"]';
  const PROMPT_FIELD_SELECTOR =
    'textarea:not([disabled]), [contenteditable="true"][role="textbox"], [contenteditable="true"], [role="textbox"]:not([aria-disabled="true"])';
  const FORBIDDEN_PROMPT_ANCESTOR_SELECTOR =
    'header, [role="banner"], [role="search"], #search-box';
  const PROMPT_CONTAINER_SELECTOR =
    'form, [role="form"], [class*="chat"], [class*="input"], [class*="composer"]';
  const SEND_BUTTON_SELECTOR =
    'button[aria-label*="Send" i], button[title*="Send" i], button[aria-label*="Odeslat" i], button[title*="Odeslat" i], button[data-testid*="send" i]';
  const SEMANTIC_MENU_SELECTOR = '[role="menu"], [role="listbox"]';
  const MENU_ROOT_SELECTOR =
    '[role="menu"], [role="listbox"], .fui-MenuPopover, [class*="MenuPopover"], :popover-open';
  const FORBIDDEN_MENU_ANCESTOR_SELECTOR = 'nav, aside, [role="navigation"]';
  const ROLE_MENU_ITEM_SELECTOR =
    '[role="menuitem"], [role="menuitemradio"], [role="menuitemcheckbox"], [role="option"]';
  const MENU_ITEM_SELECTOR =
    '[role="menuitem"], [role="menuitemradio"], [role="menuitemcheckbox"], [role="option"], button';
  const CHECKMARK_SELECTOR =
    'svg[data-testid*="check"], [data-icon-name*="Check"], [aria-label="Selected" i]';
  const TAKEOVER_PICKER_SELECTOR = `${EXPLICIT_SWITCHER_SELECTOR}, ${SWITCHER_SELECTOR}, ${MENU_ROOT_SELECTOR}`;

  // Matched against diacritic-folded lowercase text
  const RE_MODEL_SELECTOR_LABEL =
    /\b(model selector|vyber modelu|modellauswahl|selecteur de modele|selector de modelo|selettore di modello|selektor modelu|modelvalaszto)\b/i;
  const RE_SWITCHER_KEYWORD =
    /\b(model selector|vyber modelu|modellauswahl|auto|automatic\w*|automatis\w*|automatiq\w*|quick response|rychla odpoved|think deeper|hlubsi|myslet hloubeji|advanced reasoning|reasoning|gpt|claude|sonnet|opus)\b/i;
  const RE_NON_SWITCHER_BUTTON =
    /\b(send|odeslat|attach|priloh|upload|add content|add file|file|image|photo|voice|mic|microphone|dictat|record|camera|plug|plugin|tool|tools|prompt|gallery|emoji|settings|nastaveni|close|cancel|stop|delete|clear|copy|share|feedback|help|account|profile|notifications|launcher|agenti|agents|kredity|credits)\b/i;
  const PROMPT_NEGATIVE_TERMS = [
    "search",
    "find",
    "filter",
    "hledat",
    "vyhledat",
  ];
  const OBSERVER_ATTR_FILTER = [
    "class",
    "style",
    "hidden",
    "disabled",
    "aria-disabled",
    "aria-checked",
    "aria-selected",
    "aria-expanded",
    "aria-hidden",
    "aria-label",
    "title",
    "contenteditable",
  ];

  const RE_WS = /\s+/g;
  const RE_VERSION_DOT = /(\p{N})\.(?=\p{N})/gu;
  const RE_DASHES = /[\u2010-\u2015\u2212-]/g;
  const RE_NON_ALNUM = /[^\p{L}\p{N}\u0000]+/gu;
  const RE_DIACRITICS = /[\u0300-\u036f]/g;
  const MENU_IDS = {
    configure: "m365-cas-configure",
    runNow: "m365-cas-run-now",
    autoSelect: "m365-cas-auto-select",
    autoFocus: "m365-cas-auto-focus",
    reset: "m365-cas-reset",
    debug: "m365-cas-debug",
  };

  let cachedConfig = null;

  const isSupportedUrl = (url) =>
    SUPPORTED_URL_PREFIXES.some((prefix) => url.startsWith(prefix));

  function cleanPath(path) {
    if (!Array.isArray(path)) return [...DEFAULTS.modelPath];
    const cleaned = path.map((v) => String(v || "").trim()).filter(Boolean);
    return cleaned.length > 0 ? cleaned : [...DEFAULTS.modelPath];
  }

  function loadConfig() {
    try {
      const raw = GM_getValue(STORAGE_KEY, null);
      const parsed = typeof raw === "string" ? JSON.parse(raw) : raw;
      if (parsed && typeof parsed === "object") {
        return {
          modelPath: cleanPath(parsed.modelPath),
          switcherLabel:
            String(parsed.switcherLabel || "").trim() || DEFAULTS.switcherLabel,
          autoSelect:
            typeof parsed.autoSelect === "boolean"
              ? parsed.autoSelect
              : DEFAULTS.autoSelect,
          autoFocus:
            typeof parsed.autoFocus === "boolean"
              ? parsed.autoFocus
              : DEFAULTS.autoFocus,
          debug:
            typeof parsed.debug === "boolean" ? parsed.debug : DEFAULTS.debug,
        };
      }
    } catch (_) {}
    return { ...DEFAULTS, modelPath: [...DEFAULTS.modelPath] };
  }

  function getConfig() {
    if (!cachedConfig) cachedConfig = loadConfig();
    return cachedConfig;
  }

  function saveConfig(cfg) {
    cachedConfig = { ...cfg, modelPath: cleanPath(cfg.modelPath) };
    GM_setValue(STORAGE_KEY, cachedConfig);
  }

  let debugEnabled = getConfig().debug;
  const log = (...args) => {
    if (debugEnabled) console.log("[M365 Copilot Auto Select]", ...args);
  };

  const norm = (s) =>
    String(s || "")
      .replace(RE_WS, " ")
      .trim()
      .toLowerCase();
  const asciiFold = (s) => norm(s).normalize("NFD").replace(RE_DIACRITICS, "");
  const comparable = (s) =>
    norm(s)
      .replace(RE_VERSION_DOT, "$1\u0000")
      .replace(RE_DASHES, " ")
      .replace(RE_NON_ALNUM, " ")
      .replace(/\u0000/g, ".")
      .replace(RE_WS, " ")
      .trim();

  function getSearchRoots() {
    const roots = [document];
    const rootEl = document.body || document.documentElement;
    if (!rootEl) return roots;
    const stack = [rootEl];
    while (stack.length > 0) {
      const node = stack.pop();
      if (node.shadowRoot) {
        roots.push(node.shadowRoot);
        stack.push(node.shadowRoot);
      }
      const children = node.children;
      if (children) {
        for (let i = children.length - 1; i >= 0; i--) {
          stack.push(children[i]);
        }
      }
    }
    return roots;
  }

  function queryAllDeep(selector) {
    const results = [];
    for (const root of getSearchRoots()) {
      for (const el of root.querySelectorAll(selector)) {
        results.push(el);
      }
    }
    return results;
  }

  function getDeepActiveElement() {
    let active = document.activeElement;
    while (active && active.shadowRoot && active.shadowRoot.activeElement) {
      active = active.shadowRoot.activeElement;
    }
    return active;
  }

  function eventMatchesSelector(event, selector) {
    const path =
      typeof event.composedPath === "function"
        ? event.composedPath()
        : [event.target];
    for (const node of path) {
      if (node instanceof Element && node.matches(selector)) return node;
    }
    return null;
  }

  function getSpacedText(el) {
    if (!el) return "";
    const parts = [];
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const val = node.nodeValue && node.nodeValue.trim();
      if (val) parts.push(val);
    }
    return norm(parts.join(" "));
  }

  function isVisible(el) {
    if (!el || !el.isConnected) return false;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return false;

    const style = getComputedStyle(el);
    return (
      style.display !== "none" &&
      style.visibility !== "hidden" &&
      Number(style.opacity) > 0
    );
  }

  function isEditableElement(el) {
    return Boolean(
      el &&
      el !== document.body &&
      el !== document.documentElement &&
      (el.tagName === "INPUT" ||
        el.tagName === "TEXTAREA" ||
        el.isContentEditable ||
        el.getAttribute("role") === "textbox"),
    );
  }

  function getElementCenter(el) {
    const rect = el.getBoundingClientRect();
    return {
      clientX: Math.round(rect.left + rect.width / 2),
      clientY: Math.round(rect.top + rect.height / 2),
    };
  }

  function hoverElement(el) {
    if (!el) return false;
    try {
      el.scrollIntoView({ block: "nearest", inline: "nearest" });
      if (typeof el.focus === "function") el.focus({ preventScroll: true });

      const { clientX, clientY } = getElementCenter(el);
      const ptrBubbling = {
        bubbles: true,
        cancelable: true,
        composed: true,
        clientX,
        clientY,
        pointerId: 1,
        pointerType: "mouse",
        isPrimary: true,
        button: 0,
      };
      const ptrNonBubbling = {
        bubbles: false,
        cancelable: false,
        composed: false,
        clientX,
        clientY,
        pointerId: 1,
        pointerType: "mouse",
        isPrimary: true,
        button: 0,
      };
      const mouseBubbling = {
        bubbles: true,
        cancelable: true,
        composed: true,
        clientX,
        clientY,
        button: 0,
      };
      const mouseNonBubbling = {
        bubbles: false,
        cancelable: false,
        composed: false,
        clientX,
        clientY,
        button: 0,
      };

      if (typeof PointerEvent === "function") {
        el.dispatchEvent(new PointerEvent("pointerover", ptrBubbling));
        el.dispatchEvent(new PointerEvent("pointerenter", ptrNonBubbling));
      }
      el.dispatchEvent(new MouseEvent("mouseover", mouseBubbling));
      el.dispatchEvent(new MouseEvent("mouseenter", mouseNonBubbling));
      if (typeof PointerEvent === "function") {
        el.dispatchEvent(new PointerEvent("pointermove", ptrBubbling));
      }
      el.dispatchEvent(new MouseEvent("mousemove", mouseBubbling));
      return true;
    } catch (err) {
      log("Hover failed:", err);
      return false;
    }
  }

  function pressElement(el, { skipClickIfExpanded = false } = {}) {
    if (!el) return false;
    try {
      el.scrollIntoView({ block: "nearest", inline: "nearest" });
      if (typeof el.focus === "function") el.focus({ preventScroll: true });

      const { clientX, clientY } = getElementCenter(el);
      const ptrDown = {
        bubbles: true,
        cancelable: true,
        composed: true,
        clientX,
        clientY,
        pointerId: 1,
        pointerType: "mouse",
        isPrimary: true,
        button: 0,
        buttons: 1,
      };
      const ptrUp = { ...ptrDown, buttons: 0 };
      const mouseDown = {
        bubbles: true,
        cancelable: true,
        composed: true,
        clientX,
        clientY,
        button: 0,
        buttons: 1,
      };
      const mouseUp = { ...mouseDown, buttons: 0 };

      if (typeof PointerEvent === "function") {
        el.dispatchEvent(new PointerEvent("pointerover", ptrUp));
        el.dispatchEvent(new PointerEvent("pointerdown", ptrDown));
      }
      el.dispatchEvent(new MouseEvent("mouseover", mouseUp));
      el.dispatchEvent(new MouseEvent("mousedown", mouseDown));
      if (typeof PointerEvent === "function") {
        el.dispatchEvent(new PointerEvent("pointerup", ptrUp));
      }
      el.dispatchEvent(new MouseEvent("mouseup", mouseUp));
      if (
        !(skipClickIfExpanded && el.getAttribute("aria-expanded") === "true")
      ) {
        el.click();
      }
      return true;
    } catch (err) {
      log("Press failed:", err);
      return false;
    }
  }

  async function activateMenuTrigger(el, checkOpened, signal) {
    if (!el || signal?.aborted) return false;
    try {
      el.scrollIntoView({ block: "nearest", inline: "nearest" });
      if (typeof el.focus === "function") el.focus({ preventScroll: true });
      el.click();
    } catch (err) {
      log("Trigger click failed:", err);
      return false;
    }

    const opened = await waitFor(checkOpened, {
      timeout: 250,
      pollInterval: 50,
      signal,
    });
    if (opened || signal?.aborted) return true;
    if (el.isConnected && el.getAttribute("aria-expanded") !== "true") {
      return pressElement(el, { skipClickIfExpanded: true });
    }
    return true;
  }

  async function activateFinalItem(el, signal) {
    if (!el || signal?.aborted) return false;
    hoverElement(el);
    try {
      el.click();
    } catch (err) {
      log("Item click failed:", err);
      return false;
    }
    await sleep(120, signal);
    if (!signal?.aborted && el.isConnected && isVisible(el)) {
      return pressElement(el);
    }
    return true;
  }

  function closeOpenMenus(switcher = null) {
    const init = {
      key: "Escape",
      code: "Escape",
      keyCode: 27,
      which: 27,
      bubbles: true,
      cancelable: true,
      composed: true,
    };
    const openMenus = getOpenMenus();
    const targets = [
      ...openMenus.slice().reverse(),
      getDeepActiveElement(),
      switcher,
      document.body || document.documentElement,
    ].filter(Boolean);
    const seen = new Set();
    for (const target of targets) {
      if (seen.has(target) || !target.isConnected) continue;
      seen.add(target);
      target.dispatchEvent(new KeyboardEvent("keydown", init));
      target.dispatchEvent(new KeyboardEvent("keyup", init));
      if (getOpenMenus().length === 0) break;
    }
  }

  function sleep(ms, signal) {
    return new Promise((resolve) => {
      if (signal?.aborted) return resolve();
      const onAbort = () => {
        clearTimeout(id);
        resolve();
      };
      const id = setTimeout(() => {
        signal?.removeEventListener("abort", onAbort);
        resolve();
      }, ms);
      signal?.addEventListener("abort", onAbort, { once: true });
    });
  }

  // rAF-coalesced, self-disconnecting DOM observer with active-only poll fallback
  function waitFor(
    fn,
    {
      root,
      timeout = 10000,
      attributes = true,
      pollInterval = 80,
      signal,
    } = {},
  ) {
    if (signal?.aborted) return Promise.resolve(null);
    const immediate = fn();
    if (immediate) return Promise.resolve(immediate);

    return new Promise((resolve) => {
      let settled = false;
      let rafId = null;
      let settleTimer = null;
      let pollTimer = null;
      let timer = null;

      const rawRoots = root
        ? Array.isArray(root)
          ? root
          : [root]
        : getSearchRoots().map((r) =>
            r === document ? document.body || document.documentElement : r,
          );
      const targets = rawRoots.filter((n) => n && n.isConnected);
      if (targets.length === 0) {
        const fallback = document.body || document.documentElement;
        if (fallback) targets.push(fallback);
      }

      const finish = (val) => {
        if (settled) return;
        settled = true;
        obs.disconnect();
        if (rafId !== null) cancelAnimationFrame(rafId);
        if (timer) clearTimeout(timer);
        if (settleTimer) clearTimeout(settleTimer);
        if (pollTimer) clearInterval(pollTimer);
        signal?.removeEventListener("abort", onAbort);
        resolve(val);
      };

      const onAbort = () => finish(null);

      const check = () => {
        if (settled) return true;
        const res = fn();
        if (res) {
          finish(res);
          return true;
        }
        return false;
      };

      const obs = new MutationObserver(() => {
        if (rafId !== null) return;
        rafId = requestAnimationFrame(() => {
          rafId = null;
          if (check()) return;
          if (!settleTimer) {
            settleTimer = setTimeout(() => {
              settleTimer = null;
              check();
            }, 160);
          }
        });
      });

      const obsOpts = {
        childList: true,
        subtree: true,
        attributes,
        ...(attributes ? { attributeFilter: OBSERVER_ATTR_FILTER } : {}),
      };
      for (const target of targets) obs.observe(target, obsOpts);

      if (pollInterval > 0) pollTimer = setInterval(check, pollInterval);
      timer = setTimeout(() => finish(null), timeout);
      signal?.addEventListener("abort", onAbort, { once: true });
    });
  }

  /*
   * ================================================================
   * COPILOT ELEMENT DETECTION
   * ================================================================
   */

  function getSwitcherText(switcher) {
    if (!switcher) return "";
    return norm(
      [
        getSpacedText(switcher),
        switcher.getAttribute("aria-label"),
        switcher.getAttribute("title"),
      ]
        .filter(Boolean)
        .join(" "),
    );
  }

  function isUsableSwitcher(el) {
    return Boolean(
      el &&
      isVisible(el) &&
      !el.disabled &&
      el.getAttribute("aria-disabled") !== "true" &&
      getSwitcherText(el),
    );
  }

  function findSwitcherInRoot(root, expectedLabel = "", modelPath = []) {
    // 1. Explicit ID / aria-label / testid matches
    for (const el of root.querySelectorAll(EXPLICIT_SWITCHER_SELECTOR)) {
      if (isUsableSwitcher(el)) return el;
    }

    const popupButtons = [];
    for (const el of root.querySelectorAll(SWITCHER_SELECTOR)) {
      if (isUsableSwitcher(el)) popupButtons.push(el);
    }

    // 2. Explicit localized "Model Selector" / "Výběr modelu" popup buttons (including inside <header>)
    for (const el of popupButtons) {
      if (RE_MODEL_SELECTOR_LABEL.test(asciiFold(getSwitcherText(el)))) {
        return el;
      }
    }

    // 3. Popup/combobox buttons matching configured label, path terms, or known model/mode keywords
    const expectedTerms = [expectedLabel, ...modelPath]
      .map(comparable)
      .filter(Boolean);
    for (const el of popupButtons) {
      const text = getSwitcherText(el);
      const folded = asciiFold(text);
      const compText = comparable(text);
      if (
        expectedTerms.some((term) => compText.includes(term)) ||
        RE_SWITCHER_KEYWORD.test(folded)
      ) {
        return el;
      }
    }

    // 4. Language-independent fallback: text-labeled popup button inside the prompt composer
    const promptEl = findPromptField();
    if (promptEl && promptEl.getRootNode() === root) {
      let container = promptEl.parentElement;
      for (
        let depth = 0;
        container && depth < 5;
        depth++, container = container.parentElement
      ) {
        for (const el of container.querySelectorAll(SWITCHER_SELECTOR)) {
          if (!isUsableSwitcher(el)) continue;
          if (!getSpacedText(el)) continue;
          if (!RE_NON_SWITCHER_BUTTON.test(asciiFold(getSwitcherText(el)))) {
            return el;
          }
        }
      }
    }

    return null;
  }

  function findSwitcherButton(expectedLabel = "", modelPath = []) {
    for (const root of getSearchRoots()) {
      const found = findSwitcherInRoot(root, expectedLabel, modelPath);
      if (found) return found;
    }
    return null;
  }

  function logSwitcherDiagnostics() {
    if (!debugEnabled) return;
    const byIdNodes = queryAllDeep("#gptModeSwitcher").map((el) => ({
      visible: isVisible(el),
      disabled: Boolean(
        el.disabled || el.getAttribute("aria-disabled") === "true",
      ),
      text: getSwitcherText(el),
    }));
    const popupBtns = queryAllDeep(SWITCHER_SELECTOR)
      .filter(isVisible)
      .slice(0, 12)
      .map((el) => ({
        id: el.id || "",
        haspopup:
          el.getAttribute("aria-haspopup") || el.getAttribute("role") || "",
        text: getSwitcherText(el),
      }));
    log(
      "Diagnostics -> #gptModeSwitcher:",
      byIdNodes,
      "| Visible popup buttons:",
      popupBtns,
    );
  }

  function logMenuDiagnostics(context) {
    if (!debugEnabled) return;
    const summary = getOpenMenus()
      .map((menu, idx) => {
        const items = getMenuItems(menu).map(
          (item) =>
            getSpacedText(item) ||
            norm(item.getAttribute("aria-label") || item.getAttribute("title")),
        );
        return `#${idx + 1}: [${items.join(" | ")}]`;
      })
      .join(" ; ");
    log(`Menu diagnostics (${context}): ${summary || "(none)"}`);
  }

  function isConfiguredModelActive(switcher, targetLabel) {
    if (!switcher) return false;
    const expected = comparable(targetLabel);
    if (!expected) return false;

    const visibleCandidates = [getSpacedText(switcher)];
    for (const child of switcher.children || []) {
      if (child.getAttribute("aria-hidden") === "true") continue;
      const t = getSpacedText(child);
      if (t) visibleCandidates.push(t);
    }
    for (const raw of visibleCandidates) {
      const text = comparable(raw);
      if (text && (text === expected || text.startsWith(`${expected} `))) {
        return true;
      }
    }

    const attrCandidates = [
      switcher.getAttribute("aria-label"),
      switcher.getAttribute("title"),
    ];
    for (const raw of attrCandidates) {
      const text = comparable(raw);
      if (
        text &&
        (text === expected ||
          text.startsWith(`${expected} `) ||
          text.endsWith(` ${expected}`))
      ) {
        return true;
      }
    }
    return false;
  }

  function isEligiblePrompt(el) {
    if (
      !el ||
      !el.isConnected ||
      el.disabled ||
      el.getAttribute("aria-disabled") === "true" ||
      el.getAttribute("contenteditable") === "false"
    ) {
      return false;
    }
    if (el.tagName === "INPUT" && el.type === "search") return false;
    if (el.getAttribute("role") === "searchbox") return false;
    if (el.closest(FORBIDDEN_PROMPT_ANCESTOR_SELECTOR)) return false;

    const meta = norm(
      [
        el.getAttribute("aria-label"),
        el.getAttribute("placeholder"),
        el.getAttribute("title"),
        el.getAttribute("id"),
      ]
        .filter(Boolean)
        .join(" "),
    );
    return !PROMPT_NEGATIVE_TERMS.some((term) => meta.includes(term));
  }

  function findPromptField() {
    const valid = [];
    for (const el of queryAllDeep(PROMPT_FIELD_SELECTOR)) {
      if (isEligiblePrompt(el) && isVisible(el)) valid.push(el);
    }
    if (valid.length <= 1) return valid[0] || null;

    let best = valid[0];
    let bestRank = -1;
    for (const el of valid) {
      const container = el.closest(PROMPT_CONTAINER_SELECTOR);
      const rank =
        (container ? 2 : 0) +
        (container && container.querySelector(SEND_BUTTON_SELECTOR) ? 4 : 0) +
        (el.tagName === "TEXTAREA" || el.getAttribute("role") === "textbox"
          ? 1
          : 0);
      if (rank > bestRank) {
        bestRank = rank;
        best = el;
      }
    }
    return best;
  }

  function getOpenMenus() {
    const candidates = [];
    for (const el of queryAllDeep(MENU_ROOT_SELECTOR)) {
      if (!isVisible(el)) continue;
      if (el.closest(FORBIDDEN_MENU_ANCESTOR_SELECTOR)) continue;
      const isSemantic = el.matches(SEMANTIC_MENU_SELECTOR);
      const itemSel = isSemantic ? ROLE_MENU_ITEM_SELECTOR : MENU_ITEM_SELECTOR;
      if (el.querySelector(itemSel)) {
        candidates.push(el);
      }
    }
    return candidates.filter(
      (el) =>
        el.matches(SEMANTIC_MENU_SELECTOR) ||
        !candidates.some((other) => other !== el && el.contains(other)),
    );
  }

  function getMenuItems(menu) {
    if (!menu) return [];
    const isSemantic = menu.matches(SEMANTIC_MENU_SELECTOR);
    const itemSel = isSemantic ? ROLE_MENU_ITEM_SELECTOR : MENU_ITEM_SELECTOR;
    const items = [];
    for (const item of menu.querySelectorAll(itemSel)) {
      if (!isVisible(item)) continue;
      const ownerMenu = item.closest(SEMANTIC_MENU_SELECTOR);
      if (ownerMenu && ownerMenu !== menu && menu.contains(ownerMenu)) continue;
      const parentItem = item.parentElement?.closest(ROLE_MENU_ITEM_SELECTOR);
      if (!parentItem || parentItem === item) items.push(item);
    }
    return items;
  }

  function isItemDisabled(item) {
    return Boolean(
      !item ||
      item.disabled ||
      item.getAttribute("aria-disabled") === "true" ||
      item.getAttribute("data-disabled") === "true",
    );
  }

  function findMenuItem(menu, label, { allowDisabled = false } = {}) {
    const target = comparable(label);
    if (!menu || !target) return null;

    let bestItem = null;
    let bestScore = -1;
    let bestDisabled = true;

    for (const item of getMenuItems(menu)) {
      const disabled = isItemDisabled(item);
      if (disabled && !allowDisabled) continue;

      const fullValues = [
        item.getAttribute("aria-label"),
        item.getAttribute("title"),
        getSpacedText(item),
      ];
      const childValues = [];
      for (const child of item.querySelectorAll("*")) {
        if (child.getAttribute("aria-hidden") === "true") continue;
        if (child.children.length === 0 || child.parentElement === item) {
          const txt = getSpacedText(child);
          if (txt) childValues.push(txt);
        }
      }

      let itemScore = -1;
      for (const raw of fullValues) {
        if (!raw) continue;
        const text = comparable(raw);
        if (!text) continue;
        if (text === target) itemScore = Math.max(itemScore, 4);
        else if (text.startsWith(`${target} `))
          itemScore = Math.max(itemScore, 2);
        else if (text.startsWith(target)) itemScore = Math.max(itemScore, 1);
        else if (text.includes(target)) itemScore = Math.max(itemScore, 0);
      }
      for (const raw of childValues) {
        const text = comparable(raw);
        if (!text) continue;
        if (text === target) itemScore = Math.max(itemScore, 3);
        else if (text.startsWith(`${target} `))
          itemScore = Math.max(itemScore, 2);
      }

      if (itemScore === -1) continue;
      if (itemScore === 4 && !disabled) return item;
      if (
        itemScore > bestScore ||
        (itemScore === bestScore && bestDisabled && !disabled)
      ) {
        bestScore = itemScore;
        bestItem = item;
        bestDisabled = disabled;
      }
    }
    return bestItem;
  }

  function findLatestMenuWithLabel(
    label,
    { excludedMenu = null, baselineMenus = null, allowDisabled = false } = {},
  ) {
    const menus = getOpenMenus();
    for (let i = menus.length - 1; i >= 0; i--) {
      const menu = menus[i];
      if (menu === excludedMenu) continue;
      if (baselineMenus && baselineMenus.has(menu)) continue;
      if (findMenuItem(menu, label, { allowDisabled })) {
        return menu;
      }
    }
    return null;
  }

  function isMenuItemSelected(item) {
    if (!item) return false;
    return (
      item.getAttribute("aria-checked") === "true" ||
      item.getAttribute("aria-selected") === "true" ||
      item.getAttribute("data-checked") === "true" ||
      isVisible(item.querySelector(CHECKMARK_SELECTOR))
    );
  }

  /*
   * ================================================================
   * MODEL SELECTION & PROMPT AUTO-FOCUS
   * ================================================================
   */

  function placeCaretAtEnd(el) {
    if (!el.isContentEditable) return;
    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    sel.removeAllRanges();
    sel.addRange(range);
  }

  async function focusPromptField(force, signal) {
    const input = await waitFor(findPromptField, { timeout: 10000, signal });
    if (!input || signal?.aborted) return false;

    const applyFocus = () => {
      if (signal?.aborted) return false;
      const target = isVisible(input) ? input : findPromptField();
      if (!target) return false;

      const active = getDeepActiveElement();
      if (
        !force &&
        isEditableElement(active) &&
        active !== target &&
        !target.contains(active)
      ) {
        log("Prompt auto-focus skipped: another editable field is active");
        return false;
      }

      target.scrollIntoView({ block: "nearest", inline: "nearest" });
      if (typeof target.focus === "function")
        target.focus({ preventScroll: true });
      let currentActive = getDeepActiveElement();
      if (currentActive !== target && !target.contains(currentActive)) {
        target.click();
        currentActive = getDeepActiveElement();
      }
      placeCaretAtEnd(target);
      return currentActive === target || target.contains(currentActive);
    };

    applyFocus();
    return new Promise((resolve) => {
      requestAnimationFrame(() => resolve(applyFocus()));
    });
  }

  async function openSwitcherMenu(switcher, cfg, signal) {
    const backoffs = [200, 400, 700, 1000];
    const baselineMenus = new Set();

    for (let attempt = 0; attempt < backoffs.length; attempt++) {
      if (signal.aborted) return null;

      const activeBtn = isUsableSwitcher(switcher)
        ? switcher
        : findSwitcherButton(cfg.switcherLabel, cfg.modelPath);
      if (!activeBtn) return null;

      if (isConfiguredModelActive(activeBtn, cfg.switcherLabel)) {
        return "ALREADY_ACTIVE";
      }

      const isExpanded = activeBtn.getAttribute("aria-expanded") === "true";
      if (!isExpanded) {
        for (const m of getOpenMenus()) baselineMenus.add(m);
      } else {
        const existing = findLatestMenuWithLabel(cfg.modelPath[0], {
          baselineMenus,
          allowDisabled: true,
        });
        if (existing) return { menu: existing, baselineMenus };

        const nonBaseline = getOpenMenus().filter((m) => !baselineMenus.has(m));
        if (nonBaseline.length > 0) {
          const hydrated = await waitFor(
            () =>
              findLatestMenuWithLabel(cfg.modelPath[0], {
                baselineMenus,
                allowDisabled: true,
              }),
            { timeout: 1200, signal },
          );
          if (hydrated) return { menu: hydrated, baselineMenus };
        }
      }

      const openNonBaseline = getOpenMenus().filter(
        (m) => !baselineMenus.has(m),
      );
      if (openNonBaseline.length > 0) {
        closeOpenMenus(activeBtn);
        await sleep(100, signal);
        if (signal.aborted) return null;
      }

      const triggered = await activateMenuTrigger(
        activeBtn,
        () =>
          findLatestMenuWithLabel(cfg.modelPath[0], {
            baselineMenus,
            allowDisabled: true,
          }) || (activeBtn.getAttribute("aria-expanded") === "true" ? true : null),
        signal,
      );
      if (!triggered || signal.aborted) return null;

      const menu = await waitFor(
        () =>
          findLatestMenuWithLabel(cfg.modelPath[0], {
            baselineMenus,
            allowDisabled: true,
          }),
        { timeout: 1800, signal },
      );
      if (menu) return { menu, baselineMenus };

      log(
        `Switcher menu did not open for "${cfg.modelPath[0]}" (attempt ${attempt + 1}/${backoffs.length})`,
      );
      logMenuDiagnostics(`openSwitcherMenu attempt ${attempt + 1}`);
      await sleep(backoffs[attempt], signal);
    }

    return null;
  }

  function getMenuSignature(menu) {
    return getMenuItems(menu)
      .map((item) => getSpacedText(item))
      .join("||");
  }

  async function openSubmenu(
    currentMenu,
    parentLabel,
    nextLabel,
    baselineMenus,
    signal,
  ) {
    const initialSig = getMenuSignature(currentMenu);
    const initialParent = findMenuItem(currentMenu, parentLabel);

    const findNext = () => {
      const menus = getOpenMenus();
      for (let i = menus.length - 1; i >= 0; i--) {
        const menu = menus[i];
        if (baselineMenus && baselineMenus.has(menu)) continue;
        if (menu !== currentMenu) {
          if (findMenuItem(menu, nextLabel, { allowDisabled: true })) {
            return menu;
          }
        } else if (getMenuSignature(currentMenu) !== initialSig) {
          const matched = findMenuItem(currentMenu, nextLabel, {
            allowDisabled: true,
          });
          if (matched && matched !== initialParent) {
            return currentMenu;
          }
        }
      }
      return null;
    };

    for (let attempt = 0; attempt < 2; attempt++) {
      if (signal.aborted) return null;

      let parentItem = findMenuItem(currentMenu, parentLabel);
      if (!parentItem) {
        const disabledParent = findMenuItem(currentMenu, parentLabel, {
          allowDisabled: true,
        });
        if (disabledParent && isItemDisabled(disabledParent)) {
          log("Submenu parent item is disabled:", parentLabel);
        }
        return null;
      }

      // 1. Hover + pointer/mouse move (idempotent open for Fluent UI v9 submenus)
      hoverElement(parentItem);
      const afterHover = await waitFor(findNext, { timeout: 450, signal });
      if (afterHover || signal.aborted) return afterHover;

      // 2. Keyboard ArrowRight (idempotent accessible submenu expansion)
      parentItem = findMenuItem(currentMenu, parentLabel) || parentItem;
      if (!parentItem.isConnected || isItemDisabled(parentItem)) return null;
      if (typeof parentItem.focus === "function") {
        parentItem.focus({ preventScroll: true });
      }
      const arrowInit = {
        key: "ArrowRight",
        code: "ArrowRight",
        keyCode: 39,
        which: 39,
        bubbles: true,
        cancelable: true,
        composed: true,
      };
      parentItem.dispatchEvent(new KeyboardEvent("keydown", arrowInit));
      parentItem.dispatchEvent(new KeyboardEvent("keyup", arrowInit));
      const afterArrow = await waitFor(findNext, { timeout: 650, signal });
      if (afterArrow || signal.aborted) return afterArrow;

      // 3. Click fallback (only when not already aria-expanded="true", avoiding toggle-close)
      parentItem = findMenuItem(currentMenu, parentLabel) || parentItem;
      if (
        parentItem.isConnected &&
        !isItemDisabled(parentItem) &&
        parentItem.getAttribute("aria-expanded") !== "true"
      ) {
        await activateMenuTrigger(parentItem, findNext, signal);
        const afterClick = await waitFor(findNext, { timeout: 1000, signal });
        if (afterClick || signal.aborted) return afterClick;
      }
    }

    return null;
  }

  async function applyModelSelection(cfg, signal) {
    const switcher = await waitFor(
      () => findSwitcherButton(cfg.switcherLabel, cfg.modelPath),
      { timeout: SWITCHER_TIMEOUT_MS, signal },
    );
    if (!switcher || signal.aborted) {
      log("Model switcher not found");
      logSwitcherDiagnostics();
      return { ok: false, confirmedActive: false, switcher: null };
    }

    log(
      "Found model switcher:",
      switcher.id || switcher.tagName,
      "| Text:",
      getSwitcherText(switcher),
    );

    if (isConfiguredModelActive(switcher, cfg.switcherLabel)) {
      log("Already on target model:", getSwitcherText(switcher));
      return { ok: true, confirmedActive: true, switcher };
    }

    const opened = await openSwitcherMenu(switcher, cfg, signal);
    if (opened === "ALREADY_ACTIVE") {
      log("Target model became active before opening menu");
      return {
        ok: true,
        confirmedActive: true,
        switcher:
          findSwitcherButton(cfg.switcherLabel, cfg.modelPath) || switcher,
      };
    }
    if (!opened || signal.aborted) {
      log("Model menu did not open for:", cfg.modelPath[0]);
      logMenuDiagnostics("menu open failed");
      return { ok: false, confirmedActive: false, switcher };
    }

    let currentMenu = opened.menu;
    const { baselineMenus } = opened;

    for (let i = 0; i < cfg.modelPath.length; i++) {
      if (signal.aborted) {
        return { ok: false, confirmedActive: false, switcher };
      }
      const label = cfg.modelPath[i];
      const isFinal = i === cfg.modelPath.length - 1;

      const item = await waitFor(
        () => findMenuItem(currentMenu, label, { allowDisabled: true }),
        {
          root: currentMenu,
          timeout: 5000,
          signal,
        },
      );
      if (!item || signal.aborted) {
        log(`Menu item ${i + 1}/${cfg.modelPath.length} not found:`, label);
        logMenuDiagnostics(`missing item ${label}`);
        return { ok: false, confirmedActive: false, switcher };
      }

      const enabledItem = isItemDisabled(item)
        ? findMenuItem(currentMenu, label)
        : item;
      if (!enabledItem) {
        log(`Menu item is disabled: ${label}`);
        closeOpenMenus(switcher);
        return { ok: false, confirmedActive: false, switcher };
      }

      if (isFinal) {
        const liveBtn =
          findSwitcherButton(cfg.switcherLabel, cfg.modelPath) || switcher;
        if (
          isMenuItemSelected(enabledItem) &&
          isConfiguredModelActive(liveBtn, cfg.switcherLabel)
        ) {
          closeOpenMenus(liveBtn);
          log("Final model already selected:", label);
          return { ok: true, confirmedActive: true, switcher: liveBtn };
        }
        if (!(await activateFinalItem(enabledItem, signal))) {
          return { ok: false, confirmedActive: false, switcher: liveBtn };
        }

        const confirmedBtn = await waitFor(
          () => {
            const btn = findSwitcherButton(cfg.switcherLabel, cfg.modelPath);
            return isConfiguredModelActive(btn, cfg.switcherLabel) ? btn : null;
          },
          { timeout: 4000, signal },
        );
        if (confirmedBtn) {
          log("Selected model:", cfg.modelPath.join(" -> "));
          return {
            ok: !signal.aborted,
            confirmedActive: true,
            switcher: confirmedBtn,
          };
        }

        const latestBtn = findSwitcherButton(cfg.switcherLabel, cfg.modelPath);
        log(
          `Switcher text after selection ("${getSwitcherText(latestBtn)}") did not match configured switcherLabel ("${cfg.switcherLabel}")`,
        );
        return {
          ok: !signal.aborted,
          confirmedActive: false,
          switcher: latestBtn || liveBtn,
        };
      }

      currentMenu = await openSubmenu(
        currentMenu,
        label,
        cfg.modelPath[i + 1],
        baselineMenus,
        signal,
      );
      if (!currentMenu || signal.aborted) {
        log("Submenu did not open for:", cfg.modelPath[i + 1]);
        logMenuDiagnostics(`submenu failed for ${cfg.modelPath[i + 1]}`);
        return { ok: false, confirmedActive: false, switcher };
      }
    }

    return { ok: false, confirmedActive: false, switcher };
  }

  /*
   * ================================================================
   * RUNNER, USER TAKEOVER & ZERO-IDLE-OVERHEAD TRIGGERS
   * ================================================================
   */

  let activeController = null;
  let activeRunUrl = "";
  let lastRunUrl = "";
  let waitingForVisibility = false;
  let scheduledTimer = null;
  let revertGuardCleanup = null;
  let revertRetryCount = 0;

  function clearRevertGuard() {
    if (revertGuardCleanup) {
      revertGuardCleanup();
      revertGuardCleanup = null;
    }
  }

  function armRevertGuard(cfg, runUrl, switcher) {
    clearRevertGuard();
    if (!cfg.autoSelect || revertRetryCount >= MAX_REVERT_RETRIES) return;

    const observeTarget =
      (switcher && switcher.isConnected && switcher.parentElement) ||
      (switcher && switcher.isConnected && switcher.getRootNode()) ||
      document.body ||
      document.documentElement;
    if (!observeTarget) return;

    let settled = false;
    let rafId = null;
    let timer = null;

    const cleanup = () => {
      if (settled) return;
      settled = true;
      obs.disconnect();
      if (rafId !== null) cancelAnimationFrame(rafId);
      if (timer) clearTimeout(timer);
      document.removeEventListener("pointerdown", onGuardTakeover, true);
      if (revertGuardCleanup === cleanup) revertGuardCleanup = null;
    };

    const onGuardTakeover = (e) => {
      if (!e.isTrusted) return;
      if (
        eventMatchesSelector(e, TAKEOVER_PICKER_SELECTOR) &&
        !eventMatchesSelector(e, FORBIDDEN_MENU_ANCESTOR_SELECTOR)
      ) {
        cleanup();
      }
    };

    const checkReverted = () => {
      if (settled) return;
      if (location.href !== runUrl) {
        cleanup();
        return;
      }
      if (activeController || getOpenMenus().length > 0) return;
      const btn = findSwitcherButton(cfg.switcherLabel, cfg.modelPath);
      if (btn && !isConfiguredModelActive(btn, cfg.switcherLabel)) {
        cleanup();
        revertRetryCount += 1;
        log(
          `Copilot reverted selection after load/reset (${revertRetryCount}/${MAX_REVERT_RETRIES}); re-selecting...`,
        );
        lastRunUrl = "";
        run(true);
      }
    };

    const obs = new MutationObserver(() => {
      if (rafId !== null) return;
      rafId = requestAnimationFrame(() => {
        rafId = null;
        checkReverted();
      });
    });

    obs.observe(observeTarget, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: ["aria-label", "title"],
    });

    const switcherRoot = switcher?.getRootNode?.();
    if (
      switcherRoot &&
      switcherRoot !== observeTarget &&
      switcherRoot.isConnected
    ) {
      const rootTarget =
        switcherRoot === document
          ? document.body || document.documentElement
          : switcherRoot;
      if (rootTarget && rootTarget !== observeTarget) {
        obs.observe(rootTarget, { childList: true, subtree: true });
      }
    }

    document.addEventListener("pointerdown", onGuardTakeover, {
      capture: true,
      passive: true,
    });
    timer = setTimeout(cleanup, REVERT_GUARD_MS);
    revertGuardCleanup = cleanup;
  }

  const onVisibilityChange = () => {
    if (document.visibilityState === "visible") {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      waitingForVisibility = false;
      run(false);
    }
  };

  async function run(force = false) {
    const runUrl = location.href;
    if (!isSupportedUrl(runUrl)) return;
    if (!force && (lastRunUrl === runUrl || activeRunUrl === runUrl)) return;

    if (!force && document.visibilityState !== "visible") {
      if (!waitingForVisibility) {
        waitingForVisibility = true;
        document.addEventListener("visibilitychange", onVisibilityChange);
      }
      return;
    }

    if (waitingForVisibility) {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      waitingForVisibility = false;
    }

    clearRevertGuard();
    activeController?.abort();
    const controller = new AbortController();
    activeController = controller;
    activeRunUrl = runUrl;

    const cfg = getConfig();
    debugEnabled = cfg.debug;
    log(`Running v${VERSION}:`, cfg);

    // Abort immediately if the user interacts with the picker or starts typing
    const onUserTakeover = (e) => {
      if (!e.isTrusted) return;
      if (e.type === "keydown") {
        if (
          e.ctrlKey ||
          e.metaKey ||
          e.altKey ||
          e.key === "Escape" ||
          e.key === "Tab"
        )
          return;
        if (eventMatchesSelector(e, PROMPT_FIELD_SELECTOR)) {
          log("Aborted: user started typing");
          controller.abort();
        }
      } else if (e.type === "pointerdown") {
        if (
          eventMatchesSelector(e, TAKEOVER_PICKER_SELECTOR) &&
          !eventMatchesSelector(e, FORBIDDEN_MENU_ANCESTOR_SELECTOR)
        ) {
          log("Aborted: user interacted with picker");
          controller.abort();
        }
      }
    };

    document.addEventListener("keydown", onUserTakeover, {
      capture: true,
      passive: true,
    });
    document.addEventListener("pointerdown", onUserTakeover, {
      capture: true,
      passive: true,
    });

    let guardSwitcher = null;
    let shouldArmGuard = false;

    try {
      let selectionResult = { ok: true, confirmedActive: false, switcher: null };
      if (force || cfg.autoSelect) {
        selectionResult = await applyModelSelection(cfg, controller.signal);
        if (
          !selectionResult.ok &&
          !controller.signal.aborted &&
          getOpenMenus().length > 0
        ) {
          closeOpenMenus(selectionResult.switcher);
        }
      }

      if (!controller.signal.aborted && cfg.autoFocus) {
        await focusPromptField(force, controller.signal);
      }

      if (
        selectionResult.ok &&
        !controller.signal.aborted &&
        location.href === runUrl
      ) {
        lastRunUrl = runUrl;
        if (selectionResult.confirmedActive && cfg.autoSelect) {
          shouldArmGuard = true;
          guardSwitcher = selectionResult.switcher;
        }
      }
    } catch (err) {
      if (!controller.signal.aborted && getOpenMenus().length > 0)
        closeOpenMenus();
      console.error("[M365 Copilot Auto Select] Error:", err);
    } finally {
      document.removeEventListener("keydown", onUserTakeover, true);
      document.removeEventListener("pointerdown", onUserTakeover, true);
      if (activeController === controller) {
        activeController = null;
        activeRunUrl = "";
      }
    }

    if (shouldArmGuard && location.href === runUrl) {
      armRevertGuard(cfg, runUrl, guardSwitcher);
    }
  }

  function scheduleRun(delay) {
    clearRevertGuard();
    revertRetryCount = 0;
    activeController?.abort();
    lastRunUrl = "";
    activeRunUrl = "";
    clearTimeout(scheduledTimer);
    scheduledTimer = setTimeout(() => {
      scheduledTimer = null;
      run(false);
    }, delay);
  }

  /*
   * ================================================================
   * USERSCRIPT MENU COMMANDS
   * ================================================================
   */

  function registerMenuCommands() {
    const cfg = getConfig();

    GM_registerMenuCommand(
      `Configure model (${cfg.modelPath.join(" -> ")})`,
      () => {
        const current = getConfig();
        const pathInput = prompt(
          "Model menu path (separate submenu levels with |):\n" +
            'Examples: "Think deeper" or "GPT | GPT-6"\n' +
            "Tip: Use the exact labels shown in your Copilot UI language.",
          current.modelPath.join(" | "),
        );
        if (pathInput === null) return;

        const switcherInput = prompt(
          "Collapsed switcher label shown after selection:\n" +
            'Examples: "Think deeper" or "GPT-6"',
          current.switcherLabel,
        );
        if (switcherInput === null) return;

        const newPath = pathInput
          .split(/\r?\n|\|/)
          .map((v) => v.trim())
          .filter(Boolean);
        const newLabel = switcherInput.trim();
        if (newPath.length === 0 || !newLabel) {
          alert("Both fields are required.");
          return;
        }

        saveConfig({ ...current, modelPath: newPath, switcherLabel: newLabel });
        lastRunUrl = "";
        revertRetryCount = 0;
        registerMenuCommands();
        run(true);
      },
      { id: MENU_IDS.configure },
    );

    GM_registerMenuCommand(
      "Run now",
      () => {
        revertRetryCount = 0;
        run(true);
      },
      { id: MENU_IDS.runNow },
    );

    GM_registerMenuCommand(
      `Auto-select model: ${cfg.autoSelect ? "ON" : "OFF"}`,
      () => {
        const next = { ...getConfig(), autoSelect: !getConfig().autoSelect };
        saveConfig(next);
        registerMenuCommands();
        if (next.autoSelect) scheduleRun(100);
      },
      { id: MENU_IDS.autoSelect },
    );

    GM_registerMenuCommand(
      `Auto-focus prompt: ${cfg.autoFocus ? "ON" : "OFF"}`,
      () => {
        const next = { ...getConfig(), autoFocus: !getConfig().autoFocus };
        saveConfig(next);
        registerMenuCommands();
      },
      { id: MENU_IDS.autoFocus },
    );

    GM_registerMenuCommand(
      "Reset to defaults",
      () => {
        saveConfig({ ...DEFAULTS, modelPath: [...DEFAULTS.modelPath] });
        debugEnabled = DEFAULTS.debug;
        lastRunUrl = "";
        revertRetryCount = 0;
        registerMenuCommands();
        run(true);
      },
      { id: MENU_IDS.reset },
    );

    GM_registerMenuCommand(
      `Debug logging: ${cfg.debug ? "ON" : "OFF"}`,
      () => {
        const next = { ...getConfig(), debug: !getConfig().debug };
        debugEnabled = next.debug;
        saveConfig(next);
        registerMenuCommands();
        console.log(
          `[M365 Copilot Auto Select] Debug logging ${next.debug ? "enabled" : "disabled"}`,
        );
      },
      { id: MENU_IDS.debug },
    );
  }

  registerMenuCommands();

  // Zero-idle-overhead SPA route watching (with Firefox pushState click/keyboard fallback)
  let prevHref = location.href;
  const checkRouteChange = () => {
    if (location.href === prevHref) return;
    prevHref = location.href;
    scheduleRun(250);
  };

  const scheduleRouteFallbackChecks = () => {
    if (nav) return;
    setTimeout(checkRouteChange, 150);
    setTimeout(checkRouteChange, 500);
    setTimeout(checkRouteChange, 1200);
  };

  const nav =
    typeof window.navigation !== "undefined" &&
    typeof window.navigation.addEventListener === "function"
      ? window.navigation
      : null;

  if (nav) {
    nav.addEventListener("navigatesuccess", checkRouteChange);
    nav.addEventListener("currententrychange", checkRouteChange);
  }
  window.addEventListener("popstate", checkRouteChange);

  // Trigger on in-place New Chat clicks and catch SPA pushState route changes
  document.addEventListener(
    "click",
    (e) => {
      if (!e.isTrusted) return;
      if (eventMatchesSelector(e, NEW_CHAT_BTN_SELECTOR)) {
        scheduleRun(250);
        return;
      }
      scheduleRouteFallbackChecks();
    },
    { capture: true, passive: true },
  );

  document.addEventListener(
    "keydown",
    (e) => {
      if (!e.isTrusted || nav) return;
      if (e.key === "Enter") {
        scheduleRouteFallbackChecks();
      }
    },
    { capture: true, passive: true },
  );

  run(false);
})();
