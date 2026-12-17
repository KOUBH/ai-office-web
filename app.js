/* ─────────────────────────────────────────────────────────────
   AI 비서실 대시보드

   · 구글 로그인(GIS) → 릴레이 세션 토큰(sessionStorage에만 저장)
   · 탭 1 「비서실 지시」 : 대상 선택 → 1회 질문, 30초 폴링, 표시 즉시 /ack
   · 탭 2 「에이전트 채팅방」: 30초 /feed 동기화, 말풍선 대화, 정리·되돌리기(화면만)

   ?demo=1 로 열면 서버 없이 레이아웃을 미리 볼 수 있습니다.
   ───────────────────────────────────────────────────────────── */
(function () {
  "use strict";

  /* ── 설정 ─────────────────────────────────────────────── */
  const CONFIG = window.AI_OFFICE_CONFIG || {};
  const BASE_URL = String(CONFIG.RELAY_BASE_URL || "").trim().replace(/\/+$/, "");
  const CLIENT_ID = String(CONFIG.GOOGLE_CLIENT_ID || "").trim();

  const KEY = {
    session: "aiOffice.session",
    mode: "aiOffice.mode",
    turns: "aiOffice.meetingTurns",
    tab: "aiOffice.tab",
  };
  const POLL_MS = 30000;
  const TURN_OPTIONS = [2, 4, 6, 8, 10];
  const MEETING_HEADER = /^\[자동 회의\s*(\d+)\/(\d+)\]\s*주제\s*:\s*(.*)$/;

  const state = {
    token: "",
    email: "",
    tab: "office",
    target: "muse",
    mode: "single",
    turns: 4,
    items: [],
    demo: false,
    timers: {},
    clearedSnapshot: null,
    acking: new Set(),
    sending: false,
    forceScroll: false,
  };

  /* ── DOM ──────────────────────────────────────────────── */
  const $ = (selector) => document.querySelector(selector);
  const loginScreen = $("#login-screen");
  const appScreen = $("#app-screen");
  const googleSlot = $("#google-btn");
  const loginMessage = $("#login-message");
  const userEmail = $("#user-email");
  const officeThread = $("#office-thread");
  const officeEmpty = $("#office-empty");
  const officeStatus = $("#office-status");
  const officeStatusText = $("#office-status-text");
  const officeForm = $("#office-form");
  const officeInput = $("#office-input");
  const officeSend = $("#office-send");
  const roomThread = $("#room-thread");
  const roomCleared = $("#room-cleared");
  const roomStatus = $("#room-status");
  const roomForm = $("#room-form");
  const roomInput = $("#room-input");
  const roomSend = $("#room-send");
  const roomHint = $("#room-hint");
  const turnPills = $("#turn-pills");
  const clearBtn = $("#clear-btn");
  const toastEl = $("#toast");

  /* ── 작은 도구들 ─────────────────────────────────────── */
  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function sourceLabel(source) {
    return source === "pickle" ? "피클AI" : "메타 뮤즈";
  }

  function formatTime(iso) {
    if (!iso) return "";
    const date = new Date(iso);
    if (Number.isNaN(date.getTime())) return "";
    return date.toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit", hour12: false });
  }

  function sortItems(items) {
    return items.slice().sort((a, b) => {
      const byTime = String(a.created_at || "").localeCompare(String(b.created_at || ""));
      if (byTime !== 0) return byTime;
      return Number(a.turn_index || 0) - Number(b.turn_index || 0);
    });
  }

  function readSession() {
    try {
      const raw = sessionStorage.getItem(KEY.session);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || !parsed.token) return null;
      if (parsed.expiresAt && Date.parse(parsed.expiresAt) <= Date.now()) {
        sessionStorage.removeItem(KEY.session);
        return null;
      }
      return parsed;
    } catch (error) {
      return null;
    }
  }

  function writeSession(token, email, expiresAt) {
    try {
      sessionStorage.setItem(KEY.session, JSON.stringify({ token, email, expiresAt: expiresAt || "" }));
    } catch (error) {
      /* 사파리 프라이빗 모드 등: 저장 실패해도 이번 탭은 동작 */
    }
  }

  function clearSession() {
    try {
      sessionStorage.removeItem(KEY.session);
    } catch (error) {
      /* noop */
    }
  }

  function readStored(key, fallback) {
    try {
      const value = sessionStorage.getItem(key);
      return value === null ? fallback : value;
    } catch (error) {
      return fallback;
    }
  }

  function store(key, value) {
    try {
      sessionStorage.setItem(key, String(value));
    } catch (error) {
      /* noop */
    }
  }

  let toastTimer = null;
  function toast(message, options) {
    if (!toastEl) return;
    const opts = options || {};
    toastEl.textContent = message;
    toastEl.hidden = false;
    toastEl.classList.add("is-visible");
    window.clearTimeout(toastTimer);
    toastTimer = window.setTimeout(
      () => {
        toastEl.classList.remove("is-visible");
        window.setTimeout(() => {
          toastEl.hidden = true;
        }, 220);
      },
      opts.duration || 2800
    );
  }

  /* ── 오류 타입 ───────────────────────────────────────── */
  class ApiError extends Error {}
  class UnauthorizedError extends Error {}
  class NetworkError extends Error {}

  /* ── API ─────────────────────────────────────────────── */
  function buildUrl(path, query) {
    let url = BASE_URL ? BASE_URL + path : path;
    if (query) {
      const params = new URLSearchParams();
      Object.entries(query).forEach(([key, value]) => {
        if (value !== undefined && value !== null && value !== "") params.set(key, value);
      });
      const qs = params.toString();
      if (qs) url += "?" + qs;
    }
    return url;
  }

  async function api(path, options) {
    const opts = options || {};
    if (state.demo) return demoApi(path, opts);

    const headers = { Accept: "application/json" };
    if (state.token) headers.Authorization = "Bearer " + state.token;
    if (opts.body !== undefined) headers["Content-Type"] = "application/json";

    let response;
    try {
      response = await fetch(buildUrl(path, opts.query), {
        method: opts.method || "GET",
        headers,
        body: opts.body === undefined ? undefined : JSON.stringify(opts.body),
        cache: "no-store",
      });
    } catch (error) {
      throw new NetworkError("서버에 연결하지 못했어요");
    }

    if (response.status === 401) {
      handleUnauthorized();
      throw new UnauthorizedError("unauthorized");
    }
    if (response.status === 429) {
      const retry = Number(response.headers.get("Retry-After") || 0);
      throw new ApiError(`요청이 너무 많아요. ${retry || 60}초 뒤에 다시 시도해 주세요.`);
    }

    let data = null;
    try {
      data = await response.json();
    } catch (error) {
      data = null;
    }
    if (!response.ok) {
      const detail = data && data.detail ? data.detail : `요청을 처리하지 못했어요 (${response.status})`;
      throw new ApiError(typeof detail === "string" ? detail : JSON.stringify(detail));
    }
    return data;
  }

  /* ── 로그인 ──────────────────────────────────────────── */
  function setLoginMessage(text, kind) {
    if (!loginMessage) return;
    loginMessage.textContent = text || "";
    loginMessage.classList.toggle("is-info", kind === "info");
  }

  function configReady() {
    return (
      BASE_URL &&
      CLIENT_ID &&
      !CLIENT_ID.includes("YOUR_GOOGLE_CLIENT_ID") &&
      !BASE_URL.includes("YOUR-RELAY-SERVICE")
    );
  }

  let gisStarted = false;
  function initGoogleSignIn() {
    if (gisStarted) return;
    if (!configReady()) {
      setLoginMessage(
        "config.js 의 GOOGLE_CLIENT_ID 와 RELAY_BASE_URL 을 먼저 채워 주세요. (README 참고)",
        "info"
      );
      return;
    }
    gisStarted = true;

    let tries = 0;
    const waitForGis = window.setInterval(() => {
      tries += 1;
      const gis = window.google && window.google.accounts && window.google.accounts.id;
      if (gis) {
        window.clearInterval(waitForGis);
        gis.initialize({
          client_id: CLIENT_ID,
          callback: onGoogleCredential,
          auto_select: false,
          cancel_on_tap_outside: true,
          ux_mode: "popup",
        });
        gis.renderButton(googleSlot, {
          type: "standard",
          theme: "filled_black",
          size: "large",
          shape: "pill",
          text: "signin_with",
          logo_alignment: "left",
          width: 280,
        });
      } else if (tries > 40) {
        window.clearInterval(waitForGis);
        setLoginMessage("구글 로그인 스크립트를 불러오지 못했어요. 네트워크를 확인해 주세요.");
      }
    }, 250);
  }

  async function onGoogleCredential(response) {
    if (!response || !response.credential) return;
    setLoginMessage("로그인 확인 중…", "info");
    try {
      const data = await api("/api/auth/google", {
        method: "POST",
        body: { credential: response.credential },
      });
      writeSession(data.token, data.email, data.expires_at);
      state.token = data.token;
      state.email = data.email;
      setLoginMessage("");
      enterApp();
    } catch (error) {
      if (error instanceof ApiError) {
        setLoginMessage(error.message);
      } else if (error instanceof NetworkError) {
        setLoginMessage("릴레이 서버에 연결하지 못했어요. RELAY_BASE_URL 을 확인해 주세요.");
      } else {
        setLoginMessage("로그인에 실패했어요. 잠시 후 다시 시도해 주세요.");
      }
    }
  }

  function handleUnauthorized() {
    clearSession();
    state.token = "";
    state.email = "";
    stopPolling();
    showLogin("세션이 만료됐어요. 다시 로그인해 주세요.");
  }

  function showLogin(message) {
    appScreen.hidden = true;
    loginScreen.hidden = false;
    setLoginMessage(message || "");
    initGoogleSignIn();
  }

  function logout() {
    clearSession();
    state.token = "";
    state.email = "";
    state.items = [];
    stopPolling();
    showLogin("로그아웃했어요.");
  }

  /* ── 앱 진입 ─────────────────────────────────────────── */
  function enterApp() {
    loginScreen.hidden = true;
    appScreen.hidden = false;
    userEmail.textContent = state.email || "";
    applyTab(state.tab, { silent: true });
    applyModeUI();
    refresh({ reason: "enter" });
    startPolling();
  }

  /* ── 폴링 ────────────────────────────────────────────── */
  function startPolling() {
    stopPolling();
    state.timers.feed = window.setInterval(() => {
      if (document.visibilityState === "visible") refresh({ reason: "poll" });
    }, POLL_MS);
  }

  function stopPolling() {
    Object.values(state.timers).forEach((timer) => window.clearInterval(timer));
    state.timers = {};
  }

  /* ── 데이터 ──────────────────────────────────────────── */
  async function refresh(options) {
    const opts = options || {};
    if (!state.token && !state.demo) return;
    try {
      const data = await api("/api/agent-chat/feed", { query: { limit: 100 } });
      state.items = Array.isArray(data.items) ? data.items : [];
      renderAll();
    } catch (error) {
      if (error instanceof UnauthorizedError) return;
      if (opts.reason === "poll") return; // 폴링 실패는 조용히 넘긴다
      if (error instanceof NetworkError) {
        setStatusError("릴레이 서버에 연결하지 못했어요");
        toast("릴레이 서버에 연결하지 못했어요");
      } else if (error instanceof ApiError) {
        setStatusError(error.message);
      }
    }
  }

  function renderAll() {
    renderOffice();
    renderRoom();
    updateRoomStatus();
    if (state.tab === "office") maybeAck(officeItems());
    if (state.tab === "room") maybeAck(roomItems());
  }

  function officeItems() {
    return sortItems(state.items.filter((item) => !item.meeting_id));
  }

  function roomItems() {
    return sortItems(state.items);
  }

  /* ── 확인(ack) ───────────────────────────────────────── */
  async function maybeAck(items) {
    const targets = items.filter(
      (item) => item.status === "done" && item.reply && !item.acked && !state.acking.has(item.id)
    );
    if (!targets.length) return;
    targets.forEach((item) => state.acking.add(item.id));
    try {
      await api("/api/muse-chat/ack", { method: "POST", body: { ids: targets.map((item) => item.id) } });
      targets.forEach((item) => {
        item.acked = true;
      });
    } catch (error) {
      /* 확인 실패는 다음 폴링에서 다시 시도 */
    } finally {
      targets.forEach((item) => state.acking.delete(item.id));
    }
  }

  /* ── 렌더: 비서실 지시 ───────────────────────────────── */
  function renderOffice() {
    const items = officeItems().reverse(); // 최신 먼저
    officeThread.textContent = "";
    officeEmpty.hidden = items.length > 0;

    items.forEach((item) => {
      const card = el("article", "office-card");

      const header = el("header");
      const who = el("div", "office-who");
      who.append(el("span", "avatar " + avatarClass(item.source), avatarEmoji(item.source)));
      who.append(el("span", null, sourceLabel(item.source)));
      header.append(who);
      header.append(el("time", "office-time", formatTime(item.created_at)));
      card.append(header);

      card.append(el("p", "office-q", displayText(item)));

      const answer = el("div", "office-a");
      if (item.status === "done" && item.reply) {
        answer.append(el("span", "avatar " + avatarClass(item.source), avatarEmoji(item.source)));
        answer.append(el("div", "bubble " + bubbleClass(item.source), item.reply));
      } else {
        const waiting = el("div", "office-waiting");
        waiting.append(el("span", "typing", null));
        const dots = waiting.firstChild;
        dots.append(el("i"), el("i"), el("i"));
        waiting.append(el("span", null, sourceLabel(item.source) + "가 답변을 준비하고 있어요"));
        answer.append(waiting);
      }
      card.append(answer);
      officeThread.append(card);
    });

    const pending = items.filter((item) => item.status === "pending");
    if (items.length) {
      officeStatus.hidden = false;
      officeStatus.classList.toggle("is-idle", pending.length === 0);
      officeStatus.classList.remove("is-error");
      officeStatusText.textContent = pending.length
        ? `답변을 기다려요 · 25초마다 확인 (${pending.length}건 대기)`
        : "모든 지시에 답변이 도착했어요";
    } else {
      officeStatus.hidden = true;
    }
  }

  /* ── 렌더: 채팅방 ────────────────────────────────────── */
  function renderRoom() {
    const items = roomItems();
    const nearBottom =
      roomThread.scrollHeight - roomThread.scrollTop - roomThread.clientHeight < 140;
    roomThread.textContent = "";

    if (state.clearedSnapshot) {
      roomThread.hidden = true;
      roomCleared.hidden = false;
      clearBtn.textContent = "되돌리기";
      return;
    }
    roomThread.hidden = false;
    roomCleared.hidden = true;
    clearBtn.textContent = "정리";

    if (!items.length) {
      const empty = el("p", "empty-state");
      empty.append(
        document.createTextNode("아직 대화가 없어요."),
        document.createElement("br"),
        document.createTextNode("1회 질문으로 시작하거나 🤝 자동 회의를 켜 보세요.")
      );
      if (empty) {
        roomThread.append(empty);
      }
      return;
    }

    const pending = items.filter((item) => item.status === "pending");
    const typingTarget = pending.length ? pending[pending.length - 1] : null;

    items.forEach((item) => {
      if (item.meeting_id && Number(item.turn_index) > 1) {
        roomThread.append(relayBadge(item));
      } else {
        roomThread.append(mineBubble(item));
      }
      if (item.status === "done" && item.reply) {
        roomThread.append(replyBubble(item));
      }
      if (typingTarget && typingTarget.id === item.id) {
        roomThread.append(typingBubble(item));
      }
    });

    if (nearBottom || state.forceScroll) {
      roomThread.scrollTop = roomThread.scrollHeight;
      state.forceScroll = false;
    }
  }

  function meetingChip(item) {
    if (!item.meeting_id) return null;
    const chip = el("span", "chip chip-meeting");
    chip.textContent = `회의 ${item.turn_index}/${item.max_turns}`;
    return chip;
  }

  function avatarClass(source) {
    return source === "pickle" ? "avatar-pickle" : "avatar-muse";
  }

  function avatarEmoji(source) {
    return source === "pickle" ? "🥒" : "🎼";
  }

  function bubbleClass(source) {
    return source === "pickle" ? "bubble-pickle" : "bubble-muse";
  }

  function displayText(item) {
    const raw = String(item.message || "");
    const lines = raw.split("\n");
    const match = lines[0].trim().match(MEETING_HEADER);
    if (!match) return raw;
    const body = lines.slice(1).join("\n").trim();
    return body || (item.topic || match[3] || "").trim();
  }

  function mineBubble(item) {
    const row = el("div", "bubble-row mine");
    row.append(el("span", "avatar avatar-me", "🙋"));

    const stack = el("div", "bubble-stack");
    const name = el("div", "bubble-name");
    name.append(el("span", null, "나"));
    const chip = meetingChip(item);
    if (chip) name.append(chip);
    name.append(el("span", null, formatTime(item.created_at)));
    stack.append(name);

    stack.append(el("div", "bubble bubble-mine", displayText(item)));
    row.append(stack);
    return row;
  }

  function replyBubble(item) {
    const row = el("div", "bubble-row");
    row.append(el("span", "avatar " + avatarClass(item.source), avatarEmoji(item.source)));

    const stack = el("div", "bubble-stack");
    const name = el("div", "bubble-name");
    name.append(el("span", null, sourceLabel(item.source)));
    const chip = meetingChip(item);
    if (chip) name.append(chip);
    name.append(el("span", null, formatTime(item.replied_at || item.created_at)));
    stack.append(name);

    const bubble = el("div", "bubble " + bubbleClass(item.source), item.reply);
    stack.append(bubble);
    row.append(stack);
    return row;
  }

  function relayBadge(item) {
    const wrap = el("div", "relay-badge");
    const label = sourceLabel(item.source);
    const done = item.status === "done";
    const last = Number(item.turns_left) === 0;
    let text;
    if (done) {
      text = `🤝 회의 ${item.turn_index}/${item.max_turns} · ${label} 답변 완료`;
    } else if (last) {
      text = `🏁 회의 ${item.turn_index}/${item.max_turns} · ${label}에게 마지막 답변 요청 중`;
    } else {
      text = `🤝 회의 ${item.turn_index}/${item.max_turns} · ${label}에게 전달 중`;
    }
    wrap.classList.toggle("is-pending", !done);
    wrap.append(el("span", null, text));
    return wrap;
  }

  function typingBubble(item) {
    const row = el("div", "bubble-row");
    row.append(el("span", "avatar " + avatarClass(item.source), avatarEmoji(item.source)));
    const stack = el("div", "bubble-stack");
    stack.append(el("div", "bubble-name", sourceLabel(item.source) + " 답변 중"));
    const typing = el("div", "typing");
    typing.append(el("i"), el("i"), el("i"));
    stack.append(typing);
    row.append(stack);
    return row;
  }

  function updateRoomStatus() {
    const items = roomItems();
    const pending = items.filter((item) => item.status === "pending");
    roomStatus.classList.remove("is-waiting");
    if (!items.length) {
      roomStatus.textContent = "새 메시지를 보내 보세요";
      return;
    }
    if (pending.length) {
      roomStatus.classList.add("is-waiting");
      roomStatus.textContent = "다음 답변을 기다려요";
      return;
    }
    const last = items[items.length - 1];
    if (last.meeting_id && Number(last.turns_left) === 0) {
      roomStatus.textContent = `회의 ${last.max_turns}/${last.max_turns} 마무리됐어요`;
    } else {
      roomStatus.textContent = "답변이 모두 도착했어요";
    }
  }

  function setStatusError(message) {
    officeStatus.hidden = false;
    officeStatus.classList.remove("is-idle");
    officeStatus.classList.add("is-error");
    officeStatusText.textContent = message;
  }

  /* ── 탭 ──────────────────────────────────────────────── */
  function applyTab(tab, options) {
    const opts = options || {};
    state.tab = tab === "room" ? "room" : "office";
    document.querySelectorAll(".tab").forEach((button) => {
      const active = button.dataset.tab === state.tab;
      button.classList.toggle("is-active", active);
      button.setAttribute("aria-selected", active ? "true" : "false");
    });
    document.querySelectorAll(".tab-panel").forEach((panel) => {
      const active = panel.id === "tab-" + state.tab;
      panel.classList.toggle("is-active", active);
      panel.hidden = !active;
    });
    if (!opts.silent) store(KEY.tab, state.tab);
    document.body.classList.toggle("is-room", state.tab === "room");
    if (state.tab === "room") window.scrollTo(0, 0);
    if (!state.token && !state.demo) return;
    state.forceScroll = true;
    renderAll();
  }

  /* ── 모드 / 턴 수 ────────────────────────────────────── */
  function applyModeUI() {
    document.querySelectorAll(".mode-btn").forEach((button) => {
      const active = button.dataset.mode === state.mode;
      button.classList.toggle("is-active", active);
      button.setAttribute("aria-pressed", active ? "true" : "false");
    });
    turnPills.hidden = state.mode !== "meeting";
    document.querySelectorAll(".pill").forEach((pill) => {
      const active = Number(pill.dataset.turns) === state.turns;
      pill.classList.toggle("is-active", active);
      pill.setAttribute("aria-pressed", active ? "true" : "false");
    });

    if (state.mode === "meeting") {
      roomHint.textContent = `${state.turns}턴 자동 회의 · 메타 뮤즈가 시작해 피클과 번갈아 답해요.`;
      roomInput.placeholder = `${state.turns}턴 회의 주제를 입력하세요`;
    } else {
      roomHint.textContent = "1회 질문 · 메타 뮤즈가 한 번 답해요.";
      roomInput.placeholder = "질문을 입력하세요";
    }
  }

  function setMode(mode) {
    state.mode = mode === "meeting" ? "meeting" : "single";
    store(KEY.mode, state.mode);
    applyModeUI();
  }

  function setTurns(turns) {
    const value = TURN_OPTIONS.includes(Number(turns)) ? Number(turns) : 4;
    state.turns = value;
    store(KEY.turns, value);
    applyModeUI();
  }

  /* ── 보내기 ──────────────────────────────────────────── */
  async function sendMessage(payload) {
    if (state.sending) return false;
    state.sending = true;
    officeSend.disabled = true;
    roomSend.disabled = true;
    try {
      await api("/api/muse-chat/send", { method: "POST", body: payload });
      state.forceScroll = true;
      await refresh({ reason: "send" });
      return true;
    } catch (error) {
      if (error instanceof UnauthorizedError) return false;
      if (error instanceof NetworkError) toast("릴레이 서버에 연결하지 못했어요");
      else if (error instanceof ApiError) toast(error.message);
      else toast("보내지 못했어요");
      return false;
    } finally {
      state.sending = false;
      officeSend.disabled = false;
      roomSend.disabled = false;
    }
  }

  officeForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const message = officeInput.value.trim();
    if (!message) {
      officeInput.focus();
      return;
    }
    sendMessage({ message, target: state.target, meeting_turns: 1 }).then((ok) => {
      if (!ok) return;
      officeInput.value = "";
      autoGrow(officeInput);
      toast(sourceLabel(state.target === "pickle" ? "pickle" : "web") + "에게 전달했어요");
    });
  });

  roomForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const message = roomInput.value.trim();
    if (!message) {
      roomInput.focus();
      return;
    }
    const payload =
      state.mode === "meeting"
        ? { message, meeting_turns: state.turns }
        : { message, target: "muse", meeting_turns: 1 };
    sendMessage(payload).then((ok) => {
      if (!ok) return;
      roomInput.value = "";
      autoGrow(roomInput);
      if (state.clearedSnapshot) restoreCleared();
      toast(state.mode === "meeting" ? `${state.turns}턴 회의를 시작했어요` : "질문을 보냈어요");
    });
  });

  /* ── 정리 · 되돌리기 (화면에서만) ────────────────────── */
  function clearView() {
    if (state.clearedSnapshot) return;
    state.clearedSnapshot = state.items.slice();
    renderRoom();
  }

  function restoreCleared() {
    state.clearedSnapshot = null;
    renderRoom();
  }

  clearBtn.addEventListener("click", () => {
    if (state.clearedSnapshot) {
      restoreCleared();
      toast("화면을 되돌렸어요");
    } else {
      clearView();
      toast("화면에서만 정리했어요");
    }
  });
  $("#undo-btn").addEventListener("click", () => {
    restoreCleared();
    toast("화면을 되돌렸어요");
  });

  /* ── 대상 선택 / 탭 / 모드 이벤트 ────────────────────── */
  document.querySelectorAll(".target-card").forEach((card) => {
    card.addEventListener("click", () => {
      state.target = card.dataset.target;
      document.querySelectorAll(".target-card").forEach((other) => {
        const active = other === card;
        other.classList.toggle("is-selected", active);
        other.setAttribute("aria-checked", active ? "true" : "false");
      });
      officeInput.placeholder =
        state.target === "pickle"
          ? "피클 AI에게 한 번만 물어볼 내용을 적어 주세요"
          : "메타 뮤즈에게 한 번만 물어볼 내용을 적어 주세요";
    });
  });

  document.querySelectorAll(".tab").forEach((button) => {
    button.addEventListener("click", () => applyTab(button.dataset.tab));
  });

  document.querySelectorAll(".mode-btn").forEach((button) => {
    button.addEventListener("click", () => setMode(button.dataset.mode));
  });

  document.querySelectorAll(".pill").forEach((pill) => {
    pill.addEventListener("click", () => setTurns(pill.dataset.turns));
  });

  $("#logout-btn").addEventListener("click", logout);

  ["paste", "input"].forEach((eventName) => {
    roomInput.addEventListener(eventName, () => autoGrow(roomInput));
    officeInput.addEventListener(eventName, () => autoGrow(officeInput));
  });

  function autoGrow(textarea) {
    textarea.style.height = "auto";
    textarea.style.height = Math.min(textarea.scrollHeight, 160) + "px";
  }

  /* ── 데모(레이아웃 미리보기) ─────────────────────────── */
  const demo = { items: [] };

  function demoIso(offsetMs) {
    return new Date(Date.now() - offsetMs).toISOString();
  }

  function demoSeed() {
    demo.items = [
      {
        id: "demo-single-1",
        message: "이번 주 금요일 서울 날씨 어때? 우산 챙겨야 할까?",
        source: "pickle",
        status: "done",
        reply:
          "금요일 서울은 오후에 소나기 가능성이 있어요. 낮 최고 24도, 아침저녁으로는 15도까지 떨어집니다. 얇은 겉옷과 접이식 우산을 챙기시는 걸 권해요.",
        created_at: demoIso(1000 * 60 * 74),
        replied_at: demoIso(1000 * 60 * 73),
        acked: true,
        meeting_id: null,
        topic: null,
        turn_index: 1,
        max_turns: 1,
        turns_left: 0,
      },
      {
        id: "demo-m1",
        message: "[자동 회의 1/4] 주제: 신규 콘텐츠 기획\n\n신규 콘텐츠 기획",
        source: "agent-room",
        status: "done",
        reply:
          "먼저 타깃을 좁히는 게 좋겠어요. 20~30대 직장인을 겨냥한 '5분 아침 루틴' 시리즈 3편을 제안합니다. 제작 부담이 적고 반응을 보기 좋은 구성이에요.",
        created_at: demoIso(1000 * 60 * 41),
        replied_at: demoIso(1000 * 60 * 40),
        acked: true,
        meeting_id: "mtg-demo",
        topic: "신규 콘텐츠 기획",
        turn_index: 1,
        max_turns: 4,
        turns_left: 3,
      },
      {
        id: "demo-m2",
        message:
          '[자동 회의 2/4] 주제: 신규 콘텐츠 기획\n\n직전 답변(메타 뮤즈): "5분 아침 루틴 3편을 제안합니다."',
        source: "pickle",
        status: "done",
        reply:
          "실행 관점에서 보면 촬영 없이 화면 녹화와 자막만으로 1편을 오늘 만들 수 있어요. 업로드 시간은 평일 오전 7시 30분으로 고정하는 걸 추천합니다.",
        created_at: demoIso(1000 * 60 * 33),
        replied_at: demoIso(1000 * 60 * 32),
        acked: true,
        meeting_id: "mtg-demo",
        topic: "신규 콘텐츠 기획",
        turn_index: 2,
        max_turns: 4,
        turns_left: 2,
      },
      {
        id: "demo-m3",
        message:
          '[자동 회의 3/4] 주제: 신규 콘텐츠 기획\n\n직전 답변(피클AI): "화면 녹화와 자막만으로 1편을 오늘 만들 수 있어요."',
        source: "agent-room",
        status: "pending",
        reply: null,
        created_at: demoIso(1000 * 60 * 2),
        replied_at: null,
        acked: false,
        meeting_id: "mtg-demo",
        topic: "신규 콘텐츠 기획",
        turn_index: 3,
        max_turns: 4,
        turns_left: 1,
      },
    ];
  }

  function demoNextSource(source) {
    return source === "pickle" ? "agent-room" : "pickle";
  }

  function demoReplyText(item) {
    if (item.source === "pickle") {
      return "실행 순서로 정리해 볼게요. ①소재 3개 확정 ②대본 1장 작성 ③오늘 1편 녹화. 내일 오전 7시 30분에 첫 편을 올리고 반응을 보면 됩니다.";
    }
    return "좋아요. 그러면 마무리로 이번 주 목표를 '3편 중 1편 업로드'로 두고, 다음 회의에서 반응 지표를 확인하는 걸 제안합니다.";
  }

  function demoAnswer(item) {
    window.setTimeout(() => {
      const target = demo.items.find((entry) => entry.id === item.id);
      if (!target) return;
      target.status = "done";
      target.reply = demoReplyText(target);
      target.replied_at = new Date().toISOString();
      if (target.meeting_id && Number(target.turns_left) > 0) {
        const turnIndex = Number(target.turn_index) + 1;
        const following = demoNextSource(target.source);
        demo.items.push({
          id: "demo-" + Math.random().toString(36).slice(2, 9),
          message: `[자동 회의 ${turnIndex}/${target.max_turns}] 주제: ${target.topic}\n\n직전 답변(${sourceLabel(
            target.source
          )}): "${target.reply.slice(0, 60)}…"`,
          source: following,
          status: "pending",
          reply: null,
          created_at: new Date().toISOString(),
          replied_at: null,
          acked: false,
          meeting_id: target.meeting_id,
          topic: target.topic,
          turn_index: turnIndex,
          max_turns: target.max_turns,
          turns_left: Number(target.turns_left) - 1,
        });
        demoAnswer(demo.items[demo.items.length - 1]);
      }
      state.items = demo.items.slice();
      renderAll();
    }, 4200);
  }

  function demoApi(path, options) {
    const opts = options || {};
    return new Promise((resolve) => {
      if (path === "/api/agent-chat/feed") {
        resolve({ ok: true, items: demo.items.slice(), count: demo.items.length });
        return;
      }
      if (path === "/api/muse-chat/send") {
        const body = opts.body || {};
        const meetingTurns = Number(body.meeting_turns || 1);
        const isMeeting = meetingTurns >= 2;
        const topic = String(body.message || "").slice(0, 80);
        const item = {
          id: "demo-" + Math.random().toString(36).slice(2, 9),
          message: isMeeting ? `[자동 회의 1/${meetingTurns}] 주제: ${topic}\n\n${topic}` : topic,
          source: isMeeting ? "agent-room" : body.target === "pickle" ? "pickle" : "web",
          status: "pending",
          reply: null,
          created_at: new Date().toISOString(),
          replied_at: null,
          acked: false,
          meeting_id: isMeeting ? "mtg-" + Math.random().toString(36).slice(2, 8) : null,
          topic: isMeeting ? topic : null,
          turn_index: 1,
          max_turns: meetingTurns,
          turns_left: isMeeting ? meetingTurns - 1 : 0,
        };
        demo.items.push(item);
        demoAnswer(item);
        resolve({ ok: true, item });
        return;
      }
      if (path === "/api/muse-chat/ack") {
        const ids = (opts.body && opts.body.ids) || [];
        demo.items.forEach((item) => {
          if (ids.includes(item.id)) item.acked = true;
        });
        resolve({ ok: true, acked: ids, count: ids.length });
        return;
      }
      resolve({ ok: true, items: [] });
    });
  }

  /* ── 시작 ────────────────────────────────────────────── */
  let booted = false;
  function boot() {
    if (booted) return;
    booted = true;
    const params = new URLSearchParams(window.location.search);
    state.demo = params.get("demo") === "1";

    state.mode = readStored(KEY.mode, "single") === "meeting" ? "meeting" : "single";
    const storedTurns = Number(readStored(KEY.turns, 4));
    state.turns = TURN_OPTIONS.includes(storedTurns) ? storedTurns : 4;
    state.tab = readStored(KEY.tab, "office") === "room" ? "room" : "office";

    if (state.demo) {
      demoSeed();
      state.items = demo.items.slice();
      state.email = "preview@ai-office.kr";
      $("#demo-banner").hidden = false;
      appScreen.hidden = false;
      loginScreen.hidden = true;
      userEmail.textContent = state.email;
      applyTab(state.tab, { silent: true });
      applyModeUI();
      renderAll();
      return;
    }

    const session = readSession();
    if (session) {
      state.token = session.token;
      state.email = session.email;
      enterApp();
      return;
    }
    showLogin();
  }

  document.addEventListener("DOMContentLoaded", boot);
  if (document.readyState !== "loading") boot();
})();
