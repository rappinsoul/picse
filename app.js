/* ═══════════════════════════════════════════════════════════════
   AI 비서실 · app.js
   - Google 로그인 게이트(GIS) → 세션 토큰은 sessionStorage 에만
   - 탭1 비서실 지시: 대상 선택 → 1회 질문, 25초 폴링, 표시 즉시 ack
   - 탭2 에이전트 채팅방: 28초 피드 동기화, 3인 말풍선, 회의 배지
   - 프런트엔드에는 공개 설정만. 비밀 키는 절대 넣지 않습니다.
   ═══════════════════════════════════════════════════════════════ */
(function () {
  "use strict";

  const CFG = window.OFFICE_CONFIG || {};
  const BASE = String(CFG.RELAY_BASE_URL || "").replace(/\/+$/, "");
  const CLIENT_ID = String(CFG.GOOGLE_CLIENT_ID || "");
  const TURN_OPTIONS =
    Array.isArray(CFG.MEETING_TURN_OPTIONS) && CFG.MEETING_TURN_OPTIONS.length
      ? CFG.MEETING_TURN_OPTIONS.slice()
      : [4, 6, 8];
  const DEFAULT_TURNS =
    Number(CFG.DEFAULT_MEETING_TURNS) && TURN_OPTIONS.indexOf(Number(CFG.DEFAULT_MEETING_TURNS)) >= 0
      ? Number(CFG.DEFAULT_MEETING_TURNS)
      : TURN_OPTIONS[0];
  const POLL_BRIEF_MS = Number(CFG.POLL_BRIEF_MS) || 25000;
  const POLL_FEED_MS = Number(CFG.POLL_FEED_MS) || 28000;

  const KEY_SESSION = "ai_office_session";
  const KEY_EMAIL = "ai_office_email";
  const KEY_TURNS = "ai_office_meeting_turns";
  const KEY_MODE = "ai_office_mode";

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.prototype.slice.call(document.querySelectorAll(sel));

  const el = {
    loginView: $("#login-view"),
    appView: $("#app-view"),
    loginError: $("#login-error"),
    configWarning: $("#config-warning"),
    gsiSlot: $("#g_id_signin"),
    gsiFallback: $("#gsi-fallback"),
    userEmail: $("#user-email"),
    logout: $("#logout-btn"),
    tabs: $$(".tab"),
    panels: { brief: $("#panel-brief"), room: $("#panel-room") },
    targetSeg: $("#target-seg"),
    briefInput: $("#brief-input"),
    briefSend: $("#brief-send"),
    briefHint: $("#brief-hint"),
    inboxTitle: $("#inbox-title"),
    inboxList: $("#inbox-list"),
    inboxRefresh: $("#inbox-refresh"),
    modeSeg: $("#mode-seg"),
    turnPills: $("#turn-pills"),
    roomHint: $("#room-hint"),
    btnClear: $("#btn-clear"),
    btnUndo: $("#btn-undo"),
    chatScroll: $("#chat-scroll"),
    chatList: $("#chat-list"),
    roomForm: $("#room-form"),
    roomInput: $("#room-input"),
    roomSend: $("#room-send"),
    roomStatus: $("#room-status"),
    toast: $("#toast")
  };

  class ApiError extends Error {
    constructor(status, message, data) {
      super(message || "요청에 실패했습니다.");
      this.status = status;
      this.data = data || null;
    }
  }

  const state = {
    token: sessionStorage.getItem(KEY_SESSION) || "",
    email: sessionStorage.getItem(KEY_EMAIL) || "",
    tab: "brief",
    target: "pickle",
    mode: sessionStorage.getItem(KEY_MODE) === "meeting" ? "meeting" : "single",
    turns: (function () {
      const saved = Number(sessionStorage.getItem(KEY_TURNS));
      return TURN_OPTIONS.indexOf(saved) >= 0 ? saved : DEFAULT_TURNS;
    })(),
    feed: [],
    inbox: [],
    ackedIds: new Set(),
    clearedBeforeSeq: 0,
    pollTimer: null,
    lastFeedAt: null,
    sending: false,
    gsiReady: false,
    startedAt: Date.now()
  };

  /* ─────────────────────────── 공통 유틸 ─────────────────────────── */

  function fmtTime(value) {
    if (!value) return "";
    const d = value instanceof Date ? value : new Date(value);
    if (isNaN(d.getTime())) return "";
    return d.toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit", hour12: false });
  }

  function speakerOf(item) {
    return item && item.source === "pickle" ? "pickle" : "muse";
  }
  function speakerName(kind) {
    return kind === "pickle" ? "피클AI" : "뮤즈";
  }
  function speakerIcon(kind) {
    return kind === "pickle" ? "🥒" : "🎨";
  }

  function el2(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function showToast(message, type) {
    el.toast.textContent = message;
    el.toast.className = "toast" + (type === "error" ? " error" : "");
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => {
      el.toast.className = "toast hidden";
    }, 2800);
  }

  function extractMessage(data) {
    if (!data) return "";
    const d = data.detail !== undefined ? data.detail : data;
    if (typeof d === "string") return d;
    if (Array.isArray(d)) {
      const first = d[0];
      if (first && typeof first === "object") return first.msg || "";
      return String(first || "");
    }
    if (d && typeof d === "object") return d.message || d.error || "";
    return "";
  }

  /* ─────────────────────────── API ─────────────────────────── */

  async function api(path, options) {
    const opts = options || {};
    if (!BASE) throw new ApiError(0, "config.js 의 RELAY_BASE_URL 이 비어 있습니다.");
    const headers = { Accept: "application/json" };
    if (state.token) headers.Authorization = "Bearer " + state.token;
    if (opts.body !== undefined) headers["Content-Type"] = "application/json";

    let res;
    try {
      res = await fetch(BASE + path, {
        method: opts.method || "GET",
        headers: headers,
        body: opts.body === undefined ? undefined : JSON.stringify(opts.body),
        cache: "no-store"
      });
    } catch (err) {
      throw new ApiError(0, "서버에 연결하지 못했습니다. 주소와 네트워크를 확인해 주세요.");
    }

    let data = null;
    try {
      data = await res.json();
    } catch (err) {
      data = null;
    }

    if (res.status === 401 && !opts.noLogout) {
      forceLogout("세션이 만료되었습니다. 다시 로그인해 주세요.");
      throw new ApiError(401, "세션이 만료되었습니다.");
    }
    if (!res.ok) {
      throw new ApiError(res.status, extractMessage(data) || "요청 실패 (" + res.status + ")", data);
    }
    return data || {};
  }

  /* ─────────────────────────── 로그인 ─────────────────────────── */

  function configProblems() {
    const problems = [];
    if (!BASE) problems.push("RELAY_BASE_URL");
    if (!CLIENT_ID || /YOUR_GOOGLE_CLIENT_ID/i.test(CLIENT_ID)) problems.push("GOOGLE_CLIENT_ID");
    return problems;
  }

  function showConfigWarning() {
    const problems = configProblems();
    if (!problems.length) {
      el.configWarning.classList.add("hidden");
      return;
    }
    el.configWarning.textContent =
      "config.js 설정이 필요합니다: " + problems.join(", ") +
      ". 값을 채운 뒤 새로고침해 주세요. (비밀 키는 이 파일에 넣지 않습니다.)";
    el.configWarning.classList.remove("hidden");
  }

  function showLoginError(message) {
    if (!message) {
      el.loginError.classList.add("hidden");
      el.loginError.textContent = "";
      return;
    }
    el.loginError.textContent = message;
    el.loginError.classList.remove("hidden");
  }

  function initGoogle() {
    showConfigWarning();
    const problems = configProblems();
    if (problems.length) {
      /* 설정이 없으면 GIS 가 그릴 것이 없으므로 빈 자리를 남기지 않는다. */
      el.gsiSlot.parentElement.classList.add("hidden");
      if (problems.indexOf("GOOGLE_CLIENT_ID") >= 0) {
        el.gsiFallback.classList.add("hidden");
        return;
      }
    } else {
      el.gsiSlot.parentElement.classList.remove("hidden");
    }

    let tries = 0;
    const waitForLib = function () {
      if (window.google && window.google.accounts && window.google.accounts.id) {
        renderGoogleButton();
        return;
      }
      tries += 1;
      if (tries > 40) {
        el.gsiFallback.classList.remove("hidden");
        el.gsiFallback.textContent = "Google 로그인을 불러오지 못했습니다. 새로고침해 주세요.";
        return;
      }
      setTimeout(waitForLib, 250);
    };
    waitForLib();
  }

  function renderGoogleButton() {
    try {
      window.google.accounts.id.initialize({
        client_id: CLIENT_ID,
        callback: onGoogleCredential,
        auto_select: false,
        cancel_on_tap_outside: true,
        ux_mode: "popup",
        itp_support: true
      });
      window.google.accounts.id.renderButton(el.gsiSlot, {
        type: "standard",
        theme: "outline",
        size: "large",
        text: "signin_with",
        shape: "pill",
        logo_alignment: "left",
        locale: "ko",
        width: 300
      });
      el.gsiFallback.classList.add("hidden");
      state.gsiReady = true;
    } catch (err) {
      el.gsiSlot.parentElement.classList.add("hidden");
      el.gsiFallback.classList.remove("hidden");
    }
  }

  async function onGoogleCredential(response) {
    if (!response || !response.credential) return;
    showLoginError("");
    const btn = el.gsiFallback;
    btn.disabled = true;
    try {
      const data = await api("/api/auth/google", {
        method: "POST",
        body: { credential: response.credential },
        noLogout: true
      });
      setSession(data.session_token, data.email);
      await enterApp();
    } catch (err) {
      showLoginError(err.message || "로그인에 실패했습니다.");
    } finally {
      btn.disabled = false;
    }
  }

  function setSession(token, email) {
    state.token = token || "";
    state.email = email || "";
    if (state.token) sessionStorage.setItem(KEY_SESSION, state.token);
    if (state.email) sessionStorage.setItem(KEY_EMAIL, state.email);
  }

  function clearSession() {
    state.token = "";
    state.email = "";
    sessionStorage.removeItem(KEY_SESSION);
    sessionStorage.removeItem(KEY_EMAIL);
  }

  function showLogin() {
    el.appView.classList.add("hidden");
    el.loginView.classList.remove("hidden");
  }

  async function enterApp() {
    el.loginView.classList.add("hidden");
    el.appView.classList.remove("hidden");
    el.userEmail.textContent = state.email || "로그인됨";
    el.userEmail.title = state.email || "";
    showLoginError("");
    switchTab(state.tab, { silent: true });
    await Promise.all([loadBrief().catch(handleLoadError), loadFeed().catch(handleLoadError)]);
    restartTimers();
  }

  function forceLogout(message) {
    const wasLoggedIn = !!state.token;
    clearSession();
    stopTimers();
    state.feed = [];
    state.inbox = [];
    state.ackedIds.clear();
    showLogin();
    showLoginError(message || "");
    if (wasLoggedIn) {
      try {
        if (window.google && window.google.accounts && window.google.accounts.id) {
          window.google.accounts.id.disableAutoSelect();
        }
      } catch (err) {
        /* ignore */
      }
    }
    showConfigWarning();
  }

  async function logout() {
    try {
      if (window.google && window.google.accounts && window.google.accounts.id) {
        window.google.accounts.id.disableAutoSelect();
      }
    } catch (err) {
      /* ignore */
    }
    clearSession();
    stopTimers();
    state.feed = [];
    state.inbox = [];
    state.ackedIds.clear();
    showLogin();
    showLoginError("로그아웃했습니다.");
    showConfigWarning();
  }

  async function verifySession() {
    try {
      await api("/api/muse-chat/replies?limit=1", { noLogout: true });
      return true;
    } catch (err) {
      if (err.status === 401) {
        clearSession();
        return false;
      }
      return true; // network hiccup: keep the session and retry in the UI
    }
  }

  /* ──────────────────── 탭 전환 / 폴링 ──────────────────── */

  function switchTab(name, options) {
    const opts = options || {};
    state.tab = name === "room" ? "room" : "brief";
    el.tabs.forEach(function (tab) {
      const active = tab.dataset.tab === state.tab;
      tab.classList.toggle("active", active);
      tab.setAttribute("aria-selected", active ? "true" : "false");
    });
    Object.keys(el.panels).forEach(function (key) {
      const panel = el.panels[key];
      const active = key === state.tab;
      panel.classList.toggle("active", active);
      if (active) panel.removeAttribute("hidden");
      else panel.setAttribute("hidden", "");
    });
    if (!opts.silent) {
      restartTimers();
      if (state.tab === "brief") loadBrief().catch(handleLoadError);
      else loadFeed().catch(handleLoadError);
    }
  }

  function stopTimers() {
    if (state.pollTimer) clearTimeout(state.pollTimer);
    state.pollTimer = null;
  }

  function restartTimers() {
    stopTimers();
    if (!state.token) return;
    const isBrief = state.tab === "brief";
    const interval = isBrief ? POLL_BRIEF_MS : POLL_FEED_MS;
    const tick = isBrief ? loadBrief : loadFeed;
    const loop = function () {
      if (document.hidden) {
        state.pollTimer = setTimeout(loop, interval);
        return;
      }
      Promise.resolve()
        .then(tick)
        .catch(function () {
          /* keep polling quietly */
        })
        .then(function () {
          state.pollTimer = setTimeout(loop, interval);
        });
    };
    state.pollTimer = setTimeout(loop, interval);
  }

  function handleLoadError(err) {
    if (!err || err.status === 401) return;
    const message = err.message || "불러오지 못했습니다.";
    if (state.tab === "brief") {
      el.inboxList.innerHTML = "";
      el.inboxList.appendChild(el2("div", "empty-state", message));
    } else {
      updateRoomStatus(message);
    }
  }

  /* ──────────────────── 탭 1 · 비서실 지시 ──────────────────── */

  function briefSources() {
    return state.target === "pickle" ? ["pickle"] : ["web", "agent-room"];
  }

  async function loadBrief() {
    const data = await api("/api/muse-chat/replies?status=all&limit=100");
    const wanted = briefSources();
    const items = (data.items || []).filter(function (item) {
      return wanted.indexOf(item.source) >= 0 && !item.meeting_id;
    });
    state.inbox = items.slice().reverse(); // 최신이 위
    renderInbox();
    ackVisiblePending();
  }

  function ackVisiblePending() {
    const ids = state.inbox
      .filter(function (item) {
        return item.status === "pending" && !item.acked && !state.ackedIds.has(item.id);
      })
      .map(function (item) {
        return item.id;
      });
    if (!ids.length) return;
    ids.forEach(function (id) {
      state.ackedIds.add(id);
    });
    api("/api/muse-chat/ack", { method: "POST", body: { ids: ids } }).catch(function () {
      ids.forEach(function (id) {
        state.ackedIds.delete(id);
      });
    });
  }

  function renderInbox() {
    const list = el.inboxList;
    list.innerHTML = "";
    const isPickle = state.target === "pickle";
    el.inboxTitle.textContent = (isPickle ? "피클AI" : "뮤즈") + " 받은 지시";

    if (!state.inbox.length) {
      list.appendChild(
        el2("div", "empty-state", isPickle ? "아직 피클AI에게 맡긴 일이 없습니다." : "아직 뮤즈에게 물어본 것이 없습니다.")
      );
      return;
    }

    state.inbox.forEach(function (item) {
      const kind = speakerOf(item);
      const card = el2("div", "inbox-item");

      const meta = el2("div", "inbox-meta");
      const who = el2("span", "inbox-who");
      const dot = el2("span", "dot");
      dot.style.background = kind === "pickle" ? "#7ecdab" : "#b3a1f5";
      who.appendChild(dot);
      who.appendChild(document.createTextNode(speakerName(kind)));

      const right = el2("span");
      if (item.meeting_id && item.turn_index) {
        right.appendChild(el2("span", "turn-badge", "회의 " + item.turn_index + "/" + item.max_turns));
        right.appendChild(document.createTextNode(" "));
      }
      if (item.status === "pending") {
        right.appendChild(el2("span", "pending-chip", "답변 대기"));
      } else {
        right.appendChild(document.createTextNode(fmtTime(item.replied_at || item.created_at)));
      }
      meta.appendChild(who);
      meta.appendChild(right);
      card.appendChild(meta);

      const qText = item.meeting_id && item.turn_index
        ? parseTurn(item.message).topic
        : item.message || "";
      const q = el2("div", "inbox-q", qText);
      q.addEventListener("click", function () {
        q.classList.toggle("open");
      });
      card.appendChild(q);

      if (item.reply) {
        const a = el2("div", "inbox-a" + (kind === "muse" ? " muse" : ""), item.reply);
        card.appendChild(a);
      }
      list.appendChild(card);
    });
  }

  async function sendBrief() {
    const text = el.briefInput.value.trim();
    if (!text || state.sending) return;
    state.sending = true;
    el.briefSend.disabled = true;
    el.briefSend.textContent = "보내는 중";
    try {
      const source = state.target === "pickle" ? "pickle" : "web";
      await api("/api/muse-chat/send", {
        method: "POST",
        body: { message: text, source: source, meeting_turns: 1 }
      });
      el.briefInput.value = "";
      autoGrow(el.briefInput);
      showToast((source === "pickle" ? "피클AI" : "뮤즈") + "에게 전달했습니다.");
      await loadBrief();
    } catch (err) {
      showToast(err.message || "전달하지 못했습니다.", "error");
    } finally {
      state.sending = false;
      el.briefSend.disabled = false;
      el.briefSend.textContent = "보내기";
    }
  }

  /* ──────────────────── 탭 2 · 에이전트 채팅방 ──────────────────── */

  async function loadFeed() {
    const data = await api("/api/agent-chat/feed?limit=100");
    state.feed = data.items || [];
    state.lastFeedAt = new Date();
    renderChat();
    updateRoomStatus();
  }

  function parseTurn(message) {
    const text = String(message || "");
    const match = text.match(/^\[자동 회의\s*\d+\s*\/\s*\d+\]\s*([^\n]*)\n?/);
    if (!match) return { topic: text, body: "" };
    const topic = (match[1] || "").trim() || "자동 회의";
    let rest = text.slice(match[0].length).trim();
    rest = rest.replace(/^\[지시\]\s*/, "");
    return { topic: topic, body: rest };
  }

  function nearBottom() {
    const box = el.chatScroll;
    return box.scrollHeight - box.scrollTop - box.clientHeight < 80;
  }

  function renderChat() {
    const stick = nearBottom() || !state.clearedBeforeSeq;
    const list = el.chatList;
    list.innerHTML = "";

    const visible = state.feed.filter(function (item) {
      return (item.seq || 0) > state.clearedBeforeSeq;
    });

    if (!visible.length) {
      list.appendChild(
        el2(
          "div",
          "empty-state",
          state.clearedBeforeSeq
            ? "화면을 정리했습니다. ‘되돌리기’로 다시 볼 수 있어요."
            : "아직 대화가 없습니다. 아래에 첫 질문을 남겨 보세요."
        )
      );
      if (stick) el.chatScroll.scrollTop = el.chatScroll.scrollHeight;
      return;
    }

    visible.forEach(function (item) {
      const kind = speakerOf(item);
      const isMeeting = !!item.meeting_id;
      const turn = Number(item.turn_index) || 0;

      if (isMeeting && turn === 1) {
        const parsed = parseTurn(item.message);
        list.appendChild(myBubble(parsed.topic, parsed.body, item));
      } else if (isMeeting && turn >= 2) {
        list.appendChild(relayBadge(item, kind));
      } else {
        list.appendChild(myBubble(item.message || "", "", item));
      }

      if (item.reply) {
        list.appendChild(theirBubble(item.reply, kind, item));
      }
    });

    if (stick) {
      el.chatScroll.scrollTop = el.chatScroll.scrollHeight;
    }
  }

  function turnBadge(item) {
    if (!item.meeting_id || !item.turn_index) return null;
    return el2("span", "turn-badge", "회의 " + item.turn_index + "/" + item.max_turns);
  }

  function myBubble(title, detail, item) {
    const wrap = el2("div", "msg me");
    const inner = el2("div", "bubble-wrap");
    const who = el2("div", "who");
    const badge = turnBadge(item);
    if (badge) who.appendChild(badge);
    who.appendChild(document.createTextNode(fmtTime(item.created_at)));
    inner.appendChild(who);

    const bubble = el2("div", "bubble me");
    if (detail && detail !== title) {
      bubble.appendChild(el2("div", "bubble-title", title || "자동 회의"));
      bubble.appendChild(el2("div", "bubble-detail", detail));
    } else {
      bubble.textContent = title || "";
    }
    inner.appendChild(bubble);
    wrap.appendChild(inner);
    return wrap;
  }

  function theirBubble(text, kind, item) {
    const wrap = el2("div", "msg");
    wrap.appendChild(el2("div", "avatar " + kind, speakerIcon(kind)));

    const inner = el2("div", "bubble-wrap");
    const who = el2("div", "who");
    who.appendChild(el2("strong", "", speakerName(kind)));
    const badge = turnBadge(item);
    if (badge) who.appendChild(badge);
    who.appendChild(document.createTextNode(fmtTime(item.replied_at || item.created_at)));
    inner.appendChild(who);
    inner.appendChild(el2("div", "bubble " + kind, text));
    wrap.appendChild(inner);
    return wrap;
  }

  function relayBadge(item, kind) {
    const turn = Number(item.turn_index) || 0;
    const max = Number(item.max_turns) || 0;
    return el2(
      "div",
      "relay-badge",
      "🤝 회의 " + turn + "/" + max + " · " + speakerName(kind) + "에게 전달 중"
    );
  }

  function updateRoomStatus(override) {
    if (override) {
      el.roomStatus.textContent = override;
      el.roomStatus.classList.remove("waiting-text");
      return;
    }
    const last = state.feed[state.feed.length - 1];
    const stamp = state.lastFeedAt ? "마지막 확인 " + fmtTime(state.lastFeedAt) : "확인 중…";
    if (last && last.status === "pending") {
      const kind = speakerOf(last);
      const turn = last.meeting_id ? "회의 " + last.turn_index + "/" + last.max_turns + " · " : "";
      el.roomStatus.textContent = turn + speakerName(kind) + " · 다음 답변을 기다려요";
      el.roomStatus.classList.add("waiting-text");
      return;
    }
    if (last && last.meeting_id && Number(last.turns_left) === 0 && Number(last.max_turns) > 1) {
      el.roomStatus.textContent = "회의 " + last.max_turns + "턴이 끝났습니다 · " + stamp;
      el.roomStatus.classList.remove("waiting-text");
      return;
    }
    el.roomStatus.textContent = stamp + " · " + Math.round(POLL_FEED_MS / 1000) + "초마다 자동 확인";
    el.roomStatus.classList.remove("waiting-text");
  }

  function syncModeUI() {
    $$("#mode-seg .seg-btn").forEach(function (btn) {
      btn.classList.toggle("active", btn.dataset.mode === state.mode);
    });
    el.turnPills.classList.toggle("hidden", state.mode !== "meeting");
    $$("#turn-pills .pill").forEach(function (btn) {
      btn.classList.toggle("active", Number(btn.dataset.turns) === state.turns);
    });

    const isMeeting = state.mode === "meeting";
    if (isMeeting) {
      el.roomHint.textContent =
        state.turns + "턴 회의 · 뮤즈가 먼저 답하고 피클AI에게 넘깁니다. 보통 " +
        Math.round(state.turns * 2.5) + "분쯤 걸립니다.";
      el.roomInput.placeholder = state.turns + "턴 회의 안건을 적어 주세요";
    } else {
      el.roomHint.textContent = "뮤즈에게 한 번만 물어봅니다.";
      el.roomInput.placeholder = "뮤즈에게 한 번만 물어보기";
    }
  }

  function setMode(mode) {
    state.mode = mode === "meeting" ? "meeting" : "single";
    sessionStorage.setItem(KEY_MODE, state.mode);
    syncModeUI();
  }

  function setTurns(turns) {
    const value = Number(turns);
    if (TURN_OPTIONS.indexOf(value) < 0) return;
    state.turns = value;
    sessionStorage.setItem(KEY_TURNS, String(value));
    syncModeUI();
  }

  async function sendRoom() {
    const text = el.roomInput.value.trim();
    if (!text || state.sending) return;
    state.sending = true;
    el.roomSend.disabled = true;
    try {
      const meeting = state.mode === "meeting";
      const payload = {
        message: text,
        source: "web",
        meeting_turns: meeting ? state.turns : 1
      };
      if (meeting) payload.topic = text.split("\n")[0].slice(0, 80);
      await api("/api/muse-chat/send", { method: "POST", body: payload });
      el.roomInput.value = "";
      autoGrow(el.roomInput);
      state.clearedBeforeSeq = 0;
      el.btnUndo.classList.add("hidden");
      await loadFeed();
      el.chatScroll.scrollTop = el.chatScroll.scrollHeight;
      showToast(meeting ? state.turns + "턴 회의를 시작했습니다." : "뮤즈에게 전달했습니다.");
    } catch (err) {
      showToast(err.message || "보내지 못했습니다.", "error");
    } finally {
      state.sending = false;
      el.roomSend.disabled = false;
    }
  }

  function clearChatView() {
    const maxSeq = state.feed.reduce(function (acc, item) {
      return Math.max(acc, Number(item.seq) || 0);
    }, 0);
    state.clearedBeforeSeq = maxSeq;
    el.btnUndo.classList.remove("hidden");
    renderChat();
    showToast("화면만 정리했습니다. 서버 기록은 그대로입니다.");
  }

  function undoClear() {
    state.clearedBeforeSeq = 0;
    el.btnUndo.classList.add("hidden");
    renderChat();
    el.chatScroll.scrollTop = el.chatScroll.scrollHeight;
  }

  /* ─────────────────────────── 입력 동작 ─────────────────────────── */

  function autoGrow(node) {
    if (!node) return;
    node.style.height = "auto";
    const max = 128;
    node.style.height = Math.min(node.scrollHeight, max) + "px";
    node.style.overflowY = node.scrollHeight > max ? "auto" : "hidden";
  }

  function bindEvents() {
    el.tabs.forEach(function (tab) {
      tab.addEventListener("click", function () {
        switchTab(tab.dataset.tab);
      });
    });

    el.targetSeg.addEventListener("click", function (event) {
      const btn = event.target.closest(".seg-btn");
      if (!btn) return;
      state.target = btn.dataset.target === "web" ? "web" : "pickle";
      $$("#target-seg .seg-btn").forEach(function (node) {
        node.classList.toggle("active", node === btn);
      });
      el.briefHint.textContent =
        state.target === "pickle"
          ? "실행·브라우저·메일처럼 실제로 처리할 일을 맡깁니다."
          : "기획·카피·아이디어를 물어봅니다.";
      el.briefInput.placeholder =
        state.target === "pickle" ? "피클AI에게 실행을 맡길 일을 적어 주세요." : "뮤즈에게 물어볼 내용을 적어 주세요.";
      loadBrief().catch(handleLoadError);
    });

    el.briefSend.addEventListener("click", sendBrief);
    el.inboxRefresh.addEventListener("click", function () {
      loadBrief().catch(handleLoadError);
      showToast("새로고침했습니다.");
    });

    el.modeSeg.addEventListener("click", function (event) {
      const btn = event.target.closest(".seg-btn");
      if (!btn) return;
      setMode(btn.dataset.mode);
    });
    el.turnPills.addEventListener("click", function (event) {
      const btn = event.target.closest(".pill");
      if (!btn) return;
      setTurns(btn.dataset.turns);
    });

    el.btnClear.addEventListener("click", clearChatView);
    el.btnUndo.addEventListener("click", undoClear);

    el.roomForm.addEventListener("submit", function (event) {
      event.preventDefault();
      sendRoom();
    });

    [el.roomInput, el.briefInput].forEach(function (node) {
      node.addEventListener("input", function () {
        autoGrow(node);
      });
      node.addEventListener("keydown", function (event) {
        if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
          event.preventDefault();
          if (node === el.roomInput) sendRoom();
          else sendBrief();
        }
      });
    });

    el.logout.addEventListener("click", logout);

    el.gsiFallback.addEventListener("click", function () {
      if (window.google && window.google.accounts && window.google.accounts.id) {
        window.google.accounts.id.prompt();
      } else {
        showLoginError("Google 로그인 스크립트를 불러오지 못했습니다. 새로고침하거나 광고 차단기를 확인해 주세요.");
      }
    });

    document.addEventListener("visibilitychange", function () {
      if (document.hidden || !state.token) return;
      if (state.tab === "brief") loadBrief().catch(handleLoadError);
      else loadFeed().catch(handleLoadError);
      restartTimers();
    });
  }

  /* ─────────────────────────── 부트 ─────────────────────────── */

  async function boot() {
    bindEvents();
    syncModeUI();
    showConfigWarning();
    initGoogle();

    if (!state.token) {
      showLogin();
      showLoginError("");
      return;
    }

    el.loginView.classList.add("hidden");
    el.appView.classList.remove("hidden");
    el.userEmail.textContent = state.email || "로그인됨";
    el.userEmail.title = state.email || "";

    const ok = await verifySession();
    if (!ok) {
      showLogin();
      showLoginError("세션이 만료되었습니다. 다시 로그인해 주세요.");
      return;
    }
    await enterApp();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot);
  } else {
    boot();
  }

  // 테스트·디버깅용 최소 노출 (비밀값 없음)
  window.__AI_OFFICE__ = {
    parseTurn: parseTurn,
    state: state,
    switchTab: switchTab
  };
})();
