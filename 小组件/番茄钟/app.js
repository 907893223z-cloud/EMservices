document.addEventListener("DOMContentLoaded", () => {
  const STORAGE_KEYS = {
    todos: "todos",
    timer: "timer",
    notes: "notes",
  };

  // ------- DOM refs -------
  const todoInput = document.getElementById("todo-input");
  const todoAddBtn = document.getElementById("todo-add-btn");
  const todoListEl = document.getElementById("todo-list");

  const timerModeEl = document.getElementById("timer-mode");
  const timerDisplayEl = document.getElementById("timer-display");
  const timerStartBtn = document.getElementById("timer-start-btn");
  const timerPauseBtn = document.getElementById("timer-pause-btn");
  const timerResetBtn = document.getElementById("timer-reset-btn");
  const timerPanel = document.querySelector(".timer-panel");

  const notesInput = document.getElementById("notes-input");
  const notesPreview = document.getElementById("notes-preview");

  // ------- utils -------
  const readStorage = (key, fallback) => {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (err) {
      console.warn("Failed to read localStorage", err);
      return fallback;
    }
  };

  const writeStorage = (key, value) => {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch (err) {
      console.warn("Failed to write localStorage", err);
    }
  };

  const createId = () =>
    typeof crypto !== "undefined" && crypto.randomUUID
      ? crypto.randomUUID()
      : `${Date.now()}-${Math.random().toString(16).slice(2)}`;

  const escapeHtml = (str) =>
    str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");

  // ------- Todos -------
  let todos = [];

  const saveTodos = () => writeStorage(STORAGE_KEYS.todos, todos);

  const renderTodos = () => {
    todoListEl.innerHTML = "";

    if (!todos.length) {
      const empty = document.createElement("li");
      empty.className = "todo__empty";
      empty.textContent = "暂无待办，开始添加吧";
      todoListEl.appendChild(empty);
      return;
    }

    todos.forEach((item, index) => {
      const li = document.createElement("li");
      li.className = "todo__item";
      li.dataset.id = item.id;

      const left = document.createElement("label");
      left.className = "todo__label";

      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.checked = item.done;
      checkbox.addEventListener("change", () => toggleTodo(item.id));

      const text = document.createElement("span");
      text.className = "todo__text";
      text.textContent = item.text;
      if (item.done) text.classList.add("is-done");

      left.appendChild(checkbox);
      left.appendChild(text);

      const actions = document.createElement("div");
      actions.className = "todo__actions";

      const upBtn = document.createElement("button");
      upBtn.type = "button";
      upBtn.className = "todo__move";
      upBtn.textContent = "上移";
      upBtn.disabled = index === 0;
      upBtn.addEventListener("click", () => moveTodo(index, -1));

      const downBtn = document.createElement("button");
      downBtn.type = "button";
      downBtn.className = "todo__move";
      downBtn.textContent = "下移";
      downBtn.disabled = index === todos.length - 1;
      downBtn.addEventListener("click", () => moveTodo(index, 1));

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "todo__delete";
      delBtn.textContent = "删除";
      delBtn.addEventListener("click", () => deleteTodo(item.id));

      li.appendChild(left);
      actions.appendChild(upBtn);
      actions.appendChild(downBtn);
      actions.appendChild(delBtn);
      li.appendChild(actions);
      todoListEl.appendChild(li);
    });
  };

  const addTodo = (rawText) => {
    const text = rawText.trim();
    if (!text) return;

    todos.unshift({
      id: createId(),
      text,
      done: false,
    });
    saveTodos();
    renderTodos();
    todoInput.value = "";
    todoInput.focus();
  };

  const toggleTodo = (id) => {
    todos = todos.map((t) => (t.id === id ? { ...t, done: !t.done } : t));
    saveTodos();
    renderTodos();
  };

  const deleteTodo = (id) => {
    todos = todos.filter((t) => t.id !== id);
    saveTodos();
    renderTodos();
  };

  const moveTodo = (index, delta) => {
    const target = index + delta;
    if (target < 0 || target >= todos.length) return;
    const next = [...todos];
    [next[index], next[target]] = [next[target], next[index]];
    todos = next;
    saveTodos();
    renderTodos();
  };

  const initTodos = () => {
    todos = readStorage(STORAGE_KEYS.todos, []);
    renderTodos();
  };

  // ------- Timer -------
  const TIMER_DURATIONS = {
    work: 25 * 60,
    break: 5 * 60,
  };

  let timerInterval = null;
  let timerState = {
    mode: "work",
    remainingSeconds: TIMER_DURATIONS.work,
    running: false,
    lastTick: null,
  };

  const formatTime = (sec) => {
    const s = Math.max(0, Math.round(sec));
    const mPart = String(Math.floor(s / 60)).padStart(2, "0");
    const sPart = String(s % 60).padStart(2, "0");
    return `${mPart}:${sPart}`;
  };

  const saveTimer = () => writeStorage(STORAGE_KEYS.timer, timerState);

  const applyElapsed = (elapsed) => {
    let remaining = timerState.remainingSeconds - elapsed;

    while (remaining <= 0) {
      const overshoot = Math.abs(remaining);
      timerState.mode = timerState.mode === "work" ? "break" : "work";
      remaining = TIMER_DURATIONS[timerState.mode] - overshoot;
    }

    timerState.remainingSeconds = remaining;
  };

  const updateTimerUI = () => {
    timerModeEl.textContent =
      timerState.mode === "work" ? "工作" : "休息";
    timerDisplayEl.textContent = formatTime(timerState.remainingSeconds);
    timerPanel.classList.toggle("is-break", timerState.mode === "break");
  };

  const tick = () => {
    if (!timerState.running || !timerState.lastTick) return;
    const now = Date.now();
    const elapsed = Math.floor((now - timerState.lastTick) / 1000);
    if (elapsed <= 0) return;

    timerState.lastTick = now;
    applyElapsed(elapsed);
    updateTimerUI();
    saveTimer();
  };

  const startTimer = () => {
    if (timerState.running) return;
    timerState.running = true;
    timerState.lastTick = Date.now();
    timerInterval = setInterval(tick, 1000);
    saveTimer();
  };

  const pauseTimer = () => {
    if (!timerState.running) return;
    tick(); // sync latest remaining
    timerState.running = false;
    timerState.lastTick = null;
    clearInterval(timerInterval);
    saveTimer();
  };

  const resetTimer = () => {
    clearInterval(timerInterval);
    timerState = {
      mode: "work",
      remainingSeconds: TIMER_DURATIONS.work,
      running: false,
      lastTick: null,
    };
    updateTimerUI();
    saveTimer();
  };

  const resumeIntervalIfNeeded = () => {
    if (timerState.running) {
      timerState.lastTick = Date.now();
      timerInterval = setInterval(tick, 1000);
    }
  };

  const hydrateTimer = () => {
    const saved = readStorage(STORAGE_KEYS.timer, null);
    if (saved) {
      timerState = {
        ...timerState,
        ...saved,
      };
      if (timerState.running && saved.lastTick) {
        const elapsed = Math.floor((Date.now() - saved.lastTick) / 1000);
        if (elapsed > 0) applyElapsed(elapsed);
      }
    }
    updateTimerUI();
    resumeIntervalIfNeeded();
    saveTimer();
  };

  // ------- Events -------
  todoAddBtn.addEventListener("click", () => addTodo(todoInput.value));
  todoInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") addTodo(todoInput.value);
  });

  timerStartBtn.addEventListener("click", startTimer);
  timerPauseBtn.addEventListener("click", pauseTimer);
  timerResetBtn.addEventListener("click", resetTimer);

  // ------- Notes -------
  const renderMarkdown = (raw) => {
    const lines = raw.split(/\r?\n/);
    const htmlParts = [];
    let inList = false;

    const inline = (text) =>
      text
        .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
        .replace(/\*(.+?)\*/g, "<em>$1</em>")
        .replace(/`(.+?)`/g, "<code>$1</code>");

    const closeList = () => {
      if (inList) {
        htmlParts.push("</ul>");
        inList = false;
      }
    };

    lines.forEach((line) => {
      const trimmed = line.trim();
      const escaped = escapeHtml(line);

      if (/^###\s+/.test(trimmed)) {
        closeList();
        htmlParts.push(`<h3>${inline(escaped.replace(/^###\s+/, ""))}</h3>`);
        return;
      }

      if (/^##\s+/.test(trimmed)) {
        closeList();
        htmlParts.push(`<h2>${inline(escaped.replace(/^##\s+/, ""))}</h2>`);
        return;
      }

      if (/^#\s+/.test(trimmed)) {
        closeList();
        htmlParts.push(`<h1>${inline(escaped.replace(/^#\s+/, ""))}</h1>`);
        return;
      }

      if (/^-\s+/.test(trimmed)) {
        if (!inList) {
          htmlParts.push("<ul>");
          inList = true;
        }
        htmlParts.push(`<li>${inline(escaped.replace(/^-\s+/, ""))}</li>`);
        return;
      }

      closeList();

      if (trimmed === "") {
        htmlParts.push('<p class="notes__spacer"></p>');
      } else {
        htmlParts.push(`<p>${inline(escaped)}</p>`);
      }
    });

    closeList();
    notesPreview.innerHTML =
      htmlParts.join("") ||
      "<p>开始记录你的想法...</p>";
  };

  const saveNotes = (value) => writeStorage(STORAGE_KEYS.notes, value);

  const initNotes = () => {
    const saved = readStorage(STORAGE_KEYS.notes, "");
    notesInput.value = saved;
    renderMarkdown(saved);
  };

  notesInput.addEventListener("input", (e) => {
    const value = e.target.value;
    saveNotes(value);
    renderMarkdown(value);
  });

  // ------- Init -------
  initTodos();
  hydrateTimer();
  initNotes();
});
