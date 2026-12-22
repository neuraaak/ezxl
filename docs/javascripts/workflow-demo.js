// Play the demo script: each statement types itself, then its result appears.
//
// The page already contains the whole code and results. Characters not typed
// yet are painted transparent with the CSS Custom Highlight API, so the DOM,
// the copy button and assistive technologies always see the complete script.
// Everything on screen is a function of the elapsed time, which is what lets
// the reader scrub, jump to a step or move by result with the arrow keys.
// Browsers without that API, and visitors who prefer reduced
// motion, get the static version.

const DEMO_MS_PER_CHAR = 11;
const DEMO_PAUSE_AFTER_RESULT = 1100;
// Longest step between two frames: a tab left in the background must resume
// where it was, not jump to the end.
const DEMO_MAX_FRAME = 100;

// Split the script at the lines that produce a result.
function demoSchedule(demo, lines) {
  const events = [];
  for (const result of demo.querySelectorAll("[data-line]")) {
    const { line, formatLine } = result.dataset;
    const label = result.querySelector("figcaption").textContent;
    events.push({ line: Number(line), result, label, before: "ez-window--pending" });
    if (formatLine) {
      events.push({
        line: Number(formatLine), result, label: "Formatting", before: "ez-window--raw",
      });
    }
  }
  events.sort((a, b) => a.line - b.line);

  let time = 0;
  let first = 0;
  let typed = 0;
  for (const event of events) {
    event.lines = lines.slice(first, event.line);
    event.start = time;
    event.from = typed;
    typed += event.lines.reduce((sum, line) => sum + line.textContent.length, 0);
    event.to = typed;
    event.at = time + (typed - event.from) * DEMO_MS_PER_CHAR;
    event.end = event.at + DEMO_PAUSE_AFTER_RESULT;
    first = event.line;
    time = event.end;
  }
  return events;
}

function createDemoControls(duration, steps) {
  const controls = document.createElement("div");
  controls.className = "ez-demo__controls";
  const button = document.createElement("button");
  button.type = "button";
  button.className = "md-button";
  const progress = document.createElement("input");
  progress.type = "range";
  progress.max = duration;
  progress.setAttribute("aria-label", "Demo progress");
  const chapters = document.createElement("div");
  chapters.className = "ez-demo__chapters";
  const chapterButtons = steps.map(({ label, start, end }) => {
    const chapter = document.createElement("button");
    chapter.type = "button";
    chapter.textContent = label;
    // Space the chapters like the steps on the slider above them.
    chapter.style.flexGrow = end - start;
    return chapter;
  });
  chapters.append(...chapterButtons);
  controls.append(button, progress, chapters);
  return { controls, button, progress, chapterButtons };
}

function mountWorkflowDemo(demo, pending, signal) {
  const code = demo.querySelector("pre > code");
  const schedule = demoSchedule(demo, [...code.children]);
  const duration = schedule.at(-1).end;

  const walker = document.createTreeWalker(code, NodeFilter.SHOW_TEXT);
  const nodes = [];
  let length = 0;
  while (walker.nextNode()) {
    nodes.push({ node: walker.currentNode, start: length });
    length += walker.currentNode.length;
  }
  const untyped = new Range();
  untyped.selectNodeContents(code);

  const { controls, button, progress, chapterButtons } =
    createDemoControls(duration, schedule);
  demo.append(controls);

  let elapsed = duration;
  let previous = null;
  let frame = 0;

  function render() {
    const current = schedule.find((event) => elapsed < event.end);
    let typed = length;
    if (current) {
      const share = Math.min((elapsed - current.start) / (current.at - current.start), 1);
      typed = Math.floor(current.from + share * (current.to - current.from));
    }
    if (typed < length) {
      const { node, start } = nodes.findLast((entry) => entry.start <= typed);
      untyped.setStart(node, typed - start);
      pending.add(untyped);
    } else {
      pending.delete(untyped);
    }
    for (const event of schedule) {
      event.result.classList.toggle(event.before, elapsed < event.at);
      const running = event === current && elapsed >= event.at;
      event.lines.forEach((line) =>
        line.classList.toggle(
          "ez-demo__line--running",
          running && line.textContent.trim() !== "",
        ),
      );
    }
    const step = current ? schedule.indexOf(current) : schedule.length - 1;
    chapterButtons.forEach((chapter, index) =>
      chapter.toggleAttribute("aria-current", index === step),
    );
    progress.value = elapsed;
    progress.setAttribute(
      "aria-valuetext",
      `Step ${step + 1} of ${schedule.length}: ${schedule[step].label}`,
    );
    const label = elapsed >= duration ? "Replay" : "Play";
    button.textContent = frame ? "Pause" : label;
  }

  function pause() {
    cancelAnimationFrame(frame);
    frame = 0;
    render();
  }

  function tick(now) {
    // Frame timestamps can predate play(), so time runs from the first frame.
    const delta = Math.min(now - (previous ?? now), DEMO_MAX_FRAME);
    elapsed = Math.min(elapsed + delta, duration);
    previous = now;
    frame = elapsed < duration ? requestAnimationFrame(tick) : 0;
    render();
  }

  function play() {
    cancelAnimationFrame(frame);
    if (elapsed >= duration) elapsed = 0;
    previous = null;
    frame = requestAnimationFrame(tick);
    render();
  }

  button.addEventListener("click", () => (frame ? pause() : play()), { signal });
  progress.addEventListener("input", () => {
    elapsed = Number(progress.value);
    pause();
  }, { signal });
  // An arrow key moves by one result: a millisecond would not be noticeable.
  progress.addEventListener("keydown", (event) => {
    const forward = ["ArrowRight", "ArrowUp"].includes(event.key);
    if (!forward && !["ArrowLeft", "ArrowDown"].includes(event.key)) return;
    event.preventDefault();
    elapsed = forward
      ? schedule.find(({ at }) => at > elapsed)?.at ?? duration
      : schedule.findLast(({ at }) => at < elapsed)?.at ?? 0;
    pause();
  }, { signal });
  chapterButtons.forEach((chapter, index) =>
    chapter.addEventListener("click", () => {
      elapsed = schedule[index].start;
      play();
    }, { signal }),
  );

  // Start once, when the reader reaches the demo.
  const observer = new IntersectionObserver((entries) => {
    if (entries.some((entry) => entry.isIntersecting)) {
      observer.disconnect();
      if (!frame && elapsed >= duration) play();
    }
  }, { threshold: 0.2 });
  observer.observe(demo);
  render();

  signal.addEventListener("abort", () => {
    observer.disconnect();
    elapsed = duration;
    pause();
    controls.remove();
  });
}

// document$ emits on every page load, including instant navigation. Each
// emission stops the demo of the page being left before mounting the new one.
let demoLifetime = new AbortController();

function mountWorkflowDemos() {
  demoLifetime.abort();
  demoLifetime = new AbortController();
  const demos = document.querySelectorAll(".ez-demo");
  const still = matchMedia("(prefers-reduced-motion: reduce)");
  if (!demos.length || still.matches || !("highlights" in CSS)) return;

  const pending = new Highlight();
  CSS.highlights.set("ez-demo-pending", pending);
  const { signal } = demoLifetime;
  demos.forEach((demo) => mountWorkflowDemo(demo, pending, signal));
  still.addEventListener("change", () => demoLifetime.abort(), { signal });
}

document$.subscribe(mountWorkflowDemos);
