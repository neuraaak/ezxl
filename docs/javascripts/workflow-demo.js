// Play the demo script: each statement types itself, then its result appears.
//
// The page already contains the whole code and results. Characters not typed
// yet are painted transparent with the CSS Custom Highlight API, so the DOM,
// the copy button and assistive technologies always see the complete script.
// Everything on screen is a function of the elapsed time, which is what lets
// the reader scrub. Browsers without that API, and visitors who prefer reduced
// motion, get the static version.

const DEMO_MS_PER_CHAR = 11;
const DEMO_PAUSE_AFTER_RESULT = 1100;

// Split the script at the lines that produce a result.
function demoSchedule(demo, lines) {
  const events = [];
  for (const result of demo.querySelectorAll("[data-line]")) {
    const { line, formatLine } = result.dataset;
    events.push({ line: Number(line), result, before: "ezxl-window--pending" });
    if (formatLine) {
      events.push({ line: Number(formatLine), result, before: "ezxl-window--raw" });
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

  const controls = document.createElement("div");
  controls.className = "ezxl-demo__controls";
  const button = document.createElement("button");
  button.type = "button";
  button.className = "md-button";
  const progress = document.createElement("input");
  progress.type = "range";
  progress.max = duration;
  progress.setAttribute("aria-label", "Demo progress");
  controls.append(button, progress);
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
          "ezxl-demo__line--running",
          running && line.textContent.trim() !== "",
        ),
      );
    }
    progress.value = elapsed;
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
    elapsed = Math.min(elapsed + now - (previous ?? now), duration);
    previous = now;
    frame = elapsed < duration ? requestAnimationFrame(tick) : 0;
    render();
  }

  function play() {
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

  // Start once, when the reader reaches the demo.
  const observer = new IntersectionObserver((entries) => {
    if (entries.some((entry) => entry.isIntersecting)) {
      observer.disconnect();
      if (!frame) play();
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
  const demos = document.querySelectorAll(".ezxl-demo");
  const still = matchMedia("(prefers-reduced-motion: reduce)");
  if (!demos.length || still.matches || !("highlights" in CSS)) return;

  const pending = new Highlight();
  CSS.highlights.set("ezxl-demo-pending", pending);
  const { signal } = demoLifetime;
  demos.forEach((demo) => mountWorkflowDemo(demo, pending, signal));
  still.addEventListener("change", () => demoLifetime.abort(), { signal });
}

document$.subscribe(mountWorkflowDemos);
