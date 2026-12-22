// Type the demo script, then reveal the files and output it produced.
//
// The page already contains the whole code and results. Characters not typed
// yet are painted transparent with the CSS Custom Highlight API, so the DOM,
// the copy button and assistive technologies always see the complete script.
// Browsers without that API, and visitors who prefer reduced motion, get the
// static version.

const DEMO_CHARS_PER_SECOND = 90;
const DEMO_STEP_DELAY = 700;

function mountWorkflowDemo(demo, pending, signal) {
  const code = demo.querySelector("pre > code");
  const steps = [...demo.querySelectorAll(".ezxl-demo__step")];
  const walker = document.createTreeWalker(code, NodeFilter.SHOW_TEXT);
  const nodes = [];
  let length = 0;
  while (walker.nextNode()) {
    nodes.push({ node: walker.currentNode, start: length });
    length += walker.currentNode.length;
  }
  const typing = (length / DEMO_CHARS_PER_SECOND) * 1000;
  const duration = typing + steps.length * DEMO_STEP_DELAY;
  const range = new Range();
  range.selectNodeContents(code);

  const controls = document.createElement("div");
  controls.className = "ezxl-demo__controls";
  const toggle = document.createElement("button");
  const replay = document.createElement("button");
  for (const button of [toggle, replay]) {
    button.type = "button";
    button.className = "md-button";
    controls.append(button);
  }
  replay.textContent = "Replay";
  demo.prepend(controls);

  let elapsed = duration;
  let previous = null;
  let frame = 0;

  function render() {
    const typed = Math.floor((Math.min(elapsed, typing) / typing) * length);
    if (typed < length) {
      const { node, start } = nodes.findLast((entry) => entry.start <= typed);
      range.setStart(node, typed - start);
      pending.add(range);
    } else {
      pending.delete(range);
    }
    steps.forEach((step, index) => {
      const shown = elapsed >= typing + (index + 1) * DEMO_STEP_DELAY;
      step.classList.toggle("ezxl-demo__step--pending", !shown);
    });
    toggle.textContent = frame ? "Pause" : "Play";
    toggle.disabled = elapsed >= duration;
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
    cancelAnimationFrame(frame);
    previous = null;
    frame = requestAnimationFrame(tick);
    render();
  }

  function restart() {
    elapsed = 0;
    play();
  }

  toggle.addEventListener("click", () => (frame ? pause() : play()), { signal });
  replay.addEventListener("click", restart, { signal });

  // Start once, when the reader reaches the demo.
  const observer = new IntersectionObserver((entries) => {
    if (entries.some((entry) => entry.isIntersecting)) {
      observer.disconnect();
      restart();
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
