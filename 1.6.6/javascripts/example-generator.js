// Turn the static example tabs into a form that writes the example.
//
// Tasks, defaults and templates come from the JSON embedded in the page,
// generated from the ezxl sources by .scripts/dev/generate_docs_widgets.py.

function pythonLiteral(value) {
  if (value === true) return "True";
  if (value === false) return "False";
  if (value === null) return "None";
  // Every JSON string escape is valid in a Python string literal.
  return JSON.stringify(value);
}

function conditionsMet(item, values) {
  return Object.entries(item.when ?? {}).every(([name, allowed]) =>
    allowed.includes(values[name]),
  );
}

// Same rules as render_example() in generate_docs_widgets.py.
function exampleValues(task, answers) {
  const values = {};
  for (const { name, value } of task.fields) {
    const answer = answers[name];
    values[name] = answer === undefined || answer === "" ? value : answer;
  }
  return values;
}

function renderExample(task, answers) {
  const values = exampleValues(task, answers);
  const defaults = exampleValues(task, {});
  const isDefault = (name) => name && values[name] === defaults[name];
  return task.lines
    .filter((line) => !isDefault(line.unlessDefault) && conditionsMet(line, values))
    .map((line) =>
      line.text.replace(/\{(\w+)\}/g, (_, name) => pythonLiteral(values[name])),
    )
    .concat("")
    .join("\n");
}

const PYTHON_WORDS = {
  as: "k", from: "k", if: "k", import: "k", raise: "k", with: "k",
  False: "kc", None: "kc", True: "kc",
};

function pythonTokenClass(token, next) {
  if (token.startsWith('"')) return "s2";
  return PYTHON_WORDS[token] ?? (next === "(" ? "nf" : "n");
}

// Write the example into <code>, coloured with the Pygments classes the theme
// already styles. Tokens present before and after the change keep their element.
function writeExample(code, source) {
  const kept = Map.groupBy(code.querySelectorAll("[data-token]"), (el) => el.textContent);
  const parts = [];
  let end = 0;
  for (const { 0: token, index } of source.matchAll(/"(?:[^"\\]|\\.)*"|\w+/g)) {
    const gap = source.slice(end, index);
    end = index + token.length;
    const span = kept.get(token)?.shift() ?? document.createElement("span");
    span.className = pythonTokenClass(token, source[end]);
    span.dataset.token = "";
    span.textContent = token;
    parts.push(gap, span);
  }
  // The theme lays out the children of <code> as one grid row each.
  const block = document.createElement("span");
  block.append(...parts, source.slice(end));
  code.replaceChildren(block);
}

// Same, with the tokens gliding to their new place and the new ones fading in.
function morphExample(code, source) {
  const before = new Map();
  for (const token of code.querySelectorAll("[data-token]")) {
    before.set(token, token.getBoundingClientRect());
  }
  writeExample(code, source);
  if (!before.size || matchMedia("(prefers-reduced-motion: reduce)").matches) return;

  for (const token of code.querySelectorAll("[data-token]")) {
    const from = before.get(token);
    const to = token.getBoundingClientRect();
    const start = from
      ? { transform: `translate(${from.x - to.x}px, ${from.y - to.y}px)` }
      : { opacity: 0 };
    token.animate([start, {}], { duration: 380, easing: "cubic-bezier(.2,.8,.2,1)" });
  }
}

function createChoices({ name, label, value, choices }) {
  const group = document.createElement("fieldset");
  const legend = document.createElement("legend");
  legend.textContent = label;
  const list = document.createElement("div");
  list.className = "ez-choices";
  for (const choice of choices) {
    const option = document.createElement("label");
    const radio = document.createElement("input");
    radio.type = "radio";
    radio.name = name;
    radio.value = choice.value;
    radio.checked = choice.value === value;
    const text = document.createElement("span");
    text.textContent = choice.label;
    option.append(radio, text);
    if (choice.detail) {
      const detail = document.createElement("small");
      detail.textContent = choice.detail;
      text.append(detail);
    }
    list.append(option);
  }
  group.append(legend, list);
  return group;
}

function createField(field) {
  if (field.choices) return createChoices(field);
  const label = document.createElement("label");
  const text = document.createElement("span");
  text.textContent = field.label;
  const input = document.createElement("input");
  input.name = field.name;
  if (typeof field.value === "boolean") {
    label.className = "ez-switch";
    input.type = "checkbox";
    input.checked = field.value;
  } else {
    label.className = "ez-text";
    input.type = "text";
    input.value = field.value ?? "";
    input.placeholder = field.hint ?? field.value;
    input.spellcheck = false;
    input.autocomplete = "off";
  }
  label.append(text, input);
  return label;
}

function mountExampleGenerator(generator) {
  // document$ may emit again for a page that is already set up.
  if (generator.querySelector("form")) return;

  const tasks = JSON.parse(generator.querySelector("script").textContent);
  const result = generator.querySelector(".ez-generator__result");
  const code = result.querySelector("pre > code");

  const form = document.createElement("form");
  const picker = createChoices({
    name: "task",
    label: "Task",
    value: tasks[0].id,
    choices: tasks.map(({ id, label, requires }) => ({
      value: id,
      label,
      detail: requires,
    })),
  });
  picker.className = "ez-generator__cases";
  const options = document.createElement("div");
  options.className = "ez-generator__options";
  const notes = document.createElement("p");
  notes.className = "ez-generator__notes";
  notes.setAttribute("role", "status");
  form.append(picker, options);
  result.append(notes);

  let task;
  let fields;

  function update(write) {
    const answers = {};
    for (const { name } of task.fields) {
      const control = form.elements[name];
      answers[name] = control.type === "checkbox" ? control.checked : control.value;
    }
    const values = exampleValues(task, answers);
    task.fields.forEach((field, index) => {
      fields[index].hidden = !conditionsMet(field, values);
    });
    write(code, renderExample(task, answers));
    const text = task.notes
      .filter((note) => conditionsMet(note, values))
      .map((note) => note.text)
      .join(" ");
    // Announced by screen readers, so only touched when it changes.
    if (notes.textContent !== text) notes.textContent = text;
    notes.hidden = !text;
  }

  function selectTask(write) {
    task = tasks.find(({ id }) => id === form.elements.task.value);
    fields = task.fields.map(createField);
    options.replaceChildren(...fields);
    update(write);
  }

  picker.addEventListener("change", () => selectTask(morphExample));
  options.addEventListener("input", ({ target }) =>
    update(target.type === "text" ? writeExample : morphExample),
  );
  form.addEventListener("submit", (event) => event.preventDefault());

  selectTask(writeExample);
  generator.querySelector(".ez-generator__static").hidden = true;
  generator.prepend(form);
  result.hidden = false;
}

document$.subscribe(() => {
  document.querySelectorAll(".ez-generator").forEach(mountExampleGenerator);
});
