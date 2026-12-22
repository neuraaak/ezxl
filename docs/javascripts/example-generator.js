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

// Colour the example with the Pygments classes the theme already styles.
const PYTHON_WORDS = {
  as: "k", from: "k", if: "k", import: "k", raise: "k", with: "k",
  False: "kc", None: "kc", True: "kc",
};

function pythonTokenClass(token, next) {
  if (token.startsWith('"')) return "s2";
  return PYTHON_WORDS[token] ?? (next === "(" ? "nf" : "n");
}

function highlightPython(source) {
  const parts = [];
  let end = 0;
  for (const { 0: token, index } of source.matchAll(/"(?:[^"\\]|\\.)*"|\w+/g)) {
    const gap = source.slice(end, index);
    end = index + token.length;
    const span = document.createElement("span");
    span.className = pythonTokenClass(token, source[end]);
    span.textContent = token;
    parts.push(gap, span);
  }
  // The theme lays out the children of <code> as one grid row each.
  const block = document.createElement("span");
  block.append(...parts, source.slice(end));
  return block;
}

function createControl(field) {
  if (field.choices) {
    const select = document.createElement("select");
    select.append(...field.choices.map(({ value, label }) => new Option(label, value)));
    select.value = field.value;
    return select;
  }
  const input = document.createElement("input");
  if (typeof field.value === "boolean") {
    input.type = "checkbox";
    input.checked = field.value;
  } else {
    input.type = "text";
    input.value = field.value ?? "";
    input.placeholder = field.hint ?? field.value;
    input.spellcheck = false;
    input.autocomplete = "off";
  }
  return input;
}

function createField(field) {
  const label = document.createElement("label");
  label.className = "ezxl-generator__field";
  const text = document.createElement("span");
  text.textContent = field.label;
  const control = createControl(field);
  control.name = field.name;
  label.append(text, control);
  return label;
}

function mountExampleGenerator(generator) {
  // document$ may emit again for a page that is already set up.
  if (generator.querySelector("form")) return;

  const tasks = JSON.parse(generator.querySelector("script").textContent);
  const result = generator.querySelector(".ezxl-generator__result");
  const code = result.querySelector("pre > code");

  const form = document.createElement("form");
  const picker = createField({
    name: "task",
    label: "Task",
    value: tasks[0].id,
    choices: tasks.map(({ id, label }) => ({ value: id, label })),
  });
  const options = document.createElement("fieldset");
  const requires = document.createElement("p");
  const notes = document.createElement("p");
  notes.setAttribute("role", "status");
  form.append(picker, options, requires);
  result.append(notes);

  let task;

  function update() {
    const answers = {};
    for (const control of options.querySelectorAll("input, select")) {
      answers[control.name] =
        control.type === "checkbox" ? control.checked : control.value;
    }
    const values = exampleValues(task, answers);
    for (const field of task.fields) {
      const control = options.querySelector(`[name="${field.name}"]`);
      control.closest("label").hidden = !conditionsMet(field, values);
    }
    code.replaceChildren(highlightPython(renderExample(task, answers)));
    const text = task.notes
      .filter((note) => conditionsMet(note, values))
      .map((note) => note.text)
      .join(" ");
    // Announced by screen readers, so only touched when it changes.
    if (notes.textContent !== text) notes.textContent = text;
  }

  function selectTask() {
    task = tasks.find(({ id }) => id === picker.querySelector("select").value);
    const legend = document.createElement("legend");
    legend.textContent = "Options";
    options.replaceChildren(legend, ...task.fields.map(createField));
    requires.textContent = `Requires: ${task.requires}.`;
    update();
  }

  picker.addEventListener("change", selectTask);
  options.addEventListener("input", update);
  form.addEventListener("submit", (event) => event.preventDefault());

  selectTask();
  generator.querySelector(".ezxl-generator__static").hidden = true;
  generator.prepend(form);
  result.hidden = false;
}

document$.subscribe(() => {
  document.querySelectorAll(".ezxl-generator").forEach(mountExampleGenerator);
});
