var currentType = null;

document.querySelectorAll(".meeting-btn").forEach(function (btn) {
  btn.addEventListener("click", function () {
    document.querySelectorAll(".meeting-btn").forEach(function (b) {
      b.classList.remove("active");
    });
    this.classList.add("active");
    currentType = this.dataset.type;
    generateTemplate(currentType);
  });
});

// Regenerate if any input changes after a type is selected
["required", "optional", "meeting-title"].forEach(function(id) {
  document.getElementById(id).addEventListener("input", function () {
    if (currentType) generateTemplate(currentType);
  });
});

function generateTemplate(meetingType) {
  var required = document.getElementById("required").value.trim() || "—";
  var optional = document.getElementById("optional").value.trim() || "None";
  var title = document.getElementById("meeting-title").value.trim();

  // Subject line
  var subject = "[" + capitalize(meetingType) + "]" + (title ? " " + title : " [Meeting Title]");
  document.getElementById("subject-line").innerText = subject;

  // Body
  var html = buildTemplate(meetingType, required, optional);
  document.getElementById("output").innerHTML = html;

  document.getElementById("output-card").style.display = "block";
  document.getElementById("output-card").scrollIntoView({ behavior: "smooth" });
}

// ─── Templates ────────────────────────────────────────────────────────────────

var objectives = {
  inform:     "By end of this meeting, attendees will understand [topic/decision/update].",
  discuss:    "By end of this meeting, we will have thoroughly explored [topic].",
  align:      "By end of this meeting, we will agree on [topic/approach/direction].",
  brainstorm: "By end of this meeting, we will have generated ideas on [challenge/opportunity].",
  act:        "By end of this meeting, we will have completed [specific deliverable].",
  decide:     "By end of this meeting, we will have decided on [topic]."
};

function buildTemplate(meetingType, required, optional) {
  var obj = objectives[meetingType];
  var middle = getMiddleSection(meetingType);

  return (
    section("Attendees") +
    row("Required", required) +
    row("Optional", optional) +
    divider() +

    section("Objective") +
    row(capitalize(meetingType) + " Meeting", obj) +
    divider() +

    section("Background / Context") +
    italic("[Provide relevant background. Why is this meeting happening? What do attendees need to know coming in?]") +
    divider() +

    middle +
    divider() +

    section("Special Role Assignments") +
    italic("[e.g. Facilitator: Name &nbsp;|&nbsp; Scribe: Name &nbsp;|&nbsp; Devil's Advocate: Name — delete if not applicable]")
  );
}

function getMiddleSection(type) {
  switch (type) {
    case "inform":
      return section("Agenda") +
        item("1. [Agenda item]") +
        item("2. [Agenda item]") +
        item("3. Q&amp;A / Questions");

    case "discuss":
      return section("Discussion Questions") +
        item("1. [Question to explore]") +
        item("2. [Question to explore]") +
        item("3. [Question to explore]");

    case "align":
      return section("Points of Alignment Needed") +
        item("1. [Area where alignment is needed]") +
        item("2. [Area where alignment is needed]") +
        item("3. [Area where alignment is needed]");

    case "brainstorm":
      return section("Brainstorming Medium") +
        item("Platform/tool we will use: [e.g. Zoom Whiteboard / Lucid / Google Doc / Miro / Physical whiteboard]") +
        item("Link or access instructions: [Insert link or how to access]");

    case "act":
      return section("Deliverables") +
        table(
          ["Deliverable", "Owner", "Due"],
          [
            ["[Task or output]", "[Name]", "[Date/time]"],
            ["[Task or output]", "[Name]", "[Date/time]"],
            ["[Task or output]", "[Name]", "[Date/time]"]
          ]
        );

    case "decide":
      return section("Options Under Consideration") +
        item("Option A: [Describe option]") +
        item("Option B: [Describe option]") +
        item("Option C: [Describe option]") +
        item("&nbsp;") +
        item("Decision Owner: [Name]") +
        item("Decision must be made by: [Date]");

    default:
      return "";
  }
}

// ─── HTML helpers (all inline styles so formatting survives Outlook paste) ────

var S = {
  section: 'style="font-family:Segoe UI,Arial,sans-serif;font-size:11px;font-weight:700;color:#0f4c81;text-transform:uppercase;letter-spacing:0.5px;margin:0 0 4px 0;"',
  row:     'style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1a1a1a;margin:0 0 6px 0;"',
  italic:  'style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#666666;font-style:italic;margin:0 0 6px 0;"',
  item:    'style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1a1a1a;margin:0 0 4px 16px;"',
  divider: 'style="height:14px;line-height:14px;"',
  th:      'style="padding:7px 12px;background-color:#0f4c81;color:#ffffff;font-family:Segoe UI,Arial,sans-serif;font-size:12px;font-weight:600;text-align:left;border:1px solid #0f4c81;"',
  td:      'style="padding:7px 12px;border:1px solid #e0e0e0;font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1a1a1a;"'
};

function section(label) {
  return '<p ' + S.section + '>' + label + '</p>';
}

function row(label, value) {
  return '<p ' + S.row + '><strong>' + label + ':</strong> ' + value + '</p>';
}

function italic(text) {
  return '<p ' + S.italic + '>' + text + '</p>';
}

function item(text) {
  return '<p ' + S.item + '>' + text + '</p>';
}

function divider() {
  return '<p ' + S.divider + '>&nbsp;</p>';
}

function table(headers, rows) {
  var thead = "<tr>" + headers.map(function (h) {
    return '<th ' + S.th + '>' + h + '</th>';
  }).join("") + "</tr>";

  var tbody = rows.map(function (r) {
    return "<tr>" + r.map(function (cell) {
      return '<td ' + S.td + '>' + cell + '</td>';
    }).join("") + "</tr>";
  }).join("");

  return '<table style="border-collapse:collapse;width:100%;margin-bottom:8px;"><thead>' + thead + '</thead><tbody>' + tbody + '</tbody></table>';
}

function capitalize(str) {
  return str.charAt(0).toUpperCase() + str.slice(1);
}

// ─── Copy to clipboard ────────────────────────────────────────────────────────

function copyTemplate() {
  var output = document.getElementById("output");

  // Use clipboard API with HTML
  if (navigator.clipboard && window.ClipboardItem) {
    var blob = new Blob([output.innerHTML], { type: "text/html" });
    var plainBlob = new Blob([output.innerText], { type: "text/plain" });
    var item = new ClipboardItem({ "text/html": blob, "text/plain": plainBlob });
    navigator.clipboard.write([item]).then(function () {
      showCopyConfirm();
    }).catch(function () {
      fallbackCopy(output.innerText);
    });
  } else {
    fallbackCopy(output.innerText);
  }
}

function fallbackCopy(text) {
  var ta = document.createElement("textarea");
  ta.value = text;
  ta.style.position = "fixed";
  ta.style.opacity = "0";
  document.body.appendChild(ta);
  ta.select();
  document.execCommand("copy");
  document.body.removeChild(ta);
  showCopyConfirm();
}

function copySubject() {
  var text = document.getElementById("subject-line").innerText;
  navigator.clipboard.writeText(text).then(function() {
    var el = document.getElementById("subject-confirm");
    el.classList.remove("hidden");
    setTimeout(function () { el.classList.add("hidden"); }, 3000);
  });
}

function showCopyConfirm() {
  var el = document.getElementById("copy-confirm");
  el.classList.remove("hidden");
  setTimeout(function () { el.classList.add("hidden"); }, 3000);
}
