Office.onReady(function (info) {
  if (info.host === Office.HostType.Outlook) {
    document.querySelectorAll(".meeting-btn").forEach(function (btn) {
      btn.addEventListener("click", function () {
        generateTemplate(this.dataset.type, this);
      });
    });
  }
});

function generateTemplate(meetingType, btnEl) {
  setLoading(true, btnEl);

  var item = Office.context.mailbox.item;

  item.requiredAttendees.getAsync(function (reqResult) {
    item.optionalAttendees.getAsync(function (optResult) {
      var required =
        reqResult.value && reqResult.value.length
          ? reqResult.value.map(function (a) { return a.displayName || a.emailAddress; }).join(", ")
          : "None listed";

      var optional =
        optResult.value && optResult.value.length
          ? optResult.value.map(function (a) { return a.displayName || a.emailAddress; }).join(", ")
          : "None listed";

      var html = buildTemplate(meetingType, required, optional);

      item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, function (result) {
        setLoading(false, btnEl);
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          showStatus("✓ " + capitalize(meetingType) + " template applied!", "success");
        } else {
          showStatus("Something went wrong. Please try again.", "error");
        }
      });
    });
  });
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

var middleSections = {
  inform: function () {
    return block("Agenda", [
      "1. [Agenda item]",
      "2. [Agenda item]",
      "3. Q&A / Questions"
    ]);
  },
  discuss: function () {
    return block("Discussion Questions", [
      "1. [Question to explore]",
      "2. [Question to explore]",
      "3. [Question to explore]"
    ]);
  },
  align: function () {
    return block("Points of Alignment Needed", [
      "1. [Area where alignment is needed]",
      "2. [Area where alignment is needed]",
      "3. [Area where alignment is needed]"
    ]);
  },
  brainstorm: function () {
    return block("Brainstorming Medium", [
      "Platform/tool we will use: [e.g. Zoom Whiteboard / Lucid / Google Doc / Miro / Physical whiteboard]",
      "",
      "Link or access instructions: [Insert link or how to access]"
    ]);
  },
  act: function () {
    return tableBlock("Deliverables", ["Deliverable", "Owner", "Due"], [
      ["[Task or output]", "[Name]", "[Date/time]"],
      ["[Task or output]", "[Name]", "[Date/time]"],
      ["[Task or output]", "[Name]", "[Date/time]"]
    ]);
  },
  decide: function () {
    return block("Options Under Consideration", [
      "Option A: [Describe option]",
      "Option B: [Describe option]",
      "Option C: [Describe option]",
      "",
      "Decision Owner: [Name]",
      "Decision must be made by: [Date]"
    ]);
  }
};

function buildTemplate(meetingType, required, optional) {
  var obj = objectives[meetingType] || "";
  var middle = middleSections[meetingType] ? middleSections[meetingType]() : "";

  return [
    sectionHeader("Attendees"),
    row("Required", required),
    row("Optional", optional),
    spacer(),

    sectionHeader("Objective"),
    row(capitalize(meetingType) + " Meeting", obj),
    spacer(),

    sectionHeader("Background / Context"),
    placeholder("[Provide relevant background. Why is this meeting happening? What do attendees need to know coming in?]"),
    spacer(),

    middle,
    spacer(),

    sectionHeader("Special Role Assignments"),
    placeholder("[e.g. Facilitator: Name &nbsp;|&nbsp; Scribe: Name &nbsp;|&nbsp; Devil's Advocate: Name — delete if not applicable]")
  ].join("");
}

// ─── HTML helpers ─────────────────────────────────────────────────────────────

function sectionHeader(label) {
  return (
    '<p style="margin:0 0 4px 0; font-family: Segoe UI, Arial, sans-serif; font-size:13px; font-weight:700; color:#0f4c81; text-transform:uppercase; letter-spacing:0.5px;">' +
    label +
    "</p>"
  );
}

function row(label, value) {
  return (
    '<p style="margin:0 0 6px 0; font-family: Segoe UI, Arial, sans-serif; font-size:13px; color:#1a1a1a;">' +
    '<strong>' + label + ':</strong> ' + value +
    "</p>"
  );
}

function placeholder(text) {
  return (
    '<p style="margin:0 0 6px 0; font-family: Segoe UI, Arial, sans-serif; font-size:13px; color:#666; font-style:italic;">' +
    text +
    "</p>"
  );
}

function block(title, lines) {
  var items = lines
    .map(function (line) {
      return line === ""
        ? '<p style="margin:0;">&nbsp;</p>'
        : '<p style="margin:0 0 4px 16px; font-family: Segoe UI, Arial, sans-serif; font-size:13px; color:#1a1a1a;">' + line + "</p>";
    })
    .join("");

  return sectionHeader(title) + items;
}

function tableBlock(title, headers, rows) {
  var thStyle = 'style="padding:6px 12px; background:#0f4c81; color:#fff; font-family: Segoe UI, Arial, sans-serif; font-size:12px; font-weight:600; text-align:left;"';
  var tdStyle = 'style="padding:6px 12px; border-bottom:1px solid #e0e0e0; font-family: Segoe UI, Arial, sans-serif; font-size:13px; color:#1a1a1a;"';

  var thead = "<tr>" + headers.map(function (h) { return "<th " + thStyle + ">" + h + "</th>"; }).join("") + "</tr>";
  var tbody = rows.map(function (r) {
    return "<tr>" + r.map(function (cell) { return "<td " + tdStyle + ">" + cell + "</td>"; }).join("") + "</tr>";
  }).join("");

  return sectionHeader(title) + '<table style="border-collapse:collapse; width:100%; margin-bottom:8px;">' + thead + tbody + "</table>";
}

function spacer() {
  return '<p style="margin:0 0 14px 0;">&nbsp;</p>';
}

// ─── UI helpers ───────────────────────────────────────────────────────────────

function showStatus(message, type) {
  var el = document.getElementById("status");
  el.textContent = message;
  el.className = "status " + type;
  setTimeout(function () {
    el.className = "status hidden";
  }, 4000);
}

function setLoading(isLoading, btnEl) {
  document.querySelectorAll(".meeting-btn").forEach(function (b) {
    b.classList.toggle("loading", isLoading);
  });
}

function capitalize(str) {
  return str.charAt(0).toUpperCase() + str.slice(1);
}
