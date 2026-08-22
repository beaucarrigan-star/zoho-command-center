// ==========================================================
//  Command Center — widget logic
//  Talks to Zoho CRM through the Embedded App SDK (ZOHO.CRM.API)
// ==========================================================

// Backend that brokers Microsoft Graph calls for the Teams dialer.
// Browsers cannot dial MS Teams directly — point this at your server.
var TEAMS_BACKEND_URL = "https://your-backend-server.com/api/make-teams-call";

var allTasks = [];      // open tasks cache, shared by stats / calendar / overdue list
var calendar = null;    // FullCalendar instance

// 1. Initialize Zoho SDK on page load
ZOHO.embeddedApp.init().then(function () {
    console.log("Zoho App initialized.");
    loadUsers();
    refreshAll();
});

// ---------- Helpers ----------

function todayStr() {
    var d = new Date();
    return d.getFullYear() + "-" +
        String(d.getMonth() + 1).padStart(2, "0") + "-" +
        String(d.getDate()).padStart(2, "0");
}

function addDays(dateStr, days) {
    var d = new Date(dateStr + "T00:00:00");
    d.setDate(d.getDate() + days);
    return d.getFullYear() + "-" +
        String(d.getMonth() + 1).padStart(2, "0") + "-" +
        String(d.getDate()).padStart(2, "0");
}

function daysOverdue(dueDate) {
    var due = new Date(dueDate + "T00:00:00");
    var now = new Date(todayStr() + "T00:00:00");
    return Math.round((now - due) / 86400000);
}

function escapeHtml(str) {
    var div = document.createElement("div");
    div.textContent = str == null ? "" : String(str);
    return div.innerHTML;
}

function toast(message, type) {
    var box = document.getElementById("toasts");
    var el = document.createElement("div");
    el.className = "toast " + (type || "success");
    el.innerHTML = (type === "error" ? "&#9888; " : "&#10003; ") + escapeHtml(message);
    box.appendChild(el);
    setTimeout(function () { el.remove(); }, 4000);
}

function getOverdueTasks() {
    var today = todayStr();
    return allTasks.filter(function (t) {
        return t.Due_Date && t.Due_Date < today;
    });
}

// ---------- Data loading ----------

function refreshAll() {
    var btn = document.getElementById("refreshBtn");
    var label = document.getElementById("refreshLabel");
    btn.disabled = true;
    label.innerHTML = '<span class="sync-spinner"></span> Syncing';

    ZOHO.CRM.API.searchRecord({ Entity: "Tasks", Type: "criteria", Query: "(Status:equals:Not Started)" })
        .then(function (data) {
            allTasks = (data && data.data) ? data.data : [];
            renderStats();
            renderCalendar();
            renderOverdueList();
            document.getElementById("lastSynced").textContent =
                "Last synced " + new Date().toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
        })
        .catch(function (err) {
            console.error("Task load failed:", err);
            toast("Could not load tasks from CRM.", "error");
        })
        .finally(function () {
            btn.disabled = false;
            label.innerHTML = "&#8635; Refresh";
        });
}

function loadUsers() {
    ZOHO.CRM.API.getAllUsers({ Type: "ActiveUsers" }).then(function (data) {
        var ownerSelect = document.getElementById("taskOwner");
        ownerSelect.innerHTML = "";

        if (data.users) {
            data.users.forEach(function (user) {
                var option = document.createElement("option");
                option.value = user.id;
                option.text = user.full_name;
                ownerSelect.add(option);
            });
        } else {
            ownerSelect.innerHTML = "<option value=''>Error loading users</option>";
        }
    });
}

// ---------- Rendering ----------

function renderStats() {
    var today = todayStr();
    var dueToday = allTasks.filter(function (t) { return t.Due_Date === today; }).length;
    var overdue = getOverdueTasks().length;
    var high = allTasks.filter(function (t) { return t.Priority === "High" || t.Priority === "Highest"; }).length;

    document.getElementById("statOpen").textContent = allTasks.length;
    document.getElementById("statToday").textContent = dueToday;
    document.getElementById("statOverdue").textContent = overdue;
    document.getElementById("statHigh").textContent = high;
}

function renderCalendar() {
    if (typeof FullCalendar === "undefined") {
        document.getElementById("calendar").innerHTML =
            '<div class="empty-note">Calendar library failed to load — check your network and refresh.</div>';
        return;
    }
    var today = todayStr();
    var events = allTasks
        .filter(function (t) { return t.Due_Date; })
        .map(function (t) {
            var color = "#3b5bdb";                       // accent — on schedule
            if (t.Due_Date < today) color = "#d03b3b";   // critical — overdue
            else if (t.Priority === "High" || t.Priority === "Highest") color = "#ec835a"; // serious
            return { title: t.Subject, start: t.Due_Date, color: color };
        });

    var calendarEl = document.getElementById("calendar");
    if (calendar) calendar.destroy();
    calendar = new FullCalendar.Calendar(calendarEl, {
        initialView: "dayGridMonth",
        height: 480,
        events: events,
        headerToolbar: { left: "prev,next", center: "title", right: "today" }
    });
    calendar.render();
}

function renderOverdueList() {
    var listEl = document.getElementById("overdueList");
    var overdue = getOverdueTasks().sort(function (a, b) {
        return a.Due_Date < b.Due_Date ? -1 : 1;
    });

    if (!overdue.length) {
        listEl.innerHTML = '<div class="empty-note">Nothing overdue — you\'re all caught up.</div>';
        return;
    }

    listEl.innerHTML = overdue.map(function (t) {
        var days = daysOverdue(t.Due_Date);
        return '<div class="task-row">' +
            '<div class="info">' +
                '<div class="subject">' + escapeHtml(t.Subject) + '</div>' +
                '<div class="meta">Due ' + escapeHtml(t.Due_Date) +
                    ' &middot; <span class="overdue-days">' + days + (days === 1 ? ' day' : ' days') + ' overdue</span>' +
                    (t.Priority ? ' &middot; ' + escapeHtml(t.Priority) : '') +
                '</div>' +
            '</div>' +
            '<div class="actions">' +
                '<button class="btn btn-secondary btn-sm" onclick="rescheduleTask(\'' + t.id + '\')">&#8594; Today</button>' +
                '<button class="btn btn-primary btn-sm" onclick="completeTask(\'' + t.id + '\')">&#10003; Done</button>' +
            '</div>' +
        '</div>';
    }).join("");
}

// ---------- Single-task actions ----------

function updateTask(id, fields) {
    var apiData = Object.assign({ id: id }, fields);
    return ZOHO.CRM.API.updateRecord({ Entity: "Tasks", APIData: apiData });
}

function completeTask(id) {
    updateTask(id, { Status: "Completed" }).then(function (data) {
        if (data.data && data.data[0].code === "SUCCESS") {
            toast("Task marked complete.");
            refreshAll();
        } else {
            toast("Could not complete task.", "error");
        }
    });
}

function rescheduleTask(id) {
    updateTask(id, { Due_Date: todayStr() }).then(function (data) {
        if (data.data && data.data[0].code === "SUCCESS") {
            toast("Task moved to today.");
            refreshAll();
        } else {
            toast("Could not reschedule task.", "error");
        }
    });
}

// ---------- Automations ----------

function runBulkUpdate(tasks, fields, doneMessage) {
    var updates = tasks.map(function (t) { return updateTask(t.id, fields); });
    Promise.all(updates)
        .then(function () {
            toast(doneMessage.replace("{n}", tasks.length));
            refreshAll();
        })
        .catch(function (err) {
            console.error("Bulk update failed:", err);
            toast("Some tasks failed to update.", "error");
            refreshAll();
        });
}

function rescheduleAllOverdue() {
    var overdue = getOverdueTasks();
    if (!overdue.length) return toast("No overdue tasks to reschedule.");
    if (!confirm("Move all " + overdue.length + " overdue task(s) to today?")) return;
    runBulkUpdate(overdue, { Due_Date: todayStr() }, "{n} task(s) rescheduled to today.");
}

function completeAllOverdue() {
    var overdue = getOverdueTasks();
    if (!overdue.length) return toast("No overdue tasks to complete.");
    if (!confirm("Mark all " + overdue.length + " overdue task(s) as COMPLETED? This cannot be undone from here.")) return;
    runBulkUpdate(overdue, { Status: "Completed" }, "{n} task(s) marked complete.");
}

function logQuickCall() {
    var phone = prompt("Phone number called:");
    if (!phone) return;
    var notes = prompt("Call notes (optional):") || "";

    var now = new Date();
    var pad = function (n) { return String(n).padStart(2, "0"); };
    var offsetMin = -now.getTimezoneOffset();
    var sign = offsetMin >= 0 ? "+" : "-";
    var tz = sign + pad(Math.floor(Math.abs(offsetMin) / 60)) + ":" + pad(Math.abs(offsetMin) % 60);
    var startTime = now.getFullYear() + "-" + pad(now.getMonth() + 1) + "-" + pad(now.getDate()) +
        "T" + pad(now.getHours()) + ":" + pad(now.getMinutes()) + ":" + pad(now.getSeconds()) + tz;

    var callData = {
        "Subject": "Call: " + phone,
        "Call_Type": "Outbound",
        "Call_Start_Time": startTime,
        "Call_Duration": "5:00",
        "Description": notes
    };

    ZOHO.CRM.API.insertRecord({ Entity: "Calls", APIData: callData }).then(function (data) {
        if (data.data && data.data[0].code === "SUCCESS") {
            toast("Call logged to CRM.");
        } else {
            console.error("Call log response:", data);
            toast("Could not log call.", "error");
        }
    });
}

// ---------- Task creation ----------

function createTask() {
    var subject = document.getElementById("taskSubject").value.trim();
    var dueDate = document.getElementById("taskDueDate").value;
    var priority = document.getElementById("taskPriority").value;
    var ownerId = document.getElementById("taskOwner").value;
    var autoFollowUp = document.getElementById("autoFollowUp").checked;

    if (!subject) {
        toast("Subject is required.", "error");
        return;
    }

    var recordData = {
        "Subject": subject,
        "Due_Date": dueDate,
        "Priority": priority,
        "Status": "Not Started",
        "Owner": ownerId
    };

    ZOHO.CRM.API.insertRecord({ Entity: "Tasks", APIData: recordData }).then(function (data) {
        if (data.data[0].code === "SUCCESS") {
            document.getElementById("taskSubject").value = "";

            // Automation: chain a follow-up task 3 days after the due date
            if (autoFollowUp && dueDate) {
                var followUp = {
                    "Subject": "Follow up: " + subject,
                    "Due_Date": addDays(dueDate, 3),
                    "Priority": priority,
                    "Status": "Not Started",
                    "Owner": ownerId
                };
                ZOHO.CRM.API.insertRecord({ Entity: "Tasks", APIData: followUp }).then(function () {
                    toast("Task + follow-up created.");
                    refreshAll();
                });
            } else {
                toast("Task created.");
                refreshAll();
            }
        } else {
            toast("Error creating task.", "error");
        }
    });
}

// ---------- Navigation ----------

function openZohoTasks() {
    // Opens the Tasks module in the parent CRM window
    window.open("https://crm.zoho.com/crm/tab/Tasks", "_blank");
}

// ---------- Teams dialer ----------

function initiateTeamsCall() {
    var phone = document.getElementById("phoneNumber").value.trim();
    var saveTranscript = document.getElementById("recordTranscript").checked;

    if (!phone) {
        toast("Enter a phone number first.", "error");
        return;
    }

    toast("Connecting to Teams…");

    /* This fetch requires your backend server configured to handle
       Microsoft Graph API calls. Browsers cannot dial MS Teams directly. */
    fetch(TEAMS_BACKEND_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            phoneNumber: phone,
            requestTranscript: saveTranscript
        })
    })
    .then(function (response) { return response.json(); })
    .then(function (data) {
        toast("Call initiated via Teams.");
        if (saveTranscript && data.transcriptText) {
            saveGeneralTranscript(phone, data.transcriptText);
        }
    })
    .catch(function (error) {
        console.error("Teams Integration Error:", error);
        toast("Teams backend not connected.", "error");
    });
}

function saveGeneralTranscript(phone, transcriptText) {
    var callData = {
        "Subject": "Teams Call: " + phone,
        "Description": "Transcript:\n" + transcriptText,
        "Status": "Completed",
        "Call_Type": "Outbound"
    };

    ZOHO.CRM.API.insertRecord({ Entity: "Calls", APIData: callData }).then(function () {
        console.log("Transcript logged in Calls module.");
    });
}
