// 1. Initialize Zoho SDK on page load
ZOHO.embeddedApp.init().then(function() {
    console.log("Zoho App initialized. Loading Calendar and Users...");
    loadCalendar();
    loadUsers(); // <-- This tells the widget to fetch your team members!
});

// --- USER FETCHING LOGIC ---
function loadUsers() {
    // Ask Zoho for a list of all Active Users
    ZOHO.CRM.API.getAllUsers({Type:"ActiveUsers"}).then(function(data){
        var ownerSelect = document.getElementById("taskOwner");
        ownerSelect.innerHTML = ""; // Clear the "Loading users..." text

        if(data.users) {
            // Loop through the users and add them to the dropdown
            data.users.forEach(function(user) {
                var option = document.createElement("option");
                option.value = user.id; // Zoho needs the backend ID
                option.text = user.full_name; // You see the friendly name
                ownerSelect.add(option);
            });
        } else {
            ownerSelect.innerHTML = "<option value=''>Error loading users</option>";
        }
    });
}

// --- CALENDAR LOGIC ---
function loadCalendar() {
    ZOHO.CRM.API.searchRecord({Entity:"Tasks", Type:"criteria", Query:"(Status:equals:Not Started)"})
    .then(function(data){
        var eventsArray = [];
        
        if(data.data) {
            data.data.forEach(function(task) {
                if(task.Due_Date) {
                    eventsArray.push({
                        title: task.Subject,
                        start: task.Due_Date,
                        color: task.Priority === 'High' ? '#dc3545' : '#0d6efd' 
                    });
                }
            });
        }

        var calendarEl = document.getElementById('calendar');
        var calendar = new FullCalendar.Calendar(calendarEl, {
            initialView: 'dayGridMonth',
            events: eventsArray,
            headerToolbar: {
                left: 'prev,next',
                center: 'title',
                right: 'today'
            }
        });
        calendar.render();
    });
}

// --- TASK ADDER LOGIC ---
function createTask() {
    var subject = document.getElementById("taskSubject").value;
    var dueDate = document.getElementById("taskDueDate").value;
    var priority = document.getElementById("taskPriority").value;
    var ownerId = document.getElementById("taskOwner").value; // Grab the selected Owner ID

    if(!subject) {
        document.getElementById("taskStatus").innerHTML = "<span class='text-danger'>Subject is required.</span>";
        return;
    }

    // Structure the data for Zoho CRM, now including the Owner
    var recordData = {
        "Subject": subject,
        "Due_Date": dueDate,
        "Priority": priority,
        "Status": "Not Started",
        "Owner": ownerId 
    };

    document.getElementById("taskStatus").innerHTML = "Creating...";

    ZOHO.CRM.API.insertRecord({Entity:"Tasks", APIData:recordData}).then(function(data){
        if(data.data[0].code === "SUCCESS"){
            document.getElementById("taskStatus").innerHTML = "<span class='text-success'>Task Created!</span>";
            document.getElementById("taskSubject").value = ""; 
            
            // Reload calendar to show new task
            loadCalendar(); 
            
            // Clear success message after 3 seconds
            setTimeout(() => { document.getElementById("taskStatus").innerHTML = ""; }, 3000);
        } else {
            document.getElementById("taskStatus").innerHTML = "<span class='text-danger'>Error creating task.</span>";
        }
    });
}

// --- TEAMS DIALER LOGIC ---
function initiateTeamsCall() {
    var phone = document.getElementById("phoneNumber").value;
    var saveTranscript = document.getElementById("recordTranscript").checked;

    if(!phone) {
        document.getElementById("callStatus").innerHTML = "<span class='text-danger'>Enter a phone number.</span>";
        return;
    }

    document.getElementById("callStatus").innerHTML = "Connecting to Teams...";

    /* IMPORTANT: This fetch requires your backend server configured to handle 
      Microsoft Graph API calls. Browsers cannot dial MS Teams directly via Javascript. 
    */
    fetch('https://your-backend-server.com/api/make-teams-call', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ 
            phoneNumber: phone, 
            requestTranscript: saveTranscript 
        })
    })
    .then(response => response.json())
    .then(data => {
        document.getElementById("callStatus").innerHTML = "<span class='text-success'>Call initiated!</span>";
        
        if(saveTranscript && data.transcriptText) {
            saveGeneralTranscript(phone, data.transcriptText);
        }
    })
    .catch(error => {
        console.error("Teams Integration Error:", error);
        document.getElementById("callStatus").innerHTML = "<span class='text-danger'>Backend server not connected.</span>";
    });
}

function saveGeneralTranscript(phone, transcriptText) {
    var callData = {
        "Subject": "Teams Call: " + phone,
        "Description": "Transcript:\n" + transcriptText,
        "Status": "Completed",
        "Call_Type": "Outbound"
    };

    ZOHO.CRM.API.insertRecord({Entity:"Calls", APIData:callData}).then(function(data){
        console.log("Transcript logged in Calls module.");
    });
}