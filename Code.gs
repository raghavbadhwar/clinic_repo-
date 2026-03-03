/**
 * Adds a custom menu to the spreadsheet to easily run the update manually
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Clinic Tools')
      .addItem('Update Dashboard', 'updateDashboard')
      .addItem('Setup Dummy Data (Testing)', 'setup')
      .addToUi();
}

/**
 * Creates dummy data for testing purposes
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Appointments');
  if (!sheet) {
    sheet = ss.insertSheet('Appointments');
  } else {
    sheet.clear();
  }

  const headers = ['Patient Name', 'Phone Number', 'Email', 'Appointment Date (DD/MM/YYYY)', 'Appointment Time', 'Doctor Name', 'Status'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');

  const today = new Date();
  const yesterday = new Date(today.getTime() - 24 * 60 * 60 * 1000);
  const tomorrow = new Date(today.getTime() + 24 * 60 * 60 * 1000);

  const formatDate = (d) => `${d.getDate()}/${d.getMonth()+1}/${d.getFullYear()}`;

  const data = [
    ['John Doe', '123-456', 'john@example.com', formatDate(today), '10:00 AM', 'Dr. Smith', ''],
    ['Jane Smith', '987-654', 'jane@example.com', formatDate(tomorrow), '11:00 AM', 'Dr. Jones', 'Reminder Sent'],
    ['Bob Brown', '555-555', 'bob@example.com', formatDate(yesterday), '09:00 AM', 'Dr. Smith', ''],
    ['Alice White', '111-222', 'alice@example.com', formatDate(today), '02:00 PM', 'Dr. Adams', '']
  ];

  sheet.getRange(2, 1, data.length, headers.length).setValues(data);
}

/**
 * Main function to update the dashboard and color code the appointments sheet.
 * This can be triggered hourly or assigned to a button.
 */
function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const appointmentsSheet = ss.getSheetByName('Appointments');
  if (!appointmentsSheet) {
    SpreadsheetApp.getUi().alert('Appointments sheet not found!');
    return;
  }

  const dataRange = appointmentsSheet.getDataRange();
  const data = dataRange.getValues();
  const numRows = data.length;

  if (numRows <= 1) return; // No data

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // Calculate "this week" bounds (assuming week starts on Sunday)
  const startOfWeek = new Date(today);
  startOfWeek.setDate(today.getDate() - today.getDay());
  const endOfWeek = new Date(startOfWeek);
  endOfWeek.setDate(startOfWeek.getDate() + 6);

  let stats = {
    appointmentsToday: 0,
    appointmentsThisWeek: 0,
    remindersSent: 0,
    pendingReminders: 0,
    doctorStats: {}
  };

  const backgrounds = [];
  // Keep header row unchanged
  const headerBackground = appointmentsSheet.getRange(1, 1, 1, data[0].length).getBackgrounds()[0];
  backgrounds.push(headerBackground);

  // Process each appointment row
  for (let i = 1; i < numRows; i++) {
    const row = data[i];
    const dateStr = row[3]; // Column D
    const doctorName = row[5]; // Column F
    const status = row[6]; // Column G

    const apptDate = parseDate(dateStr);
    let rowColor = null; // White/Default

    if (status === "Reminder Sent") {
      rowColor = '#d9ead3'; // Light green
      stats.remindersSent++;
    } else if (apptDate) {
      stats.pendingReminders++;

      const apptTime = apptDate.getTime();
      const todayTime = today.getTime();

      if (apptTime === todayTime) {
        rowColor = '#fff2cc'; // Light yellow
      } else if (apptTime < todayTime) {
        rowColor = '#f4cccc'; // Light red
      }
    }

    // Fill the row with the calculated color
    backgrounds.push(new Array(row.length).fill(rowColor));

    // Update numerical stats
    if (apptDate) {
      if (apptDate.getTime() === todayTime) {
        stats.appointmentsToday++;
      }
      if (apptDate >= startOfWeek && apptDate <= endOfWeek) {
        stats.appointmentsThisWeek++;
      }
    }

    if (doctorName) {
      if (!stats.doctorStats[doctorName]) {
        stats.doctorStats[doctorName] = 0;
      }
      stats.doctorStats[doctorName]++;
    }
  }

  // Apply colors to Appointments sheet
  dataRange.setBackgrounds(backgrounds);

  // Render Dashboard
  renderDashboard(ss, stats);
}

/**
 * Helper function to parse Date from DD/MM/YYYY format or Date object
 */
function parseDate(dateString) {
  if (!dateString) return null;
  if (dateString instanceof Date) {
    const d = new Date(dateString.getTime());
    d.setHours(0, 0, 0, 0);
    return d;
  }

  const parts = String(dateString).split('/');
  if (parts.length === 3) {
    const d = new Date(parts[2], parts[1] - 1, parts[0]);
    d.setHours(0, 0, 0, 0);
    return d;
  }
  return null;
}

/**
 * Builds and updates the Dashboard sheet
 */
function renderDashboard(ss, stats) {
  let dashboardSheet = ss.getSheetByName('Dashboard');
  if (!dashboardSheet) {
    dashboardSheet = ss.insertSheet('Dashboard', 0);
  } else {
    dashboardSheet.clear();
  }

  // Setup Columns
  dashboardSheet.setColumnWidth(1, 20); // Spacer
  dashboardSheet.setColumnWidth(2, 250);
  dashboardSheet.setColumnWidth(3, 150);
  dashboardSheet.setColumnWidth(4, 250);
  dashboardSheet.setColumnWidth(5, 150);

  // Title
  dashboardSheet.getRange('B2:E2').merge().setValue('Clinic Dashboard')
    .setFontSize(24).setFontWeight('bold').setHorizontalAlignment('center');

  dashboardSheet.getRange('B3:E3').merge().setValue('Last Updated: ' + new Date().toLocaleString())
    .setFontSize(10).setFontStyle('italic').setHorizontalAlignment('center');

  // Summary Cards
  dashboardSheet.getRange('B5').setValue('Appointments Today').setFontWeight('bold');
  dashboardSheet.getRange('C5').setValue(stats.appointmentsToday)
    .setFontSize(16).setHorizontalAlignment('center').setBackground('#fff2cc'); // Yellow

  dashboardSheet.getRange('B7').setValue('Appointments This Week').setFontWeight('bold');
  dashboardSheet.getRange('C7').setValue(stats.appointmentsThisWeek)
    .setFontSize(16).setHorizontalAlignment('center').setBackground('#cfe2f3'); // Light Blue

  dashboardSheet.getRange('D5').setValue('Reminders Sent').setFontWeight('bold');
  dashboardSheet.getRange('E5').setValue(stats.remindersSent)
    .setFontSize(16).setHorizontalAlignment('center').setBackground('#d9ead3'); // Green

  dashboardSheet.getRange('D7').setValue('Pending Reminders').setFontWeight('bold');
  dashboardSheet.getRange('E7').setValue(stats.pendingReminders)
    .setFontSize(16).setHorizontalAlignment('center').setBackground('#f4cccc'); // Red

  dashboardSheet.getRange('B5:E7').setBorder(true, true, true, true, false, false);

  // Doctor-wise Breakdown Table
  dashboardSheet.getRange('B10:C10').merge().setValue('Doctor Breakdown')
    .setFontSize(14).setFontWeight('bold');

  dashboardSheet.getRange('B11').setValue('Doctor Name').setFontWeight('bold').setBackground('#efefef');
  dashboardSheet.getRange('C11').setValue('Appointments').setFontWeight('bold').setBackground('#efefef');

  const doctors = Object.keys(stats.doctorStats);
  let startRow = 12;

  const doctorColors = ['#e6b8af', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#cfe2f3', '#d9d2e9', '#ead1dc'];

  for (let i = 0; i < doctors.length; i++) {
    const doctor = doctors[i];
    const count = stats.doctorStats[doctor];
    const color = doctorColors[i % doctorColors.length];

    dashboardSheet.getRange(startRow, 2).setValue(doctor).setBackground(color);
    dashboardSheet.getRange(startRow, 3).setValue(count).setBackground(color).setHorizontalAlignment('center');
    startRow++;
  }

  if (doctors.length > 0) {
    dashboardSheet.getRange(11, 2, doctors.length + 1, 2).setBorder(true, true, true, true, true, true);
  }
}

/**
 * ==============================================================================
 * INSTRUCTIONS FOR SETTING UP THE AUTO-REFRESH BUTTON:
 * 1. Open the "Dashboard" sheet.
 * 2. Go to Insert > Drawing.
 * 3. Draw a button shape (e.g., rounded rectangle) and add text like "Refresh Dashboard".
 * 4. Save and Close.
 * 5. Click on the new drawing in the sheet, click the three vertical dots (top right of drawing).
 * 6. Select "Assign script".
 * 7. Type "updateDashboard" (without quotes) and click OK.
 *
 * INSTRUCTIONS FOR SETTING UP HOURLY AUTOMATIC TRIGGER:
 * 1. Open the script editor (Extensions > Apps Script).
 * 2. Click the "Triggers" icon (looks like an alarm clock) on the left sidebar.
 * 3. Click "+ Add Trigger" in the bottom right corner.
 * 4. Set the following options:
 *    - Choose which function to run: "updateDashboard"
 *    - Choose which deployment should run: "Head"
 *    - Select event source: "Time-driven"
 *    - Select type of time based trigger: "Hour timer"
 *    - Select hour interval: "Every hour"
 * 5. Click Save. You may need to grant permissions for the script to run automatically.
 * ==============================================================================
 */
