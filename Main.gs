/**
 * TENERE BATH & SHOWER - CRM LEAD INTAKE WEBHOOK
 * Target Sheet: Tenure_CRM_v14_LIVE(GS)
 * Endpoint: POST request from website contact/quote form
 */

const CONFIG = {
  // Verify this exact tab name matches your lead intake tab in the Google Sheet
  SHEET_NAME: "Leads", 
  // Optional: Set an email address to receive instant new-lead alerts, or leave blank ""
  NOTIFY_EMAIL: "" 
};

/**
 * Handles incoming POST requests from the website form
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000); // Wait up to 10 seconds to prevent concurrent write collisions

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getSheets()[0];

    // Parse incoming payload (supports both JSON fetch payloads and standard URL-encoded form posts)
    let data = {};
    if (e.postData && e.postData.type === "application/json") {
      data = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      data = e.parameter;
    }

    // Generate standardized Job ID and Timestamp
    const timestamp = new Date();
    const jobId = "TEN-" + Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");

    // Map incoming form fields to CRM columns
    // Adjust field keys (e.g., data.name, data.phone) if your website form uses different input names
    const newRow = [
      jobId,                                      // Col A: Job ID
      timestamp,                                  // Col B: Date Submitted
      "1. New Lead",                              // Col C: Lifecycle Stage
      data.name || data.fullName || "",           // Col D: Homeowner Name
      data.phone || "",                           // Col E: Phone
      data.email || "",                           // Col F: Email
      data.address || "",                         // Col G: Street Address
      data.city || data.jurisdiction || "",       // Col H: City / Jurisdiction
      data.zip || "",                             // Col I: ZIP Code
      data.projectType || data.service || "",     // Col J: Project Scope / System Type
      data.leadSource || "Website Form",          // Col K: Lead Source
      data.notes || data.message || ""            // Col L: Project Dimensions / Notes
    ];

    // Append the lead record to the bottom of the sheet
    sheet.appendRow(newRow);

    // Optional instant email notification
    if (CONFIG.NOTIFY_EMAIL) {
      MailApp.sendEmail({
        to: CONFIG.NOTIFY_EMAIL,
        subject: `New Tenere Lead: ${newRow[3]} (${newRow[7]})`,
        body: `Job ID: ${jobId}\nName: ${newRow[3]}\nPhone: ${newRow[4]}\nEmail: ${newRow[5]}\nCity: ${newRow[7]}\nScope: ${newRow[9]}\nNotes: ${newRow[11]}`
      });
    }

    // Return JSON success response with CORS headers compatibility
    return ContentService
      .createTextOutput(JSON.stringify({
        status: "success",
        jobId: jobId,
        message: "Lead recorded in Tenure CRM"
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: "error",
        message: error.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } finally {
    lock.releaseLock();
  }
}

/**
 * Handles GET requests for endpoint health checks
 */
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: "online",
      service: "Tenere CRM Webhook",
      timestamp: new Date().toISOString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}
