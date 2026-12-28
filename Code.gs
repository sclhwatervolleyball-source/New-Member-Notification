/**
 * 
 * Created 12/27/2026
 * Original Author: Anami Justesen
 * Current Owner: Anami Justesen
 * 
 * This script sends an email to the membership coordinator if there is a new member
 * that needs to be added to the membership roster.
 * 
 * It checks if there is anyone in the "New" tab of the New Players spreadsheet
 * who hasn't been added to the roster, but has paid dues and signed all forms.
 * 
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const UI = tryGetUI();

const MEMBERSHIP_COORD_PLUS_ADDR = "sclhwatervolleyball+membership@gmail.com";

const TAB_TO_CHECK = "New";

const FIRST_ROW_TO_CHECK = 5;

const LIABILITY_RELEASE_COLUMN = 5;
const MEMBERSHIP_APPLICATION_COLUMN = 6;
const DUES_PAID_COLUMN = 7;
const ADDED_TO_ROSTER_COLUMN = 8;

const EMAIL_SUBJECT = "Water Volleyball Membership";
const EMAIL_BODY = "There are new members that need to be added to the water volleyball membership roster.";


/**
 * Function tryGetUI
 * 
 * Tries to get the UI and return it.  If it fails, it returns null.
 * 
 * The SpreadsheetApp.getUi() function will fail when the script is called
 * in certain ways, such as from a time-based trigger.
 * 
 * The global ui variable is assigned by this function.
 * Using this function allows the script to continue if getUi() failed.
 * This shouldn't cause any problems as long as the ui is not used.
 */
function tryGetUI() {
  try {
    const _ui = SpreadsheetApp.getUi();
    return _ui;
  } catch (error) {
    return null;
  }
}


/**
 * Function getMembershipCoordinatorEmail
 * 
 * Gets the email address of the membership coordinator.
 * Searches the email filters for a filter with a "To:" address of MEMBERSHIP_COORD_PLUS_ADDR.
 * The email address that this filter forwards the email to is the
 * membership coordinator's email address.
 * 
 * @returns   {string}  The membership coordinator's email address.
 */
function getMembershipCoordinatorEmail() {
  const filters = Gmail.Users.Settings.Filters.list(`me`).filter;
  var addr = "";

  // Search the filters for the membership coordinator's email address
  filters.forEach(filter => {
    if (filter.criteria.to == MEMBERSHIP_COORD_PLUS_ADDR) {
      addr = filter.action.forward;
    }
  });

  // Couldn't find the plus address.  Scream!
  if (addr == "") {
    throw `Couldn't find a filter for ${MEMBERSHIP_COORD_PLUS_ADDR}`;
  }

  // Return the membership coordinator's email address
  return addr;
}


/**
 * function: checkForNewMembers
 * 
 * Emails the membership coordinator if there are new members to be added.
 */
function checkForNewMembers() {
  const MEMBERSHIP_COORD_EMAIL_ADDR = getMembershipCoordinatorEmail();

  // Get the tab to check
  const tab = SS.getSheetByName(TAB_TO_CHECK);
  const lastRow = tab.getLastRow();
  var sendEmail = false;

  var liabilityRelease, membershipApplication, duesPaid, addedToRoster;

  Logger.log(`The Membership Coordinator's email address is ${MEMBERSHIP_COORD_EMAIL_ADDR}`);
  Logger.log(`Last Row is ${lastRow}`);

  // Check for new members that need to be added
  for (let idx = FIRST_ROW_TO_CHECK; idx <= lastRow; idx++) {
    // Get column values for this row
    liabilityRelease = tab.getRange(idx, LIABILITY_RELEASE_COLUMN).getValue().toString().trim();
    membershipApplication = tab.getRange(idx, MEMBERSHIP_APPLICATION_COLUMN).getValue().toString().trim();
    duesPaid = tab.getRange(idx, DUES_PAID_COLUMN).getValue().toString().trim();
    addedToRoster = tab.getRange(idx, ADDED_TO_ROSTER_COLUMN).getValue().toString().trim();
    Logger.log(`Row ${idx}: liabilityRelease = ${liabilityRelease}, membershipApplication = ${membershipApplication}, duesPaid = ${duesPaid}, addedToRoster = ${addedToRoster}`);

    // Check if the member needs to be added
    if ((addedToRoster == "") && (liabilityRelease != "") && (membershipApplication != "") && (duesPaid != "")){
      sendEmail = true;
      break;
    }
  }

  // Send the email if needed
  Logger.log(`Send email? ${sendEmail}`);
  if (sendEmail) {
    GmailApp.sendEmail(
      MEMBERSHIP_COORD_EMAIL_ADDR,
      EMAIL_SUBJECT,
      EMAIL_BODY
    );
  }
}


/**
 * Function onOpen
 * 
 * Add the "Check" menu to the spreadsheet with a "New Member Ready to Add" item.
 */
function onOpen () {
  //UI.createMenu("Check")
  //  .addItem("New Member Ready to Add", "checkForNewMembers")
  //  .addToUi();

  try {
    SpreadsheetApp.getUi()
      .createMenu("Check")
      .addItem("New Member Ready to Add", "checkForNewMembers")
      .addToUi();
  } catch (err) {
    console.error("onOpen failed: " + err.message);
    throw err;
  }
}
