// Declare constants
// wb = WorkBook && MedTrack = the name of the workbook
const wbMedTrack = SpreadsheetApp.getActive();
// ws = WorkSheet && "MedTrack" = the worksheet name
const wsMedTrack = wbMedTrack.getActiveSheet();
// ws = WorkSheet && "Veterinarian Info" = the worksheet name
const wsVetInfo = wbMedTrack.getSheetByName("Veterinarian Info");
// ws = WorkSheet && "AdministeredBy" = the worksheet name
const wsAdministeredBy = wbMedTrack.getSheetByName("Administered By");

// Declare the named ranges as constants:
// Administered By
const nrAdministeredBy = wbMedTrack.getRangeByName("AdministeredBy");
// Appointment Actions
const nrAppointmentActions = wbMedTrack.getRangeByName("AppointmentActions");
// Medical Diagnosis
const nrMedDiagnosis = wbMedTrack.getRangeByName("MedDiagnosis");
// Medication Dosage
const nrMedDosage = wbMedTrack.getRangeByName("MedDosage");
// Medication Frequency
const nrMedFrequency = wbMedTrack.getRangeByName("MedFrequency");
// Medication Management Plan Actions
const nrMedicationManagementPlanActions = wbMedTrack.getRangeByName("MedicationManagementPlanActions");
// Medication Name
const nrMedName = wbMedTrack.getRangeByName("MedName");
// Medication Price
const nrMedPrice = wbMedTrack.getRangeByName("MedPrice");
// Medication Purchase Frequency
const nrMedPurchaseFrequency = wbMedTrack.getRangeByName("MedPurchaseFrequency");
// Medication Purchase Source
const nrMedSource = wbMedTrack.getRangeByName("MedSource");
// Note Actions
const nrNoteActions = wbMedTrack.getRangeByName("NoteActions");
// Pet Name
const nrPetName = wbMedTrack.getRangeByName("PetName");
// Time Range
const nrTime = wbMedTrack.getRangeByName("Time");
// Veterinarian Name
const nrVetName = wbMedTrack.getRangeByName("VetName");

// Old and New Value Info
var oldVal;
var newVal;

// Row and Column counters
var intSourceRow;
var intSourceCol;
var intRow;
var intCol;

function onEdit(e) {
  oldVal = e.oldValue.toLowerCase();
  newVal = e.value.toLowerCase();

  intSourceRow = e.range.getRow();
  intSourceCol = e.range.getColumn();

  var intStartIndex = 0;
  var intEndIndex = wsMedTrack.getSheetName().toString().indexOf(": ") > -1 ? wsMedTrack.getSheetName().toString().indexOf(": ") : wsMedTrack.getSheetName().toString().length;
  var newSheetName = wsMedTrack.getSheetName().substring(intStartIndex, intEndIndex);

  if (oldVal == "medtrack" && newVal == "add") {
    // Create a new sheet:

    // Step 1: Set the source Worksheet's selected value back to the original value
    wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("MedTrack");

    // Step 2: Try to create a new sheet but show an alert if the sheet name already exists
    try {
      // Create the new Worksheet and set the name
      wbMedTrack.duplicateActiveSheet().setName(newSheetName);
      // Set the Pet's Name value to "Please Select:"
      wbMedTrack.getActiveSheet().getRange(3, 3).setValue("Please Select:");
      wbMedTrack.getActiveSheet().getRange(4, 3).setValue("Please Select:");
    } catch (ex) {
      showAlert(ex.toString());
    }

    // Done
  } else if ((intSourceRow == 3 && intSourceCol == 3) && (wsMedTrack.getRange(intSourceRow, intSourceCol - 1).getValue().toString().toLowerCase() == "pet's name:") && (newVal != oldVal)) {
    // Rename the sheet in question to include the initial Worksheet name and the selected pet's name:

    // Step 1: Default the name back to the base Worksheet name if "please select:" is selected
    // Step 2: If the pet's name isn't included in the Worksheet name then set the new Worksheet name to include the pet's name
    try {
      if (newVal == "please select:") {
        wsMedTrack.setName(wsMedTrack.getSheetName().substring(intStartIndex, intEndIndex));
      } else {
        wsMedTrack.setName(wsMedTrack.getSheetName().substring(intStartIndex, intEndIndex) + ": " + wsMedTrack.getRange(intSourceRow, intSourceCol).getValue());
      }
    } catch (ex) {
      showAlert(ex.toString());
    }

    // Done
  } else if (oldVal == "medication management plan" && newVal == "add") {
    // If MedicalManagementPlan.Add == True:

    // Step 1: Find the first empty row
    intRow = findFirstEmptyRow(intSourceRow + 2, intSourceCol);
    
    // Step 2: Insert a new row
    insertNewRow(intRow);

    // Step 3: Set the new row with borders and font
    formatNewMedicationManagementPlanCells(intRow);

    // Step 4: Populate the new row with the Data Validation Rules
    //populateMedicationManagementPlanCellValues(intRow);

    // Set Medication Name Data Validation rule and default value:
    wsMedTrack.getRange(intRow, 2)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(nrTime).build())
      .setValue(nrTime.getDisplayValue().toString());

    // Set Medication Dosage Data Validation rule and default value:
    wsMedTrack.getRange(intRow, 3)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(nrMedName).build())
      .setValue(nrMedName.getDisplayValue().toString());

    // Set Medication Dosage Frequency Data Validation rule and default value:
    wsMedTrack.getRange(intRow, 4)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(nrMedDosage).build())
      .setValue(nrMedDosage.getDisplayValue().toString());

    // Set Medication Dosage Time Data Validation rule and default value:
    wsMedTrack.getRange(intRow, 5)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(nrMedFrequency).build())
      .setValue(nrMedFrequency.getDisplayValue().toString());

    // Set Medication Administered By Data Validation rule and default value:
    wsMedTrack.getRange(intRow, 6)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(nrAdministeredBy).build())
      .setValue(nrAdministeredBy.getDisplayValue().toString());

    // Step 5: Change the source cell back to its original value
    wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Medication Management Plan");

    // Done
  } else if (oldVal == "medication management plan" && newVal == "clear") {
    // If MedicalManagementPlan.Clear == True:

    // Step 1: Find the first empty row
    intRow = findFirstEmptyRow(intSourceRow + 2, intSourceCol);

    // Step 2: Delete the row range
    wsMedTrack.deleteRows(intSourceRow + 2, (intRow - (intSourceRow + 2)));

      // Set the bottom border of the Medical Management Plan selector
      wsMedTrack.getRange(intSourceRow, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      wsMedTrack.getRange(intSourceRow + 1, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);

    // Step 3: Change the source cell back to its original value
    wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Medication Management Plan");

    // Done
  } else if (intSourceCol == 6) {
    // If MedicalManagementPlan.AdministeredBy.Value.Changes == True

    // Step 1: Set the row and column counts
    intRow = 2;
    intCol = 1;

    // Step 2: Find a match from the selected cell in the Administered By sheet and get that row
    while (wsAdministeredBy.getRange(intRow, intCol).getValue().toString() != "" && wsAdministeredBy.getRange(intRow, 1).getValue().toLowerCase() != newVal) {
      intRow++;
    }

    // Step 3: Apply the preferred color to the wsMedTrack cells to match the preferred color in the wsAdministeredBy worksheet
    wsMedTrack.getRange(intSourceRow, 2, 1, 5).setBackground(wsAdministeredBy.getRange(intRow, intCol + 1).getBackground());

    // Done
  } else if (oldVal == "appointment info" && newVal == "add") {
    // If AppointmentInfo.Add == True:

    // Step 1: Get the first available row for new appointment info
    intRow = findFirstAvailableNoteRow(intSourceRow + 2, intSourceCol);

    // Step 2: Add the new row
    wsMedTrack.insertRowBefore(intRow);

    // Step 3: Format the new row
    // Set the background color, font, text alignment and borders:
    wsMedTrack.getRange(intRow, 2, 1, 5)
      .setBackground("#ffffcc")
      .setFontColor("#000000")
      .setFontFamily("Arial")
      .setFontSize(14)
      .setNumberFormat("@STRING@")
      .setVerticalAlignment(DocumentApp.VerticalAlignment.TOP)
      .setBorder(true, null, null, null, true, null, "#000000", SpreadsheetApp.BorderStyle.SOLID)
      .setBorder(null, true, true, true, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    // Step 4: Set cell values:
    // Set the Date Selector data validation rule
    wsMedTrack.getRange(intRow, 2)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireDate())
      .setNote("Double-click to select the date");

    // Step 5: Set the Time Selector Data Validation rule and default value
    wsMedTrack.getRange(intRow, 3)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(wbMedTrack.getRangeByName("Time")).build())
      .setValue(wbMedTrack.getRangeByName("Time").getDisplayValue().toString());

    // Step 6: Set the Veterinarian Name Data Validation rule and default value
    wsMedTrack.getRange(intRow, 4)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(wbMedTrack.getRangeByName("VetName")).build())
      .setValue("Please Select:");

    // Step 7: Set the Vertinarian Address note
    wsMedTrack.getRange(intRow, 5).setNote("Google Maps link will be created once the Veterinarian Name is selected.");

    // Step 8: Keep the last cell clear but add a note to enter the attenddee names
    wsMedTrack.getRange(intRow, 6).setNote("Enter Attendee Info Here");

    // Step 9: Set the bottom border of the Appointment Info selector
    wsMedTrack.getRange(intSourceRow, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);
    wsMedTrack.getRange(intSourceRow + 1, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);

    // Step 10: Change the source cell back to its original value
    wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Appointment Info");

    // Done
  } else if (newVal == "delete row") {
    // Delete Row functionality
    // If the active cell has a thick border then delete that row and set the row above it to the thick border
    if (wsMedTrack.getActiveCell().getBorder().getBottom().getBorderStyle() == SpreadsheetApp.BorderStyle.SOLID_MEDIUM) {
      // Step 1: Set intRow to the row above the selected cell
      intRow = intSourceRow - 1;

      // Step 2: Delete the row in question
      wsMedTrack.deleteRow(intSourceRow);

      // Step 3: Set the bottom border to the row above it
      wsMedTrack.getRange(intRow, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

      // Done
    } else {
      // Step 1: Simply delete the row
      wsMedTrack.deleteRow(intSourceRow);
    }

    // Done
  } else if (intSourceCol == 4) {
    // Find the row header
    intRow = intSourceRow;
    // If VetName.Change == True:

    // Step 1: Make sure that the change belongs to the "Vet/Cardiologist" row
    while (wsMedTrack.getRange(intRow, intSourceCol).getValue().toLowerCase() != "vet/cardiologist") {
      intRow--;
    }

    // Step 2: Set the row and column counts to 1
    intRow = 1;
    intCol = 1;

    // Step 3: Get the row count by looping through the VetInfo Worksheet to find a match
    while (wsVetInfo.getRange(intRow, intCol).getValue() != "" && newVal != wsVetInfo.getRange(intRow, intCol).getValue().toString().toLowerCase()) {
      intRow++;
    }

    // If the value of the "Vet/Cardiologist" cell does not equal "Please Select" then do the following:
    if (wsMedTrack.getRange(intSourceRow, intSourceCol).getValue().toString().toLowerCase() != "please select:") {
      // Build the directions link:
      // Set the text style
      var linkFormat = SpreadsheetApp.newTextStyle()
        .setFontFamily("Arial")
        .setFontSize(14)
        .setForegroundColor("#000000")
        .setUnderline(false)
        .build();
      // Set the link info
      var directionsLink = SpreadsheetApp.newRichTextValue()
        .setText(wsVetInfo.getRange(intRow, intCol + 1).getValue().toString())
        .setLinkUrl("https://www.google.com/maps/place/" + wsVetInfo.getRange(intRow, intCol + 1).getValue().toString())
        .setTextStyle(linkFormat)
        .build();

      // Insert the link into the destination cell
      wsMedTrack.getRange(intSourceRow, intSourceCol + 1).setRichTextValue(directionsLink);

      // Done
    } else {
      // No match found. Set the address value to "No match found"
      wsMedTrack.getRange(intSourceRow, intSourceCol + 1).setValue("");
    }
  } else if (oldVal == "appointment info" && newVal == "clear") {
    // Step 1: Find the first empty row
    try {
      intRow = findFirstAvailableNoteRow(intSourceRow + 2, intSourceCol);
      var intRowsToDelete;
      // Step 2: Delete the row range
      wsMedTrack.deleteRows(intSourceRow + 2, intRow - (intSourceRow + 2));

      // Step 3: Change the source cell back to its original value
      wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Appointment Info");

      // Done
    } catch (ex) {
      showAlert(ex.toString());
    }
    // Done
  } else if (oldVal == "notes" && newVal == "add") {
      // If Notes.Add == True:

      // Step 1: Find the first available row
      intRow = findFirstAvailableNoteRow(intSourceRow + 1, intSourceCol);

      // Step 2: Add a new row
      insertNewRow(intRow, intSourceCol);

      // Step 3: Format the new note row
      formatNewNoteRow(intRow, intSourceCol);

      // Step 4: Change the actions title back to its original value
      wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Notes");

      // Done
  } else if (oldVal == "notes" && newVal == "clear") {
    // If Notes.Clear == True:

      // Step 1: Find the last populated row
      intRow = findFirstAvailableNoteRow(intSourceRow + 1, intSourceCol);

      // Step 2: Get Row Count:
      var intRowCount = intRow - (intSourceRow + 1);

      // Step 3: Delete all rows within the destination range
      clearRows(intSourceRow + 1, intRowCount);

      // Step 4: Set the bottom border of the Notes selector
      wsMedTrack.getRange(intSourceRow, 2, 1, 5).setBorder(null, null, true, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);

      // Step 5: Change the actions title back to "Notes"
      wsMedTrack.getRange(intSourceRow, intSourceCol).setValue("Notes");

      // Done
  }
}

// Now I have to figure out how to OOP the bejesus out of this stuff to make it more efficient... yay

// Find the first available row under Medication Management Plan
function findFirstEmptyRow(r, c) {
  try {
    while ((wsMedTrack.getRange(r, c).getValue().toString() != "") && (wsMedTrack.getRange(r, c).getBackground().toLowerCase().toString() != "#ffffcc")) {
      r++;
    }
    return r;
  } catch (ex) {
    showAlert(ex.toString());
  }
}

// Find the first available row under Notes
function findFirstAvailableNoteRow(r, c) {
  while (wsMedTrack.getRange(r, c).getBackground().toUpperCase().toString() == "#FFFFCC") {
    r++;
  }
  return r;
}

// Insert a new row for the action in question
function insertNewRow(r) {
  try {
    wsMedTrack.insertRowBefore(r);
  } catch (ex) {
    showAlert(ex.toString());
  }
}

// Populate the new row with the data validation rules as defined in the DataValidation sheet for the Medication Management Plan selection
function populateMedicationManagementPlanCellValues(intRow) {
  var intSRCRow = 2;
  var intSRCCol = 3;
  var intDSTCol = 2;

  /*
  try {
    var sourceRange = wsDataValidationRules.getRange(2, 3, 1, 4).getDataValidation().copy();
    var destinationRange = wsMedTrack.getRange(intRow, 2, 1, 4).setDataValidation(sourceRange);
  } catch (ex) {
    showAlert(ex.toString());
  }
  */

  while (intDSTCol <= 6) {
    // Set Destination column data validation rules
    try {
      wsMedTrack.getRange(intRow, intDSTCol).setDataValidation(wsDataValidationRules.getRange(intSRCRow, intSRCCol).getDataValidation().copy()).setValue("Please Select:");
    } catch (ex) {
      showAlert(ex.toString());
    }

    intSRCCol++;
    intDSTCol++;
  }
}

function formatNewMedicationManagementPlanCells(intRow) {
  try {
    // Set Borders:
    // Top Border:
    wsMedTrack.getRange(intRow, 2, 1, 5).setBorder(true, null, null, null, true, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);
    // Left, Right and Bottom Borders:
    wsMedTrack.getRange(intRow, 2, 1, 5).setBorder(null, true, true, true, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    // Set Font Style:
    wsMedTrack.getRange(intRow, 2, 1, 5).setFontFamily("Arial").setFontColor("#000000").setFontSize(14).setNumberFormat("@STRING@");
  } catch (ex) {
    showAlert(ex.toString());
  }
}

function clearRows(intRowStart, intRowCount) {
  try {
    wsMedTrack.deleteRows(intRowStart, intRowCount);
  } catch (ex) {
    showAlert(ex.toString());
  }
}

function formatNewNoteRow(intRow, intCol) {
  // Merge the cells:
  wsMedTrack.getRange(intRow, intCol, 1, 5).mergeAcross();

  // Set the border:
  // Top Border
  wsMedTrack.getRange(intRow, intCol).setBorder(true, null, null, null, null, null, "#000000", SpreadsheetApp.BorderStyle.SOLID);
  // Left, Bottom and Right Borders
  wsMedTrack.getRange(intRow, intCol).setBorder(null, true, true, true, true, null, "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Set Background and Font:
  wsMedTrack.getRange(intRow, intCol).setBackground("#ffffcc").setFontColor("#000000").setFontFamily("Arial").setFontSize(14).setValue("Highlight and enter new note here");

  // Set WordWrap to True
  wsMedTrack.getRange(intRow, intCol).setWrap(true);
}

// Show when something is fucked...
function showAlert(msg) {
  SpreadsheetApp.getUi().alert(msg, SpreadsheetApp.getUi().ButtonSet.OK);
}