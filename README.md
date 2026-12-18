
const SHEET_NAME = "Admissions";
const PHOTO_FOLDER = "VIDYA STUDY POINT PHOTOS";

function setup() {
  const ss = SpreadsheetApp.create("VIDYA STUDY POINT ADMISSION RECORDS");
  const sheet = ss.getActiveSheet();
  sheet.setName(SHEET_NAME);

  sheet.appendRow([
    "Admission ID", "Date", "Student Name",
    "Father Name", "Mother Name", "DOB",
    "Class", "Mobile", "Address", "Photo URL"
  ]);

  const folder = DriveApp.createFolder(PHOTO_FOLDER);
  const props = PropertiesService.getScriptProperties();
  props.setProperty("SPREADSHEET_ID", ss.getId());
  props.setProperty("PHOTO_FOLDER_ID", folder.getId());

  Logger.log("Spreadsheet: " + ss.getUrl());
  Logger.log("Photo Folder: " + folder.getUrl());
}

function doPost(e) {
  try {
    const p = e.parameter;
    const props = PropertiesService.getScriptProperties();

    const ss = SpreadsheetApp.openById(
      props.getProperty("SPREADSHEET_ID")
    );
    const sheet = ss.getSheetByName(SHEET_NAME);

    let photoUrl = "";

    if (p.photoData) {
      const match = p.photoData.match(/^data:(.+);base64,(.+)$/);
      if (match) {
        const blob = Utilities.newBlob(
          Utilities.base64Decode(match[2]),
          p.photoType || match[1],
          p.photoName || "student.jpg"
        );

        const file = DriveApp.getFolderById(
          props.getProperty("PHOTO_FOLDER_ID")
        ).createFile(blob);

        photoUrl = file.getUrl();
      }
    }

    const id = "VSP-" + new Date().getTime();

    sheet.appendRow([
      id, new Date(), p.studentName || "",
      p.fatherName || "", p.motherName || "",
      p.dob || "", p.className || "",
      p.mobile || "", p.address || "", photoUrl
    ]);

    return ContentService.createTextOutput(
      JSON.stringify({success:true, admissionId:id})
    ).setMimeType(ContentService.MimeType.JSON);

  } catch(error) {
    return ContentService.createTextOutput(
      JSON.stringify({success:false, error:error.message})
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return HtmlService.createHtmlOutput(
    "<h2>VIDYA STUDY POINT Admission System Active</h2>"
  );
}
