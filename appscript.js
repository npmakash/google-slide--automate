function generateSlides() {
  var spreadsheetId = "SpreadSheet_ID";
  var sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName("Sheet8");
  
  // Get last row dynamically
  var lastRow = sheet.getLastRow();
  
  // Now fetch all data from B3 to last row
  var data = sheet.getRange(3, 2, lastRow - 2, 8).getValues();
  // (3 = start row, 2 = column B, 8 columns B→I)

  var presentationId = "Presentation_ID";
  var presentation = SlidesApp.openById(presentationId);

  var templateSlide = presentation.getSlides()[0];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];

    var number = row[0];
    var question = row[1];
    var optionA = row[2];
    var optionB = row[3];
    var optionC = row[4];
    var optionD = row[5];
    var answer = row[6];
    var explanation = row[7];

    if (!number || !question) continue;

    var newSlide = presentation.appendSlide(templateSlide);

    newSlide.replaceAllText("{{number}}", number);
    newSlide.replaceAllText("{{question}}", question);
    newSlide.replaceAllText("{{optionA}}", optionA);
    newSlide.replaceAllText("{{optionB}}", optionB);
    newSlide.replaceAllText("{{optionC}}", optionC);
    newSlide.replaceAllText("{{optionD}}", optionD);
    newSlide.replaceAllText("{{answer}}", answer);
    newSlide.replaceAllText("{{explanation}}", explanation);
  }

  console.log("All slides generated successfully!");
}
