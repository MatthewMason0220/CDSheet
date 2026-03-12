// Frequently used variables
const ss = SpreadsheetApp.getActiveSpreadsheet();
const ws = ss.getActiveSheet();
const refs = ss.getSheetByName("Refs.");
const fields = refs.getRange("NoteFields").getValues();

// A formater to turn numbers in to currency format.
const USDollar = new Intl.NumberFormat('en-US', {style: 'currency', currency: 'USD',});

/**  This is a test function so that you can pass parameters for testing other functions. */
function TestLocalFunction(){
  NewDraftCOC(5.5, false, 360, 5, "", null, null, '90%', false, "new lock", 4.5, 4, null, null, null, null, null, null, null, null, null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null,null)
  // DRAFTEMAIL("state", 6.5, "cash-out refi", false, 0, false, 100000, 12.5, false, 0, 0, 0, .15, 0);
  // DRAFTCOC(6.75, 2.924, null,"as is",false, 100, 2.513,8);
  // STATESPECIFICINFO(57025103938, "FL - Florida");
}

function Testing(){
 
  let verbiageList = ws.getRange("VerbiageCoordinates").getValues();

  let verbiageInfo = verbiageList.find((e) => e[0] == "LockNew");
  let verbiage = ws.getRange(verbiageInfo[1]).getValue();
  
  verbiage = verbiage.replace(/X/, 5);
  
  Logger.log(verbiage.toString());
}

/**
 * these actions happen when the spreadsheet is opened
 */
function onOpen() {
  // Adds a menu item to the top bar called Note Actions
  SpreadsheetApp.getUi()
    .createMenu("Note Actions")
    .addItem("Clear Note", "CLEARNOTES")
    .addItem("Save Note", "SAVENOTE")
    .addItem("Load Note", "LOADNOTE")
    .addItem("Delete Note", "DELETENOTE")
    .addToUi();

  // Creates a dropdown to select a file to load.
  var folderList = DriveApp.getFoldersByName("CDNotes");
  if (folderList.hasNext()){
    list = GETNOTEFILES();
  }
  else{
    DriveApp.createFolder("CDNotes")
  }

  UpdateLoadCellList();  
    
  ws.getRange("H1").setValue(fileName);
  ws.getRange('i2').setValue(file.getLastUpdated().toString().substring(0,25));

  // Dailog box alert letting the user know the note was saved
  SpreadsheetApp.getUi().alert("Note Saved");
}

function onEdit(e){

}

/**
 * Gets a file if it exists or creates one if it does not.
 * returns a file.
 */
function GetSelectedFile(){
  let folder;
  let fileName = ws.getRange("B2").getValue() + " " + ws.getRange("B1").getValue();

if (fileName.trim().length > 0) {
    // Gets existing folder or creates one if it does not exist
    var folderList = DriveApp.getFoldersByName("CDNotes");
    folderList.hasNext() ? folder = folderList.next() :  folder = DriveApp.createFolder("CDNotes");

    // Checks to see if the file exists and either saves data to existing file or creates a new one.
    var fileList = folder.getFilesByName(fileName);
    Logger.log(fileList.hasNext());
    if (fileList.hasNext()){
      return fileList.next();
    }
    else {
      return DriveApp.createFile(fileName, "Placeholder");
    }
  }
}

/**
 * Load the file using a dynamic list
 * 
 * TODO: Need to update the 'NoteFields' list with 2nd column that has coordinates of field.
 */
function NewLoadMethod(){
  var folderList = DriveApp.getFoldersByName("CDNotes");
  
  if (folderList.hasNext()){
    let folder = folderList.next();
    let fileName = ws.getRange('H1').getValue();
    let fileList = folder.getFilesByName(fileName);
    
    if (fileList.hasNext()){
      let file = fileList.next();
      ws.getRange('I2').setValue(file.getLastUpdated().toString().substring(0,25));
      let document = XmlService.parse(file.getBlob().getDataAsString());
      let root = document.getRootElement();
     
      CLEARNOTES();
      ws.getRange('H1').setValue(fileName);
        ws.getRange('I2').setValue(file.getLastUpdated().toString().substring(0,25));

      for (let i = 0; i < fields.length; i++) {
        let field = fields[i];
        if (root.getChild(field[0]) != null){
          
        ws.getRange(field[1]).setValue(root.getChild(field[0]).getText());
        }
      }      
    }    
  }
}

/**
 * Uses the Named Range "NoteFields" to get the fields
 */
function NewSaveMethod(){
  const root = XmlService.createElement('CDNotes');

  for (let i = 0; i < fields.length; i++){
    // Field Index 0 = Field Name, Index 1 = Field Coordinate
    let field = fields[i];
    root.addContent(XmlService.createElement(field[0]).setText(ws.getRange(field[1]).getValue()));
  }

  let doc = XmlService.createDocument(root);   
  let fileBody = XmlService.getPrettyFormat().format(doc);

    // Get the current note and formats it for saving
  let folder;
  let file = GetSelectedFile();
  let fileName = ws.getRange("B2").getValue() + " " + ws.getRange("B1").getValue();

  // Gets existing folder or creates one if it does not exist
  var folderList = DriveApp.getFoldersByName("CDNotes");
  folderList.hasNext() ? folder = folderList.next() :  folder = DriveApp.createFolder("CDNotes");

  file.setContent(fileBody);
  file.moveTo(folder);

  UpdateLoadCellList();
  ws.getRange("H1").setValue(fileName);
  ws.getRange('I2').setValue(file.getLastUpdated().toString().substring(0,25));

  // Dailog box alert letting the user know the note was saved
  SpreadsheetApp.getUi().alert("Note Saved");
}

/**
 * Updates cell H1 with a list of all files in the CDNotes folder.
 */
function UpdateLoadCellList(){
  var list = GETNOTEFILES();

  // puts an option at the beginning of the list
  list.unshift("--- Select Note ---");

  // Creates a rule for the cell where a value in the cell has to match the one in the provided list.
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
  var cell = ws.getRange('H1');
  cell.setDataValidation(rule);
}

/**
 * Helper function to get a string array of all files currently in the CDNotes folder.
 */
function GETNOTEFILES(){
  let folderList = DriveApp.getFoldersByName("CDNotes");
  if (folderList.hasNext()){
    let fileList = [];
    let files = folderList.next().getFiles();
    
    while (files.hasNext()){
      const file = files.next();
      fileList.push(file.getName());
    }
    return fileList;
  }
}

/**
 * Prompts a dialog box to confirm deletion of the note and then removes it.
 */
function DELETENOTE(){
  // The name of the file to be deleted. Currently hard coded to a specific cell.
  let fileName = ws.getRange('H1').getValue();

  var ui = SpreadsheetApp.getUi();
  var result = ui.alert(`Are you sure you want to delete ${fileName}?`, ui.ButtonSet.OK_CANCEL);
  
  if (result == ui.Button.OK){
  var folderList = DriveApp.getFoldersByName("CDNotes");
  if (folderList.hasNext()){
    let folder = folderList.next();  
    let fileList = folder.getFilesByName(fileName);
    if (fileList.hasNext()){
      fileList.next().setTrashed(true);
        UpdateLoadCellList();
        ws.getRange("H1").setValue("--- Select Note ---");
        ui.alert(`${fileName} deleted.`)
      }
    }
  }
}

/**
 * Clears all the notes to prepare for a new file.
 */
function CLEARNOTES(){  
  ws.getRange('B1:B29').clearContent();
  ws.getRange('D6:D7').clearContent();
  ws.getRange('E2').clearContent();
  ws.getRange('D9:D13').clearContent();
  ws.getRange('C16').clearContent();
  ws.getRange('D16').clearContent();
  ws.getRange('C19').clearContent();
  ws.getRange('C30').clearContent();
  ws.getRange('D19:D29').clearContent();
  ws.getRange('F5:F23').clearContent();
  ws.getRange(`E25`).clearContent();
  ws.getRange('I2').clearContent();

  LoadDefaultValues();
  ws.getRange("H1").setValue("--- Select Note ---");
  UpdateLoadCellList();
}

/**
 * Returns true if the item is in the 2d array.
 * @param {array} array 2d array to check for the value.
 * @param {object} item The item to be searched in the 2d array.
 * @return True if the item is somewhere in the array.
 */
function ITEMEXISTS(array, item) {
  for (let i = 0; i < array.length; i++) {
    for (let j = 0; j < array[i].length; j++) {
      if (array[i][j] === item) {
        return true;
      }
    }
  }
  return false;
}

/**
 * Gets an object from a 2d array based on the item at the provided index number.
 * @param {array} array The provided array to search.
 * @param {object} key The value to compare against.
 * @param {int} indexNumber The index of the value to compare the key against.
 * @return an object of the given array's type or null if nothing can be found.
 */
function GETOBJECT(array, key, indexNumber){
  for (let i = 0; i < array.length; i++) {
    let item = array[i];
    if (item[indexNumber] == key){
      return array[i];
    }
  }
  return null;
}

/**
 * Tells the user relevant State Information.
 * @param {string} loanNumber The current loan number
 * @param {string} currentState The state the loan is in
 * @customfunction
 */
function STATESPECIFICINFO(loanNumber, currentState){
let output = [];
let isNotRetail = !loanNumber.toString().startsWith('7');

// Logic for State Specific Steps. Array last updated 10/30/2025
if (currentState.length > 0){
  if (isNotRetail & loanNumber > 0){  
    let stateStepsList = refs.getRange("State_Specific_Steps").getValues();
    let stateSteps = ITEMEXISTS(stateStepsList, currentState);
    output.push(`State Steps: ${stateSteps ? "Yes" : "No"}`);
  }
  else{
    //Retail_State_Specific_Steps
    let stateStepsList = refs.getRange("Retail_State_Specific_Steps").getValues();
    let stateSteps = ITEMEXISTS(stateStepsList, currentState);
    output.push(`State Steps: ${stateSteps ? "Yes" : "No"}`);
  }

  // Logic for if a state disclosure is needed
  let disclosureList = refs.getRange("Lock_in_Agreement_States").getValues();
  let stateDisclosure = ITEMEXISTS(disclosureList, currentState);
  output.push(`State Disclosure: ${stateDisclosure ? "Yes" : "No"}`)
  

  // Logic for State and Contact License numbers.  
  let licenseInfo = GETOBJECT(refs.getRange("License_Requirements").getValues(), currentState, 0)
  licenseInfo[1] == "Yes" ? output.push("State License: Needed") : output.push("State License: Not Needed") ;
  licenseInfo[2] == "Yes" ? output.push("Contact License: Needed") : output.push("Contact License: Not Needed") ;

  // Logic for State Spouse Signing Requirements  
  let spouseSigning = GETOBJECT(refs.getRange("State_Spouse_Requirements").getValues(), currentState, 0)
  output.push(`Spouse: ${spouseSigning[1]}`);
  
}

return output.join("\n");
}


/**
 * Based on loan type determines what the allowed percentage of LtV is. 
 * @param {string} loanType The name of the loan type.
 * @param {string} cashOption The selected cash option.
 * @param {bool} priceHit Whether the loan has a price hit.
 * @return a string of the permitted percentage.
 * @customfunction
 */
function LTVRATE(loanType, cashOption, priceHit){
  
    output = 0;

  if (loanType == "VA"){
    if (priceHit){
      output = 100;
    }
    else{
      output = 90;
    }
  }

  else if (loanType == "FHA"){
    if (cashOption == "Cash-Out Refi"){
      output = 80;
    }
    else{
      output = 97.75;
    }
  }

  return output;
}

/**
 * Creates Email Template based on values provided.
 * @param {number} loanNumber The id number of the current loan
 * @param {string} state The US state the loan is in.
 * @param {number} rate The Locked rate of the loan.
 * @param {bool} qmNeeded true if QM is needed.
 * @param {number} cashToClose true if cash is from borrower
 * @param {bool} needSpouse true if we are missing spouse info
 * @param {number} loanAmount Current loan amount.
 * @param {number} loanToValue Current loan to value percent
 * @param {bool} requestFeeSheet True if a fee sheet is required
 * @param {bool} needTitle true if we are missing title info
 * @param {number} failAmount Amount of the compliance fail
 * @param {number} aporNumber APOR amount if there is a compliance fail
 * @param {number} rateReduction Rate reduction value
 * @param {number} cure The amount that needs to be cured
 * @return a formatted email string.
 * @customfunction
 */
function DRAFTEMAIL(loanNumber, state, rate, cashOption, needItp, qmNeeded, cashToCloseType, cashToClose, needSpouse, loanAmount, loanToValue, requestFeeSheet, needTitle, failType, failAmount, aporNumber, hasUnallowables, requestFeesApproval, rateReduction, cure){

let timeOfDay = "";
  var currentDate = new Date();
  var curHR = currentDate.getHours();
  if (curHR < 12)
  {
    timeOfDay = "Good Morning,";
  }
  else {
    timeOfDay = "Good Afternoon,";
  }
  // An Array that combines together the body of the email.
  let text = [`${timeOfDay}`];

let test = 1;

    if (cure > 0){
    text.push(`We are seeing a total increase in CUREFEE for the amount of ${USDollar.format(cure)}. Is there a valid reason for this increase? If not, the difference will need to be cured.`);
  }

  if (hasUnallowables === true){
    text.push("Please note that we are getting an unallowable fees fail that you will need to get with your Account Manager with to fix prior to the loan closing. This will not hold up the ICD from being released \n(Unallowables breakdown Snippet)");
  }

  switch (cashToCloseType.toLowerCase()){
    case "cash to:":
    if (cashOption === "No Cash-Out Refi"){
      text.push(`Please note that we are currently showing cash TO the borrower in the amount of ${USDollar.format(cashToClose)} on this No cash-out refinance.`);
    }
      break;
    case "cash from:":
    if (cashOption != "No Cash-Out Refi"){
      text.push(`Please note that we are currently showing cash FROM the borrower in the amount of ${USDollar.format(cashToClose)} on this cash-out refinance.`);
    }
      break;
  }

  if (failAmount > 0){
    failTypeString = failType.substring(0, failType.length - 1);
    let failVerbiage = `a ${failTypeString} fail`;
  if (failTypeString == 'ATR/QM' || failTypeString == 'Enterprise Rules' || failTypeString == 'Other'){
    failVerbiage = `an ${failTypeString} fail`;
  }

    text.push(`We are getting ${failVerbiage} for ${USDollar.format(failAmount)}. The APOR is currently at ${aporNumber}%
  (Breakdown Snippet)`)
  }  

  if (needItp === true){
    text.push('Will you please confirm if we have received intent to proceed from the borrower on this file, and the date it was received?')
  }

  if (qmNeeded === true){
    text.push(`I have checked our system and I don't see a QM form uploaded for the current lock. Please provide a QM form for the current lock at a rate of ${rate}%`);
  }

  if (needSpouse === true){
    text.push(`According to EC the borrower is marked as married, Please confirm and provide the spouse's name as ${state.substring(5)} is a spousal state and this needs to be on the CD.`)
  }
  if (requestFeeSheet === true){
    text.push(`Please provide a title fee sheet for the desired loan amount.
    \tCurrent loan amount is ${USDollar.format(loanAmount)}
    \tLTV: ${loanToValue}%`)
  }

  if (needTitle === true){
    text.push(
    `Please provide the following information for the title company.
    \tTitle Company's name:
    \tAddress:
    \tTitle Reference Number:
    \tCompany State License ID:
    \tMain Contact's Name:
    \tMain Contact's State License ID:
    \tEmail:
    \tPhone Number:`)
  }

  if (rateReduction <= 0.1499999999999999 && rateReduction >= 0 && loanNumber.toString().startsWith("5")){
    text.push('The ATR/QM has been setup per the form provided and it does not meet our criteria of .15% reduction in rate from the undiscounted rate per every 1% discount charged. Please provide an updated QM Form.') 
  }

  /**  
   * If there are more than just one item to email on will add numbering to the beginning of each item. 
   * Since 'Good Day' is the first array item the counting starts on the values after that.
  */
  if (text.length > 2){
    for (let i = 0;i < text.length; i++){
      if (i != 0){
        text[i] = `${i}. `+ text[i];
      }
    }
  }

  if (requestFeesApproval === true){
    text.push(
`Currently we have BORROWERSNAME on the Closing Disclosure, Please confirm the name of the spouse to be listed on the CD (if applicable)

Loan Amount: ${USDollar.format(loanAmount)}
LTV: ${loanToValue}%
${cashToCloseType.substring(0, cashToCloseType.length - 1)} the borrower: ${USDollar.format(cashToClose)}
(snippet COC page 3)
Please see attached and advise if we are good to send an initial CD

Thank you!`)
  }

  return text.join("\n\n");
}

/**
 * Creates COC based on values provided.
 * @param {number} loanRate The current loan rate
 * @param {number} points The current loan points
 * @param {string} borrower The name of the borrower to add to the COC
 * @param {string} propCondition Appraisal status
 * @param {string} dislcoseLoanAmt True if the loan amount has decreased
 * @param {number} ltvPercent The LTV limit for the given loan type
 * @param {number} aprChange Change in APR
 * @param {string} discloseLock Determinse the type of lock verbiage needed
 * @param {number} floodCert The flood fee before being changed to 6$
 * @param {string} appraisalChange Indicates if the appraisal value increased or decreased
 * @param {bool} dailyInterest True if daily interest value has changed from LE
 * @param {bool} hoiChange True if Homeowners Insurance changed
 * @param {bool} propTax True if property tax has changed
 * @param {bool} mipChange True if the Motage Insurance Premium has changed
 * @param {string} settlementfee Value indicating if the fee changed
 * @param {string} closingFee Value indicating if the fee changed
 * @param {string} endorsementFee Value indicating if the fee changed
 * @param {string} notaryFee Value indicating if the fee changed
 * @param {string} recordingFee Value indicating if the fee changed 
 * @param {string} recordingServiceFee Value indicating if the service fee changed
 * @param {string} docPrepFee Value indicating if the fee changed
 * @param {string} cplFee Value indicating if the fee changed
 * @param {string} lendersIns Value indicating if the fee changed
 * @param {string} transferTax Value indicating if the fee changed
 * @param {string} additonalComments COC comments to add to the end
 * @param {object} ut1 a cell added to the arguments to force updates on change.
 * @customfunction
 */
function DRAFTCOC(loanRate, loanTermChange, loanTerm, points, borrower, propCondition, discloseLoanAmt, ltvPercent, aprChange, discloseLock, leRate, lePoints, floodCert, appraisalChange, dailyInterest, hoiChange, propTax, mipChange, additonalComments, ut1, ut2, ut3, ut4, ut5, ut6, ut7, ut8, ut9, ut10, ut11, ut12, ut13, ut14, ut15, ut16, ut17, ut18, ut19, ut20){
  let text = []
  
  
  // Logic for lock disclosing verbiage
  switch (discloseLock.toLowerCase()){
    case "new lock":
      text.push(`Pricing is changing from ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts, to the locked rate of  ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts, per the borrower's request. `);
      break;

    case "lock":
      text.push(`The loan was locked at ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts, per the borrower's request.`);
      break;

    case "relocked":
    text.push(`The loan was locked at ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts and was relocked at ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts, per the borrower's request.`);
      break;

    case "pricing hit":
      text.push(`The loan was locked at ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts and was relocked at ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts, due to (put reason here for when discounts are increasing: pricing hit for what reason?)`);
      break;

    case "expired lock":
      text.push(`Because the previous lock expired pricing has changed from ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts and was relocked at ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts, per the borrower's request.`);
      break;

    case "extension cost":
// Ask Nolan about what needs to go in here.
      text.push(`The loan was extended at the same rate of ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% cost for a new price of ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% [discount points/lender credit] per the borrower's request.`);
      break;

    case "free extension":
      text.push(`The loan was extended at the same rate of ${loanRate === "" ? "X" : loanRate}% at no extra cost per the borrower's request.`);
      break;

    case "lpc to bpc":
      text.push(`Lock is changing from ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts with lender paid compensation, to the locked rate of  ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts with borrower paid compensation, per the borrower's request. `);
      break;

    case "bpc to lpc":
      text.push(`Lock is changing from ${leRate === "" ? "X" : leRate}% and ${lePoints === "" ? "X" : lePoints}% discounts  with borrower paid compensation, to the locked rate of  ${loanRate === "" ? "X" : loanRate}% and ${points === "" ? "X" : points}% discounts with lender paid compensation, per the borrower's request. `);
  }

    if (aprChange > .125){
      let lastIndex = text.length - 1;
      text[lastIndex] += "This caused a change in APR greater than .125%.";
    
  }

  switch(discloseLoanAmt){
    case "Increased Request":
      text.push("The loan amount increased per the borrower's request for an increased cash out amount. This resulted in an increase in percentage based settlement charges.");
      break;
    case "Increased Cash":
      text.push('The loan amount has increased to lower the cash from borrower per their request.  This resulted in an increase in percentage based settlement charges.')
      break;
    case "Decreased Appr":
      text.push(`The loan amount has been lowered to remain within ${ltvPercent}% loan to value ratio due to receiving the appraisal back showing a lower appraised value than estimated.`);
      break;
    case "Decreased Reason":
      text.push("The loan amount has been lowered to reduce the cash to borrower. This caused a decrease in percentage based fees. CHANGEREASON")
      break;
  } 

  if (loanTermChange === true){
    text.push(`Change in loan term from X to ${loanTerm} per the borrower's request.`);
  }


  if (borrower.length > 0){
    text.push(`${borrower} was added to the disclosure as a Title only individual per the borrower's request.`);
  }

  if (propCondition === "subj to change"){
    text.push(`Due to the appraisal report coming back as subject to repairs, a reinspection fee estimate of $200 has been added.`);
  }

  if (appraisalChange.length > 0){
    text.push(`The appraisal fee has ${appraisalChange} due to receiving an invoice that cost ${appraisalChange === "Increased" ? "more" : "less"} than initially estimated.`);
  }

  if (floodCert > 0){
    text.push(`Pricing for the flood certification was updated from $${floodCert} to $6`);
  }
  else if (floodCert === 0){
    text.push(`Flood certification of $6 was added.`);
  }

  if (dailyInterest === true){
    text.push("Closing date and date for disbursement of funds have been updated.");
  }
  
  if (hoiChange === true){
    text.push("Homeowners insurance has been updated due to receiving updated insurance documents.");
  }

  if (propTax === true){
    text.push("Property taxes have been updated due to receiving updated Tax documents.");
  }

  if (mipChange === true){
    text.push("Updated the Mortgage Insurance to match updated FHA guidelines.");
  }
   
  let titleFeesVerbiage = DraftTitleFees();
  if (titleFeesVerbiage.length > 0){
    text.push(DraftTitleFees());
  }

  

  if (additonalComments.length > 0){
    text.push(additonalComments)
  }

  return text.join("\n\n");
}

/**
 * @customfunction
 */
function NewDraftCOC(loanRate, loanTermChange, loanTerm, points, borrower, propCondition, discloseLoanAmt, ltvPercent, aprChange, discloseLock, leRate, lePoints, floodCert, appraisalChange, dailyInterest, hoiChange, propTax, mipChange, additonalComments, ut1, ut2, ut3, ut4, ut5, ut6, ut7, ut8, ut9, ut10, ut11, ut12, ut13, ut14, ut15, ut16, ut17, ut18, ut19, ut20){
let text = [];
let verbiageList = ws.getRange("VerbiageCoordinates").getValues();
let verbiageInfo;
let verbiage;

// Logic for lock disclosing verbiage
  switch (discloseLock.toLowerCase()){
    case "new lock":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockNew");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "lock":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockLoan");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      verbiage = verbiage.replace(/loanRate/, loanRate);      
      verbiage = verbiage.replace(/points/, points); 
      text.push(verbiage);
      break;

    case "relocked":
      verbiageInfo = verbiageList.find((e) => e[0] == "Relock");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "relocked reason":
      verbiageInfo = verbiageList.find((e) => e[0] == "RelockReason");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "pricing hit":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockExtensionPriceHit");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      break;

    case "expired lock":
      verbiageInfo = verbiageList.find((e) => e[0] == "RelockExpired");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "free extension":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockExtension");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "lpc to bpc":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockLPCtoBPC");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;

    case "bpc to lpc":
      verbiageInfo = verbiageList.find((e) => e[0] == "LockBPCtoLPC");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      if (leRate != "") { verbiage = verbiage.replace(/leRate/, leRate); }
      if (lePoints != "") { verbiage = verbiage.replace(/lePoints/, lePoints)}
      verbiage = verbiage.replace(/loanRate/, loanRate);
      verbiage = verbiage.replace(/points/, points);
      text.push(verbiage);
      break;
  }

    if (aprChange > .125){
      verbiageInfo = verbiageList.find((e) => e[0] == "APRchange");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      let lastIndex = text.length - 1;
      text[lastIndex] += verbiage;
    
  }

  switch(discloseLoanAmt){
    case "Increased Percent":
      verbiageInfo = verbiageList.find((e) => e[0] == "LoanIncreasePercent");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      text.push(verbiage);
      break;
    case "Decrease Cash":
      verbiageInfo = verbiageList.find((e) => e[0] == "LoanDecreaseCash");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      text.push(verbiage);
      break;
    case "Increase Cash":
      verbiageInfo = verbiageList.find((e) => e[0] == "LoanIncreaseCash");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      text.push(verbiage);
      break;
    case "Decrease Cash":
      verbiageInfo = verbiageList.find((e) => e[0] == "LoanDecreaseLTV");
      verbiage = ws.getRange(verbiageInfo[1]).getValue();
      verbiage = verbiage.replace(/80%/, ltvPercent);
      text.push(verbiage);
      break;
  } 

  if (loanTermChange === true){
    verbiageInfo = verbiageList.find((e) => e[0] == "LoanTerm");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    verbiage = verbiage.replace(/loanterm/, loanTerm);
    text.push(verbiage);
  }

  if (borrower.length > 0){
    verbiageInfo = verbiageList.find((e) => e[0] == "BorrowerAdded");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    verbiage = verbiage.replace(/(NEW BORROWER'S NAME)/, borrower);
    text.push(verbiage);
  }

  if (propCondition === "subj to change"){
    verbiageInfo = verbiageList.find((e) => e[0] == "ReinspectionFeeAdded");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(verbiage);
  }

  if (appraisalChange.length > 0){
    // rework logic on this one
    // verbiageInfo = verbiageList.find((e) => e[0] == "ReinspectionFeeAdded");
    // verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(`The appraisal fee has ${appraisalChange} due to receiving an invoice that cost ${appraisalChange === "Increased" ? "more" : "less"} than initially estimated.`);
  }

  if (floodCert > 0){
    verbiageInfo = verbiageList.find((e) => e[0] == "FloodFeeChange");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    verbiage = verbiage.replace(/8/, floodCert);
    text.push(verbiage);
  }
  else if (floodCert === 0){
    text.push(`Flood certification of $6 was added.`);
  }

  if (dailyInterest === true){
    verbiageInfo = verbiageList.find((e) => e[0] == "DailyInterestChange");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(verbiage);
  }
  
  if (hoiChange === true){
    verbiageInfo = verbiageList.find((e) => e[0] == "HomeownersInsurance");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(verbiage);
  }

  if (propTax === true){
    verbiageInfo = verbiageList.find((e) => e[0] == "PropertyTax");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(verbiage);
  }

  if (mipChange === true){
    verbiageInfo = verbiageList.find((e) => e[0] == "MortageInsuranceUpdated");
    verbiage = ws.getRange(verbiageInfo[1]).getValue();
    text.push(verbiage);
  }
   
  let titleFeesVerbiage = DraftTitleFees();
  if (titleFeesVerbiage.length > 0){
    text.push(DraftTitleFees());
  }

  if (additonalComments.length > 0){
    text.push(additonalComments)
  }

  return text.join("\n\n");

}

/**
 * Creates a string of title fees based on what title fee fields are populated.
 */
function DraftTitleFees(){
  let output = [];
  for (let i = 0; i < fields.length; i++){
    let field = fields[i];
    if (field[0].includes('cocFee')){
      let feeName = ws.getRange(field[1]).getValue();
      let feeChange = ws.getRange(`F${field[1].substring(1)}`).getValue();
      if (feeName != "" && feeChange != ""){
        // Need to find better solution than hard coding the relevant field.        
        output.push(`${feeName} ${feeChange}`);
      }
    }
  }
  if (output.length > 0){
  return `The following title fees have been updated due to receiving an updated fee sheet from title: ${output.join(", ")}`;
  }
  else {
    return output;
  }
}

/**
 * Inputs default values For fields with defined default values
 */
function LoadDefaultValues(){
  for (let i = 0; i < fields.length; i++){
    let field = fields[i];
    let defaultValue = field[2];
    if (defaultValue != ""){
      ws.getRange(field[1]).setValue(defaultValue);
    }
  }
}



