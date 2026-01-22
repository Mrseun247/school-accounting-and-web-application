function doGet(e){
  const a=e.parameter.action;
  let r={success:false};

  try{
    if(a=="signupAdmin") r=signupAdmin(e);
    if(a=="loginAdmin") r=loginAdmin(e);
    if(a=="addStudent") r=addStudent(e);
    if(a=="searchStudent") r=searchStudent(e);
    if(a=="addFee") r=addFee(e);
    if(a=="addPayment") r=addPayment(e);
    if(a=="getStudentFees") r=getStudentFees(e);
    if(a=="getStudentStatement") r=getStudentStatement(e);
    if(a=="getStudentAccount") r=getStudentAccount(e);
    if(a=="getReport") r=getReport(e);
  }catch(err){
    r={success:false,message:err.message};
  }

  return ContentService.createTextOutput(
    `${e.parameter.callback}(${JSON.stringify(r)})`
  ).setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function ss(){ return SpreadsheetApp.getActive(); }

// AUTH
function signupAdmin(e){
  ss().getSheetByName("Admins")
    .appendRow([e.parameter.email,e.parameter.password]);
  return {success:true};
}

function loginAdmin(e){
  const r=ss().getSheetByName("Admins").getDataRange().getValues();
  for(let i=1;i<r.length;i++)
    if(r[i][0]==e.parameter.email && r[i][1]==e.parameter.password)
      return {success:true,email:r[i][0]};
  return {success:false,message:"Invalid login"};
}

// STUDENTS
function addStudent(e){
  const sheet = ss().getSheetByName("Students");
  const lastRow = sheet.getLastRow();
  let newId;

  if (lastRow < 2) { // Assuming row 1 is the header
    newId = "VMCS0001";
  } else {
    const lastId = sheet.getRange(lastRow, 1).getValue();
    const idNumber = parseInt(lastId.substring(4), 10);
    const nextIdNumber = idNumber + 1;
    newId = "VMCS" + ("0000" + nextIdNumber).slice(-4);
  }
  
  sheet.appendRow([newId, e.parameter.name, e.parameter.class, e.parameter.gender, e.parameter.parentName]);
  
  return {success:true, studentID: newId};
}

function searchStudent(e){
  const q=e.parameter.query.toLowerCase();
  const data=ss().getSheetByName("Students").getDataRange().getValues();
  const students = data.slice(1) // remove header
    .filter(row => row.join(" ").toLowerCase().includes(q))
    .map(row => ({
      id: row[0],
      name: row[1],
      class: row[2],
      gender: row[3],
      parentName: row[4]
    }));
  return {
    success:true,
    students: students
  };
}

// FEES
function addFee(e) {
  const sheet = ss().getSheetByName("Fees");
  const term = e.parameter.term;
  const studentClass = e.parameter.class;
  const total = e.parameter.total;

  const feeItems = {};
  for (const key in e.parameter) {
    if (key !== 'action' && key !== 'term' && key !== 'class' && key !== 'total' && key !== 'callback') {
      feeItems[key] = e.parameter[key];
    }
  }
  
  const feeItemsJSON = JSON.stringify(feeItems);
  
  // This assumes the 'Fees' sheet has columns: Term, Class, Total, FeeItemsJSON
  sheet.appendRow([term, studentClass, total, feeItemsJSON]);

  return { success: true, message: 'Fee registered successfully.' };
}

// PAYMENTS
function addPayment(e) {
  const sheet = ss().getSheetByName("Payments");
  const paymentId = "P-" + Date.now();
  const studentID = e.parameter.studentID;
  const date = e.parameter.date;
  const amountPaid = e.parameter.amountPaid;
  const feeItems = e.parameter.feeItems;

  // Assumes 'Payments' sheet columns: PaymentID, StudentID, Date, AmountPaid, FeeItems
  sheet.appendRow([paymentId, studentID, date, amountPaid, feeItems]);

  return { success: true, message: 'Payment recorded successfully.' };
}

// ACCOUNT
function getStudentAccount(e){
  const id=e.parameter.studentID;
  let tf=0,tp=0;

  ss().getSheetByName("Fees").getDataRange().getValues()
    .forEach((r,i)=>{ if(i && r[1]==id) tf+=Number(r[2]); });

  ss().getSheetByName("Payments").getDataRange().getValues()
    .forEach((r,i)=>{ if(i && r[1]==id) tp+=Number(r[2]); });

  return {success:true,totalFee:tf,totalPaid:tp,balance:tf-tp};
}

function getStudentFees(e) {
  const studentID = e.parameter.studentID;

  // 1. Find Student and Class
  const studentsSheet = ss().getSheetByName("Students");
  const studentsData = studentsSheet.getDataRange().getValues();
  const studentRow = studentsData.find(row => row[0] === studentID);
  if (!studentRow) {
    return { success: false, message: "Student not found." };
  }
  const student = { id: studentRow[0], name: studentRow[1], class: studentRow[2] };

  // 2. Find latest fee structure for the student's class
  const feesSheet = ss().getSheetByName("Fees");
  const feesData = feesSheet.getDataRange().getValues();
  const feeStructureRow = feesData.slice(1).reverse().find(row => row[1] === student.class);
  if (!feeStructureRow) {
    return { success: false, message: "No fee structure found for class " + student.class };
  }
  const feeItems = JSON.parse(feeStructureRow[3]);

  // 3. Calculate balance for each fee item
  const outstandingFees = {};
  for (const feeName in feeItems) {
      outstandingFees[feeName] = parseFloat(feeItems[feeName]) || 0;
  }

  return { success: true, student: student, fees: outstandingFees };
}

function getStudentStatement(e) {
  const studentID = e.parameter.studentID;

  // 1. Find Student and Class
  const studentsSheet = ss().getSheetByName("Students");
  const studentsData = studentsSheet.getDataRange().getValues();
  const studentRow = studentsData.find(row => row[0] === studentID);
  if (!studentRow) {
    return { success: false, message: "Student not found." };
  }
  const student = { id: studentRow[0], name: studentRow[1], class: studentRow[2] };

  // 2. Find latest fee structure for the student's class
  const feesSheet = ss().getSheetByName("Fees");
  const feesData = feesSheet.getDataRange().getValues();
  const feeStructureRow = feesData.slice(1).reverse().find(row => row[1] === student.class);
  
  let feeStructure = {};
  let totalFee = 0;
  if (feeStructureRow) {
      feeStructure = JSON.parse(feeStructureRow[3]);
      totalFee = parseFloat(feeStructureRow[2]) || 0;
  }

  // 3. Get all payments for this student
  const paymentsSheet = ss().getSheetByName("Payments");
  const paymentsData = paymentsSheet.getDataRange().getValues();
  const paymentsHistory = [];
  let totalPaid = 0;
  paymentsData.slice(1).forEach(row => {
    if (row[1] === studentID) {
      const payment = {
        id: row[0],
        date: new Date(row[2]).toLocaleDateString(),
        amount: parseFloat(row[3]) || 0,
        items: row[4]
      };
      paymentsHistory.push(payment);
      totalPaid += payment.amount;
    }
  });

  const balance = totalFee - totalPaid;

  return { 
    success: true, 
    student: student, 
    feeStructure: feeStructure,
    totalFee: totalFee,
    payments: paymentsHistory,
    totalPaid: totalPaid,
    balance: balance
  };
}

function getReport(e) {
  const term = e.parameter.term; // We get the term, but may not be able to use it effectively.
  
  const studentsSheet = ss().getSheetByName("Students");
  const feesSheet = ss().getSheetByName("Fees");
  const paymentsSheet = ss().getSheetByName("Payments");

  const studentsData = studentsSheet.getDataRange().getValues().slice(1);
  const feesData = feesSheet.getDataRange().getValues().slice(1);
  const paymentsData = paymentsSheet.getDataRange().getValues().slice(1);

  // 1. Create a map of students for easy lookup
  const studentMap = {};
  studentsData.forEach(row => {
    const studentID = row[0];
    studentMap[studentID] = {
      id: studentID,
      name: row[1],
      class: row[2],
      totalFee: 0,
      amountPaid: 0
    };
  });

  // 2. Create a map of the latest fee for each class
  const classFeeMap = {};
  feesData.forEach(row => {
    const studentClass = row[1];
    const total = parseFloat(row[2]) || 0;
    // This will overwrite older fees, leaving only the latest for each class
    classFeeMap[studentClass] = total; 
  });

  // 3. Assign totalFee to each student based on their class
  for (const studentID in studentMap) {
    const student = studentMap[studentID];
    student.totalFee = classFeeMap[student.class] || 0;
  }
  
  // 4. Aggregate payments for each student
  paymentsData.forEach(row => {
    const studentID = row[1];
    const amountPaid = parseFloat(row[3]) || 0;
    if (studentMap[studentID]) {
      studentMap[studentID].amountPaid += amountPaid;
    }
  });

  // 5. Convert map to array for the response
  const report = Object.values(studentMap).map(s => ({
    studentID: s.id,
    name: s.name,
    class: s.class,
    amountPaid: s.amountPaid,
    totalFee: s.totalFee // The client expects this to calculate balance
  }));
  
  return { success: true, payments: report };
}
