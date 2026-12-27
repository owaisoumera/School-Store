//USE NEWEST SHEET DATABASE ID 
const supersheet = SpreadsheetApp.openById("YOUR_SPREADSHEET_ID_REDACTED") //The ID of the spreadsheet is the long sequence between two slashes in the link 
const sheetI = supersheet.getSheetByName('inventory'); //This extracts one tab of the spreadsheet to "sheetI"
const sheetU = supersheet.getSheetByName('users');
const sheetR = supersheet.getSheetByName('records');
const sheetS = supersheet.getSheetByName('shift');

let alluserdict;
let allitemlist;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index');
}

function recipt(customerinfo,checkoutlist){
  let total = 0;
  let htbody = `This is a recipt for what you purchased at the school store today:<br><span style="color:#F0F0F0;">\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/</span><span style = "font-family: 'Courier New', monospace; font-weight:bold;">`;
  for (let i =0; i<checkoutlist.length;i++){
    htbody += "<br>You bought " + checkoutlist[i]["amount"] + " " + checkoutlist[i]["item"]  +" for $"+  checkoutlist[i]["cost"];
    total +=checkoutlist[i]["cost"];
      }
    htbody+= "<br>Your cashier was " +checkoutlist[0]["cashier"]; 
    htbody+= "<br>Your total was $" +total; 

    htbody +="</span><br><span style='color:#F0F0F0;'>\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/\\/</span><br><br>Thank you for buying at the school store. All proceeds go to charity. Try out our special addition Hershey Kisses!<br>The Den School Store Team<br>--<br>If you have any suggestions or feedback let us know <a href=\'https://docs.google.com/forms/d/e/1FAIpQLSebqbfmEtYI7bMKr3PCi7lX2XLLG4v-K9qDgYsirmyMz8YLXw/viewform?usp=dialog\'>HERE</a> "
  let email = customerinfo["first"][0]+customerinfo["last"]+"@ideaventionsacademy.org";

  MailApp.sendEmail({
    to: email,
    subject: 'School Store reciept',
    htmlBody: htbody,
  });
}

function transpose(a)
{
  return Object.keys(a[0]).map(function (c) { return a.map(function (r) { return r[c]; }); });
}

const signdata = sheetU.getDataRange().getValues();
const passcodes = transpose(signdata)[5];

function addmoney(name,amount){
  let data = sheetU.getDataRange().getValues(); //Data from sheetU (users tab of database)
  let id = transpose(data)[0] //Transpose rotates data so that columns become rows; [0] takes first row of transposed data (containing IDs) and puts it in "id"
  id = id.slice(1,id.length) //Eliminates first item of new "id" list (header)
  let first = transpose(data)[2].slice(1,id.length) //Similar process, extracts all but header of first name data to "first"
  let last = transpose(data)[3].slice(1,id.length) //You get the idea
  let names = first.map((i, o) => i + " " + last[o]); //Combines first and last names into full names with spaces, stored in "names"
  const finish = data[names.indexOf(name)+1][1] + amount //Finds index of inputted name in "names," finds corresponding row in data, adds money to balance column (column [1])
  sheetU.getRange(names.indexOf(name)+2,2).setValue(String(finish))
  return sheetU.getDataRange().getValues()[names.indexOf(name)+1]
}

function usersAndNames(){
//NAMES
  let data = sheetI.getDataRange().getValues();
  let names = transpose(data)[0];
  let cost = transpose(data)[2];
  let stock = transpose(data)[3];
  allitemlist = [names.slice(1,names.length), cost.slice(1,cost.length),stock.slice(1,stock.length)];

//USERS
  let dataB = sheetU.getDataRange().getValues();
  let id = transpose(dataB)[0]
  id = id.slice(1,id.length)
  let first = transpose(dataB)[2].slice(1,id.length)
  let last = transpose(dataB)[3].slice(1,id.length)
  let money = transpose(dataB)[1].slice(1,id.length).map(a => Number.parseFloat(a).toFixed(2))
  let level = transpose(dataB)[4].slice(1,id.length)

  let name = first.map((i, o) => i + " " + last[o]);
  let namedict = {}

  for (let i = 0; i < name.length; i++) {
    namedict[name[i]] = {'first':String(first[i]),'last':String(last[i]),'id':id[i],'level':String(level[i]),'money':money[i]}
  }

  return [namedict, allitemlist];

}

function names() {
  let data = sheetI.getDataRange().getValues();
  let names = transpose(data)[0];
  let cost = transpose(data)[2];
  let stock = transpose(data)[3];
  allitemlist = [names.slice(1,names.length), cost.slice(1,cost.length),stock.slice(1,stock.length)];
  return allitemlist;
}

function sign(value) {
  let user = signdata[passcodes.indexOf(value)]
  if (user == null){return 'error'}
  if (value == ''){return 'error'}
  else{return [user[2]+' '+user[3],user[4]]}
}
function users() {
  let data = sheetU.getDataRange().getValues();

  let id = transpose(data)[0]
  id = id.slice(1,id.length)
  let first = transpose(data)[2].slice(1,id.length)
  let last = transpose(data)[3].slice(1,id.length)
  let money = transpose(data)[1].slice(1,id.length).map(a => Number.parseFloat(a).toFixed(2))
  let level = transpose(data)[4].slice(1,id.length)

  let name = first.map((i, o) => i + " " + last[o]);
  let namedict = {}
  for (let i = 0; i < name.length; i++) {
    namedict[name[i]] = {'first':String(first[i]),'last':String(last[i]),'id':id[i],'level':String(level[i]),'money':money[i]}
  }

  return [namedict,"N/A"];
}

function write(v) {
  names()
  for (let i = 0; i < v.length; i++) {
    sheetR.appendRow([v[i].item,v[i].amount,v[i].cost,v[i].time,v[i].date,v[i].name,v[i].cashier]);
    let inventorystock = sheetI.getRange(allitemlist[0].indexOf(v[i].item)+2,4);
    if (inventorystock.getValues()[0]  != ""){
    inventorystock.setValue(inventorystock.getValues()[0]-v[i].amount)
    }
  }

}

function logshift(v) {
  sheetS.appendRow([v.name,v.day,v.date,v.timestart,v.timeend,v.elaps,v.shift,v.customers,'Coming soon'])
}




