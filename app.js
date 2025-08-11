const xlsx = require("xlsx");
const fs = require("fs");

const workbook = xlsx.readFile("contacts.xlsx");
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];

// แปลง worksheet เป็น array ของแถว (แบบ raw)
const range = xlsx.utils.decode_range(worksheet["!ref"]);
const result = [];

// เริ่มจากแถวที่ 2 (สมมติแถว 1 คือ header)
for (let rowNum = range.s.r + 1; rowNum <= range.e.r; rowNum++) {
  // อ่านค่าจากคอลัมน์ B=1, C=2, D=3 (0-based index)
  const cellB = worksheet[xlsx.utils.encode_cell({ r: rowNum, c: 1 })];
  const cellC = worksheet[xlsx.utils.encode_cell({ r: rowNum, c: 2 })];
  const cellD = worksheet[xlsx.utils.encode_cell({ r: rowNum, c: 3 })];

  result.push({
    document: cellB ? cellB.v : "",
    firstname: cellC ? cellC.v : "",
    phone: cellD ? cellD.v : "",
    received: false,
  });
}

// เขียน JSON ลงไฟล์
fs.writeFileSync("output.json", JSON.stringify(result, null, 2), "utf8");
console.log("แปลง Excel คอลัมน์ B,C,D เป็น JSON เรียบร้อยแล้ว");
