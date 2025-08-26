const express = require("express");
const bodyParser = require("body-parser");
const xlsx = require("xlsx");
const fs = require("fs");

const app = express();
app.use(bodyParser.json());
app.use((req, res, next) => {
    res.setHeader("Access-Control-Allow-Origin", "*");
    res.setHeader("Access-Control-Allow-Methods", "POST, GET, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type");
    next();
});

// Save data into Excel
app.post("/save", (req, res) => {
    const filePath = "data.xlsx";

    let data = [];
    if (fs.existsSync(filePath)) {
        const wb = xlsx.readFile(filePath);
        const ws = wb.Sheets[wb.SheetNames[0]];
        data = xlsx.utils.sheet_to_json(ws);
    }

    data.push(req.body);

    const newWb = xlsx.utils.book_new();
    const newWs = xlsx.utils.json_to_sheet(data);
    xlsx.utils.book_append_sheet(newWb, newWs, "Sheet1");
    xlsx.writeFile(newWb, filePath);

    res.send("Saved!");
});

// Get data from Excel
app.get("/data", (req, res) => {
    const filePath = "data.xlsx";

    if (!fs.existsSync(filePath)) {
        return res.json([]);
    }

    const wb = xlsx.readFile(filePath);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const data = xlsx.utils.sheet_to_json(ws);

    res.json(data);
});

app.listen(5000, () => console.log("✅ Server running on http://localhost:5000"));
