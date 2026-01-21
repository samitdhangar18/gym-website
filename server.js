const express = require("express");
const bodyParser = require("body-parser");
const nodemailer = require("nodemailer");
const XLSX = require("xlsx");
const fs = require("fs");

const app = express();
app.use(bodyParser.json());
app.use(express.static("public"));

app.post("/submit", (req, res) => {
    const { name, email, phone, age, plan } = req.body;

    const file = "GymMembers.xlsx";
    let data = [];

    if (fs.existsSync(file)) {
        const workbook = XLSX.readFile(file);
        const sheet = workbook.Sheets["Members"];
        data = XLSX.utils.sheet_to_json(sheet);
    }

    data.push({ Name: name, Email: email, Phone: phone, Age: age, Plan: plan });

    const newSheet = XLSX.utils.json_to_sheet(data);
    const newWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(newWorkbook, newSheet, "Members");
    XLSX.writeFile(newWorkbook, file);

    // Email Setup
    const transporter = nodemailer.createTransport({
        service: "gmail",
        auth: {
            user: "yourgmail@gmail.com",
            pass: "your_app_password"
        }
    });

    const mailOptions = {
        from: "yourgmail@gmail.com",
        to: "gymowner@gmail.com",
        subject: "New Gym Registration",
        text: "New member details attached.",
        attachments: [{ filename: "GymMembers.xlsx", path: file }]
    };

    transporter.sendMail(mailOptions, () => {
        res.json({ message: "Form submitted successfully!" });
    });
});

app.listen(3000, () => {
    console.log("Server running on http://localhost:3000");
});