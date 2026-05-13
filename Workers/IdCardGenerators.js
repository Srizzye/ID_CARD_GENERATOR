const { parentPort } = require("worker_threads");
const { workerData } = require("worker_threads");
const Student = require("../database/models/students.js");
const fs = require("fs");
const template = fs.readFileSync(
  "../ID_CARD - GENERATOR/template/id_card_template.html",
  "utf-8"
);
const hbrs = require("handlebars");
const puppeteer = require("puppeteer");
const { default: mongoose } = require("mongoose");

const compiled = hbrs.compile(template);
const generate = async () => {
  try {
    if (mongoose.connection.readyState === 0) {
      await mongoose.connect(process.env.DB_URI);
      console.log("Worker Connected To DB");
    }

    const skip = workerData.skip;
    const limit = workerData.limit;
    const Browser = await puppeteer.launch();
    let IDBuffer = [];

    const students = await Student.find({}).limit(limit).skip(skip);
    for (let student of students) {
      const htmlcontent = compiled({
        name: `${student.name}`,
        class: `${student.class}`,
        section: `${student.section}`,
        dateofbirth: `${student.date_of_birth}`,
      });

      const page = await Browser.newPage();

      await page.setContent(htmlcontent, {
        waitUntil: "networkidle0",
      });

      const single_id = await page.pdf({
        format: "A4",
        printBackground: true,
      });

      IDBuffer.push(single_id);
      await page.close();
    }
    parentPort.postMessage(IDBuffer);
    await Browser.close();
  } catch (error) {
    console.log("Error In Card Generator:", error);
  }
};

generate();
