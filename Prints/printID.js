const pdf = require("pdf-creator-node");
const fs = require("fs");
const template = fs.readFileSync("./template/id_card_template.html", "utf-8");
const handlebars = require("handlebars");
const Student = require("../database/models/students.js");
const puppeteer = require("puppeteer");
const mergePdf = require("../functions/mergePdf.js");

const compiled = handlebars.compile(template);

const printID = async () => {
  try {
    const data = await Student.find({});
    const browser = await puppeteer.launch();
    const page = await browser.newPage();
    // const htmlcontent = compiled({
    //   name: `${data[8].name}`,
    //   class: `${data[8].class}`,
    //   section: `${data[8].section}`,
    //   date_of_birth: `${data[8].date_of_birth}`,
    // });

    // await page.setContent(htmlcontent, { waitUntil: "networkidle0" });

    // const id = await page.pdf({
    //   path: "../ID_CARD - GENERATOR/pdf/id_cards.pdf",
    //   format: "A4",
    //   printBackground: true,
    // });

    await page.close();
    let IDBuffers = [];
    for (let student of data) {
      const htmlcontent = compiled({
        name: `${student.name}`,
        class: `${student.class}`,
        section: `${student.section}`,
        dateofbirth: `${student.date_of_birth}`,
      });

      const page = await browser.newPage();

      await page.setContent(htmlcontent, { waitUntil: "networkidle0" });

      const single_id = await page.pdf({
        format: "A4",
        printBackground: true,
      });

      await page.close();
      IDBuffers.push(single_id);
    }
    await browser.close();

    await mergePdf(IDBuffers);
    console.log("PDF Saved");
  } catch (error) {
    console.log(error);
  }
};

module.exports = printID;
