const hbrs = require("handlebars");
const Student = require("../database/models/students.js");
const puppeteer = require("puppeteer");
const pdfmerger = require("pdf-merger-js").default;
const fs = require("fs");
const { Worker, workerData } = require("worker_threads");

const template = fs.readFileSync("./template/id_card_template.html", "utf-8");
const compiled = hbrs.compile(template);
const generateid = async (req, res) => {
  try {
    let IDBuffer = [];
    const count = await Student.countDocuments({});
    console.log(count);
    const Batch = Math.ceil(count / process.env.THREAD_COUNT);

    const workerPromise = (skip, limit) => {
      return new Promise((resolve, reject) => {
        const worker = new Worker(
          "../ID_CARD - GENERATOR/Workers/IdCardGenerators.js",
          {
            workerData: {
              skip: skip,
              limit: limit,
            },
          }
        );

        worker.on("message", (buffers) => {
          fs.writeFileSync("test_card.pdf", buffers[0]);
          for (let buffer of buffers) {
            IDBuffer.push(buffer);
          }
          resolve();
        });

        worker.on("error", (err) => {
          console.log("Error In Generating IDs:", err);
          reject();
        });
      });
    };

    let threads = [];
    for (let i = 0; i < process.env.THREAD_COUNT; i++) {
      skip = i * Batch;
      limit = Math.min(Batch, count - skip);
      threads.push(workerPromise(skip, limit));
    }
    await Promise.all(threads);

    const MergedPDF = new pdfmerger();

    for (let buffer of IDBuffer) {
      await MergedPDF.add(buffer);
    }

    MergedPDF.save("../ID_CARD - GENERATOR/pdf/id_cards.pdf");

    // const data = await Studen.find({});
    // const Browser = await puppeteer.launch();
    // let IDBuffer = [];

    // for (let studen of data) {
    //   const page = await Browser.newPage();
    //   const htmlcontent = compiled({
    //     name: `${studen.name}`,
    //     class: `${studen.class}`,
    //     section: `${studen.section}`,
    //     dateofbirth: `${studen.date_of_birth}`,
    //   });

    //   await page.setContent(htmlcontent, { waitUntil: "networkidle0" });

    //   const single_id = await page.pdf({
    //     format: "A4",
    //     printBackground: true,
    //   });

    //   IDBuffer.push(single_id);

    //   await page.close();
    // }
    // await Browser.close();

    // const MergedPDF = new pdfmerger();

    // for (let buffer of IDBuffer) {
    //   await MergedPDF.add(buffer);
    // }

    // MergedPDF.save("../ID_CARD - GENERATOR/pdf/id_cards.pdf");

    console.log("ID Cards Generated");
    res.send("ID Cards Generated");
  } catch (error) {
    res.send("Error In Generating IDs :", error);
    console.log(error);
  }
};

module.exports = generateid;
