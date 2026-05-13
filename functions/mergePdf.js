// const { PDFDocument } = require("pdf-lib");
const { default: PDFMerger } = require("pdf-merger-js");
const path = require("path");

const mergePdf = async (IDBuffers) => {
  const mergedPDF = new PDFMerger();
  try {
    for (let buffer of IDBuffers) {
      await mergedPDF.add(buffer);
    }
    await mergedPDF.save("../ID_CARD - GENERATOR/pdf/id_cards.pdf");
    console.log("PDF Saved");
  } catch (error) {
    console.log("Error In Merging", error);
  }
};

module.exports = mergePdf;
