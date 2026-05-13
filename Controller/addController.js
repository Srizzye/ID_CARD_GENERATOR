const Student = require("../database/models/students");
const printID = require("../Prints/printID.js");

const addController = async (req, res) => {
  try {
    await Student.create(req.body);
    await printID();
    res.send("Details Added");
  } catch (error) {
    res.send("Error In Addin", error);
  }
};

module.exports = addController;
