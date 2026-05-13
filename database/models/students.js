const mongoose = require("mongoose");

const studentschema = mongoose.Schema({
  name: String,
  class: String,
  section: String,
  date_of_birth: String,
  roll_no: Number,
  id_printed: {
    type: Boolean,
    default: false,
  },
});

const Student = mongoose.model("Student", studentschema);

module.exports = Student;
