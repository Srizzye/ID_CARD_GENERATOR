const mongoose = require("mongoose");

const connectdb = async () => {
  await mongoose
    .connect(process.env.DB_URI)
    .then(() => console.log("Database Connected Successfully"))
    .catch((err) => console.log("Error In Database Connection", err));
};

module.exports = connectdb;
