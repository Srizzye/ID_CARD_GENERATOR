const express = require("express");
const generateid = require("../Controller/generateController.js");
const Router = express.Router();

Router.get("/generateid", generateid);

module.exports = Router;
