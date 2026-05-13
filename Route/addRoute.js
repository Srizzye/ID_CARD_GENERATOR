const express = require("express");
const Router = express.Router();
const addController = require("../Controller/addController.js");

Router.post("/", addController);

module.exports = Router;
