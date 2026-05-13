const express = require("express");
const dotenv = require("dotenv");
dotenv.config();
const connectdb = require("./database/connectdb");
const addRoute = require("./Route/addRoute.js");
const puppeteer = require("puppeteer");
const handlebars = require("handlebars");
const Routes = require("./Route/Routes.js");
const app = express();

connectdb();
app.use(express.json());

app.listen(process.env.PORT, () =>
  console.log("Server Is Running On Port", process.env.PORT)
);

app.use("/add", addRoute);
app.use("/", Routes);
