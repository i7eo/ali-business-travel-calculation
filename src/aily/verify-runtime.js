module.exports = async function main(args) {
  if (!args || typeof args !== "object" || Array.isArray(args)) {
    throw new TypeError("args 必须为对象");
  }

  const payloadOk = args.record_id === "probe-001";
  const runIdOk = args.run_id === "p1-001";
  let axiosStatus = "load_failed";
  let excelStatus = "load_failed";

  try {
    const axios = require("axios");
    axiosStatus =
      typeof axios.create().post === "function" ? "ok" : "api_missing";
  } catch (error) {
    if (error.code === "MODULE_NOT_FOUND") axiosStatus = "missing_module";
  }

  try {
    const ExcelJS = require("exceljs");
    excelStatus = "write_failed";
    const order = "1000000000000000001";
    const book = new ExcelJS.Workbook();
    book.addWorksheet("验证").getCell("A1").value = order;
    const buffer = await book.xlsx.writeBuffer();
    excelStatus = "read_failed";
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(buffer);
    excelStatus =
      copy.getWorksheet("验证").getCell("A1").value === order
        ? "ok"
        : "precision_loss";
  } catch (error) {
    if (error.code === "MODULE_NOT_FOUND") excelStatus = "missing_module";
  }

  return {
    ok: payloadOk && runIdOk && axiosStatus === "ok" && excelStatus === "ok",
    inputType: typeof args,
    payloadOk,
    runIdOk,
    axios: axiosStatus,
    exceljs: excelStatus,
    node:
      typeof process !== "undefined" && process.version
        ? process.version
        : "unknown",
  };
};
