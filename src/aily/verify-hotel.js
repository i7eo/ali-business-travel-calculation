// 仅本地执行：所有请求均由内存模拟器处理，不加载真实 Axios，不使用飞书凭据。
const assert = require("node:assert/strict");
// 从工作区读取部署稿，模拟写入只改内存副本。
const { readFileSync } = require("node:fs");
// 以当前脚本所在目录定位部署稿。
const { join } = require("node:path");
// 使用独立上下文注入模拟的依赖和日志。
const { runInNewContext } = require("node:vm");
// 合成账单与实际入口使用同一个解析库。
const ExcelJS = require("exceljs");

/** 生成脱敏样例：一笔中间退夜、一笔证据不足、两笔同订单无原单退款。 */
async function sample() {
  // 模拟从指定视图收到的完整名称。
  const centers = Array.from({ length: 6 }, (_, index) => `模拟主体${index}`);
  // 构造仅在内存存在的账单。
  const workbook = new ExcelJS.Workbook();
  // 与实际账单相同的表头位置。
  const sheet = workbook.addWorksheet("国内酒店记账数据");
  sheet.getRow(3).values = ["成本中心", "入账时间", "账单ID", "订单号", "费用类型", "入住人名称",
    "房间序号", "酒店名称", "入住城市", "入住日期", "离店日期", "间夜", "是否提前离店", "结算金额"];
  // 复用同一姓名、酒店和日期，确认不会按姓名合并。
  for (const [bill, order, start, end, nights] of [[1, 1, 7, 11, 4], [2, 1, 8, 9, -1],
    [3, 2, 7, 11, 4], [4, 2, 8, 11, -1], [5, 3, 8, 9, -1], [6, 3, 8, 9, -1]]) {
    // 时间保留自然日，长订单号始终为文本。
    const day = (date) => `2026-12-${String(date).padStart(2, "0")}`;
    sheet.addRow([centers[0], day(12), bill, `0000123456789012345${order}`,
      nights > 0 ? "酒店预订" : "酒店退款", "模拟住客", 1, "模拟酒店", "模拟城市", day(start), day(end),
      nights, bill === 4 ? "是" : "否", nights * 100]);
  }
  return { centers, buffer: await workbook.xlsx.writeBuffer() };
}

/** 验证完整入口。传入本地样本时，仅传入已获准的范围和工作簿缓冲区。 */
async function verify({ centers, buffer, baseline = false }) {
  // 资源名及虚拟标识用于检验按键解析，无线上资源标识。
  const resources = { Config: "差旅计算基础数据", Task: "差旅计算任务表", Center: "差旅计算报销人对照表",
    Hotel: "酒店行程明细表", Issue: "差旅异常记录表" };
  // 模拟同一查找的两列，七项和十一项都需通过。
  const pairs = [["多维表格 base_token", "mockBaseOnly"], ...Object.entries(resources).flatMap(([id, name]) =>
    [[`${name} table_id`, `tbl${id}`], [`${name} view_id`, `vew${id}`]])];
  // 不重排或分别过滤配置两列。
  const config = (count) => ({ config_keys: pairs.slice(0, count).map(([key]) => key).join(","),
    config_values: pairs.slice(0, count).map(([, value]) => value).join(",") });
  // 模拟待计算测试任务，文件名不含日期。
  const task = { 任务类型: ["测试"], 核算开始日期: "2026-12-01", 核算结束日期: "2026-12-15",
    核算年份: 2026, 核算月份: 12, 任务状态: ["待计算"], 酒店账单: [{ name: "模拟.xlsx", size: buffer.length, file_token: "mockFile" }] };
  // 模拟阶段事件不复用待计算预览编号。
  const args = { ...config(11), access_token: "mockAccess", record_id: "recMock", expected_task_type: "测试",
    expected_centers: centers.join(","), period_from: task.核算开始日期, period_through: task.核算结束日期,
    preview_pending: true, apply: false };
  // 只存储本次内存调用中的行，异常与正常输出均不包含明细。
  const tables = { Hotel: [], Issue: [] };
  // 只跟踪请求方法和操作，不记录请求体。
  const writes = [];
  // 注入部分写入、超时和任务归属变化。
  let fault = "";
  // 模拟飞书成功信封。
  const ok = (data) => ({ status: 200, data: { code: 0, data } });
  // 按真实字段类型模拟 v3 投影结果，并颠倒列序。
  const type = (name) => name === "计算任务" ? "link" : name.endsWith("日期") ? "datetime" :
    ["退款处理结果", "异常类型", "处理状态"].includes(name) ? "select" : name === "实际住宿金额" ? "number" : "text";
  /** 模拟所有接口，不支持的路径直接报错，禁止回退到真实请求。 */
  async function request({ method, url, data }) {
    // 用路径和参数路由至内存中的表。
    const { pathname, searchParams, hostname } = new URL(url);
    if (hostname === "mock.feishu.cn") return { status: 200, data: buffer };
    if (pathname.includes("batch_get_tmp_download_url")) return ok({ tmp_download_urls: [
      { file_token: "mockFile", tmp_download_url: "https://mock.feishu.cn/mock" }] });
    // 表标识均由 mock 配置构造。
    const [, id, route] = pathname.match(/\/tables\/tbl(\w+)(.*)$/);
    if (method !== "GET") writes.push(`${method}:${id}${route}`);
    if (!route) return ok({ id: `tbl${id}`, name: resources[id] });
    if (route.startsWith("/views/")) return ok({ id: `vew${id}`, type: "grid", name:
      id === "Task" ? "全部任务" : tables[id] ? "全部记录" : "表格" });
    if (id === "Task") {
      if (method === "PATCH") Object.assign(task, data);
      if (fault === "交接响应丢失" && data?.当前执行阶段) throw new Error("模拟超时");
      return ok({ record: structuredClone(task) });
    }
    if (id === "Center") return ok({ fields: ["成本中心名称"], field_type_list: ["lookup"], rev: 1,
      has_more: false, data: centers.map((name) => [name]), record_id_list: centers.map((_, index) => `recC${index}`) });
    // 不允许调用模拟两表以外的记录写入。
    const rows = tables[id];
    if (method === "GET") {
      // 强制分两行一页，以覆盖多页及翻页时记录标识映射。
      const offset = Number(searchParams.get("offset"));
      // 行序、列序不作为定位依据。
      const fields = searchParams.getAll("field_id").reverse();
      assert.deepEqual(JSON.parse(searchParams.get("filter")).conditions[0], ["计算任务", "intersects", ["recMock"]]);
      // 模拟一页响应。
      const page = rows.slice(offset, offset + 2);
      return ok({ fields, field_type_list: fields.map(type), rev: 1, has_more: offset + page.length < rows.length,
        record_id_list: page.map((row) => row.id), data: page.map((row) => fields.map((field) => row[field])) });
    }
    if (route === "/records/batch_create") {
      for (const fields of data.create_records) rows.push({ id: `rec${id}${rows.length}`, ...fields });
    } else if (route === "/records/batch_update") {
      for (const [recordId, patch] of Object.entries(data.update_records)) {
        if (fault !== "丢失更新") Object.assign(rows.find((row) => row.id === recordId), patch);
      }
    } else throw new Error("未模拟的请求");
    if (fault === "换号") task.当前运行编号 = "another";
    if (fault === "超时") throw Object.assign(new Error("模拟超时"), { code: "ETIMEDOUT" });
    return ok({});
  }
  // 只在模拟网络下构建写入分支，磁盘上的部署文件始终保持关闭。
  const source = readFileSync(join(__dirname, "02-process-hotel.js"), "utf8");
  /** 显式限定可加载的依赖，任何外部 HTTP 请求都只会交给上述内存模拟器。 */
  function load(allow) {
    // 每个版本使用单独的模块实例。
    const context = { module: {}, URL, URLSearchParams, Buffer, Date, setTimeout,
      logger: { info() {}, error() {} }, require: (name) => name === "exceljs" ? ExcelJS : { request } };
    runInNewContext(allow ? source.replace("const HOTEL_WRITE_ENABLED = false;", "const HOTEL_WRITE_ENABLED = true;") : source, context);
    return context.module.exports;
  }
  // 原稿和仅内存模拟可写的副本。
  const preview = load(false);
  // 真实运行标识只能由模拟阶段事件注入。
  const apply = load(true);
  await assert.rejects(preview({ ...args, apply: true }), /未开放写入/);
  await assert.rejects(apply({ ...args, apply: true }), /待计算预览/);
  await assert.rejects(preview({ ...args, ...config(10) }), /基础配置缺少/);
  assert.equal((await preview({ ...args, ...config(7) })).write_plan, undefined);
  // 验证新增、总金额、候选间夜和异常计数，不输出明细。
  const result = await preview(args);
  assert.equal(result.state_written, false);
  assert.equal(result.write_plan.hotel.create, baseline ? 19 : 2);
  assert.equal(result.write_plan.exception.create, 3);
  assert.equal(result.ready_settlement_amount, baseline ? 11895.8 : 300);
  assert.equal(result.ready_nights, baseline ? 25 : 3);
  assert.equal(result.e10_count, 2);
  assert.equal(result.e11_count, 1);
  assert.equal(writes.length, 0);
  /** 从一个已认领的模拟 02 任务开始，清空调用轨迹但保留表数据。 */
  function restart(mode = "") {
    fault = mode;
    writes.length = 0;
    Object.assign(task, { 任务状态: ["计算中"], 当前执行阶段: ["02 酒店处理"], 当前运行编号: "run-test" });
    return { ...args, apply: true, preview_pending: false, run_id: "run-test" };
  }
  await assert.rejects(apply({ ...restart(), run_id: "old" }), /已变化/);
  assert.equal(writes.length, 0);
  // 归属已明确但附件缺失时，只允许登记本轮失败，不写明细。
  const attachment = task.酒店账单.pop();
  await assert.rejects(apply(restart()), /酒店账单必须包含/);
  assert.equal(task.任务状态[0], "计算失败");
  assert.deepEqual(writes, ["PATCH:Task/records/recMock"]);
  task.酒店账单.push(attachment);
  assert.equal((await apply(restart())).state_written, true);
  assert.equal(task.当前执行阶段[0], "03 审批处理");
  assert.equal(tables.Hotel.length, result.intersecting_bookings);
  assert.equal(tables.Issue.length, 3);
  // 待核与可计夜行独立验证。
  const pending = tables.Hotel.find((row) => row.退款处理结果[0] === "待核实");
  assert.equal(pending.实际住宿金额, null);
  assert.equal(pending.有效住宿日期明细, null);
  if (!baseline) assert.equal(tables.Hotel[0].有效住宿日期明细, "2026-12-07\n2026-12-09\n2026-12-10");
  Object.assign(tables.Issue[0], { 处理状态: ["已处理"], 处理结论: "保留", 补充证明: ["保留"] });
  const replay = await apply(restart());
  assert.equal(replay.write_plan.hotel.unchanged, tables.Hotel.length);
  assert.equal(replay.write_plan.exception.unchanged, 3);
  assert.equal(writes.length, 1);
  Object.assign(pending, { 有效住宿日期明细: "旧值", 实际住宿金额: 1, 关联人员: ["保留"] });
  tables.Issue[0].异常说明 = "旧说明";
  await apply(restart());
  assert.equal(pending.有效住宿日期明细, null);
  assert.equal(pending.实际住宿金额, null);
  assert.equal(pending.关联人员[0], "保留");
  assert.equal(tables.Issue[0].处理状态[0], "已处理");
  assert.equal(tables.Issue[0].处理结论, "保留");
  assert.equal(tables.Issue[0].补充证明[0], "保留");
  tables.Issue.push({ ...tables.Issue[0], id: "recOther" });
  await assert.rejects(apply(restart()), /重复业务标识/);
  tables.Issue.at(-1).来源业务编号 = "失去来源";
  await assert.rejects(apply(restart()), /旧行/);
  tables.Issue.pop();
  await assert.rejects(apply(restart("交接响应丢失")), /未确认失败登记/);
  assert.equal(task.当前执行阶段[0], "03 审批处理");
  assert.equal(task.任务状态[0], "计算中");
  pending.实际住宿金额 = 1;
  await assert.rejects(apply(restart("丢失更新")), /回读内容不一致/);
  assert.equal(task.任务状态[0], "计算失败");
  await assert.rejects(apply(restart("超时")), /ETIMEDOUT/);
  assert.equal(writes.filter((route) => route.startsWith("POST")).length, 1);
  pending.实际住宿金额 = 1;
  tables.Issue[0].异常说明 = "旧说明";
  await assert.rejects(apply(restart("换号")), /已变化/);
  assert.equal(writes.length, 1);
  assert.equal(task.任务状态[0], "计算中");
  console.log(`02 模拟通过：酒店 ${result.intersecting_bookings}，异常 3，候选 ${result.ready_nights} 间夜；覆盖、防重、失败保护和交接通过`);
}

// 默认只使用合成样本；原始账单模式仅在本机额外核对既有基线，禁止输出异常对象。
if (require.main === module) {
  sample().then(verify).catch((error) => {
    console.error(`02 合成验证失败：${error.message}`);
    process.exitCode = 1;
  });
} else module.exports = verify;
