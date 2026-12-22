// 仅本地执行：使用内存模拟接口，不读取真实审批内容，不发送飞书写请求。
const assert = require("node:assert/strict");
// 从工作区读取部署脚本源码，保证验证的是可部署文件。
const { readFileSync } = require("node:fs");
// 使用 VM 注入模拟 Axios 和日志运行 Aily CommonJS 文件。
const { runInNewContext } = require("node:vm");

// 构造与真实接口字段形态一致的合成审批、任务和目标表。
function createFixture() {
  // 六个主体均来自工作流固定范围，审批选项只暴露其中四个。
  const centers = ["主体一", "主体二", "主体三", "主体四", "主体五", "主体六"];
  // 只构造 4 条审批：通过单段、通过跨期多段、撤回、含同行人。
  const approvals = [
    { id: "recA1", center: centers[1], itinerary: "开始时间:2026-12-02 上午 | 结束时间:2026-12-04 下午 | 出发地:西安 | 目的地:北京", number: "A-001", status: "已通过", applicant: "甲", companions: [], related: "" },
    { id: "recA2", center: centers[2], itinerary: "开始时间:2026-11-30 上午 | 结束时间:2026-12-02 下午 | 出发地:西安 | 目的地:上海;开始时间:2026-12-05 上午 | 结束时间:2026-12-06 下午 | 出发地:上海 | 目的地:西安", number: "A-002", status: "已通过", applicant: "乙", companions: [], related: "" },
    { id: "recA3", center: centers[3], itinerary: "开始时间:2026-12-07 上午 | 结束时间:2026-12-08 下午 | 出发地:西安 | 目的地:成都", number: "A-003", status: "已撤回", applicant: "丙", companions: [], related: "" },
    { id: "recA4", center: centers[4], itinerary: "开始时间:2026-12-09 上午 | 结束时间:2026-12-10 下午 | 出发地:西安 | 目的地:广州", number: "A-004", status: "已通过", applicant: "丁", companions: ["戊"], related: "" },
  ];
  // 任务记录只用于验证范围和待计算状态。
  const task = { 任务类型: ["测试"], 核算开始日期: "2026-12-01", 核算结束日期: "2026-12-15", 核算年份: 2026, 核算月份: 12, 任务状态: ["待计算"], 酒店账单: [{ name: "不含日期.xlsx", size: 100, file_token: "file" }] };
  // 目标表初始为空，验证计划数量和只读状态。
  const targets = { travel: [], exception: [] };
  return { centers, approvals, task, targets };
}

// 返回接口成功信封，模拟 Aily 请求函数的解包结果。
function success(data) {
  return { status: 200, data: { code: 0, data } };
}

// 运行 03 主入口并模拟基础配置、源表和目标表的接口。
async function verify() {
  // 读取待部署脚本，不修改脚本中的只读锁。
  const source = readFileSync(require("node:path").join(__dirname, "03-process-travel.js"), "utf8");
  // 创建内存数据。
  const fixture = createFixture();
  const { centers, approvals, task, targets } = fixture;
  // 构造同一次配置查找的 17 行键值。
  const configPairs = [
    ["多维表格 base_token", "mockBaseToken"], ["差旅计算基础数据 table_id", "tblConfig"], ["差旅计算基础数据 view_id", "vewConfig"],
    ["差旅计算任务表 table_id", "tblTask"], ["差旅计算任务表 view_id", "vewTask"], ["阿里商旅-差旅审批 table_id", "tblApproval"], ["阿里商旅-差旅审批 view_id", "vewApproval"],
    ["差旅行程明细表 table_id", "tblTravel"], ["差旅行程明细表 view_id", "vewTravel"], ["差旅异常记录表 table_id", "tblException"], ["差旅异常记录表 view_id", "vewException"],
    ["差旅计算报销人对照表 table_id", "tblCenter"], ["差旅计算报销人对照表 view_id", "vewCenter"],
  ];
  // 仅演示本阶段需要的配置；多出的工作流配置仍可随同传入。
  const args = {
    access_token: "mockAccess", record_id: "recTask", expected_task_type: "测试", period_from: "2026-12-01", period_through: "2026-12-15",
    expected_centers: centers.join(","), config_keys: configPairs.map(([key]) => key).join(","), config_values: configPairs.map(([, value]) => value).join(","),
    preview_pending: true, apply: false,
  };
  // 字段类型映射与目标表字段保持一致。
  const types = (name) => name === "计算任务" ? "link" : name === "行程段序号" ? "number" : name === "异常日期" ? "datetime" : name === "异常类型" || name === "处理状态" || name === "申请状态" ? "select" : "text";
  const detailTypes = (name) => name === "申请状态" ? "select" : name === "发起人" || name === "同行人" ? "user" : "text";
  // 把真实审批行程格式转换为 scope 查询值。
  const scopeRows = approvals.map((row) => [[row.center], row.itinerary]);
  // 仅保留字段定义，不输出合成业务内容。
  const approvalSchema = { fields: [
    { name: "成本中心", type: "select", multiple: false, options: centers.slice(1, 5).map((name) => ({ name })) },
    { name: "出差行程", type: "text" }, { name: "申请编号", type: "text" }, { name: "申请状态", type: "select" },
    { name: "发起人", type: "user" }, { name: "同行人", type: "user" }, { name: "关联审批", type: "text" },
  ], total: 7 };
  // 目标查询根据请求列生成空页，覆盖列名和类型校验。
  async function request({ method, url, data }) {
    // 解析路径，拒绝任何非 mock 请求。
    const parsed = new URL(url);
    assert.equal(parsed.hostname, "open.feishu.cn");
    const match = parsed.pathname.match(/\/tables\/(tbl\w+)(.*)$/);
    if (!match) throw new Error("未模拟的接口路径");
    const table = match[1];
    const suffix = match[2];
    // 表元数据和视图元数据只返回脚本声明的名称。
    const tableNames = { tblConfig: "差旅计算基础数据", tblTask: "差旅计算任务表", tblApproval: "阿里商旅-差旅审批", tblTravel: "差旅行程明细表", tblException: "差旅异常记录表", tblCenter: "差旅计算报销人对照表" };
    if (!suffix) return success({ id: table, name: tableNames[table] });
    if (suffix.startsWith("/views/")) return success({ id: suffix.slice(7), name: table === "tblApproval" ? "阿里商旅-差旅审批" : table === "tblTask" ? "全部任务" : table === "tblConfig" || table === "tblCenter" ? "表格" : "全部记录", type: "grid" });
    if (suffix === "/fields") return success(approvalSchema);
    if (table === "tblTask" && suffix.endsWith("/records/recTask")) return success({ record: structuredClone(task) });
    if (table === "tblCenter" && suffix.startsWith("/records")) return success({ fields: ["成本中心名称"], field_type_list: ["lookup"], data: centers.map((name) => [name]), record_id_list: centers.map((_, index) => `recC${index}`), has_more: false, rev: 1 });
    if (table === "tblApproval" && suffix.endsWith("/records/batch_get")) {
      const names = data.select_fields;
      const rows = approvals.map((row) => [row.number, [row.status], [{ name: row.applicant }], row.companions.map((name) => ({ name })), row.related]);
      return success({ fields: names, field_type_list: names.map((name) => detailTypes(name)), data: rows, record_id_list: approvals.map((row) => row.id), has_more: false, rev: 1 });
    }
    if (table === "tblApproval" && suffix.startsWith("/records")) return success({ fields: ["成本中心", "出差行程"], field_type_list: ["select", "text"], data: scopeRows, record_id_list: approvals.map((row) => row.id), has_more: false, rev: 1 });
    if ((table === "tblTravel" || table === "tblException") && suffix.startsWith("/records")) {
      const names = parsed.searchParams.getAll("field_id");
      const target = table === "tblTravel" ? targets.travel : targets.exception;
      return success({ fields: names, field_type_list: names.map(types), data: target.map((row) => names.map((name) => row[name])), record_id_list: target.map((row) => row.id), has_more: false, rev: 1 });
    }
    throw new Error("未模拟的记录接口");
  }
  // 注入依赖，脚本中的 axios.request 只访问内存模拟函数。
  const context = { module: {}, URL, URLSearchParams, Date, setTimeout, logger: { info() {}, error() {} }, require: (name) => name === "axios" ? { request } : (() => { throw new Error(`不允许依赖 ${name}`); })() };
  runInNewContext(source, context);
  const result = await context.module.exports(args);
  assert.equal(result.state_written, false);
  assert.equal(result.approvals, 4);
  assert.equal(result.intersecting_legs, 5);
  assert.equal(result.full_legs, 5);
  assert.equal(result.approved, 3);
  assert.equal(result.withdrawn, 1);
  assert.equal(result.crossing_legs, 1);
  assert.equal(result.valid_rows, 4);
  assert.equal(result.write_plan.travel.create, 4);
  assert.equal(result.write_plan.travel.update, 0);
  assert.equal(result.write_plan.travel.unchanged, 0);
  assert.equal(result.write_plan.exception.create, 2);
  assert.equal(result.write_plan.exception.update, 0);
  assert.equal(result.write_plan.exception.unchanged, 0);
  await assert.rejects(context.module.exports({ ...args, apply: true }), /仅支持只读/);
  console.log("03 模拟通过：审批 4，行程段 5，有效行程 4，异常 2，跨期 1；只读锁和防重计划通过");
}

// 默认执行本地合成验证，不连接飞书，不写入工作区业务数据。
if (require.main === module) verify().catch((error) => { console.error(`03 合成验证失败：${error.message}`); process.exitCode = 1; });
