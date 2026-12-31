// 仅本地：在隔离环境运行两份真实部署脚本，读写均限制在合成数据内。
const assert = require("node:assert/strict");
// 读取脚本原文，避免引入真实飞书客户端。
const { readFileSync } = require("node:fs");
// 两个独立工作流仅通过模拟表交接，不共享脚本上下文。
const { runInNewContext } = require("node:vm");

// 合成表名、视图和字段类型独立于业务脚本，避免错误配置自证通过。
const tables = {
  Config: "差旅计算基础数据", Task: "差旅计算任务表", Center: "差旅计算报销人对照表",
  Person: "差旅计算人员信息总表", Approval: "阿里商旅-差旅审批", Travel: "差旅行程明细表",
  Daily: "差旅日明细表", Exception: "差旅异常记录表", Standard: "差旅补助标准表",
  Hotel: "酒店行程明细表",
};
// 月表字段，校验双行程关联均为单向链接。
const header = "姓名 成本中心 财务备注 计算任务 核算批次 任务类型 差旅日明细 异常记录 报销负责人 出差次数 出差天数 应补伙食天数 建议伙食补贴 核定伙食补贴 差旅行程明细 酒店行程明细 最终补助合计 审核状态 创建人 创建时间".split(" ");
// 单向关联的目标表。
const targets = { 计算任务: "Task", 差旅日明细: "Daily", 异常记录: "Exception", 差旅行程明细: "Travel", 酒店行程明细: "Hotel" };
// 合成审核公式只供元数据校验，测试不模拟飞书公式求值。
const total = 'IF(AND([审核状态]="已确认",[计算任务].[任务状态]="计算完成",COUNTA([差旅日明细])>0,[异常记录].[处理状态]="已处理",[财务备注]<>""),IF(ISBLANK([核定伙食补贴]),[建议伙食补贴],[核定伙食补贴]),"")';

/** 同一列在源审批和目标行程的类型不同。 */
function typeOf(table, name) {
  if (table === "Approval" && name === "成本中心") return "select";
  if (name === "BASE 地") return "select";
  // 独立的飞书字段契约。
  const types = {
    lookup: "成本中心名称", user: "人员 发起人 报销负责人", datetime: "核算日期 异常日期",
    link: "计算任务 关联审批记录 关联人员 关联酒店行程 关联差旅行程 涉及人员 差旅日明细 异常记录 差旅行程明细 酒店行程明细",
    number: "行程段序号 标准金额 有效住宿夜数 应补伙食天数 建议伙食补贴 核定伙食补贴 出差次数 出差天数",
    select: "适用规则 伙食补贴 是否需要住宿凭证 特殊出发城市 特殊目的城市 申请状态 住宿状态 异常来源 异常类型 处理状态 日期类型 适用人员 计算单位 费用类型 计算方式 地区类型 审核状态",
    checkbox: "启用旺季上浮", formula: "核算批次 任务类型 最终补助合计", created_by: "创建人", created_at: "创建时间",
  };
  return Object.keys(types).find((key) => types[key].split(" ").includes(name)) || "text";
}

/** 公开日历的合成响应，仅验证字段、年份与分类，不代替真实放假安排。 */
function calendarResponse(url) {
  // 以实际请求的年度生成互相隔离的测试数据。
  const year = Number(url.slice(-9, -5));
  const names = ["元旦", "春节", "清明节", "劳动节", "端午节", "中秋节", "国庆节"];
  const days = names.map((name, index) => ({ name, date: `${year}-01-0${index + 1}`, isOffDay: true }));
  return { status: 200, data: { $id: url, year, days, papers: ["https://www.gov.cn/example.htm"] } };
}

/** 生成一笔任务及三天、两晚的审批，不使用真实员工资料。 */
function fixture() {
  // 表内容按记录 ID 保存，既用于读取也用于写后核对。
  const rows = Object.fromEntries(Object.keys(tables).map((key) => [key, {}]));
  // 结果表不作为配置参数，06 须动态查找。
  const names = { ...tables, Month: "2026-12 差旅补助汇总表（测试）" };
  rows.Month = {};
  // 工作流同一查找节点返回的两列。
  const config = [["多维表格 base_token", "mockBaseToken"], ["节假日差补 include_keywords", "加班"],
    ["节假日差补 exclude_keywords", "不加班|无需加班|取消加班|未加班"]];
  for (const [key, name] of Object.entries(tables))
    config.push([`${name} table_id`, `tbl${key}`], [`${name} view_id`, `vew${key}`]);
  // 六个合成主体，与受控入参逆序排列。
  const centers = Array.from({ length: 6 }, (_, index) => `合成主体${index}`);
  centers.forEach((center, index) => {
    rows.Center[`recCenter${index}`] = { 成本中心名称: center, 报销负责人: [{ id: `ou_owner${index}` }] };
  });
  // 模拟完成 04 的交接事件。
  const args = { access_token: "mockCredential", record_id: "recTask", run_id: "run-sample",
    expected_centers: [...centers].reverse().join(), expected_task_type: "测试", preview_pending: false,
    period_from: "2026-12-01", period_through: "2026-12-15",
    config_keys: config.map(([key]) => key).join(), config_values: config.map(([, value]) => value).join() };
  // 精确任务记录，模拟飞书单选及附件。
  const task = { 任务类型: ["测试"], 核算年份: 2026, 核算月份: 12, 核算开始日期: args.period_from,
    核算结束日期: args.period_through, 酒店账单: [{ name: "样本.xlsx", size: 123, file_token: "mockFile" }],
    任务状态: ["计算中"], 当前执行阶段: ["05 每日核算"], 当前运行编号: args.run_id };
  // 测试人员一和仅有异常的人员二。
  rows.Person.recPerson = { 人员: [{ id: "ou_first", name: "样本甲" }], 成本中心名称: centers[0] };
  rows.Person.recOther = { 人员: [{ id: "ou_second", name: "样本乙" }], 成本中心名称: centers[1] };
  // 配置一般、特殊、旺季及定额标准。
  for (const [region, amount] of [["一般地区", 600], ["特殊地区", 700], ["全部地区", 100]]) {
    rows.Standard[`recRate${amount}`] = { 适用人员: ["全体员工"], 计算单位: ["元/人/天"], 地区类型: [region],
      费用类型: [amount === 100 ? "伙食补贴" : "住宿费"], 计算方式: [amount === 100 ? "定额补贴" : "住宿标准"],
      标准金额: amount, 启用旺季上浮: true };
  }
  // 飞书单向关联只用记录 ID。
  const owner = [{ id: args.record_id }], person = [{ id: "recPerson" }];
  /** 设置分段及对应的期内人日。多个段共用的日期只生成一次。 */
  function route(legs) {
    rows.Approval = {}; rows.Travel = {}; rows.Daily = {};
    legs.forEach(([start, end, from, to], index) => {
      // 半天场景起止都为上午。
      const begin = `${start} 上午`, finish = `${end} ${start === end ? "上午" : "下午"}`;
      // 模拟 03、04 的真实关联。
      const source = `recApproval${index}`, trip = `recTrip${index}`, number = `A${index}`;
      rows.Approval[source] = { 申请编号: number, 申请状态: ["已通过"], 成本中心: [centers[0]],
        发起人: rows.Person.recPerson.人员, 出差事由: "会议", 出差行程: `开始时间:${begin}|结束时间:${finish}|出发地:${from}|目的地:${to}` };
      rows.Travel[trip] = { 申请编号: number, "原始审批记录 ID": source, 关联审批记录: [{ id: source }],
        计算任务: owner, 关联人员: person, 出差人: "样本甲", 成本中心: centers[0], 出发城市: from, 目的城市: to,
        行程段序号: 1, 开始时间: begin, 结束时间: finish };
      for (let stamp = Date.parse(start); stamp <= Date.parse(end); stamp += 86400000) {
        // 以日期为索引方便断言每天的金额。
        const date = new Date(stamp).toISOString().slice(0, 10);
        if (date > args.period_through) continue;
        const key = `recDay${date.slice(-2)}`;
        if (!rows.Daily[key]) rows.Daily[key] = { 计算任务: owner, 关联人员: person, 关联差旅行程: [],
          核算日期: date, 核算说明: "04 住宿事实", 核算城市: "其他城市", 住宿状态: ["无需住宿"] };
        rows.Daily[key].关联差旅行程.push({ id: trip });
        if (date < end) rows.Daily[key].住宿状态 = ["住宿缺失"];
      }
    });
  }
  route([["2026-12-01", "2026-12-03", "西安", "上海"]]);
  rows.Daily.recDay02.住宿状态 = ["待核实"];
  // 异常可归属于人员、仅有异常的人员或无法归属的原始订单。
  for (const [code, links] of [["E09", person], ["E11", person], ["E04", [{ id: "recOther" }]], ["E10", null]]) {
    rows.Exception[`rec${code}`] = { 计算任务: owner, 涉及人员: links, 异常类型: [code], 处理状态: ["待处理"],
      异常日期: "2026-12-01", 异常来源: [code === "E11" ? "酒店账单" : "行程关联"], 来源业务编号: code };
  }
  // 仅统计真实写操作，不把审批只读 batch_get 算作写入。
  const writes = [], logs = [];
  // 可控故障注入，仅限内存环境。
  const hooks = { github: calendarResponse, downloads: [], now: "2026-12-23T12:00:00+08:00" };
  /** 模拟响应先复制再返回，避免脚本直接修改底层记录。 */
  function ok(data) {
    return { status: 200, data: { code: 0, data: JSON.parse(JSON.stringify(data)) } };
  }
  /** 只支持这两个阶段的飞书接口；无网络回退。 */
  async function request({ method, url, data, headers, maxRedirects }) {
    // 精确限制请求路径和读写目标。
    const parsed = new URL(url);
    if (parsed.hostname === "raw.githubusercontent.com") {
      assert.equal(method, "GET");
      assert.equal(headers, undefined);
      assert.equal(data, undefined);
      assert.equal(maxRedirects, 0);
      assert.match(url, /^https:\/\/raw\.githubusercontent\.com\/NateScarlet\/holiday-cn\/master\/20\d{2}\.json$/);
      hooks.downloads.push(url.slice(-9, -5));
      return hooks.github(url);
    }
    assert.equal(parsed.hostname, "open.feishu.cn");
    const [, table, suffix] = parsed.pathname.match(/^\/open-apis\/base\/v3\/bases\/mockBaseToken(?:\/tables(?:\/tbl(\w+)(.*))?)?$/);
    if (!table && parsed.pathname.endsWith("/tables")) {
      const list = Object.entries(names).map(([key, name]) => ({ name, id: `tbl${key}` }));
      return ok({ tables: list, total: list.length });
    }
    if (!table) return ok({ base_token: "mockBaseToken", url: "https://sample.feishu.cn/base/mockBaseToken" });
    if (method !== "GET" && suffix !== "/records/batch_get") writes.push({ table, suffix, data });
    if (hooks.before) hooks.before(table, suffix, method);
    if (!suffix) return ok({ id: `tbl${table}`, name: names[table] });
    if (suffix === `/views/vew${table}`) return ok({ id: `vew${table}`, type: "grid", name: table === "Approval" ? names[table] : "表格" });
    if (suffix === "/views") return ok({ views: [{ id: `vew${table}`, _meta: { filter: null } }], total: 1 });
    if (suffix === "/fields") {
      // 校验 06 不依赖字段元数据行序或固定字段 ID。
      const fields = [...header].reverse().map((name) => ({ name, type: typeOf(table, name),
        link_table: targets[name] && `tbl${targets[name]}`,
        expression: name === "最终补助合计" ? total : `IF(COUNTA([计算任务])=1,[计算任务].[${name}].ARRAYJOIN(""),"")` }));
      return ok({ fields, total: fields.length });
    }
    if (suffix === "/copy" && table === "Month") {
      assert.equal(data.range, "schema");
      names.Formal = data.name; rows.Formal = {};
      return ok({});
    }
    if (table === "Task" && suffix === "/records/recTask") {
      if (method === "PATCH") Object.assign(task, structuredClone(data));
      return ok({ record: task });
    }
    if (suffix === "/records/batch_create" || suffix === "/records/batch_update") {
      assert.ok(["Daily", "Exception", "Month", "Formal"].includes(table));
      if (hooks.ignore) return ok({ ignored_fields: ["建议伙食补贴"] });
      for (const [id, patch] of Object.entries(data.update_records || {})) Object.assign(rows[table][id], structuredClone(patch));
      for (const fields of data.create_records || []) rows[table][`recNew${Object.keys(rows[table]).length}`] = structuredClone(fields);
      return ok({});
    }
    // 读时变换列序、清空空关联，并按任务筛选。
    assert.ok(suffix === "/records" || (table === "Approval" && suffix === "/records/batch_get"));
    const columns = data?.select_fields || parsed.searchParams.getAll("field_id");
    const fields = columns.length ? [...columns].reverse() : (hooks.visibleFields ?? header);
    const filter = JSON.parse(parsed.searchParams.get("filter") || "{}");
    const ids = (data?.record_id_list || Object.keys(rows[table])).filter((id) => !filter.conditions ||
      rows[table][id].计算任务?.some((item) => filter.conditions[0][2].includes(item.id)));
    const values = ids.map((id) => fields.map((name) => {
      const value = rows[table][id][name];
      return Array.isArray(value) && !value.length ? null : value ?? null;
    }));
    return ok({ fields, record_id_list: ids, field_type_list: fields.map((name) => typeOf(table, name)),
      data: values, rev: 1, has_more: false });
  }
  /** 运行真实脚本，冻结时钟、缩短模拟重读等待。 */
  function load(name) {
    // 审批和住宿均已发生。
    class Clock extends Date {
      static now() { return Date.parse(hooks.now); }
    }
    // 模拟 Aily 依赖和单独的导出对象。
    const context = { module: {}, Date: Clock, URL, URLSearchParams, setTimeout: (resolve) => resolve(),
      logger: { info: (value) => logs.push(value), error: (value) => logs.push(value) },
      require: (dependency) => { assert.equal(dependency, "axios"); return { request }; } };
    runInNewContext(readFileSync(`${__dirname}/${name}.js`, "utf8"), context, { filename: name });
    return (overrides = {}) => context.module.exports({ ...args, ...overrides });
  }
  return { rows, task, args, hooks, writes, logs, route,
    daily: load("05-calculate-daily"), monthly: load("06-summarize-monthly") };
}

/** E09、E11 不扣建议，月表保留来源和人工金额。 */
async function verifyFlow() {
  const { daily, monthly, rows, task, writes, logs } = fixture();
  const preview = await daily();
  assert.equal(preview.food_days, 3);
  assert.equal(preview.approved_lodging_nights, 2);
  assert.equal(preview.write_plan.daily.update, 3);
  assert.equal(writes.length, 0);
  const applied = await daily({ apply: true });
  assert.equal(applied.pending_amount_days, 0);
  assert.equal(task.当前执行阶段[0], "06 月度汇总");
  assert.deepEqual(Object.values(rows.Daily).map((row) => [row.建议伙食补贴, row.日期类型[0], row.有效住宿夜数 ?? null]),
    [[100, "工作日", 0], [100, "工作日", null], [100, "工作日", 0]]);
  assert.ok(!("建议住宿补助" in rows.Daily.recDay01));
  assert.equal(writes.filter((item) => item.table === "Exception").length, 0);
  // 已交接事件不得重放；06 预检不得写月表或状态。
  const previous = writes.length;
  await assert.rejects(daily({ apply: true }), /阶段/);
  const plan = await monthly();
  assert.equal(plan.people_count, 2);
  assert.equal(plan.pending_people, 2);
  assert.equal(plan.unassigned_pending, 1);
  assert.equal(writes.length, previous);
  await monthly({ apply: true });
  assert.equal(task.任务状态[0], "计算完成");
  assert.match(task.计算结果, /table=tblMonth&view=vewMonth/);
  const [first, second] = Object.values(rows.Month);
  assert.deepEqual([first.出差次数, first.出差天数, first.应补伙食天数, first.建议伙食补贴], [1, 3, 3, 300]);
  assert.deepEqual(first.差旅行程明细, [{ id: "recTrip0" }]);
  assert.equal(first.异常记录.length, 2);
  assert.equal(first.审核状态[0], "待核实");
  assert.equal(second.建议伙食补贴 ?? null, null);
  assert.ok(!("建议住宿补助" in first));
  // 针对原任务模拟一轮重新交接，核定零元不能当成空值。
  Object.assign(first, { 核定伙食补贴: 0, 财务备注: "人工复核", 建议伙食补贴: 1 });
  task.任务状态 = ["计算中"]; task.当前执行阶段 = ["05 每日核算"];
  assert.equal((await daily({ apply: true })).write_plan.daily.update, 0);
  const rerun = await monthly({ apply: true });
  assert.equal(rerun.write_plan.monthly.create, 0);
  assert.equal(rerun.write_plan.monthly.update, 1);
  assert.deepEqual([first.核定伙食补贴, first.财务备注, first.建议伙食补贴], [0, "人工复核", 300]);
  task.任务状态 = ["计算中"]; first.审核状态 = ["已确认"];
  await assert.rejects(monthly(), /已确认/);
  assert.doesNotMatch(logs.join("\n"), /样本甲|样本乙|mockCredential|mockFile/);
}

/** 同日去重、跨城市交接、历史证据和异常恢复。 */
async function verifyDates() {
  // 整月合成审批覆盖首尾两天；模拟日历的 12 月只有八个周末休息日。
  const december = fixture();
  december.hooks.now = "2027-01-01T00:01:00+08:00";
  december.args.period_through = december.task.核算结束日期 = "2026-12-31";
  december.route([["2026-12-01", "2026-12-31", "西安", "上海"]]);
  december.rows.Exception = {};
  // 05 不得在月中截断，也不得把无加班依据的周末计入伙食天数。
  const result = await december.daily({ apply: true });
  assert.deepEqual([result.daily_count, result.food_days], [31, 23]);
  assert.equal(december.rows.Daily.recDay31.建议伙食补贴, 100);
  await december.monthly({ apply: true });
  // 月表保留全部人日链接，只汇总符合伙食补贴条件的日期。
  const [summary] = Object.values(december.rows.Month);
  assert.deepEqual([summary.差旅日明细.length, summary.出差天数, summary.应补伙食天数, summary.建议伙食补贴], [31, 31, 23, 2300]);
  // 当天半天和当日往返均不按半价折算。
  const half = fixture();
  half.route([["2026-12-01", "2026-12-01", "西安", "上海"]]);
  half.rows.Exception = {};
  await half.daily({ apply: true });
  await half.monthly({ apply: true });
  const [single] = Object.values(half.rows.Month);
  assert.deepEqual([single.建议伙食补贴, single.审核状态[0]], [100, "待确认"]);
  // 同人同日多个目的地不再产生住宿标准异常，日明细与异常链接去重。
  const multi = fixture();
  multi.route([["2026-12-01", "2026-12-02", "西安", "上海、深圳"], ["2026-12-02", "2026-12-03", "上海", "厦门"]]);
  Object.assign(multi.rows.Daily.recDay01, { 关联酒店行程: [{ id: "recH1" }], 住宿状态: ["有住宿"] });
  multi.rows.Exception.recE11.关联酒店行程 = [{ id: "recH1" }, { id: "recH2" }];
  assert.equal((await multi.daily({ apply: true })).write_plan.exception.create, 0);
  await multi.monthly({ apply: true });
  const [both] = Object.values(multi.rows.Month);
  assert.deepEqual([both.建议伙食补贴, both.应补伙食天数, both.差旅行程明细.length], [300, 3, 2]);
  assert.deepEqual(both.酒店行程明细, [{ id: "recH1" }, { id: "recH2" }]);
  // 历史期外人日只作证据；本期最后一天仍可能是跨期审批的住宿夜。
  const historical = fixture();
  historical.route([["2026-11-30", "2026-12-02", "西安", "上海"], ["2026-12-15", "2026-12-17", "西安", "上海"]]);
  const late = historical.rows.Daily.recDay30;
  Object.assign(late, { 住宿状态: ["有住宿"], 关联酒店行程: [{ id: "recEvidence" }] });
  assert.equal((await historical.daily({ apply: true })).daily_count, 3);
  assert.equal(late.建议住宿补助, undefined);
  await historical.monthly({ apply: true });
  const [period] = Object.values(historical.rows.Month);
  assert.deepEqual([period.出差天数, period.应补伙食天数, period.建议伙食补贴], [3, 3, 300]);
  // 住宿费配置变化不能改变伙食标准。
  const revised = fixture();
  revised.rows.Standard.recRate100.标准金额 = 105;
  revised.rows.Standard.recRate600.标准金额 = -1;
  await revised.daily({ apply: true });
  assert.equal(revised.rows.Daily.recDay01.建议伙食补贴, 105);
  // 缺标准时只影响实际应补人日，财务结案后才能保留旧异常重算。
  const missing = fixture();
  const standard = missing.rows.Standard.recRate100;
  delete missing.rows.Standard.recRate100;
  assert.equal((await missing.daily({ apply: true })).write_plan.exception.create, 3);
  await missing.monthly({ apply: true });
  const [partial] = Object.values(missing.rows.Month);
  assert.equal(partial.建议伙食补贴 ?? null, null);
  missing.task.任务状态 = ["计算中"]; missing.task.当前执行阶段 = ["05 每日核算"];
  assert.equal((await missing.daily()).write_plan.exception.create, 0);
  missing.rows.Standard.recRate100 = standard;
  await assert.rejects(missing.daily(), /先复核/);
  for (const issue of Object.values(missing.rows.Exception)) {
    if (issue.异常类型[0] === "E12") issue.处理状态 = ["已处理"];
  }
  await missing.daily({ apply: true });
  await missing.monthly({ apply: true });
  assert.equal(partial.建议伙食补贴, 300);
  assert.equal(partial.异常记录.length, 5);
}

/** 覆盖工作日、调休、原审批唯一休息日和歧义转人工。 */
async function verifyOvertime() {
  for (const [reason, expected] of [
    ["客户会议", [0, 0]], ["周末驻场", [0, 0]], ["无需加班", [0, 0]],
    ["原计划周末加班，现取消加班", [0, 0]], ["是否加班待定", [null, null]],
    ["项目加班", [null, null]], ["12月5日加班完成验收", [100, 0]],
    ["12月5日至6日加班", [100, 100]], ["2026-12-06现场加班", [0, 100]],
    ["12月9日加班", [null, null]], ["12月5日开会，周末加班", [null, null]],
    ["12月5日加班，其他时间加班待定", [null, null]],
  ]) {
    // 两个休息日和一个工作日，工作日不因加班描述改变。
    const sample = fixture();
    sample.rows.Exception = {};
    sample.route([["2026-12-05", "2026-12-07", "西安", "上海"]]);
    sample.rows.Approval.recApproval0.出差事由 = reason;
    const result = await sample.daily({ apply: true });
    assert.deepEqual(Object.values(sample.rows.Daily).map((day) => day.建议伙食补贴 ?? null), [...expected, 100], reason);
    assert.equal(result.rest_days, 2);
    assert.equal(result.pending_amount_days, expected.filter((value) => value == null).length);
    // 仅处理异常不能代替补齐金额。
    for (const issue of Object.values(sample.rows.Exception)) issue.处理状态 = ["已处理"];
    await sample.monthly({ apply: true });
    const [row] = Object.values(sample.rows.Month);
    assert.equal(row.建议伙食补贴, 100 + expected.reduce((sum, value) => sum + (value || 0), 0));
    assert.equal(row.审核状态[0], expected.includes(null) ? "待核实" : "待确认");
    assert.ok(!sample.logs.join("").includes(reason));
  }
  // 关联审批必须各自归属，不能用另一张原审批的事由补齐同一行程的周日。
  const merged = fixture();
  merged.route([["2026-12-05", "2026-12-05", "西安", "上海"], ["2026-12-06", "2026-12-06", "上海", "北京"]]);
  merged.rows.Approval.recApproval0.出差事由 = "加班";
  Object.assign(merged.rows.Travel.recTrip0, { 申请编号: "A0\nA1", "原始审批记录 ID": "recApproval0\nrecApproval1",
    关联审批记录: [{ id: "recApproval1" }, { id: "recApproval0" }], 结束时间: "2026-12-06 上午", 目的城市: "北京" });
  delete merged.rows.Travel.recTrip1;
  merged.rows.Daily.recDay06.关联差旅行程 = [{ id: "recTrip0" }];
  await merged.daily({ apply: true });
  assert.deepEqual(Object.values(merged.rows.Daily).map((day) => day.建议伙食补贴), [100, 0]);
  // 同一个周末只覆盖一天且没有指定日期，按当日计补。
  const one = fixture();
  one.route([["2026-12-04", "2026-12-05", "西安", "上海"]]);
  one.rows.Approval.recApproval0.出差事由 = "加班";
  assert.equal((await one.daily()).overtime_days, 1);
  // 无法可靠解释的简写不按唯一休息日猜测。
  one.rows.Approval.recApproval0.出差事由 = "1204加班";
  assert.equal((await one.daily()).pending_amount_days, 1);
  one.rows.Approval.recApproval0.出差事由 = "加班";
  Object.assign(one.rows.Person.recPerson, { 适用规则: ["全程特殊"], 伙食补贴: ["不予补助"], 是否需要住宿凭证: ["需要"] });
  assert.equal((await one.daily()).food_days, 0);
  // 原审批跨核算期，不能将期内仅一天误判为原单仅一天。
  const across = fixture();
  across.args.period_through = across.task.核算结束日期 = "2026-12-05";
  across.route([["2026-12-04", "2026-12-06", "西安", "上海"]]);
  across.rows.Approval.recApproval0.出差事由 = "加班";
  assert.equal((await across.daily()).pending_amount_days, 1);
  // 周六调休须计补，普通工作日被指定为节假日则不计补。
  const adjusted = fixture();
  adjusted.route([["2026-12-04", "2026-12-05", "西安", "上海"]]);
  adjusted.hooks.github = (url) => {
    const response = calendarResponse(url);
    response.data.days.push({ name: "模拟假期", date: "2026-12-04", isOffDay: true },
      { name: "模拟假期", date: "2026-12-05", isOffDay: false });
    return response;
  };
  await adjusted.daily({ apply: true });
  assert.deepEqual(Object.values(adjusted.rows.Daily).map((day) => [day.日期类型[0], day.建议伙食补贴]), [["节假日", 0], ["调休工作日", 100]]);
}

/** 验证各类人员待遇，免凭证不等于免伙食。 */
async function verifyPolicies() {
  for (const [rule, extra, from, to, meal] of [
    ["全程特殊", {}, "西安", "上海", 0],
    ["双BASE地", { "BASE 地": ["西安", "上海"] }, "上海", "西安", 0],
    ["外派人员", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "上海", "西安", 0],
    ["指定路线", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "西安", "上海", 100],
    ["指定路线", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "上海", "西安", 100],
  ]) {
    const sample = fixture();
    sample.route([["2026-12-01", "2026-12-02", from, to]]);
    Object.assign(sample.rows.Person.recPerson, { 适用规则: [rule], 伙食补贴: [rule === "指定路线" ? "正常核算" : "不予补助"],
      是否需要住宿凭证: ["无需"], ...extra });
    await sample.daily({ apply: true });
    assert.equal(sample.rows.Daily.recDay01.建议伙食补贴, meal);
    await sample.monthly({ apply: true });
    const [month] = Object.values(sample.rows.Month);
    assert.equal(month.建议伙食补贴, meal * 2);
  }
  // 04 既有的人员规则异常不重复登记为 05 加班异常。
  const invalid = fixture();
  invalid.route([["2026-12-01", "2026-12-01", "西安", "上海"]]);
  invalid.rows.Person.recPerson.适用规则 = ["全程特殊"];
  await assert.rejects(invalid.daily(), /人员规则/);
  invalid.rows.Exception.recPolicy = { ...invalid.rows.Exception.recE09, 异常类型: ["E12"],
    来源业务编号: "recTrip0", 关联差旅行程: [{ id: "recTrip0" }] };
  assert.equal((await invalid.daily({ apply: true })).write_plan.exception.create, 0);
  assert.equal(invalid.rows.Daily.recDay01.建议伙食补贴 ?? null, null);
}

/** 月表追加业务列不影响汇总，缺少可见列或破坏分组顺序仍须停止。 */
async function verifyMonthLayout() {
  // 各场景只变更模拟视图，不改变实际字段定义。
  const sample = fixture();
  await sample.daily({ apply: true });
  // 模拟 12 月测试月表：三个新增字段排在创建时间之后。
  const appended = ["应补伙食天数", "差旅行程明细", "酒店行程明细"];
  const visible = header.filter((name) => !appended.includes(name)).concat(appended);
  for (const hidden of ["创建人", "创建时间", "核定伙食补贴"]) {
    sample.hooks.visibleFields = visible.filter((name) => name !== hidden);
    await assert.rejects(sample.monthly(), { message: `月表缺少可见列：${hidden}` });
  }
  sample.hooks.visibleFields = visible.filter((name) => name !== "核算批次").concat("核算批次");
  await assert.rejects(sample.monthly(), /月表分组列须依次相邻/);
  assert.equal(sample.writes.some((item) => item.table === "Month"), false);
  sample.hooks.visibleFields = visible;
  assert.equal((await sample.monthly()).write_plan.monthly.create, 2);
  await sample.monthly({ apply: true });
  assert.equal(sample.task.任务状态[0], "计算完成");
}

/** 错序、重复、数据变化或缺少完整依据时不得误判成功。 */
async function verifyProtection() {
  const sample = fixture();
  await assert.rejects(sample.daily({ run_id: "old", apply: true }), /阶段/);
  await assert.rejects(sample.daily({ period_from: "2026-12-02" }), /任务核算日期/);
  await assert.rejects(sample.daily({ preview_pending: true }), /预览/);
  await assert.rejects(sample.daily({ apply: "true" }), /布尔/);
  await assert.rejects(sample.monthly({ apply: true }), /阶段/);
  const days = sample.rows.Daily;
  days.recDuplicate = days.recDay01;
  await assert.rejects(sample.daily(), /重复/);
  delete days.recDuplicate;
  const original = days.recDay02;
  delete days.recDay02;
  await assert.rejects(sample.daily(), /不完整/);
  days.recDay02 = original;
  sample.rows.Approval.recApproval0.申请状态 = ["已撤回"];
  await assert.rejects(sample.daily(), /有效状态/);
  assert.equal(sample.writes.length, 0);
  const ignored = fixture();
  ignored.hooks.ignore = true;
  await assert.rejects(ignored.daily({ apply: true }), /被忽略/);
  assert.equal(ignored.task.任务状态[0], "计算失败");
  assert.equal(ignored.task.当前执行阶段[0], "05 每日核算");
  const changed = fixture();
  let reads = 0;
  changed.hooks.before = (table, suffix) => {
    if (table === "Task" && suffix === "/records/recTask" && ++reads === 2)
      changed.task.酒店账单[0].file_token = "newFile";
  };
  await assert.rejects(changed.daily(), /附件|账单/);
  assert.equal(changed.writes.length, 0);
  const mismatch = fixture();
  await mismatch.daily({ apply: true });
  mismatch.task.计算结果 = "https://sample.feishu.cn/base/mockBaseToken?table=tblWrong";
  await assert.rejects(mismatch.monthly(), /月表不符/);
  delete mismatch.task.计算结果;
  mismatch.rows.Daily.recDay01.建议伙食补贴 = null;
  await assert.rejects(mismatch.monthly(), /空金额/);
  // 月表规划后另一执行已新增相同人员，禁止提交第二次创建。
  const concurrent = fixture();
  await concurrent.daily({ apply: true });
  let monthReads = 0;
  concurrent.hooks.before = (table, suffix) => {
    if (table === "Month" && suffix === "/records" && ++monthReads === 4)
      concurrent.rows.Month.recParallel = { 姓名: "样本甲", 成本中心: "合成主体0", 审核状态: ["待核实"],
        计算任务: [{ id: "recTask" }], 差旅日明细: [{ id: "recDay01" }] };
  };
  await assert.rejects(concurrent.monthly({ apply: true }), /并发新增/);
  assert.equal(concurrent.writes.some((item) => item.table === "Month"), false);
  // 正式缺表仅在合成环境验证复制结构，预检绝不创建。
  const formal = fixture();
  formal.task.任务类型 = ["正式"]; formal.args.expected_task_type = "正式";
  await formal.daily({ apply: true });
  assert.equal((await formal.monthly()).write_plan.create_table, true);
  assert.equal(formal.rows.Formal, undefined);
  await formal.monthly({ apply: true });
  assert.equal(Object.keys(formal.rows.Formal).length, 2);
  assert.equal(Object.keys(formal.rows.Month).length, 0);
  assert.equal(formal.writes.filter((item) => item.suffix === "/copy").length, 1);
}

/** 逐年度请求、逐运行隔离，不允许失败时退回普通星期或触碰业务明细。 */
async function verifyCalendar() {
  // 同年多条审批和多个核算日仅请求一次，下一次执行重新拉取。
  const sample = fixture();
  const plan = await sample.daily();
  assert.equal(plan.calendar_versions.length, 1);
  assert.deepEqual(sample.hooks.downloads, ["2026"]);
  await sample.daily();
  assert.deepEqual(sample.hooks.downloads, ["2026", "2026"]);
  assert.equal(sample.writes.length, 0);
  // 当期只覆盖一个周末日，原单还覆盖下一年度假期，不允许自动计补当期周末。
  const across = fixture();
  across.args.period_through = across.task.核算结束日期 = "2026-12-05";
  across.route([["2026-12-05", "2026-12-05", "西安", "上海"]]);
  across.rows.Approval.recApproval0.出差事由 = "加班";
  across.rows.Approval.recApproval0.出差行程 += ";开始时间:2027-01-01 上午|结束时间:2027-01-01 下午|出发地:上海|目的地:西安";
  assert.equal((await across.daily()).pending_amount_days, 1);
  assert.deepEqual(across.hooks.downloads, ["2026", "2027"]);
  // 错年、伪造的通知域名、缺失主要节日、重复日期、无效布尔值及禁止的跳转均须停止。
  for (const mutate of [
    (doc) => { doc.year = 2025; },
    (doc) => { doc.papers = ["https://example.com/not-a-notice"]; },
    (doc) => { doc.days.pop(); },
    (doc) => { doc.days.push(doc.days[0]); },
    (doc) => { doc.days[0].date = "2026-02-30"; },
    (doc) => { doc.days[0].isOffDay = "false"; },
  ]) {
    const broken = fixture();
    broken.hooks.github = (url) => {
      const response = calendarResponse(url);
      mutate(response.data);
      return response;
    };
    await assert.rejects(broken.daily(), /日历|节假日/);
    assert.equal(broken.hooks.downloads.length, 1);
    assert.equal(broken.writes.length, 0);
  }
  // 限流和服务器错误共享重试次数；不可恢复的 HTTP 状态不再重试。
  const busy = fixture();
  busy.hooks.github = (url) => busy.hooks.downloads.length <= 2
    ? { status: busy.hooks.downloads.length === 1 ? 429 : 503 } : calendarResponse(url);
  assert.equal((await busy.daily()).food_days, 3);
  assert.equal(busy.hooks.downloads.length, 3);
  const redirect = fixture();
  redirect.hooks.github = () => ({ status: 302 });
  await assert.rejects(redirect.daily(), /HTTP 302/);
  assert.equal(redirect.hooks.downloads.length, 1);
  // 写入模式超时只能登记任务失败，不得写明细、推进阶段或输出请求内容。
  const timeout = fixture();
  timeout.hooks.github = () => { throw { code: "ETIMEDOUT", message: "mockCredential" }; };
  await assert.rejects(timeout.daily({ apply: true }), /已重试 3 次/);
  assert.equal(timeout.hooks.downloads.length, 4);
  assert.deepEqual(timeout.writes.map((item) => item.table), ["Task"]);
  assert.equal(timeout.task.任务状态[0], "计算失败");
  assert.equal(timeout.task.当前执行阶段[0], "05 每日核算");
  assert.doesNotMatch(timeout.logs.join(""), /mockCredential/);
}

/** 运行全部模拟断言，仅输出合成核验结论。 */
async function verify() {
  await verifyCalendar();
  await verifyFlow();
  await verifyDates();
  await verifyOvertime();
  await verifyPolicies();
  await verifyMonthLayout();
  await verifyProtection();
  console.log("日历直连、05→06 合成验证通过：按年复用、网络失败保护、周末调休、加班日期与合并审批、凭证与待遇、伙食汇总、双行程关联、重算与确认保护");
}

verify().catch((error) => { console.error(error); process.exitCode = 1; });
