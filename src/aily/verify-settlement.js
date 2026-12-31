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
  Daily: "差旅日明细表", Exception: "差旅异常记录表", City: "差旅补助城市表", Standard: "差旅补助标准表",
};
// 月表实际显示顺序，字段元数据刻意以反序返回。
const header = "姓名 成本中心 财务备注 计算任务 核算批次 任务类型 差旅日明细 异常记录 报销负责人 出差次数 出差天数 住宿夜数 建议伙食补贴 建议住宿补助 核定伙食补贴 核定住宿补助 最终补助合计 审核状态 创建人 创建时间".split(" ");
// 单向关联的目标表。
const targets = { 计算任务: "Task", 差旅日明细: "Daily", 异常记录: "Exception" };
// 合成审核公式只供元数据校验，测试不模拟飞书公式求值。
const total = 'IF(AND([审核状态]="已确认",[计算任务].[任务状态]="计算完成",[异常记录].[处理状态]="已处理",[财务备注]<>""),IF(ISBLANK([核定伙食补贴]),[建议伙食补贴],[核定伙食补贴])+IF(ISBLANK([核定住宿补助]),[建议住宿补助],[核定住宿补助]),"")';

/** 同一列在源审批和目标行程的类型不同。 */
function typeOf(table, name) {
  if (table === "Approval" && name === "成本中心") return "select";
  if (name === "BASE 地") return "select";
  // 独立的飞书字段契约。
  const types = {
    lookup: "成本中心名称", user: "人员 发起人 报销负责人", datetime: "核算日期 异常日期",
    link: "计算任务 关联审批记录 关联人员 关联酒店行程 关联差旅行程 涉及人员 差旅日明细 异常记录",
    number: "行程段序号 旺季上浮比例 标准金额 有效住宿夜数 应补伙食天数 应补住宿夜数 适用住宿标准 建议伙食补贴 建议住宿补助 核定伙食补贴 核定住宿补助 出差次数 出差天数 住宿夜数",
    select: "适用规则 伙食补贴 住宿补贴 特殊出发城市 特殊目的城市 申请状态 住宿状态 异常来源 异常类型 处理状态 城市 城市类型 旺季月份 适用人员 计算单位 费用类型 计算方式 地区类型 审核状态",
    checkbox: "启用旺季上浮", formula: "核算批次 任务类型 最终补助合计", created_by: "创建人", created_at: "创建时间",
  };
  return Object.keys(types).find((key) => types[key].split(" ").includes(name)) || "text";
}

/** 生成一笔任务及三天、两晚的审批，不使用真实员工资料。 */
function fixture() {
  // 表内容按记录 ID 保存，既用于读取也用于写后核对。
  const rows = Object.fromEntries(Object.keys(tables).map((key) => [key, {}]));
  // 结果表不作为配置参数，06 须动态查找。
  const names = { ...tables, Month: "2026-12 差旅补助汇总表（测试）" };
  rows.Month = {};
  // 工作流同一查找节点返回的两列。
  const config = [["多维表格 base_token", "mockBaseToken"]];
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
  rows.City.recCity = { 城市: ["上海"], 城市类型: ["特殊"] };
  rows.City.recPeak = { 城市: ["厦门"], 城市类型: ["特殊"], 旺季月份: ["十二月"], 旺季上浮比例: 0.2 };
  rows.City.recNormal = { 城市: ["西安"], 城市类型: ["一般"] };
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
  const hooks = {};
  /** 模拟响应先复制再返回，避免脚本直接修改底层记录。 */
  function ok(data) {
    return { status: 200, data: { code: 0, data: JSON.parse(JSON.stringify(data)) } };
  }
  /** 只支持这两个阶段的飞书接口；无网络回退。 */
  async function request({ method, url, data }) {
    // 精确限制请求路径和读写目标。
    const parsed = new URL(url);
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
      if (hooks.ignore) return ok({ ignored_fields: ["建议住宿补助"] });
      for (const [id, patch] of Object.entries(data.update_records || {})) Object.assign(rows[table][id], structuredClone(patch));
      for (const fields of data.create_records || []) rows[table][`recNew${Object.keys(rows[table]).length}`] = structuredClone(fields);
      return ok({});
    }
    // 读时变换列序、清空空关联，并按任务筛选。
    assert.ok(suffix === "/records" || (table === "Approval" && suffix === "/records/batch_get"));
    const columns = data?.select_fields || parsed.searchParams.getAll("field_id");
    const fields = columns.length ? [...columns].reverse() : header;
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
      static now() { return Date.parse("2026-12-23T12:00:00+08:00"); }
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
  assert.deepEqual(Object.values(rows.Daily).map((row) => [row.建议伙食补贴, row.建议住宿补助, row.有效住宿夜数 ?? null]),
    [[100, 700, 0], [100, 700, null], [100, 0, 0]]);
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
  assert.deepEqual([first.出差次数, first.出差天数, first.住宿夜数, first.建议伙食补贴, first.建议住宿补助], [1, 3, 2, 300, 1400]);
  assert.equal(first.异常记录.length, 2);
  assert.equal(first.审核状态[0], "待核实");
  assert.equal(second.建议住宿补助 ?? null, null);
  assert.equal(second.建议伙食补贴 ?? null, null);
  // 针对原任务模拟一轮重新交接，核定零元不能当成空值。
  Object.assign(first, { 核定伙食补贴: 0, 核定住宿补助: 500, 财务备注: "人工复核", 建议伙食补贴: 1 });
  task.任务状态 = ["计算中"]; task.当前执行阶段 = ["05 每日核算"];
  assert.equal((await daily({ apply: true })).write_plan.daily.update, 0);
  const rerun = await monthly({ apply: true });
  assert.equal(rerun.write_plan.monthly.create, 0);
  assert.equal(rerun.write_plan.monthly.update, 1);
  assert.deepEqual([first.核定伙食补贴, first.核定住宿补助, first.财务备注, first.建议伙食补贴], [0, 500, "人工复核", 300]);
  task.任务状态 = ["计算中"]; first.审核状态 = ["已确认"];
  await assert.rejects(monthly(), /已确认/);
  assert.doesNotMatch(logs.join("\n"), /样本甲|样本乙|mockCredential|mockFile/);
}

/** 同日去重、跨城市交接、历史证据和异常恢复。 */
async function verifyDates() {
  // 当天半天和当日往返均不按半价折算。
  const half = fixture();
  half.route([["2026-12-01", "2026-12-01", "西安", "上海"]]);
  half.rows.Exception = {};
  await half.daily({ apply: true });
  await half.monthly({ apply: true });
  const [single] = Object.values(half.rows.Month);
  assert.deepEqual([single.建议伙食补贴, single.建议住宿补助, single.审核状态[0]], [100, 0, "待确认"]);
  // 交接日仅按新段目的地计算当晚标准，不采用上一段的返程城市。
  const multi = fixture();
  multi.route([["2026-12-01", "2026-12-02", "西安", "中国/上海市"], ["2026-12-02", "2026-12-03", "上海", "厦门"]]);
  await multi.daily({ apply: true });
  assert.deepEqual(Object.values(multi.rows.Daily).map((row) => row.建议住宿补助), [700, 840, 0]);
  await multi.monthly({ apply: true });
  const [both] = Object.values(multi.rows.Month);
  assert.deepEqual([both.建议伙食补贴, both.建议住宿补助, both.住宿夜数], [300, 1540, 2]);
  // 两段相同审批夜有两个目的地，不自行选高、选低或选酒店城市。
  const conflict = fixture();
  conflict.route([["2026-12-01", "2026-12-02", "西安", "上海"], ["2026-12-01", "2026-12-02", "西安", "厦门"]]);
  assert.equal((await conflict.daily({ apply: true })).write_plan.exception.create, 1);
  assert.equal(conflict.rows.Daily.recDay01.建议住宿补助 ?? null, null);
  assert.equal(conflict.rows.Daily.recDay01.建议伙食补贴, 100);
  // 历史期外人日只作证据；本期最后一天仍可能是跨期审批的住宿夜。
  const historical = fixture();
  historical.route([["2026-11-30", "2026-12-02", "西安", "上海"], ["2026-12-15", "2026-12-17", "西安", "上海"]]);
  const late = historical.rows.Daily.recDay30;
  Object.assign(late, { 住宿状态: ["有住宿"], 关联酒店行程: [{ id: "recEvidence" }] });
  assert.equal((await historical.daily({ apply: true })).daily_count, 3);
  assert.equal(late.建议住宿补助, undefined);
  await historical.monthly({ apply: true });
  const [period] = Object.values(historical.rows.Month);
  assert.deepEqual([period.出差天数, period.住宿夜数, period.建议伙食补贴, period.建议住宿补助], [3, 2, 300, 1400]);
  // 未列入城市表的明确目的地套用一般地区标准；不得新增 E12 或跟随其他城市上浮。
  const ordinary = fixture();
  ordinary.route([["2026-12-01", "2026-12-03", "西安", "中国/陕西省/宝鸡市/渭滨区"]]);
  assert.equal((await ordinary.daily({ apply: true })).write_plan.exception.create, 0);
  assert.equal(ordinary.rows.Daily.recDay01.适用住宿标准, 600);
  assert.match(ordinary.rows.Daily.recDay01.核算说明, /宝鸡.*按一般地区/);
  await ordinary.monthly({ apply: true });
  assert.equal(Object.values(ordinary.rows.Month)[0].建议住宿补助, 1200);
  // 变更一般地区标准后按配置动态核算，金额不能在部署稿中写死。
  const revised = fixture();
  revised.route([["2026-12-01", "2026-12-02", "西安", "宝鸡"]]);
  revised.rows.Standard.recRate600.标准金额 = 620;
  await revised.daily({ apply: true });
  assert.equal(revised.rows.Daily.recDay01.建议住宿补助, 620);
  // 多城或没有明确城市时不能因匹配到相同地区而跳过冲突检查。
  for (const destination of ["宝鸡、咸阳", "上海、宝鸡", "中国/陕西省"]) {
    const ambiguous = fixture();
    ambiguous.route([["2026-12-01", "2026-12-02", "西安", destination]]);
    assert.equal((await ambiguous.daily({ apply: true })).write_plan.exception.create, 1);
    assert.equal(ambiguous.rows.Daily.recDay01.建议住宿补助 ?? null, null);
  }
  // 一般地区标准本身缺失时只留空住宿；原 E12 需先由财务处理才能在修复后保留旧行重算。
  const missing = fixture();
  missing.route([["2026-12-01", "2026-12-03", "西安", "宝鸡"]]);
  // 暂存标准，供后续模拟财务补齐后的重算。
  const standard = missing.rows.Standard.recRate600;
  delete missing.rows.Standard.recRate600;
  assert.equal((await missing.daily({ apply: true })).write_plan.exception.create, 2);
  await missing.monthly({ apply: true });
  const [partial] = Object.values(missing.rows.Month);
  assert.equal(partial.建议住宿补助 ?? null, null);
  assert.equal(partial.建议伙食补贴, 300);
  missing.task.任务状态 = ["计算中"]; missing.task.当前执行阶段 = ["05 每日核算"];
  assert.equal((await missing.daily()).write_plan.exception.create, 0);
  missing.rows.Standard.recRate600 = standard;
  await assert.rejects(missing.daily(), /先复核/);
  for (const issue of Object.values(missing.rows.Exception)) {
    if (issue.异常类型[0] === "E12") issue.处理状态 = ["已处理"];
  }
  await missing.daily({ apply: true });
  await missing.monthly({ apply: true });
  assert.equal(partial.建议住宿补助, 1200);
  assert.equal(partial.异常记录.length, 4);
}

/** 月表展示已知小计，部分金额缺失时保持待核，不改日明细或人工字段。 */
async function verifyPartialTotals() {
  // 合成三晚：首晚有标准，后两晚同一审批段存在多城，最后一天返程。
  const sample = fixture();
  sample.rows.Exception = {};
  sample.route([["2026-12-01", "2026-12-02", "西安", "上海"], ["2026-12-02", "2026-12-04", "上海", "厦门、宝鸡"]]);
  await sample.daily({ apply: true });
  // 即便单独把异常标已处理，日明细没有补齐仍不能转待确认。
  for (const issue of Object.values(sample.rows.Exception)) issue.处理状态 = ["已处理"];
  const plan = await sample.monthly();
  assert.equal(plan.pending_people, 1);
  assert.equal(Object.keys(sample.rows.Month).length, 0);
  await sample.monthly({ apply: true });
  // 仅合计已明确的一晚，不把另外两晚标作已解决或扣减应补夜数。
  const [row] = Object.values(sample.rows.Month);
  assert.deepEqual([row.建议伙食补贴, row.建议住宿补助, row.住宿夜数, row.审核状态[0]], [400, 700, 3, "待核实"]);
  assert.equal(row.异常记录.length, 2);
  assert.equal(sample.rows.Daily.recDay02.建议住宿补助 ?? null, null);
  assert.equal(row.最终补助合计, undefined);
  // 模拟旧版已留空的月建议，按新规则重算应更新原行并保留人工核定零元。
  Object.assign(row, { 建议住宿补助: null, 核定住宿补助: 0, 财务备注: "待复核" });
  sample.task.任务状态 = ["计算中"];
  const rerun = await sample.monthly({ apply: true });
  assert.equal(rerun.write_plan.monthly.update, 1);
  assert.deepEqual([row.建议住宿补助, row.核定住宿补助, row.财务备注], [700, 0, "待复核"]);
  // 同一待核人日的伙食也缺失时，两项分别累计已知金额。
  Object.assign(sample.rows.Daily.recDay02, { 应补伙食天数: null, 建议伙食补贴: null });
  sample.task.任务状态 = ["计算中"];
  await sample.monthly({ apply: true });
  assert.deepEqual([row.建议伙食补贴, row.建议住宿补助, row.审核状态[0]], [300, 700, "待核实"]);
}

/** 验证各类人员待遇，不按人名写分支。 */
async function verifyPolicies() {
  for (const [rule, extra, from, to, meal, lodging] of [
    ["全程特殊", {}, "西安", "上海", 0, 0],
    ["双BASE地", { "BASE 地": ["西安", "上海"] }, "上海", "西安", 0, 0],
    ["外派人员", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "上海", "西安", 0, 0],
    ["指定路线", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "西安", "上海", 100, 0],
    ["指定路线", { 特殊出发城市: ["西安"], 特殊目的城市: ["上海"] }, "上海", "西安", 100, 600],
  ]) {
    const sample = fixture();
    sample.route([["2026-12-01", "2026-12-02", from, to]]);
    Object.assign(sample.rows.Person.recPerson, { 适用规则: [rule], 伙食补贴: [rule === "指定路线" ? "正常核算" : "不予补助"],
      住宿补贴: ["不予补助"], ...extra });
    await sample.daily({ apply: true });
    const row = sample.rows.Daily.recDay01;
    assert.deepEqual([row.建议伙食补贴, row.建议住宿补助], [meal, lodging]);
    // 全程明确不享受时，月建议应为数字零，不能误判为缺项。
    if (rule === "全程特殊") {
      await sample.monthly({ apply: true });
      const [month] = Object.values(sample.rows.Month);
      assert.deepEqual([month.建议伙食补贴, month.建议住宿补助], [0, 0]);
    }
  }
  // 04 既有的人员规则异常不重复登记为 05 标准异常。
  const invalid = fixture();
  invalid.route([["2026-12-01", "2026-12-01", "西安", "上海"]]);
  invalid.rows.Person.recPerson.适用规则 = ["全程特殊"];
  await assert.rejects(invalid.daily(), /人员规则/);
  invalid.rows.Exception.recPolicy = { ...invalid.rows.Exception.recE09, 异常类型: ["E12"],
    来源业务编号: "recTrip0", 关联差旅行程: [{ id: "recTrip0" }] };
  assert.equal((await invalid.daily({ apply: true })).write_plan.exception.create, 0);
  assert.equal(invalid.rows.Daily.recDay01.建议伙食补贴 ?? null, null);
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

/** 运行全部模拟断言，仅输出合成核验结论。 */
async function verify() {
  await verifyFlow();
  await verifyDates();
  await verifyPartialTotals();
  await verifyPolicies();
  await verifyProtection();
  console.log("05→06 合成验证通过：E09/E11、跨期与多城市、特殊待遇、E12、分项汇总、结构复制、重算与确认保护");
}

verify().catch((error) => { console.error(error); process.exitCode = 1; });
