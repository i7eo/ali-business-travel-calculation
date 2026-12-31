// 仅本地执行：使用内存模拟接口，不读取真实审批内容，不发送飞书写请求。
const assert = require("assert").strict;
// 从工作区读取部署脚本源码，保证验证的是可部署文件。
const { readFileSync } = require("fs");
// 使用 VM 注入模拟 Axios 和日志运行 Aily CommonJS 文件。
const { runInNewContext } = require("vm");

// 模拟数据仅有 JSON 值，按接口序列化复制，兼容没有 structuredClone 的 Node 14。
function copy(value) {
  return JSON.parse(JSON.stringify(value));
}

// 构造与真实接口字段形态一致的合成审批、任务和目标表。
function createFixture() {
  // 六个主体均来自工作流固定范围，审批选项只暴露其中四个。
  const centers = ["主体一", "主体二", "主体三", "主体四", "主体五", "主体六"];
  // 三条通过的审批和一条没有行程的撤回单；后者不得进入行程解析和详情查询。
  const approvals = [
    {
      id: "recA1",
      center: centers[1],
      itinerary:
        "开始时间:2026-12-02 上午 | 结束时间:2026-12-04 下午 | 出发地:西安 | 目的地:北京",
      number: "A-001",
      status: "已通过",
      applicant: "甲",
      companions: [],
      related: "",
    },
    {
      id: "recA2",
      center: centers[2],
      itinerary:
        "开始时间:2026-11-30 上午 | 结束时间:2026-12-02 下午 | 出发地:西安 | 目的地:上海;开始时间:2026-12-05 上午 | 结束时间:2026-12-06 下午 | 出发地:上海 | 目的地:西安",
      number: "A-002",
      status: "已通过",
      applicant: "乙",
      companions: [],
      related: "",
    },
    {
      id: "recA3",
      center: centers[3],
      itinerary: null,
      number: "A-003",
      status: "已撤回",
      applicant: "丙",
      companions: [],
      related: "",
    },
    {
      id: "recA4",
      center: centers[4],
      itinerary:
        "开始时间:2026-12-09 上午 | 结束时间:2026-12-10 下午 | 出发地:西安 | 目的地:广州",
      number: "A-004",
      status: "已通过",
      applicant: "丁",
      companions: ["戊"],
      related: "",
    },
  ];
  // 非测试事由、空文本和空值均正常处理；不能因任务类型为「测试」就过滤整批。
  approvals[0].reason = "项目现场调研";
  approvals[1].reason = "";
  // 测试审批故意复用正常申请编号；撤回、同行、多段和缺失行程均应在详情读取前排除。
  approvals.push(
    { ...approvals[1], id: "recSkip1", reason: "出差测试流程" },
    { ...approvals[2], id: "recSkip2", reason: "TEST" },
    { ...approvals[3], id: "recSkip3", reason: "联调TeSt申请" },
    { ...approvals[0], id: "recSkip4", reason: "ceshi流程" },
    { ...approvals[0], id: "recSkip5", reason: "出差CeShi", itinerary: null },
    { ...approvals[0], id: "recSkip6", reason: "ＣＥＳＨＩ" },
  );
  // 任务记录先用于预览，再切换为真实 03 阶段事件验证写入和交接。
  const task = {
    任务类型: ["测试"],
    核算开始日期: "2026-12-01",
    核算结束日期: "2026-12-15",
    核算年份: 2026,
    核算月份: 12,
    任务状态: ["待计算"],
    酒店账单: [{ name: "不含日期.xlsx", size: 100, file_token: "file" }],
  };
  // 目标表初始为空，验证计划数量和只读状态。
  const targets = { travel: [], exception: [] };
  return { centers, approvals, task, targets, hotels: [] };
}

// 返回接口成功信封，模拟 Aily 请求函数的解包结果。
function success(data) {
  return { status: 200, data: { code: 0, data } };
}

// 每组场景使用独立的任务、来源、目标表和模拟接口。
function createSimulation() {
  // 读取待部署脚本，验证 apply 分支和待计算预览分支。
  const source = readFileSync(
    require("path").join(__dirname, "03-process-travel.js"),
    "utf8",
  );
  // 创建内存数据。
  const fixture = createFixture();
  const { centers, approvals, task, targets } = fixture;
  // 构造同一次配置查找的键值。
  const configPairs = [
    ["多维表格 base_token", "mockBaseToken"],
    ["差旅计算基础数据 table_id", "tblConfig"],
    ["差旅计算基础数据 view_id", "vewConfig"],
    ["差旅计算任务表 table_id", "tblTask"],
    ["差旅计算任务表 view_id", "vewTask"],
    ["阿里商旅-差旅审批 table_id", "tblApproval"],
    ["阿里商旅-差旅审批 view_id", "vewApproval"],
    ["差旅行程明细表 table_id", "tblTravel"],
    ["差旅行程明细表 view_id", "vewTravel"],
    ["差旅异常记录表 table_id", "tblException"],
    ["差旅异常记录表 view_id", "vewException"],
    ["差旅计算报销人对照表 table_id", "tblCenter"],
    ["差旅计算报销人对照表 view_id", "vewCenter"],
    ["酒店行程明细表 table_id", "tblHotel"],
    ["酒店行程明细表 view_id", "vewHotel"],
  ];
  // 仅演示本阶段需要的配置；多出的工作流配置仍可随同传入。
  const args = {
    access_token: "mockAccess",
    record_id: "recTask",
    expected_task_type: "测试",
    period_from: "2026-12-01",
    period_through: "2026-12-15",
    expected_centers: centers.join(","),
    config_keys: configPairs.map(([key]) => key).join(","),
    config_values: configPairs.map(([, value]) => value).join(","),
    preview_pending: true,
    apply: false,
  };
  // 字段类型映射与目标表字段保持一致。
  const types = (name) =>
    ({
      计算任务: "link",
      关联审批记录: "link",
      行程段序号: "number",
      异常日期: "datetime",
      异常来源: "select",
      异常类型: "select",
      处理状态: "select",
      退款处理结果: "select",
    })[name] || "text";
  // 来源表人员字段与目标表的多行文本字段类型不同。
  const detailTypes = (name) =>
    name === "发起人" || name === "同行人" ? "user" : "text";
  // 记录每次补查范围，验证忽略的审批不会读取人员等详情。
  const detailBatches = [];
  // 仅保留字段定义，不输出合成业务内容。
  const approvalSchema = {
    fields: [
      {
        name: "成本中心",
        type: "select",
        multiple: false,
        options: centers.slice(1, 5).map((name) => ({ name })),
      },
      { name: "出差行程", type: "text" },
      { name: "出差事由", type: "text" },
      { name: "申请编号", type: "text" },
      { name: "申请状态", type: "select" },
      { name: "发起人", type: "user" },
      { name: "同行人", type: "user" },
      { name: "关联审批", type: "text" },
    ],
    total: 8,
  };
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
    const tableNames = {
      tblConfig: "差旅计算基础数据",
      tblTask: "差旅计算任务表",
      tblApproval: "阿里商旅-差旅审批",
      tblTravel: "差旅行程明细表",
      tblHotel: "酒店行程明细表",
      tblException: "差旅异常记录表",
      tblCenter: "差旅计算报销人对照表",
    };
    if (!suffix) return success({ id: table, name: tableNames[table] });
    if (suffix.startsWith("/views/"))
      return success({
        id: suffix.slice(7),
        name: table === "tblApproval" ? "阿里商旅-差旅审批" : "表格",
        type: "grid",
      });
    if (suffix === "/fields") return success(approvalSchema);
    if (table === "tblTask" && suffix.endsWith("/records/recTask")) {
      if (method === "PATCH") {
        Object.assign(task, data);
        return success({ record: copy(task) });
      }
      return success({ record: copy(task) });
    }
    if (table === "tblCenter" && suffix.startsWith("/records"))
      return success({
        fields: ["成本中心名称"],
        field_type_list: ["lookup"],
        data: centers.map((name) => [name]),
        record_id_list: centers.map((_, index) => `recC${index}`),
        has_more: false,
        rev: 1,
      });
    if (table === "tblHotel" && suffix === "/records") {
      assert.equal(method, "GET");
      assert.deepEqual(
        JSON.parse(parsed.searchParams.get("filter")).conditions,
        [["计算任务", "intersects", [args.record_id]]],
      );
      // 按实际投影返回本批的有效日期清单。
      const names = parsed.searchParams.getAll("field_id");
      return success({
        fields: names,
        field_type_list: names.map(types),
        data: fixture.hotels.map((row) => names.map((name) => row[name])),
        record_id_list: fixture.hotels.map((_, index) => `recHotel${index}`),
        has_more: false,
        rev: 1,
      });
    }
    if (table === "tblApproval" && suffix.endsWith("/records/batch_get")) {
      // 不允许写入同步表或补查事由、重复读取状态。
      assert.equal(method, "POST");
      assert.deepEqual(
        Array.from(data.select_fields).sort(),
        ["申请编号", "发起人", "同行人", "关联审批"].sort(),
      );
      detailBatches.push(Array.from(data.record_id_list));
      // 详情刻意换列、换行，确保按编号及列名定位。
      const names = ["关联审批", "发起人", "申请编号", "同行人"];
      // 仅对请求的行构造人员对象。
      const selected = approvals
        .filter((row) => data.record_id_list.includes(row.id))
        .reverse();
      // 同名人员可有不同标识，缺失发起人使用空人员数组。
      const rows = selected.map((row) => [
        row.related,
        row.applicant ? [{ name: row.applicant, id: row.personId }] : [],
        row.number,
        row.companions.map((name) => ({ name })),
      ]);
      return success({
        fields: names,
        field_type_list: names.map(detailTypes),
        data: rows,
        record_id_list: selected.map((row) => row.id),
        has_more: false,
        rev: 1,
      });
    }
    if (table === "tblApproval" && suffix.startsWith("/records")) {
      // 刻意调整列序，验证按列名定位事由，且确实在首轮请求了该列。
      const names = ["出差事由", "成本中心", "出差行程", "申请状态"];
      assert.equal(method, "GET");
      assert.equal(parsed.searchParams.get("view_id"), "vewApproval");
      assert.deepEqual(JSON.parse(parsed.searchParams.get("filter")), {
        logic: "or",
        conditions: centers.slice(1, 5).map((name) => ["成本中心", "==", name]),
      });
      assert.deepEqual(
        parsed.searchParams.getAll("field_id").sort(),
        [...names].sort(),
      );
      // 每次按当前样本构造范围页，便于模拟旧审批改为测试事由后的重算。
      const rows = approvals.map((row) => [
        row.reason ?? null,
        [row.center],
        row.itinerary,
        [row.status],
      ]);
      return success({
        fields: names,
        field_type_list: ["text", "select", "text", "select"],
        data: rows,
        record_id_list: approvals.map((row) => row.id),
        has_more: false,
        rev: 1,
      });
    }
    if (
      (table === "tblTravel" || table === "tblException") &&
      suffix.endsWith("/records/batch_create")
    ) {
      const target = table === "tblTravel" ? targets.travel : targets.exception;
      for (const fields of data.create_records || []) {
        target.push({
          ...copy(fields),
          id: `rec${table === "tblTravel" ? "T" : "E"}${target.length + 1}`,
        });
      }
      return success({});
    }
    if (
      (table === "tblTravel" || table === "tblException") &&
      suffix.endsWith("/records/batch_update")
    ) {
      const target = table === "tblTravel" ? targets.travel : targets.exception;
      for (const [id, fields] of Object.entries(data.update_records || {})) {
        const row = target.find((item) => item.id === id);
        if (!row) throw new Error("更新记录不存在");
        assert.ok(
          !("处理状态" in fields) &&
            !("处理结论" in fields) &&
            !("关联差旅行程" in fields),
        );
        Object.assign(row, copy(fields));
      }
      return success({});
    }
    if (
      (table === "tblTravel" || table === "tblException") &&
      suffix.startsWith("/records")
    ) {
      // 目标表预检和回读都必须请求新列，不能只写不验。
      const names = parsed.searchParams.getAll("field_id");
      if (table === "tblTravel")
        assert.deepEqual(
          names.sort(),
          [
            "计算任务",
            "申请编号",
            "原始审批记录 ID",
            "关联审批记录",
            "出差人",
            "成本中心",
            "出发城市",
            "目的城市",
            "同行人",
            "行程段序号",
            "开始时间",
            "结束时间",
          ].sort(),
        );
      else assert.ok(names.includes("异常来源"));
      // 模拟读取本任务的目标行。
      const target = table === "tblTravel" ? targets.travel : targets.exception;
      return success({
        fields: names,
        field_type_list: names.map(types),
        data: target.map((row) => names.map((name) => row[name])),
        record_id_list: target.map((row) => row.id),
        has_more: false,
        rev: 1,
      });
    }
    throw new Error("未模拟的记录接口");
  }
  // 注入依赖，脚本中的 axios.request 只访问内存模拟函数。
  const context = {
    module: {},
    URL,
    URLSearchParams,
    Date: class extends Date {
      static now() {
        return Date.parse("2026-12-23T00:00:00Z");
      }
    },
    setTimeout,
    logger: { info() {}, error() {} },
    require: (name) =>
      name === "axios"
        ? { request }
        : (() => {
            throw new Error(`不允许依赖 ${name}`);
          })(),
  };
  runInNewContext(source, context);
  // 在内存中模拟 02 的真实交接事件，不复用待计算预览身份。
  function enterTravel() {
    Object.assign(task, {
      任务状态: ["计算中"],
      当前执行阶段: ["03 审批处理"],
      当前运行编号: "run-test",
    });
    return { ...args, apply: true, preview_pending: false, run_id: "run-test" };
  }
  return { ...fixture, args, context, detailBatches, enterTravel };
}

// 验证既有单段、多段、跨期、测试过滤和待计算预览约束。
async function verifyBaseline() {
  // 未关联的两段即使同人同主体，也保留原始段号和证据。
  const {
    approvals,
    task,
    targets,
    args,
    context,
    detailBatches,
    enterTravel,
  } = createSimulation();
  // 待计算预览只出计划，不形成任何目标行。
  const result = await context.module.exports(args);
  assert.deepEqual(detailBatches, [["recA1", "recA2", "recA4"]]);
  assert.equal(result.state_written, false);
  assert.deepEqual(targets, { travel: [], exception: [] });
  assert.equal(result.approvals, 3);
  assert.equal(result.intersecting_legs, 4);
  assert.equal(result.full_legs, 4);
  assert.equal(result.approved, 3);
  assert.equal(result.withdrawn, 0);
  assert.equal(result.crossing_legs, 1);
  assert.equal(result.valid_rows, 4);
  assert.equal(result.write_plan.travel.create, 4);
  assert.equal(result.write_plan.travel.update, 0);
  assert.equal(result.write_plan.travel.unchanged, 0);
  assert.equal(result.write_plan.exception.create, 1);
  assert.equal(result.write_plan.exception.update, 0);
  assert.equal(result.write_plan.exception.unchanged, 0);
  await assert.rejects(
    context.module.exports({ ...args, apply: true }),
    /待计算预览不允许写入/,
  );
  // 写入必须使用当前 03 事件。
  const applyArgs = enterTravel();
  // 模拟真正写入后的回读和交接。
  const applied = await context.module.exports(applyArgs);
  assert.equal(applied.mode, "apply");
  assert.equal(applied.state_written, true);
  assert.equal(task.当前执行阶段[0], "04 行程关联");
  assert.equal(targets.travel.length, 4);
  assert.equal(targets.exception.length, 1);
  assert.deepEqual(targets.exception[0].异常类型, ["E05"]);
  assert.deepEqual(targets.exception[0].异常来源, ["差旅审批"]);
  assert.equal(targets.exception[0].来源业务编号, "A-004");
  assert.deepEqual(
    targets.travel.map((row) => row.行程段序号),
    [1, 1, 2, 1],
  );
  for (const row of targets.travel) {
    assert.deepEqual(row.关联审批记录, [{ id: row["原始审批记录 ID"] }]);
    assert.ok(row.开始时间 && row.结束时间 && row.出发城市 && row.目的城市);
  }
  assert.ok(
    targets.travel.every(
      (row) => !row["原始审批记录 ID"].startsWith("recSkip"),
    ),
  );
  // 已落表的审批改为测试事由后，重算必须拦截旧明细，不允许流入 04 或自动删除。
  task.当前执行阶段 = ["03 审批处理"];
  approvals[0].reason = "本次为test";
  await assert.rejects(
    context.module.exports({ ...applyArgs, apply: false }),
    /差旅行程明细表有旧行无法匹配本次来源/,
  );
  assert.equal(targets.travel.length, 4);
  // 未撤回且无日期依据时不能猜测范围，更不能按发起时间兜底。
  approvals[2].status = "已通过";
  await assert.rejects(
    context.module.exports({ ...applyArgs, apply: false }),
    /无法核对核算期/,
  );
}

// 构造原始行程文本，保留半天、时分和秒，不把时间提前转成自然日。
function itinerary(start, end, origin = "西安", destination = "上海") {
  return `开始时间:${start} | 结束时间:${end} | 出发地:${origin} | 目的地:${destination}`;
}

// 验证多级、分支、重叠、相邻和断档，整组换序后应仍然按原业务键回读。
async function verifyGroups() {
  // 所有样本同人同主体，不能据此把没有显式关联的审批一起合并。
  const { approvals, targets, context, detailBatches, enterTravel } =
    createSimulation();
  // 复用一条无同行人的有效样本。
  const base = approvals[0];
  // 补充单先于原单返回；嵌套短程不能缩短长程或制造空档。
  approvals.splice(
    0,
    approvals.length,
    {
      ...base,
      id: "recLast",
      number: "202612110014",
      related: "202612110013",
      companions: ["乙"],
      itinerary: itinerary(
        "2026-12-05 上午",
        "2026-12-06 18:15:09",
        "北京",
        "杭州",
      ),
    },
    {
      ...base,
      id: "recMid",
      number: "[202612110013](https://example.invalid/202612110099)",
      related: "202612110012-XX-项目调研-2026-12-11 09:30:00",
      companions: ["乙", "丙"],
      itinerary: itinerary("2026-12-02 09:30", "2026-12-02 下午"),
    },
    {
      ...base,
      id: "recRoot",
      number:
        "[202612110012](https://example.invalid/approval?other=202612110013)",
      itinerary: [
        itinerary("2026-11-30 上午", "2026-11-30 下午"),
        itinerary("2026-12-01 上午", "2026-12-04 下午", "上海", "北京"),
        itinerary("2026-12-10 08:30", "2026-12-11 下午"),
      ].join(";"),
    },
    {
      ...base,
      id: "recBranch",
      number: "202612110015",
      related: "202612110012",
      itinerary: itinerary(
        "2026-12-12 上午",
        "2026-12-16 下午",
        "上海",
        "西安",
      ),
    },
    {
      ...base,
      id: "recLoose",
      number: "A-001",
      itinerary: itinerary("2026-12-03", "2026-12-04"),
    },
    {
      ...base,
      id: "recGap",
      number: "A-002",
      related: "A-001",
      itinerary: itinerary("2026-12-08", "2026-12-08"),
    },
    {
      ...base,
      id: "recPlain",
      number: "A-003",
      itinerary: itinerary("2026-12-04", "2026-12-05"),
    },
    {
      ...base,
      id: "recOut",
      number: "A-004",
      related: "A-001",
      itinerary: itinerary("2026-11-29", "2026-11-30"),
    },
  );
  // 只有命中范围的审批才允许补查，原单内紧邻的期外段应留在同一区间。
  const result = await context.module.exports(enterTravel());
  assert.deepEqual(detailBatches, [
    [
      "recLast",
      "recMid",
      "recRoot",
      "recBranch",
      "recLoose",
      "recGap",
      "recPlain",
    ],
  ]);
  assert.equal(result.approvals, 7);
  assert.equal(result.full_legs, 9);
  assert.equal(result.intersecting_legs, 8);
  assert.equal(result.valid_rows, 5);
  assert.equal(result.write_plan.travel.create, 5);
  assert.equal(result.write_plan.exception.create, 1);
  // 各审批仅关联一次，行程表只保留本区间边界和来源段序号。
  const first = targets.travel.find(
    (row) => row.申请编号 === "202612110014\n202612110013\n202612110012",
  );
  assert.ok(first);
  assert.equal(first["原始审批记录 ID"], "recLast\nrecMid\nrecRoot");
  assert.deepEqual(first.关联审批记录, [
    { id: "recLast" },
    { id: "recMid" },
    { id: "recRoot" },
  ]);
  assert.equal(first.出发城市, "西安");
  assert.equal(first.目的城市, "杭州");
  assert.equal(first.开始时间, "2026-11-30 上午");
  assert.equal(first.结束时间, "2026-12-06 18:15:09");
  assert.equal(first.同行人, "乙\n丙");
  assert.equal(first.行程段序号, 1);
  // 断开后只记录本区间实际贡献者，不跨越空白日，不多计同行人。
  const second = targets.travel.find(
    (row) => row.申请编号 === "202612110015\n202612110012",
  );
  assert.deepEqual(second.关联审批记录, [
    { id: "recBranch" },
    { id: "recRoot" },
  ]);
  assert.equal(second.开始时间, "2026-12-10 08:30");
  assert.equal(second.结束时间, "2026-12-16 下午");
  assert.equal(second.行程段序号, 1);
  assert.deepEqual(
    targets.travel
      .filter((row) => row.申请编号.startsWith("A-"))
      .map((row) => [row.申请编号, row.关联审批记录.length]),
    [
      ["A-001", 1],
      ["A-002", 1],
      ["A-003", 1],
    ],
  );
  // 合并后的同行异常只引用最终行号，不由 03 回填关联列。
  const issue = targets.exception[0];
  assert.equal(issue.来源业务编号, first.申请编号);
  assert.equal(issue.异常日期, "2026-12-01 00:00");
  assert.deepEqual(issue.异常来源, ["差旅审批"]);
  assert.deepEqual(issue.异常类型, ["E05"]);
  assert.ok(!("关联差旅行程" in issue));
  // 换序重放不生成新行，保留人工处理结果及 04 补充的关联。
  Object.assign(issue, {
    处理状态: ["已处理"],
    处理结论: "已核实",
    关联差旅行程: [{ id: first.id }],
  });
  // 旧编号和旧异常都以 & 拼接，转换时要复用原行，且只补本段对应的审批。
  const previous = copy(first);
  first.申请编号 = first.申请编号.replace(/\n/g, "&");
  first["原始审批记录 ID"] = first["原始审批记录 ID"].replace(/\n/g, "&");
  first.关联审批记录 = null;
  issue.来源业务编号 = first.申请编号;
  const migration = await context.module.exports(enterTravel());
  assert.equal(migration.write_plan.travel.update, 1);
  assert.equal(migration.write_plan.travel.create, 0);
  assert.equal(migration.write_plan.exception.update, 1);
  assert.deepEqual(first, previous);
  assert.equal(issue.来源业务编号, previous.申请编号);
  // 飞书回读可能重排关联并附带展示名称，不应产生多余更新。
  first.关联审批记录.reverse()[0].name = "模拟原单";
  approvals.reverse();
  const replay = await context.module.exports(enterTravel());
  assert.equal(replay.write_plan.travel.unchanged, 5);
  assert.equal(replay.write_plan.exception.unchanged, 1);
  // 模拟旧计算字段需修正，写入时不覆盖人工状态及其他阶段字段。
  first.出发城市 = "旧城市";
  first.关联审批记录.pop();
  issue.异常说明 = "旧提示";
  const updated = await context.module.exports(enterTravel());
  assert.equal(updated.write_plan.travel.update, 1);
  assert.equal(updated.write_plan.exception.update, 1);
  assert.equal(first.出发城市, previous.出发城市);
  assert.deepEqual(first.关联审批记录, previous.关联审批记录);
  assert.deepEqual(issue.处理状态, ["已处理"]);
  assert.deepEqual(issue.关联差旅行程, [{ id: first.id }]);
  assert.equal(issue.处理结论, "已核实");
}

// 同日多段只合并有明确关联的记录，保留真实时段和来源段序号。
async function verifySameDay() {
  // 同一天内上午、下午与精确钟点混用；关联字段尾部为紧凑时间戳。
  const { approvals, targets, context, enterTravel } = createSimulation();
  // 同一发起人在同一天的独立申请不属于该关联组。
  const base = approvals[0];
  // 两个补充单引用同一原单，行程时间顺序与编号顺序不同。
  approvals.splice(
    0,
    approvals.length,
    {
      ...base,
      id: "recMorning",
      number: "202612110001",
      itinerary: itinerary("2026-12-11 上午", "2026-12-11 11:30"),
    },
    {
      ...base,
      id: "recEvening",
      number: "202612110002",
      related: "202612110001-XX-调研-20261211153000",
      itinerary: itinerary(
        "2026-12-11 13:00",
        "2026-12-11 下午",
        "上海",
        "西安",
      ),
    },
    {
      ...base,
      id: "recNoon",
      number: "202612110003",
      related: "202612110001",
      itinerary: itinerary("2026-12-11 10:30", "2026-12-11 14:00"),
    },
    {
      ...base,
      id: "recStandalone",
      number: "Plain",
      itinerary: [
        itinerary("2026-12-11 上午", "2026-12-11 下午"),
        itinerary("2026-12-12 上午", "2026-12-12 下午"),
      ].join(";"),
    },
  );
  await context.module.exports(enterTravel());
  assert.equal(targets.exception.length, 0);
  assert.equal(targets.travel.length, 3);
  // 同层按编号倒序，出发和结束城市跟随实际时段而非编号顺序。
  const merged = targets.travel.find((row) => row.关联审批记录.length > 1);
  assert.equal(merged.申请编号, "202612110003\n202612110002\n202612110001");
  assert.equal(merged.开始时间, "2026-12-11 上午");
  assert.equal(merged.结束时间, "2026-12-11 下午");
  assert.equal(merged.目的城市, "西安");
  assert.deepEqual(
    merged.关联审批记录.map((part) => part.id),
    ["recNoon", "recEvening", "recMorning"],
  );
  assert.deepEqual(
    targets.travel
      .filter((row) => row.关联审批记录.length === 1)
      .map((row) => row.行程段序号),
    [1, 2],
  );
}

// 缺原单、重复编号、跨人跨主体和环路只阻断有问题的审批及下游，不影响有效原单。
async function verifyInvalidApprovals() {
  // 以相同日期构造多类异常，验证来源编号不能串单。
  const {
    approvals,
    centers,
    task,
    targets,
    context,
    detailBatches,
    enterTravel,
  } = createSimulation();
  // 合成编号及人员 ID 均不代表真实业务数据。
  const base = { ...approvals[0], personId: "mockPerson" };
  // 数组每项依次给出编号、关联编号、预期说明和专用覆盖字段。
  const invalid = [
    ["Missing", "Never", /找不到关联原单/],
    ["WithdrawnChild", "Withdrawn", /找不到关联原单/],
    ["TestChild", "Test", /找不到关联原单/],
    ["OutsideChild", "Outside", /找不到关联原单/],
    ["BadParent", "", /未确认通过/, { status: "审批中" }],
    ["BadChild", "BadParent", /关联原单无效/],
    ["OtherCenter", "Good", /跨成本中心/, { center: centers[2] }],
    ["OtherPerson", "Good", /跨人员/, { applicant: "丙" }],
    ["SameName", "Good", /跨人员/, { personId: "anotherPerson" }],
    ["Self", "Self", /自关联/],
    ["CycleChild", "Cycle1", /环路/],
    ["Cycle1", "Cycle2", /环路/],
    ["Cycle2", "Cycle1", /环路/],
    ["Broken", "Good&Other", /无法唯一解析/],
    [
      "Multiple",
      "202612110001-XX-调研-时间；202612110002-XX-调研-时间",
      /无法唯一解析/,
    ],
    ["NoPerson", "", /发起人缺失/, { applicant: null }],
    [
      "NoCity",
      "",
      /目的地/,
      { itinerary: itinerary("2026-12-02", "2026-12-03", "西安", "") },
    ],
    ["Duplicate", "", /申请编号重复/],
    ["Ambiguous", "Duplicate", /关联原单申请编号重复/],
  ];
  approvals.splice(
    0,
    approvals.length,
    ...invalid.map(([number, related, , fields]) => ({
      ...base,
      id: `rec${number}`,
      number,
      related,
      ...fields,
    })),
    { ...base, id: "recGood", number: "Good" },
    { ...base, id: "recDup", number: "[Duplicate](https://example.invalid/)" },
    {
      ...base,
      id: "recWithdrawn",
      number: "Withdrawn",
      status: "已撤回",
      itinerary: "无法解析",
    },
    {
      ...base,
      id: "recTest",
      number: "Test",
      reason: "项目ＴｅＳＴ",
      itinerary: null,
    },
    {
      ...base,
      id: "recOutside",
      number: "Outside",
      itinerary: itinerary("2026-11-29", "2026-11-30"),
    },
  );
  // 缺失的原单不得触发越界查询。
  const result = await context.module.exports(enterTravel());
  assert.deepEqual(detailBatches, [
    [...invalid.map(([number]) => `rec${number}`), "recGood", "recDup"],
  ]);
  assert.equal(result.valid_rows, 1);
  assert.equal(targets.travel[0].申请编号, "Good");
  assert.deepEqual(targets.travel[0].关联审批记录, [{ id: "recGood" }]);
  assert.equal(targets.exception.length, invalid.length);
  for (const [number, , reason] of invalid) {
    // 同号异常必须明确说明问题，且新建状态为待处理。
    const issue = targets.exception.find((row) => row.来源业务编号 === number);
    assert.ok(issue);
    assert.deepEqual(issue.异常来源, ["差旅审批"]);
    assert.deepEqual(issue.异常类型, ["E04"]);
    assert.deepEqual(issue.处理状态, ["待处理"]);
    assert.match(issue.异常说明, reason);
    assert.match(issue.异常说明, /不计入行程/);
  }
  // 04 与 03 同编号、同日、同说明时也按来源隔离，不能依赖文案。
  const approvalIssue = targets.exception[0];
  // 04 写入的来源为行程关联，已有人工状态不能被 03 重置。
  const hotelIssue = {
    ...copy(approvalIssue),
    id: "recHotelIssue",
    异常来源: ["行程关联"],
    处理状态: ["已处理"],
  };
  targets.exception.push(copy(hotelIssue));
  approvalIssue.异常说明 = "酒店没有可匹配的有效审批，请核对审批同步范围。";
  approvalIssue.处理状态 = ["已处理"];
  // 重算只更新审批异常，保留酒店同号行及双方人工状态。
  const replay = await context.module.exports(enterTravel());
  assert.equal(replay.write_plan.exception.update, 1);
  assert.equal(replay.write_plan.exception.unchanged, invalid.length - 1);
  assert.deepEqual(approvalIssue.处理状态, ["已处理"]);
  assert.match(approvalIssue.异常说明, /找不到关联原单/);
  assert.deepEqual(targets.exception[invalid.length], hotelIssue);
  // 遗留空来源和审批旧行失配均应在写入前停止，禁止删除、覆盖或推进。
  const args = enterTravel();
  targets.exception[invalid.length].异常来源 = null;
  await assert.rejects(
    context.module.exports({ ...args, apply: false }),
    /请核实异常来源/,
  );
  targets.exception[invalid.length] = copy(hotelIssue);
  approvalIssue.来源业务编号 = "Old";
  targets.travel[0].目的城市 = "待核对";
  const before = copy(targets);
  await assert.rejects(context.module.exports(args), /有旧行无法匹配本次来源/);
  assert.deepEqual(targets, before);
  assert.equal(task.当前执行阶段[0], "03 审批处理");
  assert.equal(task.任务状态[0], "计算失败");
}

// 补查只允许命中已核实的同人、同主体住宿夜，不延长整个核算期。
async function verifyLateStays() {
  // 同期有其他员工、其他主体、仅返程日相交、待核实和未来住宿。
  const {
    approvals,
    hotels,
    targets,
    context,
    detailBatches,
    enterTravel,
    centers,
  } = createSimulation();
  // 仅第一笔属于当前住宿人的有效期外依据。
  const original = {
    ...approvals[0],
    itinerary: itinerary("2026-11-28", "2026-11-30"),
  };
  approvals.splice(
    0,
    approvals.length,
    original,
    { ...original, id: "recOther", number: "Other", applicant: "乙" },
    { ...original, id: "recAnother", number: "Another", center: centers[2] },
    {
      ...original,
      id: "recEnd",
      number: "End",
      itinerary: itinerary("2026-11-27", "2026-11-29"),
    },
    {
      ...original,
      id: "recFuture",
      number: "Future",
      itinerary: itinerary("2026-12-16", "2026-12-19"),
    },
  );
  // 只认清单，不根据早到、晚退或待核实日期推断其他住宿夜。
  const hotel = {
    计算任务: [{ id: "recTask" }],
    入住人: "甲",
    成本中心: centers[1],
    退款处理结果: ["无退款"],
    有效住宿日期明细: "2026-11-29\n2026-12-16",
  };
  hotels.push(hotel, {
    ...hotel,
    退款处理结果: ["待核实"],
    有效住宿日期明细: "2026-11-27",
  });
  // 期外同主体的其他人员只做详情核对，不能写入任何行程或异常。
  const result = await context.module.exports(enterTravel());
  assert.deepEqual(detailBatches, [["recA1", "recOther"]]);
  assert.equal(result.late_legs, 1);
  assert.equal(result.intersecting_legs, 0);
  assert.deepEqual(
    targets.travel.map((row) => row.申请编号),
    [original.number],
  );
  assert.equal(targets.exception.length, 0);
}

// 逐组运行，任一断言失败都使本地命令返回非零退出码。
async function verify() {
  await verifyLateStays();
  await verifyBaseline();
  await verifyGroups();
  await verifySameDay();
  await verifyInvalidApprovals();
  console.log(
    "03 模拟通过：测试和撤回过滤、限定取数、关联链与日期合并、原始证据、E04/E05 来源隔离、旧行拦截、人工状态保留、换序防重、回读和交接",
  );
}

// 默认执行本地合成验证，不连接飞书，不写入工作区业务数据。
if (require.main === module)
  verify().catch((error) => {
    console.error(`03 合成验证失败：${error.message}`);
    process.exitCode = 1;
  });
