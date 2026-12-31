// 仅本地执行：所有请求均由内存模拟器处理，不加载真实 Axios，不使用飞书凭据。
const assert = require("assert").strict;
// 从工作区读取部署稿，模拟写入只改内存副本。
const { readFileSync } = require("fs");
// 以当前脚本所在目录定位部署稿。
const { join } = require("path");
// 使用独立上下文注入模拟的依赖和日志。
const { runInNewContext } = require("vm");
// 合成账单与实际入口使用同一个解析库。
const ExcelJS = require("exceljs");

/** 生成脱敏样例，区分入账范围、原始住宿区间和退款后的有效夜。 */
async function sample() {
  // 模拟从指定视图收到的完整名称。
  const centers = Array.from({ length: 6 }, (_, index) => `模拟主体${index}`);
  // 构造仅在内存存在的账单。
  const workbook = new ExcelJS.Workbook();
  // 与实际账单相同的表头位置。
  const sheet = workbook.addWorksheet("国内酒店记账数据");
  sheet.getRow(3).values = [
    "成本中心",
    "入账时间",
    "账单ID",
    "订单号",
    "费用类型",
    "入住人名称",
    "房间序号",
    "酒店名称",
    "入住城市",
    "入住日期",
    "离店日期",
    "间夜",
    "是否提前离店",
    "结算金额",
    "审批单号",
    "预订日期",
  ];
  // 允许使用 0 和负数表示 12 月 1 日前的自然日。
  const day = (date) =>
    new Date(Date.UTC(2026, 11, date)).toISOString().slice(0, 10);
  /** 复用同一入住人和房间，订单号始终以带前导零的长文本保存。 */
  function add(
    bill,
    order,
    start,
    end,
    nights,
    { early = false, posted = 12, center = centers[0] } = {},
  ) {
    sheet.addRow([
      center,
      day(posted),
      bill,
      `0000123456789012345${order}`,
      nights > 0 ? "酒店预订" : "酒店退款",
      "模拟住客",
      1,
      "模拟酒店",
      "模拟城市",
      day(start),
      day(end),
      nights,
      early ? "是" : "否",
      nights * 100,
      bill === 1 ? "00012345678901234567" : null,
      bill === 1
        ? "2026-12-02 12:59:59"
        : bill === 7
          ? new Date("2026-12-02T13:00:01Z")
          : null,
    ]);
  }
  // 普通退夜剔除中间一天；完全相同的重复账单只保留一次。
  add(1, 1, 7, 11, 4);
  add(1, 1, 7, 11, 4);
  add(2, 1, 8, 9, -1);
  // 提前离店剩余三晚，但入住日不符；两笔无原单退款分别生成 E10。
  add(3, 2, 7, 11, 4);
  add(4, 2, 8, 11, -1, { early: true });
  add(5, 3, 8, 9, -1);
  add(6, 3, 8, 9, -1);
  // 退款在前，原订四晚退三晚，退款区间为剩余一晚。
  add(8, 4, 7, 8, -3, { early: true });
  add(7, 4, 7, 11, 4);
  // 同组的跨期和未来预订，仅第一笔完整覆盖退夜；两端入账日均有效。
  add(9, 5, 14, 17, 3, { posted: 1 });
  add(10, 5, 16, 18, 2, { posted: 15 });
  add(11, 5, 15, 16, -1);
  // 离店日恰为期初，仍全量保留此前的两晚。
  add(12, 6, -1, 1, 2, { center: centers[5] });
  // 除账单 ID 外完全相同的两笔预订必须各自入表。
  add(13, 7, 2, 4, 2);
  add(14, 7, 2, 4, 2);
  // 同组两笔均能覆盖退款，不能猜测原单或重复抵扣。
  add(15, 8, 7, 11, 4);
  add(16, 8, 7, 11, 4);
  add(17, 8, 8, 9, -1);
  // 入住日相同但跨度等于退夜而非剩余夜，不能作为有效提前离店。
  add(18, 9, 7, 11, 4);
  add(19, 9, 7, 10, -3, { early: true });
  // 服务费无住宿字段；范围外同 ID 冲突应在去重之前排除。
  sheet.addRow([
    centers[0],
    day(12),
    20,
    "00001234567890123451",
    "酒店预订服务费",
  ]);
  add(1, 1, 1, 2, 1, { posted: 0 });
  add(1, 1, 1, 2, 1, { posted: 16 });
  add(1, 1, 1, 2, 1, { center: `${centers[0]}分部` });
  return { centers, buffer: await workbook.xlsx.writeBuffer() };
}

/** 只对合成账单逐项核对；真实样本不在断言或日志中展开原始记录。 */
function verifySample(tables) {
  // 通过原预订 ID 独立定位，不依赖输出顺序或候选三元组。
  const hotels = new Map(
    tables.Hotel.map((row) => [row["来源账单 ID"].split("\n")[0], row]),
  );
  // 异常与酒店的关联由 04 回填，02 仅提供可追溯的业务编号。
  const issues = new Map(tables.Issue.map((row) => [row.来源业务编号, row]));
  assert.equal(hotels.size, 11);
  assert.equal(
    hotels.get("1").有效住宿日期明细,
    "2026-12-07\n2026-12-09\n2026-12-10",
  );
  assert.equal(hotels.get("1").实际住宿金额, 300);
  assert.equal(hotels.get("1").预订日期, "2026-12-02 12:59:59");
  assert.equal(hotels.get("1").审批单号, "00012345678901234567");
  assert.equal(hotels.get("3").预订日期, null);
  assert.equal(hotels.get("7").预订日期, "2026-12-02 13:00:01");
  // 提前离店保留首夜，实际离店日取退款行离店日。
  const early = hotels.get("7");
  assert.equal(early["来源账单 ID"], "7\n8");
  assert.equal(early.有效入住日期, "2026-12-07 00:00");
  assert.equal(early.有效离店日期, "2026-12-08 00:00");
  assert.equal(early.有效住宿日期明细, "2026-12-07");
  assert.equal(early.实际住宿金额, 100);
  assert.equal(early.退款处理结果[0], "部分退款");
  // 同组三元组仅匹配唯一覆盖退款的原预订，期外夜晚不被裁剪。
  assert.equal(hotels.get("9")["来源账单 ID"], "9\n11");
  assert.equal(hotels.get("9").有效住宿日期明细, "2026-12-14\n2026-12-16");
  assert.equal(hotels.get("10")["来源账单 ID"], "10");
  assert.equal(hotels.get("10").有效住宿日期明细, "2026-12-16\n2026-12-17");
  assert.equal(hotels.get("12").有效住宿日期明细, "2026-11-29\n2026-11-30");
  assert.notEqual(hotels.get("13").id, hotels.get("14").id);
  // 无原单、提前离店日期冲突和多候选各有具体说明。
  for (const id of ["5", "6"]) {
    assert.equal(issues.get(id).异常类型[0], "E10");
    assert.match(issues.get(id).异常说明, /未找到.*订单号.*入住人.*房间序号/);
  }
  assert.match(issues.get("3").异常说明, /提前离店.*入住日/);
  assert.match(issues.get("18").异常说明, /提前离店.*跨度.*剩余间夜/);
  for (const id of ["15", "16"]) {
    assert.match(issues.get(id).异常说明, /多笔原预订.*无法唯一/);
    assert.equal(hotels.get(id)["来源账单 ID"], `${id}\n17`);
  }
  for (const id of ["3", "15", "16", "18"]) {
    assert.equal(issues.get(id).异常类型[0], "E11");
    assert.equal(hotels.get(id).退款处理结果[0], "待核实");
    assert.equal(hotels.get(id).实际住宿金额, null);
    assert.equal(hotels.get(id).有效住宿日期明细, null);
  }
}

/** 历史仅用合成文件；验证非顺序列、退款先于原单、离店边界及范围外记录隔离。 */
async function historyFile(centers) {
  // 样本专用工作簿，绝不读取本机真实历史附件。
  const workbook = new ExcelJS.Workbook();
  // 模拟不同表头顺序，原单跨期、退款自身在期前。
  const sheet = workbook.addWorksheet("国内酒店记账数据");
  sheet.getRow(3).values = [
    "预订日期",
    "审批单号",
    "成本中心",
    "入账时间",
    "账单ID",
    "订单号",
    "费用类型",
    "入住人名称",
    "房间序号",
    "酒店名称",
    "入住城市",
    "入住日期",
    "离店日期",
    "间夜",
    "是否提前离店",
    "结算金额",
  ];
  /** 仅为测试构造相互关联的历史订单和退款。 */
  function add(
    bill,
    start,
    end,
    nights,
    order = "000099",
    center = centers[0],
  ) {
    sheet.addRow([
      "2026-11-21 09:08:07",
      "00021",
      center,
      "2026-11-28",
      bill,
      order,
      nights > 0 ? "酒店预订" : "酒店退款",
      "模拟住客",
      1,
      "模拟酒店",
      "模拟城市",
      start,
      end,
      nights,
      "否",
      nights * 100,
    ]);
  }
  add("r-old", "2026-11-30", "2026-12-01", -1);
  add("b-old", "2026-11-30", "2026-12-04", 4);
  add("b-old", "2026-11-30", "2026-12-04", 4);
  add("b-out", "2026-11-29", "2026-12-01", 2, "000098");
  add("r-out", "2026-11-29", "2026-11-30", -1, "000098");
  add("b-next", "2026-12-16", "2026-12-18", 2, "000097");
  add("b-other", "2026-11-30", "2026-12-04", 4, "000099", `${centers[0]}分部`);
  return workbook.xlsx.writeBuffer();
}

/** 验证完整入口。传入本地样本时，仅传入已获准的范围和工作簿缓冲区。 */
async function verify({ centers, buffer, baseline = false }) {
  // 资源名及虚拟标识用于检验按键解析，无线上资源标识。
  const resources = {
    Config: "差旅计算基础数据",
    Task: "差旅计算任务表",
    Center: "差旅计算报销人对照表",
    Hotel: "酒店行程明细表",
    Issue: "差旅异常记录表",
    Travel: "差旅行程明细表",
    Daily: "差旅日明细表",
  };
  // 模拟同一查找的两列，七项和十一项都需通过。
  const pairs = [
    ["多维表格 base_token", "mockBaseOnly"],
    ...Object.entries(resources).flatMap(([id, name]) => [
      [`${name} table_id`, `tbl${id}`],
      [`${name} view_id`, `vew${id}`],
    ]),
  ];
  // 不重排或分别过滤配置两列。
  const config = (count) => ({
    config_keys: pairs
      .slice(0, count)
      .map(([key]) => key)
      .join(","),
    config_values: pairs
      .slice(0, count)
      .map(([, value]) => value)
      .join(","),
  });
  // 模拟待计算测试任务，文件名不含日期。
  const task = {
    任务类型: ["测试"],
    核算开始日期: "2026-12-01",
    核算结束日期: "2026-12-15",
    核算年份: 2026,
    核算月份: 12,
    任务状态: ["待计算"],
    酒店账单: [
      { name: "模拟.xlsx", size: buffer.length, file_token: "mockFile" },
    ],
  };
  // 模拟阶段事件不复用待计算预览编号。
  const args = {
    ...config(11),
    access_token: "mockAccess",
    record_id: "recMock",
    expected_task_type: "测试",
    expected_centers: centers.join(","),
    period_from: task.核算开始日期,
    period_through: task.核算结束日期,
    preview_pending: true,
    apply: false,
  };
  // 只存储本次内存调用中的行，异常与正常输出均不包含明细。
  const tables = { Hotel: [], Issue: [], History: [] };
  // 独立补录表单，与普通任务隔离。
  const archiveBuffer = await historyFile(centers);
  const archive = {
    任务类型: ["测试补录"],
    核算开始日期: "2026-11-01",
    核算结束日期: "2026-11-30",
    任务状态: ["待计算"],
    核算年份: 2026,
    核算月份: 11,
    酒店账单: [
      {
        name: "历史.xlsx",
        size: archiveBuffer.length,
        file_token: "mockArchive",
      },
    ],
  };
  // 在不同测试间切换模拟本期附件，历史文件及其明细只读。
  let currentBuffer = buffer;
  // 只跟踪请求方法和操作，不记录请求体。
  const writes = [];
  // 注入部分写入、超时和任务归属变化。
  let fault = "";
  // 模拟飞书成功信封。
  const ok = (data) => ({ status: 200, data: { code: 0, data } });
  // 按真实字段类型模拟 v3 投影结果，并颠倒列序。
  const type = (name) =>
    name === "计算任务"
      ? "link"
      : name.endsWith("日期")
        ? "datetime"
        : ["退款处理结果", "异常类型", "异常来源", "处理状态"].includes(name)
          ? "select"
          : name === "实际住宿金额"
            ? "number"
            : "text";
  /** 模拟所有接口，不支持的路径直接报错，禁止回退到真实请求。 */
  async function request({ method, url, data }) {
    // 用路径和参数路由至内存中的表。
    const { pathname, searchParams, hostname } = new URL(url);
    if (hostname === "mock.feishu.cn")
      return {
        status: 200,
        data: pathname === "/mockArchive" ? archiveBuffer : currentBuffer,
      };
    if (pathname.includes("batch_get_tmp_download_url")) {
      // 仅使用受控的模拟附件标识。
      const token = searchParams.get("file_tokens");
      return ok({
        tmp_download_urls: [
          {
            file_token: token,
            tmp_download_url: `https://mock.feishu.cn/${token}`,
          },
        ],
      });
    }
    // 表标识均由 mock 配置构造。
    const [, id, route] = pathname.match(/\/tables\/tbl(\w+)(.*)$/);
    if (method !== "GET") writes.push(`${method}:${id}${route}`);
    if (!route) return ok({ id: `tbl${id}`, name: resources[id] });
    if (route.startsWith("/views/"))
      return ok({ id: `vew${id}`, type: "grid", name: "表格" });
    if (id === "Task") {
      if (route === "/records/recHistory") {
        if (method === "PATCH") {
          assert.deepEqual(
            Object.keys(data).sort(),
            ["任务状态", "当前运行编号", "错误信息"].sort(),
          );
          Object.assign(archive, JSON.parse(JSON.stringify(data)));
        }
        return ok({ record: JSON.parse(JSON.stringify(archive)) });
      }
      if (route === "/records") {
        assert.equal(method, "GET");
        // 严格按环境、完整账单月及占用状态筛选。
        const conditions = JSON.parse(searchParams.get("filter")).conditions;
        assert.deepEqual(conditions, [
          ["任务类型", "intersects", ["测试补录"]],
          ["核算年份", "==", "2026"],
          ["核算月份", "==", "11"],
          ["任务状态", "intersects", ["补录中", "补录完成", "补录失败"]],
        ]);
        // 表单未被认领时不占用，正式补录绝不出现在测试查询中。
        const visible =
          archive.任务类型[0] === "测试补录" &&
          conditions[3][2].includes(archive.任务状态?.[0]);
        const ids =
          fault === "重复资料"
            ? ["recHistory", "recDuplicate"]
            : visible
              ? ["recHistory"]
              : [];
        return ok({
          fields: ["当前运行编号", "任务状态", "任务类型"],
          field_type_list: ["text", "select", "select"],
          rev: 1,
          has_more: false,
          data: ids.map(() => [
            archive.当前运行编号,
            archive.任务状态,
            archive.任务类型,
          ]),
          record_id_list: ids,
        });
      }
      if (method === "PATCH") Object.assign(task, data);
      if (fault === "交接响应丢失" && data?.当前执行阶段)
        throw new Error("模拟超时");
      // 任务只有接口可传输的 JSON 值，兼容 Node 14 且不共享可变引用。
      return ok({ record: JSON.parse(JSON.stringify(task)) });
    }
    if (id === "Center" && fault === "补录中断")
      throw new Error("模拟读取中断");
    if (id === "Center")
      return ok({
        fields: ["成本中心名称"],
        field_type_list: ["lookup"],
        rev: 1,
        has_more: false,
        data: centers.map((name) => [name]),
        record_id_list: centers.map((_, index) => `recC${index}`),
      });
    // 不允许调用模拟两表以外的记录写入。
    const historical =
      id === "Hotel" &&
      (method === "GET"
        ? JSON.parse(searchParams.get("filter")).conditions[0][2][0] ===
          "recHistory"
        : data.create_records?.[0]?.计算任务[0].id === "recHistory");
    const rows = historical ? tables.History : tables[id];
    if (method === "GET") {
      // 强制分两行一页，以覆盖多页及翻页时记录标识映射。
      const offset = Number(searchParams.get("offset"));
      // 行序、列序不作为定位依据。
      const fields = searchParams.getAll("field_id").reverse();
      // 旧 E10/E11 可能没有异常来源，不能通过来源筛选遗漏旧行。
      const conditions = JSON.parse(searchParams.get("filter")).conditions;
      assert.deepEqual(conditions[0], [
        "计算任务",
        "intersects",
        [historical ? "recHistory" : "recMock"],
      ]);
      if (id === "Issue") {
        assert.deepEqual(conditions.slice(1), [
          ["异常类型", "intersects", ["E10", "E11"]],
        ]);
        assert.ok(fields.includes("异常来源"));
        assert.ok(!fields.includes("关联酒店行程"));
      }
      // 模拟一页响应。
      const page = rows.slice(offset, offset + 2);
      return ok({
        fields,
        field_type_list: fields.map(type),
        rev: 1,
        has_more: offset + page.length < rows.length,
        record_id_list: page.map((row) => row.id),
        data: page.map((row) => fields.map((field) => row[field])),
      });
    }
    if (route === "/records/batch_create") {
      for (const fields of data.create_records)
        rows.push({
          id: `rec${historical ? "History" : id}${rows.length}`,
          ...fields,
        });
    } else if (route === "/records/batch_update") {
      for (const [recordId, patch] of Object.entries(data.update_records)) {
        if (fault !== "丢失更新")
          Object.assign(
            rows.find((row) => row.id === recordId),
            patch,
          );
      }
    } else throw new Error("未模拟的请求");
    if (fault === "换号") task.当前运行编号 = "another";
    if (fault === "超时")
      throw Object.assign(new Error("模拟超时"), { code: "ETIMEDOUT" });
    return ok({});
  }
  // 通过内存模拟器验证预检和 apply=true 两条入口，磁盘上的脚本不做替换。
  const source = readFileSync(join(__dirname, "02-process-hotel.js"), "utf8");
  /** 显式限定可加载的依赖，任何外部 HTTP 请求都只会交给上述内存模拟器。 */
  function load(script = source) {
    // 每个版本使用单独的模块实例。
    const context = {
      module: {},
      URL,
      URLSearchParams,
      Buffer,
      Date,
      setTimeout,
      logger: { info() {}, error() {} },
      require: (name) => (name === "exceljs" ? ExcelJS : { request }),
    };
    runInNewContext(script, context);
    return context.module.exports;
  }
  // 预检和写入均使用同一份部署稿；是否写入只由 args.apply 决定。
  const preview = load();
  // 真实运行标识只能由模拟阶段事件注入。
  const apply = load();
  await assert.rejects(
    preview({ ...args, apply: true }),
    /待计算预览不允许写入/,
  );
  await assert.rejects(preview({ ...args, ...config(10) }), /基础配置缺少/);
  assert.equal(
    (await preview({ ...args, ...config(7) })).write_plan,
    undefined,
  );
  // 验证新增、总金额、候选间夜和异常计数，不输出明细。
  const result = await preview(args);
  assert.equal(result.state_written, false);
  assert.equal(result.cost_center_count, 6);
  assert.equal(result.bills, baseline ? 53 : 20);
  assert.equal(result.duplicates, baseline ? 0 : 1);
  assert.equal(result.bookings, baseline ? 25 : 11);
  assert.equal(result.fees, baseline ? 25 : 1);
  assert.equal(result.refunds, baseline ? 3 : 8);
  assert.equal(result.intersecting_bookings, baseline ? 19 : 9);
  assert.equal(result.outside_bookings, baseline ? 6 : 2);
  assert.equal(result.ready_bookings, baseline ? 25 : 7);
  assert.equal(result.pending_bookings, baseline ? 0 : 4);
  assert.equal(result.write_plan.hotel.create, result.bookings);
  assert.equal(result.write_plan.exception.create, baseline ? 2 : 6);
  assert.equal(result.ready_settlement_amount, baseline ? 17037.93 : 1400);
  assert.equal(result.full_ready_nights, baseline ? 38 : 14);
  assert.equal(result.ready_nights, baseline ? 26 : 9);
  assert.equal(result.matched_refunds, baseline ? 1 : 5);
  assert.equal(result.unmatched_refunds, 2);
  assert.equal(result.ambiguous_refunds, baseline ? 0 : 1);
  assert.equal(result.e10_count, 2);
  assert.equal(result.e11_count, baseline ? 0 : 4);
  assert.equal(writes.length, 0);
  // 00 在独立模块运行，仅使用补录表单事件标识与受控整月参数。
  const importHistory = load(
    readFileSync(join(__dirname, "00-import-historical-hotel.js"), "utf8"),
  );
  const { record_id, preview_pending, ...common } = args;
  const historyArgs = {
    ...common,
    record_id: "recHistory",
    expected_task_type: "测试补录",
    period_from: archive.核算开始日期,
    period_through: archive.核算结束日期,
  };
  // 即使 01 收到补录表单的首算或覆盖事件，也必须在任何写入前中止。
  const initialize = load(
    readFileSync(join(__dirname, "01-initialize.js"), "utf8"),
  );
  const misrouted = {
    ...historyArgs,
    ...config(15),
    expected_task_type: "测试",
    apply: true,
  };
  await assert.rejects(
    initialize({ ...misrouted, action: "create" }),
    /补录请使用 00/,
  );
  await assert.rejects(
    initialize({ ...misrouted, action: "recalculate", run_id: "import-old" }),
    /补录请使用 00/,
  );
  assert.equal(writes.length, 0);
  await assert.rejects(
    importHistory({ ...historyArgs, record_id }),
    /任务类型/,
  );
  await assert.rejects(
    importHistory({ ...historyArgs, run_id: "old" }),
    /不接收/,
  );
  await assert.rejects(
    importHistory({ ...historyArgs, expected_task_type: "测试" }),
    /任务类型/,
  );
  await assert.rejects(
    importHistory({ ...historyArgs, expected_task_type: "正式补录" }),
    /运行环境/,
  );
  await assert.rejects(
    importHistory({ ...historyArgs, period_through: "2026-11-29" }),
    /完整自然月/,
  );
  await assert.rejects(
    importHistory({ ...historyArgs, apply: "true" }),
    /布尔/,
  );
  archive.当前执行阶段 = ["01 初始化"];
  await assert.rejects(importHistory(historyArgs), /禁止接管/);
  delete archive.当前执行阶段;
  delete archive.任务状态;
  fault = "重复资料";
  await assert.rejects(importHistory(historyArgs), /重复/);
  fault = "";
  const before = await importHistory(historyArgs);
  assert.equal(before.bookings, 3);
  assert.equal(before.refunds, 2);
  assert.equal(before.duplicates, 1);
  assert.equal(before.ready_nights, 1);
  assert.equal(before.write_plan.hotel.create, 3);
  assert.equal(before.run_id, null);
  assert.equal(writes.length, 0);
  // 模拟认领后中断，只登记本轮补录失败，不能污染日常状态或重投。
  fault = "补录中断";
  await assert.rejects(importHistory({ ...historyArgs, apply: true }));
  assert.equal(archive.任务状态[0], "补录失败");
  assert.ok(archive.错误信息);
  assert.equal(task.任务状态[0], "待计算");
  fault = "";
  await assert.rejects(
    importHistory({ ...historyArgs, apply: true }),
    /已占用/,
  );
  assert.equal(writes.length, 2);
  // 测试夹具复位，模拟另一次无故障表单录入，不是线上重置流程。
  Object.assign(archive, {
    任务状态: ["待计算"],
    当前运行编号: null,
    错误信息: null,
  });
  writes.length = 0;
  const imported = await importHistory({ ...historyArgs, apply: true });
  assert.equal(imported.created, 3);
  assert.match(imported.run_id, /^import-/);
  assert.equal(archive.任务状态[0], "补录完成");
  assert.equal(archive.当前执行阶段, undefined);
  assert.equal(
    (await importHistory({ ...historyArgs, apply: true })).state_written,
    false,
  );
  // 已完成的导入一旦缺行，须阻断重放，不能无声地补写或再次发号。
  const missing = tables.History.pop();
  await assert.rejects(
    importHistory({ ...historyArgs, apply: true }),
    /尚未完整导入/,
  );
  tables.History.push(missing);
  assert.deepEqual(writes, [
    "PATCH:Task/records/recHistory",
    "POST:Hotel/records/batch_create",
    "PATCH:Task/records/recHistory",
  ]);
  assert.deepEqual(
    tables.History.map((row) => row["来源账单 ID"]),
    ["b-old\nr-old", "b-out\nr-out", "b-next"],
  );
  writes.length = 0;
  assert.equal(tables.History[0]["来源账单 ID"], "b-old\nr-old");
  assert.equal(tables.History[0].预订日期, "2026-11-21 09:08:07");
  assert.equal(tables.History[0].实际住宿金额, 300);
  // 秒值变更或精度丢失不能通过当日相等检查。
  tables.History[0].预订日期 = "2026-11-21 09:08";
  await assert.rejects(preview(args), /与原始附件不一致/);
  tables.History[0].预订日期 = "2026-11-21 09:08:07";
  const historicalPreview = await preview(args);
  assert.equal(historicalPreview.history_checked, true);
  assert.equal(historicalPreview.historical_ready_nights, 3);
  assert.equal(historicalPreview.bookings, result.bookings);
  assert.equal(JSON.stringify(historicalPreview).includes("b-old"), false);
  assert.equal(historicalPreview.historical_bookings, 3);
  assert.equal(historicalPreview.historical_referenced_bookings, 1);
  assert.equal(writes.length, 0);
  console.log(
    "00 合成验证通过：独立认领、整月预订及退款、失败保护、完成回读及幂等重放",
  );
  // 构造另一份当期账单，验证当前无原单时回查历史、跨文件退款防重及累计判定。
  if (!baseline) {
    // 与原附件隔离，确保切换账单不会改变后面的重放基线。
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    // 本期没有历史原预订，只包含新退款和上月已入账的退款副本。
    const sheet = workbook.getWorksheet("国内酒店记账数据");
    const refund = sheet.addRow([
      centers[0],
      "2026-12-05",
      "r-new",
      "000099",
      "酒店退款",
      "模拟住客",
      1,
      "模拟酒店",
      "模拟城市",
      "2026-12-02",
      "2026-12-03",
      -1,
      "否",
      -100,
    ]);
    const copied = sheet.addRow([
      centers[0],
      "2026-12-05",
      "r-old",
      "000099",
      "酒店退款",
      "模拟住客",
      1,
      "模拟酒店",
      "模拟城市",
      "2026-11-30",
      "2026-12-01",
      -1,
      "否",
      -100,
    ]);
    /** 每次从工作簿重新加载，模拟下游没有上游内存、只能按来源复算。 */
    async function replaySource() {
      currentBuffer = await workbook.xlsx.writeBuffer();
      task.酒店账单[0].size = currentBuffer.length;
      return load()(args);
    }
    const checked = await replaySource();
    assert.equal(checked.historical_duplicate_refunds, 1);
    assert.equal(checked.historical_matched_refunds, 1);
    assert.equal(checked.historical_ready_nights, 2);
    assert.equal(checked.write_plan.hotel.create, result.bookings);
    assert.equal(
      checked.ready_settlement_amount,
      result.ready_settlement_amount,
    );
    // 仅在合成验证中检查内部证据，不在部署稿导出新入口或暴露真实明细。
    const reconstruct =
      load(`${source}\nmodule.exports = async function simulateConsumer(args) {
      const {accessToken, ...input} = parseArgs(args);
      const logger = createLogger();
      const request = createRequest(accessToken, logger);
      const centers = await readCostCenters(request, input);
      const task = await readHotelTask(request, input.resources.task.path + '/records/' + input.recordId, input);
      const current = await inspectWorkbook(await downloadWorkbook(request, task.酒店账单[0], logger), centers, input);
      return reconcileHotels(current, await priorArchive(request, input, centers, logger), input).evidence;
    }`);
    const [evidence] = await reconstruct(args);
    assert.equal(evidence.id, tables.History[0].id);
    assert.equal(evidence.fields.有效住宿日期明细, "2026-12-01\n2026-12-03");
    assert.equal(evidence.fields.实际住宿金额, 200);
    assert.equal(evidence.fields["来源账单 ID"], "b-old\nr-new\nr-old");
    // 上月退一晚，本期退三晚，金额和夜数全抵仍须提供明确取消凭据。
    refund.getCell(10).value = "2026-12-01";
    refund.getCell(11).value = "2026-12-04";
    refund.getCell(12).value = -3;
    refund.getCell(14).value = -300;
    const full = await replaySource();
    assert.equal(full.e11_count, result.e11_count + 1);
    assert.equal(full.write_plan.exception.create, result.write_plan.exception.create + 1);
    assert.deepEqual(Array.from((await reconstruct(args))[0].currentIds), ["r-new"]);
    assert.equal(full.historical_ready_nights, 0);
    assert.equal((await reconstruct(args))[0].fields.实际住宿金额, null);
    // 上次单文件判断的 E10 必须保留来源与人工结论，错日或失去来源则继续阻断。
    const previousIssue = {
      id: "recLegacy",
      计算任务: [{ id: "recMock" }],
      异常来源: ["酒店账单"],
      异常类型: ["E10"],
      来源业务编号: "r-new",
      异常日期: "2026-12-05",
      处理状态: ["已处理"],
      处理结论: "保留",
    };
    tables.Issue.push(previousIssue);
    const reviewed = await replaySource();
    assert.equal(reviewed.retained_e10_count, 1);
    assert.equal(reviewed.write_plan.exception.unchanged, 1);
    assert.equal(previousIssue.处理结论, "保留");
    previousIssue.异常日期 = "2026-12-06";
    await assert.rejects(replaySource(), /旧行/);
    tables.Issue.pop();
    // 同一退款号原始结算金额不同必须中止，不得按重复行直接忽略。
    copied.getCell(14).value = -101;
    await assert.rejects(replaySource(), /跨期账单 ID 相同/);
    copied.getCell(14).value = -100;
    // 缺整列必须拒绝，不能把整批审批单号当作缺号。
    sheet.getRow(3).getCell(15).value = "非审批编号";
    await assert.rejects(replaySource(), /缺少列：审批单号/);
    assert.equal(writes.length, 0);
    assert.equal(tables.History[0].实际住宿金额, 300);
    currentBuffer = buffer;
    task.酒店账单[0].size = buffer.length;
    console.log(
      "跨期模拟通过：独立复算、退夜日期、原单不重入、全额缺证、同号冲突及模板缺列",
    );
  }
  /** 从一个已认领的模拟 02 任务开始，清空调用轨迹但保留表数据。 */
  function restart(mode = "") {
    fault = mode;
    writes.length = 0;
    Object.assign(task, {
      任务状态: ["计算中"],
      当前执行阶段: ["02 酒店处理"],
      当前运行编号: "run-test",
    });
    return { ...args, apply: true, preview_pending: false, run_id: "run-test" };
  }
  await assert.rejects(
    apply({ ...restart(), history_record_id: args.record_id }),
    /请移除/,
  );
  archive.任务类型 = ["正式补录"];
  await assert.rejects(apply({ ...restart(), apply: false }), /同环境上月/);
  archive.任务类型 = ["测试补录"];
  await assert.rejects(apply({ ...restart("重复资料"), apply: false }), /重复/);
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
  assert.equal(tables.Hotel.length, result.bookings);
  assert.equal(tables.Issue.length, result.e10_count + result.e11_count);
  assert.ok(
    tables.Issue.every(
      (row) =>
        Array.isArray(row.异常来源) &&
        row.异常来源[0] === "酒店账单" &&
        !("关联酒店行程" in row),
    ),
  );
  if (!baseline) verifySample(tables);
  // 调换读表顺序并保留不同关联，不能按行号对齐同组的两笔原单。
  tables.Hotel.reverse();
  for (const row of tables.Hotel) row.关联人员 = [row.id];
  // 已有异常包括人工处理字段和 04 的关联，重算不得覆盖。
  const issue = tables.Issue[0];
  Object.assign(issue, {
    处理状态: ["已处理"],
    处理结论: "保留",
    补充证明: ["保留"],
    关联酒店行程: ["保留"],
  });
  // 相同输入重放时只推进任务，不重复新增或更新明细。
  const replay = await apply(restart());
  assert.equal(replay.write_plan.hotel.unchanged, tables.Hotel.length);
  assert.equal(replay.write_plan.exception.unchanged, tables.Issue.length);
  assert.equal(writes.length, 1);
  // 旧记录只有预订 ID，新退款须追加到原行而非重新建行。
  const refunded = baseline
    ? tables.Hotel.find((row) => row.退款处理结果[0] === "部分退款")
    : tables.Hotel.find((row) => row["来源账单 ID"] === "7\n8");
  // 比对时只在内存中保留快照，不向断言输出原始账单内容。
  const original = { ...refunded };
  refunded["来源账单 ID"] = original["来源账单 ID"].split("\n")[0];
  // 合成样本另核对待核值置空；真实样本新口径下没有待核订单。
  const changed =
    tables.Hotel.find((row) => row.退款处理结果[0] === "待核实") || refunded;
  // 更新后校验原始计算列已恢复，不能因有人工内容而跳过。
  const previous = { ...changed };
  Object.assign(changed, { 有效住宿日期明细: "旧值", 实际住宿金额: 1 });
  Object.assign(issue, { 异常说明: "旧说明", 异常来源: baseline ? null : [] });
  // 旧异常就地补来源，不新增另一条异常或重置已处理状态。
  const corrected = await apply(restart());
  assert.equal(corrected.write_plan.hotel.create, 0);
  assert.equal(corrected.write_plan.exception.update, 1);
  assert.ok(
    refunded.id === original.id &&
      refunded["来源账单 ID"] === original["来源账单 ID"],
  );
  assert.ok(
    changed.有效住宿日期明细 === previous.有效住宿日期明细 &&
      changed.实际住宿金额 === previous.实际住宿金额,
  );
  assert.ok(tables.Hotel.every((row) => row.关联人员[0] === row.id));
  assert.equal(issue.异常来源[0], "酒店账单");
  assert.equal(issue.处理状态[0], "已处理");
  assert.equal(issue.处理结论, "保留");
  assert.equal(issue.补充证明[0], "保留");
  assert.equal(issue.关联酒店行程[0], "保留");
  /** 重复、失去来源或归属冲突时必须在两表业务写入前停止，只允许登记本轮失败。 */
  async function blocked(pattern) {
    await assert.rejects(apply(restart()), pattern);
    assert.deepEqual(writes, ["PATCH:Task/records/recMock"]);
    assert.equal(task.任务状态[0], "计算失败");
  }
  tables.Hotel.push({
    ...refunded,
    id: "recDuplicate",
    "来源账单 ID": refunded["来源账单 ID"].split("\n")[0],
  });
  await blocked(/重复业务标识/);
  tables.Hotel.pop();
  refunded["来源账单 ID"] = null;
  await blocked(/来源账单 ID 缺失/);
  refunded["来源账单 ID"] = "失去原预订来源";
  await blocked(/旧行/);
  refunded["来源账单 ID"] = `${original["来源账单 ID"]}\n失去退款来源`;
  await blocked(/退款来源消失/);
  refunded["来源账单 ID"] = original["来源账单 ID"];
  issue.异常来源 = ["其他来源"];
  await blocked(/异常来源不符/);
  issue.异常来源 = ["酒店账单"];
  // 新口径不再生成的旧 E11 不删除、不关闭，也不跳过后推进。
  const legacy = { ...issue, id: "recOther" };
  tables.Issue.push(legacy);
  await blocked(/重复业务标识/);
  Object.assign(legacy, { 异常类型: ["E10"], 来源业务编号: "失去来源" });
  await blocked(/旧行/);
  // 模拟旧版判为待核的提前离店，先核对预检无写入，再核对正式阶段阻断。
  Object.assign(legacy, {
    异常类型: ["E11"],
    异常来源: null,
    来源业务编号: refunded["来源账单 ID"].split("\n")[0],
  });
  await assert.rejects(
    preview({ ...restart(), apply: false }),
    /旧 E11.*人工核对/,
  );
  assert.equal(writes.length, 0);
  await blocked(/旧 E11.*人工核对/);
  assert.equal(legacy.处理状态[0], "已处理");
  assert.equal(legacy.处理结论, "保留");
  tables.Issue.pop();
  await assert.rejects(apply(restart("交接响应丢失")), /未确认失败登记/);
  assert.equal(task.当前执行阶段[0], "03 审批处理");
  assert.equal(task.任务状态[0], "计算中");
  changed.实际住宿金额 = 1;
  await assert.rejects(apply(restart("丢失更新")), /回读内容不一致/);
  assert.equal(task.任务状态[0], "计算失败");
  await assert.rejects(apply(restart("超时")), /ETIMEDOUT/);
  assert.equal(writes.filter((route) => route.startsWith("POST")).length, 1);
  changed.实际住宿金额 = 1;
  issue.异常说明 = "旧说明";
  await assert.rejects(apply(restart("换号")), /已变化/);
  assert.equal(writes.length, 1);
  assert.equal(task.任务状态[0], "计算中");
  console.log(
    `02 模拟通过：酒店 ${result.bookings}，相交 ${result.intersecting_bookings}，期外 ${result.outside_bookings}，完整 ${result.full_ready_nights} 间夜，期内 ${result.ready_nights} 间夜，E10 ${result.e10_count}，E11 ${result.e11_count}；覆盖、防重、失败保护和交接通过`,
  );
}

// 默认只使用合成样本；原始账单模式仅在本机额外核对既有基线，禁止输出异常对象。
if (require.main === module) {
  sample()
    .then(verify)
    .catch((error) => {
      console.error(`02 合成验证失败：${error.message}`);
      process.exitCode = 1;
    });
} else module.exports = verify;
