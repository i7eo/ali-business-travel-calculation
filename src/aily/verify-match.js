// 仅本地执行：使用内存模拟飞书接口，不读取真实数据，也不发送线上写请求。
const assert = require("node:assert/strict");
// 从工作区读取待部署脚本，确保验证的是实际 Aily 文件。
const { readFileSync } = require("node:fs");
// 使用 VM 注入模拟 Axios 和日志运行 CommonJS 脚本。
const { runInNewContext } = require("node:vm");
// 独立生成两个内存附件，不读取用户真实历史文件。
const ExcelJS = require("exceljs");

// 深复制模拟记录，避免接口返回值反向修改内存数据。
function clone(value) {
  return JSON.parse(JSON.stringify(value));
}

// 返回与飞书 Base v3 相同的成功响应信封。
function success(data) {
  return { status: 200, data: { code: 0, data } };
}

// 创建包含期外审批、缺夜、同夜多酒店及退款异常的合成数据。
function createFixture() {
  // 成本中心名单与工作流固定范围保持一一对应。
  const centers = ["主体一", "主体二", "主体三", "主体四", "主体五", "主体六"];
  // 人员总表按姓名加成本中心提供唯一人员记录。
  const people = [
    { id: "recP1", fields: { 人员: "甲", 成本中心名称: "主体一" } },
    { id: "recP2", fields: { 人员: "乙", 成本中心名称: "主体二" } },
    { id: "recP3", fields: { 人员: "丙", 成本中心名称: "主体三" } },
    { id: "recP4", fields: { 人员: "丁", 成本中心名称: "主体四" } },
  ];
  // 审批覆盖跨期、正常住宿、当日往返和同行人四种场景。
  const travel = [
    {
      id: "recT1",
      fields: {
        申请编号: "A-001",
        出差人: "甲",
        成本中心: "主体一",
        出发城市: "西安",
        目的城市: "北京",
        同行人: "",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联酒店行程: [],
        行程段序号: 1,
        开始时间: "2026-11-30 上午",
        结束时间: "2026-12-04 下午",
      },
    },
    {
      id: "recT2",
      fields: {
        申请编号: "A-002",
        出差人: "乙",
        成本中心: "主体二",
        出发城市: "西安",
        目的城市: "上海",
        同行人: "",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联酒店行程: [],
        行程段序号: 1,
        开始时间: "2026-12-05 上午",
        结束时间: "2026-12-07 下午",
      },
    },
    {
      id: "recT3",
      fields: {
        申请编号: "A-003",
        出差人: "丙",
        成本中心: "主体三",
        出发城市: "西安",
        目的城市: "成都",
        同行人: "",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联酒店行程: [],
        行程段序号: 1,
        开始时间: "2026-12-10 上午",
        结束时间: "2026-12-10 下午",
      },
    },
    {
      id: "recT4",
      fields: {
        申请编号: "A-004",
        出差人: "丁",
        成本中心: "主体四",
        出发城市: "西安",
        目的城市: "广州",
        同行人: "戊",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联酒店行程: [],
        行程段序号: 1,
        开始时间: "2026-12-12 上午",
        结束时间: "2026-12-14 下午",
      },
    },
  ];
  // 酒店记录覆盖正常匹配、同夜多单和城市冲突；退款来源用于补回 E10/E11 人员。
  const hotel = [
    {
      id: "recH1",
      fields: {
        订单号: "H-001",
        "来源账单 ID": "booking-1\nrefund-e11",
        入住人: "甲",
        成本中心: "主体一",
        酒店城市: "北京",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联差旅行程: [],
        原入住日期: "2026-12-01",
        原离店日期: "2026-12-03",
        有效住宿日期明细: "2026-12-01\n2026-12-02",
        退款处理结果: "无退款",
      },
    },
    {
      id: "recH2",
      fields: {
        订单号: "H-002",
        "来源账单 ID": "booking-2\nrefund-e10",
        入住人: "乙",
        成本中心: "主体二",
        酒店城市: "上海",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联差旅行程: [],
        原入住日期: "2026-12-05",
        原离店日期: "2026-12-07",
        有效住宿日期明细: "2026-12-05\n2026-12-06",
        退款处理结果: "无退款",
      },
    },
    {
      id: "recH3",
      fields: {
        订单号: "H-003",
        "来源账单 ID": "booking-3",
        入住人: "甲",
        成本中心: "主体一",
        酒店城市: "北京",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联差旅行程: [],
        原入住日期: "2026-12-02",
        原离店日期: "2026-12-03",
        有效住宿日期明细: "2026-12-02",
        退款处理结果: "无退款",
      },
    },
    {
      id: "recH4",
      fields: {
        订单号: "H-004",
        "来源账单 ID": "booking-4",
        入住人: "甲",
        成本中心: "主体一",
        酒店城市: "成都",
        计算任务: [{ id: "recTask" }],
        关联人员: [],
        关联差旅行程: [],
        原入住日期: "2026-12-03",
        原离店日期: "2026-12-04",
        有效住宿日期明细: "2026-12-03",
        退款处理结果: "无退款",
      },
    },
  ];
  // 02 生成的退款异常先不带人员，04 需按来源账单 ID 尝试补回。
  const exception = [
    {
      id: "recE1",
      fields: {
        计算任务: [{ id: "recTask" }],
        涉及人员: [],
        异常类型: ["E10"],
        来源业务编号: "refund-e10",
        异常日期: "2026-12-08",
        异常说明: "退款账单缺少原预订。",
        处理状态: ["待处理"],
      },
    },
    {
      id: "recE2",
      fields: {
        计算任务: [{ id: "recTask" }],
        涉及人员: [],
        异常类型: ["E11"],
        来源业务编号: "refund-e11",
        异常日期: "2026-12-09",
        异常说明: "退款依据不足。",
        处理状态: ["待处理"],
      },
    },
  ];
  // 任务处于 04 阶段，供真实阶段事件调用。
  const task = {
    任务类型: ["测试"],
    核算开始日期: "2026-12-01",
    核算结束日期: "2026-12-15",
    核算年份: 2026,
    核算月份: 12,
    任务状态: ["计算中"],
    当前执行阶段: ["04 行程关联"],
    当前运行编号: "run-match",
    错误信息: null,
    酒店账单: [{ name: "酒店账单.xlsx", size: 100, file_token: "file-match" }],
  };
  // 日明细初始为空，验证新增、防重和期内日期裁剪。
  const daily = [];
  return { centers, people, travel, hotel, daily, exception, task };
}

// 为模拟字段返回与脚本声明一致的飞书字段类型。
function fieldType(name) {
  // 关联字段统一使用 link，日期使用 datetime，单选使用 select。
  if (
    [
      "BASE 地",
      "适用规则",
      "伙食补贴",
      "是否需要住宿凭证",
      "特殊出发城市",
      "特殊目的城市",
    ].includes(name)
  )
    return "select";
  if (
    [
      "计算任务",
      "关联人员",
      "关联差旅行程",
      "关联酒店行程",
      "涉及人员",
    ].includes(name)
  )
    return "link";
  if (
    [
      "原入住日期",
      "原离店日期",
      "核算日期",
      "异常日期",
      "核算结束日期",
      "有效入住日期",
      "有效离店日期",
      "预订日期",
    ].includes(name)
  )
    return "datetime";
  if (name === "实际住宿金额") return "number";
  if (
    [
      "退款处理结果",
      "住宿状态",
      "异常类型",
      "处理状态",
      "异常来源",
      "任务状态",
      "任务类型",
    ].includes(name)
  )
    return "select";
  if (name === "关联审批记录") return "link";
  if (name === "行程段序号") return "number";
  if (name === "人员") return "user";
  if (name === "成本中心名称") return "lookup";
  return "text";
}

// 构造 04 所需的 19 项资源和一项启用时刻，特意打乱业务键的行位。
function configPairs() {
  // 配置顺序不参与脚本逻辑，名称和值必须按同一行配对。
  return [
    ["多维表格 base_token", "mockBaseToken"],
    ["差旅审批 start_time", "2026-12-02 13:00:00"],
    ["差旅计算基础数据 table_id", "tblConfig"],
    ["差旅计算基础数据 view_id", "vewConfig"],
    ["差旅计算任务表 table_id", "tblTask"],
    ["差旅计算任务表 view_id", "vewTask"],
    ["酒店行程明细表 table_id", "tblHotel"],
    ["酒店行程明细表 view_id", "vewHotel"],
    ["阿里商旅-差旅审批 table_id", "tblApproval"],
    ["阿里商旅-差旅审批 view_id", "vewApproval"],
    ["差旅行程明细表 table_id", "tblTravel"],
    ["差旅行程明细表 view_id", "vewTravel"],
    ["差旅日明细表 table_id", "tblDaily"],
    ["差旅日明细表 view_id", "vewDaily"],
    ["差旅异常记录表 table_id", "tblException"],
    ["差旅异常记录表 view_id", "vewException"],
    ["差旅计算报销人对照表 table_id", "tblCenter"],
    ["差旅计算报销人对照表 view_id", "vewCenter"],
    ["差旅计算人员信息总表 table_id", "tblPerson"],
    ["差旅计算人员信息总表 view_id", "vewPerson"],
  ];
}

// 构造本地调用参数，模拟 04 工作流的事件输入。
function makeArgs(pairs, centers, overrides = {}) {
  // 所有资源 ID 通过同批配置传入，不在脚本参数中逐表传递。
  return {
    access_token: "mockAccess",
    record_id: "recTask",
    run_id: "run-match",
    expected_task_type: "测试",
    period_from: "2026-12-01",
    period_through: "2026-12-15",
    expected_centers: centers.join(","),
    config_keys: pairs.map(([key]) => key).join(","),
    config_values: pairs.map(([, value]) => value).join(","),
    preview_pending: false,
    apply: false,
    ...overrides,
  };
}

// 运行 04 脚本并用内存对象模拟表、视图、读取、批量写入和任务推进。
async function verify() {
  // 读取部署脚本源文件，不导入本地业务模块。
  const source = readFileSync(
    require("node:path").join(__dirname, "04-match-itinerary.js"),
    "utf8",
  );
  // 初始化模拟数据和配置。
  const fixture = createFixture();
  const { centers, people, travel, hotel, daily, exception, task } = fixture;
  const pairs = configPairs();
  // 单独模拟只读审批表；一条审批有多段时使用原始文本格式。
  const approvals = new Map();
  /** 按编号显示顺序写两列，刻意颠倒关联，确认脚本按 ID 对齐。 */
  function bindSources(fields, sources) {
    fields["原始审批记录 ID"] = sources.map((item) => item.recordId).join("\n");
    fields.关联审批记录 = sources
      .map((item) => ({ id: item.recordId }))
      .reverse();
    for (const item of sources) {
      // 使用与同步源一致的 Markdown 编号、人员、单选和分段行程。
      const legs = item.legs || [item];
      approvals.set(item.recordId, {
        申请编号: `[${item.number}](https://example.invalid/approval)`,
        申请状态: ["已通过"],
        出差事由: "现场核对",
        成本中心: [fields.成本中心],
        发起人: [{ name: fields.出差人 }],
        出差行程: legs
          .map(
            (leg) =>
              `开始时间:${leg.start} | 结束时间:${leg.end} | 出发地:${leg.origin} | 目的地:${leg.destination}`,
          )
          .join(";"),
      });
    }
  }
  for (const { id, fields } of travel) {
    bindSources(fields, [
      {
        recordId: id + "Source",
        number: fields.申请编号,
        start: fields.开始时间,
        end: fields.结束时间,
        origin: fields.出发城市,
        destination: fields.目的城市,
      },
    ]);
  }
  // 将表元数据与内存记录统一挂在表标识下。
  const tables = {
    tblConfig: {
      name: "差旅计算基础数据",
      viewId: "vewConfig",
      viewName: "表格",
      rows: [],
    },
    tblTask: {
      name: "差旅计算任务表",
      viewId: "vewTask",
      viewName: "表格",
      rows: [],
    },
    tblHotel: {
      name: "酒店行程明细表",
      viewId: "vewHotel",
      viewName: "表格",
      rows: hotel,
    },
    tblApproval: {
      name: "阿里商旅-差旅审批",
      viewId: "vewApproval",
      viewName: "阿里商旅-差旅审批",
    },
    tblTravel: {
      name: "差旅行程明细表",
      viewId: "vewTravel",
      viewName: "表格",
      rows: travel,
    },
    tblDaily: {
      name: "差旅日明细表",
      viewId: "vewDaily",
      viewName: "表格",
      rows: daily,
    },
    tblException: {
      name: "差旅异常记录表",
      viewId: "vewException",
      viewName: "表格",
      rows: exception,
    },
    tblCenter: {
      name: "差旅计算报销人对照表",
      viewId: "vewCenter",
      viewName: "表格",
      rows: centers.map((name, index) => ({
        id: `recC${index + 1}`,
        fields: { 成本中心名称: name },
      })),
    },
    tblPerson: {
      name: "差旅计算人员信息总表",
      viewId: "vewPerson",
      viewName: "表格",
      rows: people,
    },
  };
  // 任务表使用独立记录对象，方便模拟阶段更新和旧事件保护。
  tables.tblTask.rows = [{ id: "recTask", fields: task }];
  // 补录任务只读，不混入已完成日常任务和历史人日查询。
  const archive = {
    任务类型: ["测试补录"],
    任务状态: ["补录完成"],
    当前运行编号: "import-sample",
    核算开始日期: "2026-11-01",
    核算结束日期: "2026-11-30",
    核算年份: 2026,
    核算月份: 11,
  };
  // 为真实下载、解析、原件比对和复算提供可切换的虚拟附件及历史行。
  const files = {};
  const archived = { id: "recArchivedHotel", fields: {} };
  /** 一份纯期前预订，或 11 月入账、12 月退掉第二晚的跨期订单。 */
  async function configureArchive(crossMonth, withBooking = false) {
    // 合成附件保留与现有行程一致的人员和城市。
    const start = crossMonth ? "2026-12-02" : "2026-11-02";
    const second = crossMonth ? "2026-12-03" : "2026-11-03";
    const end = crossMonth ? "2026-12-04" : "2026-11-04";
    for (const [token, record] of [
      ["history", archive],
      ["current", task],
    ]) {
      // 本期文件包含跨期退款时，历史表仍保持原始两晚。
      const workbook = new ExcelJS.Workbook();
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
      if (token === "history")
        sheet.addRow([
          centers[0],
          "2026-11-01",
          "archive-bill",
          "0123",
          "酒店预订",
          "甲",
          1,
          "模拟酒店",
          "上海",
          start,
          end,
          2,
          "否",
          200,
          null,
          "2026-11-01 11:12:13",
        ]);
      else if (crossMonth)
        sheet.addRow([
          centers[0],
          "2026-12-03",
          "archive-refund",
          "0123",
          "酒店退款",
          "甲",
          1,
          "模拟酒店",
          "上海",
          second,
          end,
          -1,
          "否",
          -100,
        ]);
      else if (withBooking)
        sheet.addRow([
          centers[0],
          "2026-12-02",
          "bill-1",
          "0124",
          "酒店预订",
          "甲",
          1,
          "模拟酒店",
          "上海",
          "2026-12-05",
          "2026-12-06",
          1,
          "否",
          100,
          "000123",
          "2026-12-02 13:00:00",
        ]);
      else
        sheet.addRow([
          centers[0],
          "2026-12-01",
          "fee",
          "0123",
          "酒店预订服务费",
        ]);
      files[token] = await workbook.xlsx.writeBuffer();
      record.酒店账单 = [
        { name: "凭证.xlsx", size: files[token].length, file_token: token },
      ];
    }
    archived.fields = {
      计算任务: [{ id: "recArchive" }],
      订单号: "0123",
      "来源账单 ID": "archive-bill",
      成本中心: centers[0],
      入住人: "甲",
      房间序号: "1",
      酒店名称: "模拟酒店",
      酒店城市: "上海",
      原入住日期: start,
      原离店日期: end,
      有效入住日期: start,
      有效离店日期: end,
      有效住宿日期明细: `${start}\n${second}`,
      退款处理结果: ["无退款"],
      实际住宿金额: 200,
      预订日期: "2026-11-01 11:12:13",
      审批单号: null,
    };
  }
  await configureArchive(false);
  // 模拟批量请求成功但酒店关联未实际写入。
  let ignoreHotelUpdate = false;

  // 将批量写入体中的字段合并到模拟记录，返回飞书成功信封。
  function writeBatch(table, data, action) {
    if (ignoreHotelUpdate && table === tables.tblHotel && action === "update")
      return success({});
    // 批量创建为每条记录生成合法的 rec 标识。
    if (action === "create") {
      for (const fields of data.create_records || []) {
        const prefix = table.name === "差旅日明细表" ? "D" : "X";
        const id = `rec${prefix}${table.rows.length + 1}`;
        table.rows.push({ id, fields: clone(fields) });
      }
    } else {
      // 批量更新按记录 ID 精确定位，拒绝更新不存在的记录。
      for (const [id, fields] of Object.entries(data.update_records || {})) {
        const row = table.rows.find((item) => item.id === id);
        if (!row) throw new Error("模拟更新记录不存在");
        Object.assign(row.fields, clone(fields));
      }
    }
    return success({});
  }

  // 模拟 Axios 请求，只允许访问 04 声明的 open.feishu.cn Base v3 资源。
  async function request({ method, url, data }) {
    // 校验请求目标域名，防止脚本偷偷访问其他地址。
    const parsed = new URL(url);
    if (parsed.hostname === "mock.feishu.cn")
      return { status: 200, data: files[parsed.pathname.slice(1)] };
    assert.equal(parsed.hostname, "open.feishu.cn");
    if (parsed.pathname.includes("batch_get_tmp_download_url")) {
      // 模拟飞书附件短链，不允许其他外部请求。
      const token = parsed.searchParams.get("file_tokens");
      return success({
        tmp_download_urls: [
          {
            file_token: token,
            tmp_download_url: `https://mock.feishu.cn/${token}`,
          },
        ],
      });
    }
    const match = parsed.pathname.match(/\/tables\/([^/]+)(.*)$/);
    if (!match) throw new Error("未模拟的接口路径");
    const tableId = match[1];
    const suffix = match[2];
    const table = tables[tableId];
    if (!table) throw new Error(`未模拟的表：${tableId}`);
    // 表元数据和视图元数据用于校验配置归属。
    if (!suffix) return success({ id: tableId, name: table.name });
    if (suffix.startsWith("/views/")) {
      return success({
        id: suffix.slice(7),
        name: table.viewName,
        type: "grid",
      });
    }
    // 审批只允许按已关联的记录 ID 批读，返回行列均换序。
    if (tableId === "tblApproval") {
      assert.equal(method, "POST");
      assert.equal(suffix, "/records/batch_get");
      const names = [...data.select_fields].reverse();
      const ids = [...data.record_id_list]
        .reverse()
        .filter((id) => approvals.has(id));
      const types = { 申请状态: "select", 成本中心: "select", 发起人: "user" };
      return success({
        fields: names,
        field_type_list: names.map((name) => types[name] || "text"),
        record_id_list: ids,
        data: ids.map((id) => names.map((name) => approvals.get(id)[name])),
        has_more: false,
        rev: 1,
      });
    }
    // 任务记录使用精确记录接口读取和推进阶段。
    if (tableId === "tblTask" && suffix.endsWith("/records/recTask")) {
      if (method === "PATCH") Object.assign(task, clone(data));
      return success({ record: clone(task) });
    }
    if (tableId === "tblTask" && suffix === "/records/recArchive") {
      assert.equal(method, "GET");
      return success({ record: clone(archive) });
    }
    // 目标表写入只允许脚本使用批量创建和批量更新接口。
    if (method === "POST" && suffix.endsWith("/records/batch_create"))
      return writeBatch(table, data, "create");
    if (method === "POST" && suffix.endsWith("/records/batch_update"))
      return writeBatch(table, data, "update");
    // 成本中心视图返回无记录 ID 的矩阵，符合 readCostCenters 的读取方式。
    if (tableId === "tblCenter" && method === "GET") {
      const names = parsed.searchParams.getAll("field_id");
      return success({
        fields: names,
        field_type_list: names.map(fieldType),
        data: table.rows.map((row) => names.map((name) => row.fields[name])),
        record_id_list: table.rows.map((row) => row.id),
        has_more: false,
        rev: 1,
      });
    }
    // 所有普通记录读取按请求列返回，验证脚本不依赖固定列序。
    if (method === "GET" && suffix.startsWith("/records")) {
      const names = parsed.searchParams.getAll("field_id");
      // 模拟当前任务和历史任务的服务端关联过滤，禁止旧数据混入本轮写入。
      const filter = JSON.parse(parsed.searchParams.get("filter") || "{}");
      const owners = filter.conditions?.find(
        ([name]) => name === "计算任务",
      )?.[2];
      // 不能用计算完成代替补录完成，更不能把补录行写回普通任务。
      const isArchive =
        tableId === "tblTask" && filter.conditions[0][2][0] === "测试补录";
      const rows = isArchive
        ? [{ id: "recArchive", fields: archive }]
        : owners?.includes("recArchive")
          ? [archived]
          : owners
            ? table.rows.filter((row) =>
                owners.includes(row.fields.计算任务[0].id),
              )
            : table.rows;
      return success({
        fields: names,
        field_type_list: names.map(fieldType),
        data: rows.map((row) =>
          names.map((name) => {
            // 飞书将未填写和已清空的关联都回读为 null，不原样回显写入的空数组。
            const value = row.fields[name];
            return fieldType(name) === "link" &&
              (value == null || value.length === 0)
              ? null
              : value;
          }),
        ),
        record_id_list: rows.map((row) => row.id),
        has_more: false,
        rev: 1,
      });
    }
    throw new Error(`未模拟的请求：${method} ${suffix}`);
  }

  // 注入依赖，脚本中的 axios.request 只调用内存模拟函数。
  // 固定审批截止日之后的时钟，不依赖运行测试当天的日期。
  class FixtureDate extends Date {
    static now() {
      return Date.parse("2026-12-23T12:00:00+08:00");
    }
  }
  const context = {
    module: {},
    URL,
    URLSearchParams,
    Buffer,
    Date: FixtureDate,
    setTimeout,
    logger: { info() {}, error() {} },
    require: (name) =>
      name === "axios"
        ? { request }
        : name === "exceljs"
          ? ExcelJS
          : (() => {
              throw new Error(`不允许依赖 ${name}`);
            })(),
  };
  runInNewContext(source, context);
  const main = context.module.exports;
  const args = makeArgs(pairs, centers);
  // 启用时刻只从同批查找结果取值，不接受缺失、重复、无秒、非法日期或其他时区。
  const resourcePairs = pairs.filter(([key]) => key !== "差旅审批 start_time");
  await assert.rejects(
    main(makeArgs(resourcePairs, centers)),
    /缺少：差旅审批 start_time/,
  );
  await assert.rejects(
    main(makeArgs([...pairs, pairs[1]], centers)),
    /名称重复/,
  );
  for (const invalid of [
    "2026-12-02 13:00",
    "2026-02-30 13:00:00",
    "2026-12-02T05:00:00Z",
  ]) {
    await assert.rejects(
      main(
        makeArgs([...resourcePairs, ["差旅审批 start_time", invalid]], centers),
      ),
      /有效北京时间/,
    );
  }
  // 缺少完成状态、历史原件或来源不一致时禁止继续关联。
  archive.任务状态 = ["补录失败"];
  await assert.rejects(main(args), /同环境上月/);
  archive.任务状态 = ["补录完成"];
  archived.fields.实际住宿金额 = 0;
  await assert.rejects(main(args), /补录酒店与原件不一致/);
  archived.fields.实际住宿金额 = 200;

  // 只读预检不应写入四张过程表，也不应推进任务阶段。
  const preview = await main(args);
  assert.equal(preview.mode, "preflight");
  assert.equal(preview.state_written, false);
  assert.equal(preview.daily_count, 8);
  assert.equal(preview.exception_count, 5);
  assert.equal(preview.write_plan.daily.create, 8);
  assert.equal(preview.write_plan.exception.create, 3);
  assert.equal(preview.write_plan.exception.update, 2);
  assert.equal(daily.length, 0);
  assert.equal(task.当前执行阶段[0], "04 行程关联");

  // 正式执行写入、回读并推进到 05。
  const applied = await main({ ...args, apply: true });
  assert.equal(applied.mode, "apply");
  assert.equal(applied.state_written, true);
  assert.equal(task.当前执行阶段[0], "05 每日核算");
  assert.equal(daily.length, 8);
  assert.equal(exception.length, 5);
  // 不需要住宿的日期不应反复写入空关联。
  assert.ok(daily.some((row) => !("关联酒店行程" in row.fields)));

  // 期外的 11 月 30 日不能进入日明细，期内每天必须有日期前缀。
  const dailyDates = daily.map((row) =>
    String(row.fields.核算日期).slice(0, 10),
  );
  assert.equal(dailyDates.includes("2026-11-30"), false);
  assert.equal(
    dailyDates.every((date) => date >= "2026-12-01" && date <= "2026-12-15"),
    true,
  );

  // E10/E11 按来源账单 ID 关联回酒店对应人员。
  const e10 = exception.find(
    (row) =>
      String(row.fields.异常类型) === "E10" ||
      row.fields.异常类型?.[0] === "E10",
  );
  const e11 = exception.find(
    (row) =>
      String(row.fields.异常类型) === "E11" ||
      row.fields.异常类型?.[0] === "E11",
  );
  assert.deepEqual(
    e10.fields.涉及人员.map((item) => item.id),
    ["recP2"],
  );
  assert.deepEqual(
    e11.fields.涉及人员.map((item) => item.id),
    ["recP1"],
  );
  assert.deepEqual(e11.fields.关联酒店行程, [{ id: "recH1" }]);
  assert.deepEqual(e11.fields.异常来源, ["酒店账单"]);
  // 城市不符不是缺少住宿凭证，不能同时报 E09。
  const mismatch = exception.find(
    (row) => row.fields.异常类型[0] === "E07",
  ).fields;
  assert.deepEqual(mismatch.异常来源, ["行程关联"]);
  assert.deepEqual(mismatch.关联酒店行程, [{ id: "recH4" }]);
  assert.deepEqual(mismatch.关联差旅行程, [{ id: "recT1" }]);
  assert.match(mismatch.异常说明, /城市.*不匹配/);
  assert.ok(!exception.some((row) => row.fields.异常类型[0] === "E09"));
  const overlap = exception.find(
    (row) => row.fields.异常类型[0] === "E08",
  ).fields;
  assert.equal(overlap.关联酒店行程.length, 2);

  // 模拟同一 04 事件重复到达：恢复阶段后不得重复新增，四类结果应全部不变。
  task.当前执行阶段 = ["04 行程关联"];
  const replay = await main({ ...args, apply: true });
  assert.equal(replay.write_plan.hotel.unchanged, 4);
  assert.equal(replay.write_plan.travel.unchanged, 4);
  assert.equal(replay.write_plan.daily.unchanged, 8);
  assert.equal(replay.write_plan.exception.unchanged, 5);
  assert.equal(daily.length, 8);
  assert.equal(exception.length, 5);

  // 冲突订单应为空关联：未知结构不能静默忽略，真实旧关联仍需清除并按 null 回读。
  task.当前执行阶段 = ["04 行程关联"];
  hotel[3].fields.关联差旅行程 = [{ name: "缺少标识" }];
  await assert.rejects(main(args), /关联记录标识无效/);
  hotel[3].fields.关联差旅行程 = [{ id: "recT1" }];
  const cleared = await main({ ...args, apply: true });
  assert.equal(cleared.write_plan.hotel.update, 1);
  assert.deepEqual(hotel[3].fields.关联差旅行程, []);
  assert.equal(task.当前执行阶段[0], "05 每日核算");

  // 旧运行编号不能接管当前任务，不得产生任何新写入。
  task.当前执行阶段 = ["04 行程关联"];
  task.当前运行编号 = "run-newer";
  await assert.rejects(
    main({ ...args, apply: true }),
    /任务状态、阶段或运行编号已变化/,
  );
  assert.equal(daily.length, 8);
  assert.equal(exception.length, 5);

  // 本轮应有的非空关联未落表时仍必须报错，保留 04 阶段，错误只包含字段名。
  hotel[0].fields.关联差旅行程 = null;
  ignoreHotelUpdate = true;
  await assert.rejects(
    main({ ...args, run_id: task.当前运行编号, apply: true }),
    /^Error: 酒店行程明细表回读字段不一致：关联差旅行程$/,
  );
  assert.equal(task.任务状态[0], "计算失败");
  assert.equal(task.当前执行阶段[0], "04 行程关联");
  // 独立新批次：补充审批与原单日期重叠时，先按夜选分段，再按合并行去重。
  ignoreHotelUpdate = false;
  Object.assign(task, { 任务状态: ["计算中"], 当前运行编号: args.run_id });
  daily.length = 0;
  exception.length = 0;
  travel.length = 1;
  hotel.length = 1;
  const original = {
    number: "A-001",
    recordId: "recA",
    sequence: 1,
    start: "2026-12-01 上午",
    end: "2026-12-04 下午",
    origin: "西安",
    destination: "北京",
  };
  const additional = {
    ...original,
    number: "A-002",
    recordId: "recB",
    start: "2026-12-02 上午",
    destination: "上海",
  };
  Object.assign(travel[0].fields, {
    申请编号: "A-002\nA-001",
    开始时间: original.start,
  });
  // 原单另有不连续区间，不允许拿该段城市或日期来匹配本行。
  bindSources(travel[0].fields, [
    additional,
    {
      ...original,
      legs: [
        original,
        {
          ...original,
          start: "2026-12-10",
          end: "2026-12-12",
          destination: "深圳",
        },
      ],
    },
  ]);
  // 失去关联、撤回或源审批缺行时不得用首尾城市代替真实分段。
  travel[0].fields.关联审批记录.pop();
  await assert.rejects(main(args), /关联审批记录不符/);
  travel[0].fields.关联审批记录.push({ id: additional.recordId });
  const backup = approvals.get(additional.recordId);
  approvals.delete(additional.recordId);
  await assert.rejects(main(args), /审批详情缺失/);
  approvals.set(additional.recordId, { ...backup, 申请状态: ["已撤回"] });
  await assert.rejects(main(args), /有效状态变化/);
  approvals.set(additional.recordId, backup);
  // 独立验证 00 留存两晚，04 重新核对本期退款后只关联一晚，不改补录行。
  await configureArchive(true);
  const snapshot = clone(archived);
  hotel[0].fields.有效住宿日期明细 = "2026-12-01";
  // 上月原单如有本期新退款，既有 E11 不能仅因酒店来自补录而被关单。
  exception.push({ id: "recCurrentRefund", fields: {
    计算任务: [{ id: "recTask" }], 异常来源: ["酒店账单"], 异常类型: ["E11"],
    来源业务编号: "archive-bill", 异常日期: "2026-12-02", 异常说明: "本期退款待核",
    处理状态: ["待处理"], 关联酒店行程: [], 关联差旅行程: [],
  } });
  const projected = await main({ ...args, apply: true });
  const currentIndex = exception.findIndex((row) => row.id === "recCurrentRefund");
  assert.equal(exception[currentIndex].fields.处理状态[0], "待处理");
  assert.deepEqual(exception[currentIndex].fields.关联酒店行程, [{ id: archived.id }]);
  exception.splice(currentIndex, 1);
  assert.equal(projected.carried_hotel_count, 1);
  assert.deepEqual(
    daily.find((row) => row.fields.核算日期.startsWith("2026-12-02")).fields
      .关联酒店行程,
    [{ id: archived.id }],
  );
  assert.equal(
    daily.filter((row) =>
      row.fields.关联酒店行程?.some((link) => link.id === archived.id),
    ).length,
    1,
  );
  assert.ok(
    exception.some(
      (row) =>
        row.fields.异常类型[0] === "E09" &&
        row.fields.异常日期.startsWith("2026-12-03"),
    ),
  );
  assert.deepEqual(archived, snapshot);
  task.当前执行阶段 = ["04 行程关联"];
  await configureArchive(false);
  // 留存订单本次只有一晚已到期；同单重复出现在新附件时不能重复关联。
  tables.tblTask.rows.push({
    id: "recPrevious",
    fields: {
      任务类型: ["测试"],
      任务状态: ["计算完成"],
      核算结束日期: "2026-11-30",
    },
  });
  const carried = {
    id: "recPreviousH",
    fields: {
      ...clone(hotel[0].fields),
      计算任务: [{ id: "recPrevious" }],
      "来源账单 ID": "old-bill",
      酒店城市: "上海",
      有效住宿日期明细: "2026-12-02",
    },
  };
  const copy = clone(carried);
  hotel[0].fields.有效住宿日期明细 = "2026-12-01";
  const future = {
    id: "recFuture",
    fields: {
      ...clone(hotel[0].fields),
      "来源账单 ID": "future-bill",
      有效住宿日期明细: "2026-12-16\n2026-12-17",
    },
  };
  hotel.push(carried, future);
  const combined = await main({ ...args, apply: true });
  assert.equal(combined.carried_hotel_count, 1);
  assert.equal(combined.deferred_hotel_count, 1);
  assert.equal(daily.length, 4);
  assert.deepEqual(carried, copy);
  assert.deepEqual(travel[0].fields.关联酒店行程, [{ id: "recH1" }]);
  const dayTwo = daily.find((row) =>
    row.fields.核算日期.startsWith("2026-12-02"),
  ).fields;
  assert.deepEqual(dayTwo.关联酒店行程, [{ id: "recPreviousH" }]);
  assert.equal(dayTwo.住宿状态[0], "有住宿");
  assert.equal(dayTwo.核算城市, "上海");
  assert.equal(exception.length, 1);
  assert.deepEqual(exception[0].fields.异常类型, ["E09"]);
  assert.deepEqual(exception[0].fields.关联差旅行程, [{ id: "recT1" }]);
  // 历史补录异常若曾被旧版本复制到当前任务，只保留审计记录并隔离为无需处理。
  exception.push({
    id: "recCopiedHistoricalE11",
    fields: {
      计算任务: [{ id: "recTask" }],
      异常来源: ["酒店账单"],
      异常类型: ["E11"],
      来源业务编号: "old-bill",
      异常日期: "2026-12-02",
      异常说明: "历史退款依据不足",
      处理状态: ["待处理"],
      关联酒店行程: [],
      关联差旅行程: [],
    },
  });
  task.当前执行阶段 = ["04 行程关联"];
  const quarantined = await main({ ...args, apply: true });
  assert.equal(quarantined.write_plan.exception.update, 1);
  assert.equal(
    exception.find((row) => row.id === "recCopiedHistoricalE11").fields
      .处理状态[0],
    "无需处理",
  );
  assert.match(
    exception.find((row) => row.id === "recCopiedHistoricalE11").fields
      .异常说明,
    /历史补录异常保留在原补录任务/,
  );
  task.当前执行阶段 = ["04 行程关联"];
  // 旧异常与换行后的行程仍按同一业务键防重，单张编号能定位合并行。
  travel[0].fields.申请编号 = "A-002&A-001";
  const legacy = await main(args);
  assert.equal(legacy.write_plan.exception.create, 0);
  travel[0].fields.申请编号 = "A-002\nA-001";
  const currentCopy = {
    id: "recCopy",
    fields: { ...clone(carried.fields), 计算任务: [{ id: "recTask" }] },
  };
  hotel.push(currentCopy);
  const duplicate = await main(args);
  assert.equal(duplicate.carried_hotel_count, 0);
  assert.equal(duplicate.write_plan.exception.create, 0);
  // 提前一天只有原段生效，不能把补充单的城市提前用于匹配。
  hotel[0].fields.酒店城市 = "上海";
  const wrongCity = await main(args);
  assert.equal(wrongCity.write_plan.exception.create, 1);
  // 失去依据的旧行程冲突不能静默带入下一阶段，也不自动删除。
  exception.push({
    id: "recStale",
    fields: {
      ...clone(exception[0].fields),
      异常类型: ["E07"],
      来源业务编号: "stale",
    },
  });
  await assert.rejects(main(args), /差旅异常记录表有旧行无法匹配/);
  exception.pop();
  // 单独构造完全在期前的晚到行程，不能因为整趟审批在期前就漏算住宿。
  daily.length = 0;
  hotel.length = 1;
  exception.length = 0;
  Object.assign(hotel[0].fields, {
    酒店城市: "北京",
    原入住日期: "2026-11-29",
    原离店日期: "2026-11-30",
    有效住宿日期明细: "2026-11-29",
  });
  Object.assign(travel[0].fields, {
    申请编号: "A-001",
    开始时间: "2026-11-27",
    结束时间: "2026-11-30",
  });
  const lateSource = { ...original, start: "2026-11-27", end: "2026-11-30" };
  bindSources(travel[0].fields, [lateSource]);
  // 模拟 03 写入的同行异常，确认 04 按来源补链接，不重置人工状态或新增同类异常。
  travel.push({
    id: "recCompanion",
    fields: {
      ...clone(travel[0].fields),
      申请编号: "A-006\r\nA-005",
      同行人: "己",
    },
  });
  bindSources(travel[1].fields, [
    { ...lateSource, number: "A-006", recordId: "recSix" },
    { ...lateSource, number: "A-005", recordId: "recFive" },
  ]);
  exception.push({
    id: "recCompanionIssue",
    fields: {
      计算任务: [{ id: "recTask" }],
      异常类型: ["E05"],
      异常来源: ["差旅审批"],
      处理状态: ["已处理"],
      来源业务编号: "A-006&A-005",
      异常日期: "2026-11-29",
      异常说明: "同行人待核对",
    },
  });
  // 整段审批只产生凭证对应的一夜。
  const late = await main({ ...args, apply: true });
  assert.equal(late.daily_count, 1);
  assert.equal(late.exception_count, 1);
  assert.equal(daily[0].fields.核算日期.slice(0, 10), "2026-11-29");
  assert.equal(daily[0].fields.住宿状态[0], "有住宿");
  assert.match(daily[0].fields.核算说明, /晚到/);
  assert.deepEqual(exception[0].fields.关联差旅行程, [{ id: "recCompanion" }]);
  assert.deepEqual(exception[0].fields.处理状态, ["已处理"]);
  // 同一份凭证如已有历史日明细，则本期只登记核实事项，不再创建一份人日。
  task.当前执行阶段 = ["04 行程关联"];
  daily[0].fields.计算任务 = [{ id: "recPrevious" }];
  const previous = clone(daily[0]);
  const repeated = await main({ ...args, apply: true });
  assert.equal(repeated.daily_count, 0);
  assert.equal(repeated.write_plan.exception.create, 1);
  assert.deepEqual(daily, [previous]);
  assert.match(exception[1].fields.异常说明, /历史任务/);
  assert.deepEqual(exception[1].fields.关联酒店行程, [{ id: "recH1" }]);

  // 下列各组独立模拟新的 03 交接，不复用旧日明细、人员配置或历史任务。
  tables.tblTask.rows.length = 1;
  /** 每轮恢复一名员工、一个过夜分段、一笔匹配住宿；只在本地重置模拟表。 */
  function resetCase(policy = {}, origin = "西安", destination = "上海") {
    // 使用一晚加返程日，便于验证返程不报 E09。
    const leg = {
      ...original,
      number: "000123",
      start: "2026-12-05",
      end: "2026-12-06",
      origin,
      destination,
    };
    task.当前执行阶段 = ["04 行程关联"];
    daily.length = exception.length = 0;
    people.splice(0, people.length, {
      id: "recP1",
      fields: { 人员: "甲", 成本中心名称: centers[0], ...policy },
    });
    // 原审批直接由分段重建，防止前一测试的关联污染本轮。
    const fields = {
      申请编号: leg.number,
      出差人: "甲",
      成本中心: centers[0],
      出发城市: origin,
      目的城市: destination,
      计算任务: [{ id: args.record_id }],
      行程段序号: 1,
      开始时间: leg.start,
      结束时间: leg.end,
    };
    travel.splice(0, travel.length, { id: "recT1", fields });
    bindSources(fields, [leg]);
    hotel.splice(0, hotel.length, {
      id: "recH1",
      fields: {
        订单号: "订单",
        "来源账单 ID": "bill-1",
        入住人: "甲",
        成本中心: centers[0],
        酒店城市: "上海",
        计算任务: [{ id: args.record_id }],
        预订日期: "2026-12-02 13:00:00",
        审批单号: leg.number,
        原入住日期: leg.start,
        原离店日期: leg.end,
        有效住宿日期明细: leg.start,
        退款处理结果: ["无退款"],
      },
    });
    return leg;
  }
  /** 从单笔模拟中读取实际写后的异常，不使用日志或预检计数代替字段核对。 */
  function issue(code) {
    return exception.find((row) => row.fields.异常类型[0] === code)?.fields;
  }
  // 以服务端完整秒值区分切换点；缺号且没有审批时不得依据住宿日期生成人日。
  for (const [time, expected] of [
    ["2026-12-02 12:59:59", /启用前订单.*财务.*起止日期/],
    ["2026-12-02 13:00:00", /启用后订单.*同步/],
    ["2026-12-02 13:00:01", /启用后订单/],
    ["2026-12-02T04:59:59Z", /启用前订单/],
    [null, /预订时间缺失或无效/],
    ["2026-12-02", /预订时间缺失或无效/],
  ]) {
    resetCase();
    travel.length = 0;
    Object.assign(hotel[0].fields, { 审批单号: null, 预订日期: time });
    const result = await main({ ...args, apply: true });
    assert.equal(result.daily_count, 0);
    assert.equal(result.match_issue_counts.E04, 1);
    assert.match(issue("E04").异常说明, expected);
    assert.deepEqual(issue("E04").处理状态, ["待处理"]);
  }
  // 替换同批配置中的时间、移动键位置并用数组入参，排除脚本暗藏固定分界值。
  resetCase();
  travel.length = 0;
  const shifted = [
    ...resourcePairs,
    ["差旅审批 start_time", "2026-12-02 13:00:01"],
  ];
  await main({
    ...args,
    apply: true,
    config_keys: shifted.map(([key]) => key),
    config_values: shifted.map(([, value]) => value),
  });
  assert.match(issue("E04").异常说明, /启用前订单/);
  // 已有编号缺失不能借用同人、同城且日期一致的审批；关联冲突不得再报 E09。
  resetCase();
  hotel[0].fields.审批单号 = "123";
  await main({ ...args, apply: true });
  assert.match(issue("E04").异常说明, /未改配其他审批/);
  assert.equal(hotel[0].fields.关联差旅行程, undefined);
  assert.equal(issue("E09"), undefined);
  // 原单与补充单同日不同城：只能按第二个编号的实际分段匹配，不能借用首项城市。
  for (const [number, matched] of [
    ["000123", true],
    ["000456", false],
  ]) {
    const leg = resetCase();
    const extra = {
      ...leg,
      number: "000456",
      recordId: "recOther",
      destination: "北京",
    };
    travel[0].fields.申请编号 = `${extra.number}\n${leg.number}`;
    bindSources(travel[0].fields, [extra, leg]);
    hotel[0].fields.审批单号 = number;
    await main({ ...args, apply: true });
    if (matched) {
      assert.deepEqual(hotel[0].fields.关联差旅行程, [{ id: "recT1" }]);
      assert.match(daily[0].fields.核算说明, /审批单号精确匹配/);
    } else {
      assert.match(issue("E07").异常说明, /指定审批.*不匹配/);
      assert.equal(hotel[0].fields.关联差旅行程, undefined);
    }
  }
  // 日期越界且存在其他同城审批时不允许改配；指向他人的号码也不能回退。
  for (const mismatch of ["日期", "人员"]) {
    const leg = resetCase();
    const other = { ...leg, number: "123456", recordId: "recWrong" };
    const fields = { ...clone(travel[0].fields), 申请编号: other.number };
    if (mismatch === "日期") other.start = fields.开始时间 = "2026-12-06";
    else {
      fields.出差人 = "乙";
      people.push({
        id: "recP2",
        fields: { 人员: "乙", 成本中心名称: centers[0] },
      });
    }
    bindSources(fields, [other]);
    travel.push({ id: "recOtherTrip", fields });
    hotel[0].fields.审批单号 = other.number;
    await main({ ...args, apply: true });
    assert.match(
      issue("E07").异常说明,
      mismatch === "日期" ? /不覆盖/ : /出差人或成本中心/,
    );
    assert.equal(hotel[0].fields.关联差旅行程, undefined);
  }
  // 多个同城行程时，显式编号精确选中；无号只能停在冲突，不能任选第一项。
  for (const number of ["000123", null]) {
    const leg = resetCase();
    const other = { ...leg, number: "000999", recordId: "recOther" };
    const fields = { ...clone(travel[0].fields), 申请编号: other.number };
    bindSources(fields, [other]);
    travel.push({ id: "recOtherTrip", fields });
    hotel[0].fields.审批单号 = number;
    await main({ ...args, apply: true });
    if (number)
      assert.deepEqual(hotel[0].fields.关联差旅行程, [{ id: "recT1" }]);
    else assert.equal(issue("E07").关联差旅行程.length, 2);
  }
  // 同一人只有一个匹配时可无号回退，命中路径和直辖市的标准市名。
  resetCase({}, "中国/陕西省/西安市", "中国/上海市/浦东新区");
  hotel[0].fields.审批单号 = null;
  await main({ ...args, apply: true });
  assert.match(daily[0].fields.核算说明, /无号.*唯一匹配/);
  // 人员待遇来自配置，不因姓名改变。无酒店时只对仍需证据的实际缺夜报 E09。
  const excluded = { 伙食补贴: ["不予补助"], 是否需要住宿凭证: ["无需"] };
  const bases = {
    ...excluded,
    适用规则: ["双BASE地"],
    "BASE 地": [{ name: "上海" }, { name: "西安" }],
  };
  const assigned = {
    ...excluded,
    适用规则: ["外派人员"],
    特殊出发城市: ["西安"],
    特殊目的城市: ["上海"],
  };
  const route = { ...assigned, 适用规则: ["指定路线"], 伙食补贴: ["正常核算"] };
  for (const [policy, origin, destination, note, needsHotel] of [
    [
      { "BASE 地": ["上海"], 特殊出发城市: ["西安"] },
      "西安",
      "上海",
      /标准规则/,
      true,
    ],
    [
      { ...excluded, 适用规则: ["全程特殊"] },
      "西安",
      "北京",
      /全程特殊.*伙食不予补助（0）.*无需住宿凭证/,
      false,
    ],
    [bases, "上海", "西安市", /双BASE地.*命中/, false],
    [bases, "西安", "北京", /双BASE地.*未命中/, true],
    [assigned, "西安", "上海", /外派人员.*命中/, false],
    [assigned, "上海", "西安", /外派人员.*命中/, false],
    [assigned, "上海", "成都", /外派人员.*未命中/, true],
    [
      route,
      "西安",
      "上海",
      /指定路线.*西安→上海.*伙食正常核算.*无需住宿凭证/,
      false,
    ],
    [route, "上海", "西安", /指定路线.*未命中/, true],
    [route, "西安", "广州", /指定路线.*未命中/, true],
  ]) {
    resetCase(policy, origin, destination);
    hotel.length = 0;
    const result = await main({ ...args, apply: true });
    assert.equal(result.match_issue_counts.E09, needsHotel ? 1 : 0);
    assert.equal(result.exception_count, needsHotel ? 1 : 0);
    assert.match(daily[0].fields.核算说明, note);
    assert.equal(daily[1].fields.住宿状态[0], "无需住宿");
    assert.ok(!("建议住宿补助" in daily[0].fields));
    if (needsHotel) assert.match(issue("E09").异常说明, /2026-12-05/);
  }
  // 伙食不补且免凭证时保留 E04 事实，不新增补证待办，也不虚构人日。
  resetCase(bases);
  travel.length = 0;
  await main({ ...args, apply: true });
  assert.deepEqual(issue("E04").处理状态, ["无需处理"]);
  assert.match(issue("E04").异常说明, /启用后订单.*无需补证/);
  assert.equal(daily.length, 0);
  // 老版 E04 免证事实未变时保留原说明，不沿用审批时间或人员变化前的结论。
  issue("E04").异常说明 = issue("E04").异常说明.replace("伙食不予补助", "伙食、住宿均不予补助");
  task.当前执行阶段 = ["04 行程关联"];
  await main({ ...args, apply: true });
  assert.match(issue("E04").异常说明, /伙食、住宿均不予补助/);
  // 事实变化时不得沿用旧人工状态，也不得改写结论、附件或已经核定的值。
  task.当前执行阶段 = ["04 行程关联"];
  Object.assign(issue("E04"), {
    处理状态: ["已处理"],
    处理结论: "已复核",
    补充证明: ["模拟凭据"],
  });
  const reviewed = clone(exception);
  people[0].fields.是否需要住宿凭证 = ["需要"];
  await assert.rejects(main(args), /异常依据变化/);
  assert.deepEqual(exception, reviewed);
  // 缺项、多选冲突、双地不足和路线错误不得回退到标准或零，也不重复开缺夜待办。
  for (const policy of [
    { ...route, 伙食补贴: [] },
    { ...assigned, 特殊目的城市: null },
    { ...bases, "BASE 地": ["西安"] },
    { ...route, 特殊目的城市: ["西安"] },
    { ...route, 是否需要住宿凭证: ["需要", "无需"] },
    { ...bases, 特殊目的城市: ["上海"] },
  ]) {
    resetCase(policy);
    hotel.length = 0;
    const result = await main({ ...args, apply: true });
    assert.ok(result.match_issue_counts.E12 > 0);
    assert.equal(result.match_issue_counts.E09, 0);
    assert.match(daily[0].fields.核算说明, /待核实.*金额留空/);
    assert.deepEqual(issue("E12").涉及人员, [{ id: "recP1" }]);
  }
  // 有依据的旧缺夜也不能直接删除，先待财务确认留痕路径。
  resetCase();
  const savedHotel = hotel.pop();
  await main({ ...args, apply: true });
  task.当前执行阶段 = ["04 行程关联"];
  hotel.push(savedHotel);
  await assert.rejects(main(args), /旧行无法匹配/);
  assert.equal(issue("E09").处理状态[0], "待处理");
  // 真实格式的当期原件保留前导零和预订秒值；02 漏写、截断时禁止降级成缺号匹配。
  resetCase();
  await configureArchive(false, true);
  hotel[0].fields.订单号 = "0124";
  assert.equal((await main(args)).match_issue_counts.E04, 0);
  hotel[0].fields.审批单号 = null;
  await assert.rejects(main(args), /审批单号或预订时间与原件不一致/);
  Object.assign(hotel[0].fields, {
    审批单号: "000123",
    预订日期: "2026-12-02 12:59:59",
  });
  await assert.rejects(main(args), /审批单号或预订时间与原件不一致/);
  hotel.length = 0;
  await assert.rejects(main(args), /原件不一致/);
  assert.equal(daily.length + exception.length, 0);
  console.log(
    "04 新规则通过：启用秒边界、编号与分段、人员待遇、E04/E07/E09/E12 及人工结论保护",
  );
  console.log(
    "04 模拟通过：跨期复用、未来留存、分段合并、异常来源和双链接、空关联、回读防重及旧运行保护",
  );
}

// 默认执行本地合成验证，不连接飞书，不修改线上数据。
if (require.main === module) {
  verify().catch((error) => {
    console.error(`04 合成验证失败：${error.message}`);
    process.exitCode = 1;
  });
} else module.exports = verify;
