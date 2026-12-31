module.exports = async function main(args) {
  const started = Date.now();
  const SOURCE = Object.freeze({
    base_token: "BzvsbannMaJFnQs6AQFc4f4snOh",
    config_table_id: "tblBUbWW8Mr5rzCg",
    approval_table_id: "tblV3Ddr6hy9x2Ol",
    cost_center_table_id: "tblfkeZBwaGAxUxl",
    cost_center_view_id: "vewgSjRwCp",
  });
  // 只读探测从已授权的 12 月首日开始。
  const FROM = "2026-12-01";
  // 含月末当日；日常工作流另由各自的 period_through 绑定。
  const THROUGH = "2026-12-31";
  const EXPECTED_CENTERS = [
    "西安初创空间科技孵化器有限公司",
    "西安中科光机投资控股有限公司",
    "西安中科曲率引擎科技空间有限公司",
    "西安追光硬科技创业投资管理有限公司",
    "中科硬科技产业发展（北京）有限公司",
    "上海光速曲擎科技发展有限公司",
  ];

  class VerificationError extends Error {}

  function check(condition, message) {
    if (!condition) throw new VerificationError(message);
  }

  function validateArgs() {
    check(
      args && typeof args === "object" && !Array.isArray(args),
      "args 必须为对象",
    );
    check(
      Object.keys(args).length,
      "args 为空，请填写 IDE 右下方「调试参数」中的 args 对象",
    );
    for (const key of [
      "base_token",
      "config_table_id",
      "cost_center_table_id",
      "cost_center_view_id",
    ]) {
      check(
        typeof args[key] === "string" && args[key].trim(),
        `缺少参数：args.${key}`,
      );
      check(
        args[key] === SOURCE[key],
        `非授权数据源：args.${key} 与指定标识不一致`,
      );
    }
    for (const key of ["record_id", "run_id"]) {
      check(
        typeof args[key] === "string" && /^[\w.-]{1,80}$/.test(args[key]),
        `参数无效：${key}`,
      );
    }
    const mode = args.mode ?? "params";
    if (mode === "approvals" || mode === "approvals-cli") {
      check(
        args.approval_table_id === SOURCE.approval_table_id,
        "非授权审批表",
      );
    } else {
      check(mode === "params" || mode === "hotel", "未知验证模式");
    }
    if (mode === "approvals" || mode === "hotel") {
      check(
        typeof args.access_token === "string" ||
          typeof args.readWithCli === "function",
        "当前模式需要安全访问令牌或本地只读读取器",
      );
    } else if (mode !== "approvals-cli") {
      check(
        args.access_token == null && args.readWithCli == null,
        "当前验证模式不需要访问令牌或读取器",
      );
    }
    return mode;
  }

  function normalize(value) {
    return typeof value === "string"
      ? value.normalize("NFKC").replace(/\s+/g, "")
      : "";
  }

  function businessDate(value, source) {
    const format =
      /^(\d{4}-\d{2}-\d{2})(?:\s+(?:上午|下午|(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?))?$/;
    const match = typeof value === "string" && value.trim().match(format);
    check(match, `${source}日期格式无效`);
    const date = match[1];
    const timestamp = Date.parse(`${date}T00:00:00Z`);
    check(
      Number.isFinite(timestamp) &&
        new Date(timestamp).toISOString().startsWith(date),
      `${source}日期无效`,
    );
    return date;
  }

  function counters(centerNames, initial) {
    return new Map(
      centerNames.map((name) => [normalize(name), { ...initial }]),
    );
  }

  function summarize(byCenter, centerNames) {
    const totals = {};
    for (const counts of byCenter.values()) {
      for (const [key, count] of Object.entries(counts))
        totals[key] = (totals[key] ?? 0) + count;
    }
    const groups = centerNames.map((name, index) => ({
      center: `C${String(index + 1).padStart(2, "0")}`,
      centerName: name,
      ...byCenter.get(normalize(name)),
    }));
    return { totals, byCenter: groups };
  }

  async function readCostCenters(get) {
    const tablePath = `/open-apis/base/v3/bases/${args.base_token}/tables/${args.cost_center_table_id}`;
    const centerField = "fldFyLyZ2J";
    const field = await get(`${tablePath}/fields/${centerField}`, {});
    check(
      field &&
        field.id === centerField &&
        field.name === "成本中心名称" &&
        field.type === "lookup",
      "成本中心来源字段结构异常",
    );

    const names = [];
    const seen = new Set();
    let offset = 0;
    let revision;
    while (true) {
      const page = await get(`${tablePath}/records`, {
        view_id: args.cost_center_view_id,
        field_id: [centerField],
        offset,
        limit: 100,
      });
      check(
        page &&
          Array.isArray(page.data) &&
          Array.isArray(page.record_id_list) &&
          page.data.length === page.record_id_list.length &&
          typeof page.has_more === "boolean",
        "成本中心来源分页结构异常",
      );
      if (revision == null) revision = page.rev;
      check(
        Number.isSafeInteger(revision) && revision === page.rev,
        "成本中心来源在分页中发生变化，请重新查询",
      );
      check(
        Array.isArray(page.field_id_list) &&
          page.field_id_list.length === 1 &&
          page.field_id_list[0] === centerField,
        "成本中心来源返回字段不符",
      );
      for (const row of page.data) {
        check(
          Array.isArray(row) &&
            row.length === 1 &&
            typeof row[0] === "string" &&
            row[0].trim(),
          "成本中心来源存在空值或非文本值",
        );
        const name = row[0].trim();
        const key = normalize(name);
        check(!seen.has(key), `成本中心来源存在重复主体：${name}`);
        seen.add(key);
        names.push(name);
      }
      offset += page.data.length;
      if (!page.has_more) break;
      check(page.data.length > 0, "成本中心来源分页中断");
    }

    check(
      names.length === EXPECTED_CENTERS.length,
      "成本中心来源数量不符合开发范围",
    );
    const expected = new Set(EXPECTED_CENTERS.map(normalize));
    check(
      names.every((name) => expected.has(normalize(name))) &&
        EXPECTED_CENTERS.every((name) => seen.has(normalize(name))),
      "成本中心来源超出或缺少开发范围",
    );
    return names;
  }

  async function verifyHotel(buffer, centerNames) {
    check(buffer && buffer.length, "缺少酒店工作簿内容");
    const ExcelJS = require("exceljs");
    const book = new ExcelJS.Workbook();
    await book.xlsx.load(buffer);
    const sheet = book.getWorksheet("国内酒店记账数据");
    check(sheet, "未找到国内酒店记账数据工作表");
    const columns = new Map();
    sheet.getRow(3).eachCell((cell, index) => {
      const name = normalize(cell.text).toLowerCase();
      check(!columns.has(name), "酒店账单表头重复");
      columns.set(name, index);
    });
    for (const name of [
      "成本中心",
      "入账时间",
      "账单id",
      "订单号",
      "费用类型",
      "入住日期",
      "离店日期",
    ]) {
      check(columns.has(name), `酒店账单缺少列：${name}`);
    }

    const byCenter = counters(centerNames, {
      bills: 0,
      bookings: 0,
      fees: 0,
      refunds: 0,
      intersectingBookings: 0,
    });
    const billIds = new Set();
    sheet.eachRow((row, number) => {
      if (number < 4) return;
      const value = (name) => row.getCell(columns.get(name)).value;
      const center = byCenter.get(normalize(value("成本中心")));
      if (!center) return;
      const source = `酒店第 ${number} 行：`;
      const posted = businessDate(value("入账时间"), source);
      if (posted < FROM || posted > THROUGH) return;
      const bill = value("账单id");
      const order = value("订单号");
      check(
        Number.isSafeInteger(bill) || (typeof bill === "string" && bill.trim()),
        `${source}账单 ID 缺失或精度异常`,
      );
      check(
        typeof order === "string" && /^\d+$/.test(order.trim()),
        `${source}订单号必须为数字文本`,
      );
      const id = String(bill).trim();
      check(!billIds.has(id), `${source}账单 ID 重复，需核查`);
      billIds.add(id);
      center.bills++;
      switch (value("费用类型")) {
        case "酒店预订": {
          const arrival = businessDate(value("入住日期"), source);
          const departure = businessDate(value("离店日期"), source);
          check(departure > arrival, `${source}住宿区间异常`);
          center.bookings++;
          if (arrival <= THROUGH && departure > FROM)
            center.intersectingBookings++;
          break;
        }
        case "酒店预订服务费":
          center.fees++;
          break;
        case "酒店退款":
          center.refunds++;
          break;
        default:
          throw new VerificationError(`${source}未知费用类型`);
      }
    });
    return summarize(byCenter, centerNames);
  }

  function feishuReader(token) {
    check(
      typeof token === "string" && /^\S+$/.test(token),
      "缺少有效的飞书访问令牌，请检查受保护的授权参数",
    );
    const axios = require("axios");
    return async function get(path, params) {
      const query = Object.entries(params)
        .flatMap(([key, value]) =>
          [value].flat().map((part) => `${key}=${encodeURIComponent(part)}`),
        )
        .join("&");
      const url = `https://open.feishu.cn${path}${query ? `?${query}` : ""}`;
      for (let attempt = 0; ; attempt++) {
        let response;
        try {
          response = await axios.get(url, {
            headers: { Authorization: `Bearer ${token}` },
            timeout: 10000,
            maxRedirects: 0,
            validateStatus: () => true,
          });
        } catch (error) {
          check(
            ["ECONNABORTED", "ETIMEDOUT", "ECONNRESET"].includes(error.code),
            "审批查询连接失败",
          );
        }
        if (response && response.status !== 429 && response.status < 500) {
          const { status, data } = response;
          const code = data && data.code;
          check(
            status === 200 && code === 0,
            `审批查询失败，HTTP ${status}，飞书错误码：${Number.isInteger(code) ? code : "未知"}`,
          );
          return data.data;
        }
        check(attempt < 2, "审批查询超时、限流或服务不可用");
        await new Promise((resolve) => setTimeout(resolve, 500 * 2 ** attempt));
      }
    };
  }

  function countItinerary(text, center) {
    const legs = text
      .normalize("NFKC")
      .trim()
      .split(/;\s*(?=开始时间:)|;[ \t]*\r?\n\s*/);
    let hits = 0;
    for (const leg of legs) {
      const dates = leg.match(/^开始时间:([^|]+)\|\s*结束时间:([^|]+)(?:\||$)/);
      check(
        dates && leg.match(/(?:开始|结束)时间:/g).length === 2,
        "审批行程分段格式异常",
      );
      const start = businessDate(dates[1], "审批开始");
      const end = businessDate(dates[2], "审批结束");
      check(start <= end, "审批行程日期倒置");
      if (start > THROUGH || end < FROM) continue;
      hits++;
      if (start < FROM || end > THROUGH) center.crossingLegs++;
    }
    if (hits === 0) return;
    center.records++;
    center.legs += hits;
    if (legs.length > 1) center.multiLegRecords++;
  }

  async function verifyApprovals(get, centerNames) {
    const TABLE_PATH = `/open-apis/base/v3/bases/${args.base_token}/tables/${args.approval_table_id}`;
    const CENTER_FIELD = "fldtBTwcQv";
    // 与 03 一致按中文字段名读取范围列，不保存事由原文。
    const scopeFields = ["成本中心", "出差事由", "出差行程"];
    // 忽略整条测试审批，不区分英文大小写。
    const testReasonPattern = /测试|test|ceshi/i;
    const PAGE_SIZE = 20;
    const byCenter = counters(centerNames, {
      records: 0,
      legs: 0,
      multiLegRecords: 0,
      crossingLegs: 0,
    });
    const field = await get(`${TABLE_PATH}/fields/${CENTER_FIELD}`, {});
    check(
      field &&
        field.id === CENTER_FIELD &&
        field.name === "成本中心" &&
        field.type === "select" &&
        field.multiple === false &&
        Array.isArray(field.options),
      "成本中心单选字段结构异常",
    );
    check(
      field.options.every(
        (option) => option && typeof option.name === "string",
      ),
      "成本中心选项格式异常",
    );
    const names = field.options
      .map((option) => option.name)
      .filter((name) => byCenter.has(normalize(name)));
    check(names.length, "未匹配到指定成本中心，拒绝无条件查询");
    const filter = JSON.stringify({
      logic: "or",
      conditions: names.map((name) => [CENTER_FIELD, "==", name]),
    });
    const seen = new Set();
    let pages = 0;
    let revision;
    while (true) {
      const page = await get(`${TABLE_PATH}/records`, {
        field_id: scopeFields,
        filter,
        offset: seen.size,
        limit: PAGE_SIZE,
      });
      check(
        page &&
          Array.isArray(page.data) &&
          Array.isArray(page.record_id_list) &&
          page.data.length === page.record_id_list.length &&
          page.data.length <= PAGE_SIZE &&
          typeof page.has_more === "boolean",
        "审批分页结构异常",
      );
      check(
        page.data.length || (!pages && !page.has_more),
        "审批分页中断，未返回下一批数据",
      );
      if (!pages) revision = page.rev;
      check(
        Number.isSafeInteger(revision) && revision === page.rev,
        "审批表版本缺失或在分页中变化，请重新查询",
      );
      // 三列按返回的名称定位，不能依赖列序。
      check(
        Array.isArray(page.fields) &&
          page.fields.length === scopeFields.length &&
          scopeFields.every((name) => page.fields.includes(name)),
        "审批返回字段不符",
      );
      const [centerIndex, reasonIndex, tripIndex] = scopeFields.map((name) =>
        page.fields.indexOf(name),
      );
      for (const [index, row] of page.data.entries()) {
        const id = page.record_id_list[index];
        check(
          typeof id === "string" && id.trim() && !seen.has(id),
          "审批记录标识缺失或分页重复",
        );
        seen.add(id);
        check(
          Array.isArray(row) && row.length === scopeFields.length,
          "审批行结构异常",
        );
        const choice = row[centerIndex];
        check(
          Array.isArray(choice) && choice.length === 1,
          "成本中心单选值异常",
        );
        const center = byCenter.get(normalize(choice[0]));
        check(center, "审批查询返回了范围外的成本中心");
        // 记录已计入分页偏移，命中时仅跳过行程校验与汇总。
        const reason = row[reasonIndex];
        check(
          reason == null || typeof reason === "string",
          "审批出差事由字段格式异常",
        );
        if (reason && testReasonPattern.test(reason.normalize("NFKC")))
          continue;
        check(typeof row[tripIndex] === "string", "出差行程字段缺失或格式异常");
        countItinerary(row[tripIndex], center);
      }
      pages++;
      if (!page.has_more) break;
    }
    check(seen.size > 0, "审批查询为空，请核实数据可见性和筛选条件");
    const summary = summarize(byCenter, centerNames);
    const matched = new Set(names.map(normalize));
    const missingCenterOptions = summary.byCenter
      .filter((group) => !matched.has(normalize(group.centerName)))
      .map((group) => group.center);
    return { pages, missingCenterOptions, ...summary };
  }

  try {
    const mode = validateArgs();
    let result;
    if (mode === "hotel") {
      const get =
        typeof args.readWithCli === "function"
          ? args.readWithCli
          : feishuReader(args.access_token);
      const centerNames = await readCostCenters(get);
      result = await verifyHotel(args.hotel_buffer, centerNames);
    } else if (mode === "approvals") {
      const get = feishuReader(args.access_token);
      const centerNames = await readCostCenters(get);
      result = await verifyApprovals(get, centerNames);
    } else if (mode === "approvals-cli") {
      check(
        typeof args.readWithCli === "function",
        "approvals-cli 仅供本地入口使用",
      );
      const centerNames = await readCostCenters(args.readWithCli);
      result = await verifyApprovals(args.readWithCli, centerNames);
    }
    return {
      stage: "P1",
      mode,
      run_id: args.run_id,
      from: FROM,
      through: THROUGH,
      ...result,
      durationMs: Date.now() - started,
    };
  } catch (error) {
    if (error instanceof VerificationError) throw error;
    throw new VerificationError(
      "P1 验证失败，请检查参数格式、文件完整性与运行环境",
    );
  }
};
