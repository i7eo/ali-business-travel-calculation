// ==================== 依赖库 ====================
// Aily 环境提供的 HTTP 客户端，直接调用飞书 Base v3 接口。
const axios = require("axios");

// ==================== 静态变量 ====================

// 飞书接口固定使用受信任的域名，禁止携带授权跟随重定向。
const FEISHU_CONFIG = Object.freeze({
  baseURL: "https://open.feishu.cn",
  basePath: "/open-apis/base/v3/bases",
  timeout: 15000,
  maxRedirects: 0,
  pageSize: 100,
  viewType: "grid",
});

// 各类标识的格式约束，不包含任何实际资源标识。
const ID_PATTERNS = Object.freeze({
  base: /^[A-Za-z0-9_-]{10,100}$/,
  table: /^tbl[A-Za-z0-9]+$/,
  view: /^vew[A-Za-z0-9]+$/,
  record: /^rec[\w-]{1,80}$/,
  run: /^[\w.-]{1,80}$/,
});

// 基础数据的 Base 键名及表、视图配置键的公共后缀。
const CONFIG_KEYS = Object.freeze({
  baseToken: "多维表格 base_token",
  tableId: "table_id",
  viewId: "view_id",
});
// 报销人对照表只读取查找引用类型的成本中心名称。
const COST_CENTER_FIELDS = Object.freeze([
  { name: "成本中心名称", type: "lookup" },
]);

// 内部别名对应的表名和业务视图名；实际 ID 从同一查找节点的两列解析。
const RESOURCES = Object.freeze({
  config: ["差旅计算基础数据", "表格"],
  task: ["差旅计算任务表", "表格"],
  approval: ["阿里商旅-差旅审批", "阿里商旅-差旅审批"],
  person: ["差旅计算人员信息总表", "表格"],
  standard: ["差旅补助标准表", "表格"],
  travel: ["差旅行程明细表", "表格"],
  daily: ["差旅日明细表", "表格"],
  exception: ["差旅异常记录表", "表格"],
  cost_center: ["差旅计算报销人对照表", "表格"],
});

// 仅维护本阶段读写的中文字段名，不查询或比对任务表字段 ID。
const TASK_FIELDS = Object.freeze({
  type: "任务类型",
  from: "核算开始日期",
  through: "核算结束日期",
  year: "核算年份",
  month: "核算月份",
  attachment: "酒店账单",
  status: "任务状态",
  phase: "当前执行阶段",
  runId: "当前运行编号",
  error: "错误信息",
});

// 任务表可选类型；本次允许执行哪一种由工作流固定绑定。
const TASK_TYPES = Object.freeze(["测试", "正式"]);
// 入口动作由两个受控触发器分别绑定，不从任务表单读取。
const TASK_ACTION = Object.freeze({
  create: "create",
  recalculate: "recalculate",
});
// 任务生命周期，写入与回读使用同一套值。
const TASK_STATUS = Object.freeze({
  pending: "待计算",
  running: "计算中",
  completed: "计算完成",
  failed: "计算失败",
  confirmed: "已确认",
});
// 顺序与任务表单选值一致，禁止跳过中间阶段。
const TASK_PHASES = Object.freeze([
  "01 初始化",
  "02 酒店处理",
  "03 审批处理",
  "04 行程关联",
  "05 每日核算",
  "06 月度汇总",
]);
// 05 的阶段由脚本固定，不能通过外部参数指定。
const CURRENT_PHASE = TASK_PHASES[4];
// 只检查一份非空工作簿的元数据，不从文件名推断核算期。
const ATTACHMENT_RULES = Object.freeze({ count: 1, extension: ".xlsx" });
// 每轮均由 01 生成新编号，禁止沿用上一轮编号。
const RUN_ID_PREFIX = "run";
// 核算结果中的执行模式，默认只读预检。
const RUN_MODE = Object.freeze({ preflight: "preflight", apply: "apply" });

// 只读请求首次失败后最多再试三次，各类瞬时故障共用同一份重试次数。
const RETRY_POLICY = Object.freeze({
  method: "GET",
  maxRetries: 3,
  baseDelayMs: 500,
  jitterMs: 300,
});
// 仅对超时和连接重置等明确的瞬时网络异常重试。
const RETRYABLE_NETWORK_CODES = new Set([
  "ECONNABORTED",
  "ETIMEDOUT",
  "ECONNRESET",
]);
// 飞书业务层错误码：数据未就绪、内部错误、请求超时和短时限流。
const RETRYABLE_FEISHU_CODES = new Set([
  1254607, 1255001, 1255040, 1254290, 99991400,
]);
// 额度耗尽不是短时限流，即使返回 HTTP 429 也不重试。
const QUOTA_EXHAUSTED = 99991403;

// 人员表只取匹配和待遇判定所需的结构化字段，不解析自由文本说明。
const PERSON_COLUMNS = Object.freeze({
  人员: "user",
  成本中心名称: "lookup",
  "BASE 地": "select",
  适用规则: "select",
  伙食补贴: "select",
  是否需要住宿凭证: "select",
  特殊出发城市: "select",
  特殊目的城市: "select",
});
// 审批来源字段包含 03 生成的关联值，05 仅核实来源，不修改行程。
const TRAVEL_SOURCE_COLUMNS = Object.freeze({
  申请编号: "text",
  "原始审批记录 ID": "text",
  关联审批记录: "link",
  出差人: "text",
  成本中心: "text",
  出发城市: "text",
  目的城市: "text",
  同行人: "text",
  计算任务: "link",
  关联人员: "link",
  关联酒店行程: "link",
  行程段序号: "number",
  开始时间: "text",
  结束时间: "text",
});
// 仅按 03 已关联的记录读取分段及归属依据，不扫描整个同步表。
const APPROVAL_COLUMNS = Object.freeze({
  申请编号: "text",
  申请状态: "select",
  成本中心: "select",
  发起人: "user",
  出差事由: "text",
  出差行程: "text",
});
// 日明细由 04 建立基础事实，05 负责填写金额和补助天数。
const DAILY_COLUMNS = Object.freeze({
  计算任务: "link",
  关联人员: "link",
  关联差旅行程: "link",
  关联酒店行程: "link",
  核算日期: "datetime",
  核算城市: "text",
  核算说明: "text",
  住宿状态: "select",
  有效住宿夜数: "number",
  应补伙食天数: "number",
  日期类型: "select",
  建议伙食补贴: "number",
});
// 异常状态只在新建时初始化，旧行由财务维护。
const ISSUE_COLUMNS = Object.freeze({
  计算任务: "link",
  涉及人员: "link",
  异常来源: "select",
  关联酒店行程: "link",
  关联差旅行程: "link",
  异常类型: "select",
  来源业务编号: "text",
  异常日期: "datetime",
  异常说明: "text",
  处理状态: "select",
});
// 公开日历只接收四位年份，不允许从参数传入请求地址。
const CALENDAR_BASE =
  "https://raw.githubusercontent.com/NateScarlet/holiday-cn/master/";
// 与 Aily 直连测试相同的单次超时上限。
const CALENDAR_TIMEOUT_MS = 10000;
// 伙食按人日定额核算，不读取酒店费及城市上浮参数。
const STANDARD_COLUMNS = Object.freeze({
  适用人员: "select",
  计算单位: "select",
  费用类型: "select",
  计算方式: "select",
  标准金额: "number",
  地区类型: "select",
});

// 单批最大写入条数。
const WRITE_BATCH_SIZE = 200;
// 独立工作流以稳定前缀区分 04 的事实说明和 05 的当次试算。
const NOTE_PREFIX = "05 每日核算：";

// ==================== 工具函数 ====================

// 只允许此类型携带脱敏后的业务说明，底层异常不直接记录或返回给工作流。
class InitializationError extends Error {}

/**
 * 从 args 中读取非空文本参数。
 * @param {Object} args 当前工作流的参数对象。
 * @param {string} name 参数名称。
 * @returns {string} 去除首尾空白后的参数值。
 */
function requireText(args, name) {
  // 读取当前参数值并检查参数类型。
  const value = args[name];
  if (typeof value !== "string" || !value.trim())
    throw new InitializationError(`缺少参数 args.${name}`);
  return value.trim();
}

/**
 * 仅允许格式正确的标识参与接口路径拼接，实际归属由基础数据及表、视图元数据核对。
 * @param {Object} args 当前工作流的参数对象。
 * @param {string} name 参数名。
 * @param {RegExp} pattern 当前标识允许的格式。
 * @returns {string} 已去除首尾空白的标识。
 */
function requireId(args, name, pattern) {
  // 读取待校验的资源标识。
  const value = requireText(args, name);
  if (!pattern.test(value))
    throw new InitializationError(`args.${name} 格式无效`);
  return value;
}

/**
 * 将飞书单选、人员或普通值转换成单一值。
 * @param {*} value 飞书字段原始值。
 * @returns {*} 归一化后的单一值。
 */
function scalar(value) {
  // 处理飞书单选或多选字段返回的数组结构。
  if (Array.isArray(value)) return value.length ? scalar(value[0]) : null;
  // 处理飞书人员、关联等对象中的展示名称。
  if (value && typeof value === "object" && typeof value.name === "string")
    return value.name;
  // 保留普通值，空值统一为 null。
  return value == null ? null : value;
}

/**
 * 归一化文本，便于成本中心名称进行稳定比较。
 * @param {*} value 待归一化的值。
 * @returns {string} 去除空白并完成全半角归一化的文本。
 */
function normalize(value) {
  // 非文本值不能作为成本中心名称参与匹配。
  return typeof value === "string"
    ? value.normalize("NFKC").replace(/\s+/g, "")
    : "";
}

/**
 * 从工作流固定配置中读取用于核对来源视图的成本中心集合。
 * @param {Object} args 当前工作流的参数对象。
 * @returns {string[]} 已检查非空且互不重复的成本中心全名。
 */
function readExpectedCenters(args) {
  // 工作流可直接传入英文逗号分隔的全名，也兼容原有数组。
  const centers = readTextList(args, "expected_centers");
  // 禁止同一主体以空白或全半角差异重复传入。
  const keys = centers.map(normalize);
  if (new Set(keys).size !== centers.length)
    throw new InitializationError("args.expected_centers 存在重复主体");
  return centers;
}

/**
 * 提取并校验日期字段的自然日部分。
 * @param {*} value 日期原始值。
 * @param {string} name 日期字段中文名称。
 * @returns {string} YYYY-MM-DD 格式日期。
 */
function dateOnly(value, name) {
  // 将飞书日期值转换为文本，兼容带时区的 ISO 日期。
  const text = typeof value === "string" ? value : String(value ?? "");
  // 提取日期前缀并拒绝无法识别的值。
  const match = text.match(/^(\d{4}-\d{2}-\d{2})(?:T|\s|$)/);
  if (!match) throw new InitializationError(`${name}日期格式无效`);
  // 保存提取出的自然日。
  const date = match[1];
  // 使用 UTC 零点校验日期是否真实存在，避免本地时区影响。
  const timestamp = Date.parse(`${date}T00:00:00Z`);
  if (
    !Number.isFinite(timestamp) ||
    !new Date(timestamp).toISOString().startsWith(date)
  ) {
    throw new InitializationError(`${name}日期无效`);
  }
  return date;
}

/**
 * 工作流配置只接受完整自然日，不接受飞书记录中可能出现的时间后缀。
 * @param {Object} args 工作流固定绑定的参数。
 * @param {string} name 核算起止日参数名。
 * @returns {string} 校验通过的 YYYY-MM-DD 日期。
 */
function requireDate(args, name) {
  // 先确认日期真实存在，再拒绝任何时间或时区后缀。
  const value = requireText(args, name);
  if (dateOnly(value, `args.${name}`) !== value)
    throw new InitializationError(`args.${name} 必须为 YYYY-MM-DD`);
  return value;
}

/**
 * 将年月等值转换为用于比较的文本。
 * @param {*} value 原始值。
 * @returns {string} 去除首尾空白后的文本。
 */
function numberText(value) {
  // 空值保持为空文本，便于统一判断公式字段是否缺失。
  if (value == null || value === "") return "";
  return String(value).trim();
}

/**
 * 生成本次运行的唯一标识。
 * @returns {string} 运行编号。
 */
function makeRunId() {
  // 组合当前时间和随机片段，避免重复运行互相覆盖。
  return `${RUN_ID_PREFIX}-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
}

/**
 * 将查询参数编码为飞书接口需要的查询字符串。
 * @param {Object} params 查询参数对象。
 * @returns {string} 编码后的查询字符串。
 */
function queryString(params) {
  // 创建标准 URL 查询参数对象。
  const query = new URLSearchParams();
  // 遍历查询参数并兼容单值、数组值两种输入。
  for (const [key, value] of Object.entries(params)) {
    // 将当前参数值统一转换为数组。
    const values = Array.isArray(value) ? value : [value];
    // 逐个追加非空参数值。
    for (const item of values) {
      if (item != null) query.append(key, String(item));
    }
  }
  // 读取最终编码结果。
  const text = query.toString();
  return text ? `?${text}` : "";
}

// ==================== 公共函数 ====================

/** 统一解析配置列和成本中心全名列表，保留空位以便准确拒绝错误输入。 */
function readTextList(args, name) {
  // 不过滤空元素，也不单独对某一列排序或去重。
  const value = args[name];
  // 仅按英文逗号拆分文本，数组保持原行顺序。
  const items = typeof value === "string" ? value.split(",") : value;
  if (!Array.isArray(items) || !items.length)
    throw new InitializationError(
      `args.${name} 必须为非空文本数组或英文逗号分隔的文本`,
    );
  // Array.from 同时检查稀疏数组中的空位，只记录行号，不输出原文。
  return Array.from(items, (item, index) => {
    if (typeof item !== "string" || !item.trim()) {
      throw new InitializationError(
        `args.${name} 第 ${index + 1} 项必须为非空文本`,
      );
    }
    return item.trim();
  });
}

/**
 * 同一次查找的两列按行配对，再按配置名解析本阶段需要的表和视图。
 * @param {Object} args 查找节点绑定的配置列。
 * @param {Object} definitions 本阶段按运行模式选择的资源清单。
 * @returns {Object} 已校验格式的资源映射和收到的配置数量。
 */
function parseConfig(args, definitions = RESOURCES) {
  // param1 为字段名称，param2 为同批记录的字段值。
  const keys = readTextList(args, "config_keys");
  // 保持与名称列相同的行序。
  const values = readTextList(args, "config_values");
  if (keys.length !== values.length)
    throw new InitializationError("基础配置名称和值的数量不一致");
  // 禁止同名项覆盖在先配置；外部键名不拼入日志。
  const config = new Map();
  for (const [index, key] of keys.entries()) {
    if (config.has(key))
      throw new InitializationError(`基础配置第 ${index + 1} 项名称重复`);
    config.set(key, values[index]);
  }
  // 只按脚本声明的受控键名取值，不依赖 Base 或资源的行号。
  function getId(key, pattern) {
    // 资源路径拼接前拒绝缺项和类型不符的标识。
    const value = config.get(key);
    if (!value) throw new InitializationError(`基础配置缺少：${key}`);
    if (!pattern.test(value))
      throw new InitializationError(`基础配置标识格式无效：${key}`);
    return value;
  }
  // Base 只取自固定查找节点的配置行，不允许将访问令牌拼入请求路径。
  const baseToken = getId(CONFIG_KEYS.baseToken, ID_PATTERNS.base);
  if (baseToken === args.access_token?.trim()) {
    throw new InitializationError("多维表格 base_token 不能使用访问令牌");
  }
  // 仅返回本脚本声明的资源；不向业务层传递其他原始配置。
  const resources = {};
  for (const [prefix, [name, viewName]] of Object.entries(definitions)) {
    // 按实际表名取得表标识。
    const tableId = getId(`${name} ${CONFIG_KEYS.tableId}`, ID_PATTERNS.table);
    // 同表视图必须显式配置，不使用默认视图。
    const viewId = getId(`${name} ${CONFIG_KEYS.viewId}`, ID_PATTERNS.view);
    // 用配置中的 Base 构建资源路径，后续仍核对表和视图归属。
    const path = `${FEISHU_CONFIG.basePath}/${baseToken}/tables/${tableId}`;
    resources[prefix] = { name, viewName, tableId, viewId, path };
  }
  return { resources, configCount: config.size };
}

/** 为当前运行添加任务与运行编号；本地未注入 Aily 日志时使用控制台。 */
function createLogger(prefix = "") {
  // 同时兼容 Aily 注入的 logger 变量及本地全局对象，不共享任务上下文。
  const runtime = typeof logger !== "undefined" ? logger : console;
  return {
    // 正常进度和汇总只走信息日志。
    info(message) {
      runtime.info(`${prefix}${message}`);
    },
    // 仅接受脱敏后的错误描述，不传入原始异常对象。
    error(message) {
      runtime.error(`${prefix}${message}`);
    },
  };
}

/**
 * 将正常响应和 Axios 抛出的 HTTP 异常按同一规则分类，不读取原始响应消息。
 * @param {Object} response 飞书 HTTP 响应，无响应时为空。
 * @param {string} networkCode Axios 网络错误标识。
 * @returns {Object|null} 成功时返回 null，失败时返回脱敏原因及是否可重试。
 */
function classifyError(response, networkCode) {
  if (!response) {
    // 只展示已知的网络错误枚举，禁止透传底层异常文本。
    const retryable = RETRYABLE_NETWORK_CODES.has(networkCode);
    return {
      retryable,
      reason: retryable ? `网络错误 ${networkCode}` : "未收到有效响应",
    };
  }
  // HTTP 成功和业务成功必须同时成立。
  const status = response.status;
  // 兼容数字文本，不能把 null、空串或缺失的 code 转为成功码 0。
  const rawCode = response.data?.code;
  // 飞书返回的数字错误码，用于分类和脱敏日志。
  const code =
    typeof rawCode === "string" && /^\d+$/.test(rawCode)
      ? Number(rawCode)
      : rawCode;
  if (status >= 200 && status < 300 && code === 0) return null;

  // 权限不足或额度耗尽优先停止，不因 HTTP 限流而重复调用。
  const blocked = status === 401 || status === 403 || code === QUOTA_EXHAUSTED;
  // HTTP 与业务码共用一次重试决策。
  const retryable =
    !blocked &&
    (status === 429 ||
      (status >= 500 && status < 600) ||
      RETRYABLE_FEISHU_CODES.has(code));
  // 不直接输出飞书 msg，避免暴露业务数据或凭据。
  const reason = `HTTP ${Number.isInteger(status) ? status : "未知"}，飞书 code=${Number.isSafeInteger(code) ? code : "未知"}`;
  return { retryable, reason };
}

/**
 * 统一执行飞书调用，仅允许只读请求退避；写请求结果不明时绝不重放。
 * @param {Function} fn 每次调用都发起一次新的 Axios 请求。
 * @param {Object} options 方法、操作名称及本次运行的日志对象。
 * @returns {Promise<Object>} 飞书成功响应中的业务数据。
 */
async function callWithRetry(fn, { method, label, logger }) {
  // 首次请求不计入重试次数，写入操作的重试次数始终为零。
  const maxRetries =
    method === RETRY_POLICY.method ? RETRY_POLICY.maxRetries : 0;
  // 首次请求编号为 0，重试编号从 1 开始。
  for (let attempt = 0; ; attempt += 1) {
    // HTTP 响应既可能正常返回，也可能由 Axios 异常携带。
    let response;
    // 没有 HTTP 响应时使用的网络错误标识。
    let networkCode;
    try {
      response = await fn();
    } catch (error) {
      response = error?.response;
      networkCode = error?.code;
    }
    // 分类和业务异常抛出均在请求的 catch 之外，避免误把校验错误当网络故障。
    const issue = classifyError(response, networkCode);
    if (!issue) return response.data.data;
    if (!issue.retryable || attempt >= maxRetries) {
      // 终止错误交给 main 统一记录一次。
      const retries = attempt ? `，已重试 ${attempt} 次` : "";
      throw new InitializationError(`${label}失败：${issue.reason}${retries}`);
    }
    // 以 500、1000、2000 毫秒为基准，加入随机抖动以错开并发请求。
    const delayMs =
      RETRY_POLICY.baseDelayMs * 2 ** attempt +
      Math.floor(Math.random() * RETRY_POLICY.jitterMs);
    logger.error(
      `${label}：${issue.reason}，${delayMs}ms 后重试（${attempt + 1}/${maxRetries}）`,
    );
    await new Promise((resolve) => setTimeout(resolve, delayMs));
  }
}

/**
 * 为当前运行创建请求函数，不在模块级缓存凭据或任务状态。
 * @param {string} accessToken 受保护的飞书授权。
 * @param {Object} logger 已绑定任务及运行编号的日志对象。
 * @returns {Function} 按方法、接口路径、操作名称和可选请求体调用飞书。
 */
function createRequest(accessToken, logger) {
  // 仅将受控的业务操作名称传给日志，不记录 URL 或请求载荷。
  return function request(method, path, label, data) {
    // 每次重试重新发起请求，交由公共函数统一检查 HTTP 和飞书错误码。
    return callWithRetry(
      () =>
        axios.request({
          method,
          url: `${FEISHU_CONFIG.baseURL}${path}`,
          headers: { Authorization: `Bearer ${accessToken}` },
          data,
          timeout: FEISHU_CONFIG.timeout,
          maxRedirects: FEISHU_CONFIG.maxRedirects,
          validateStatus: () => true,
        }),
      { method, label, logger },
    );
  };
}

/**
 * 核对资源归属，不读取任务字段定义或过程表业务数据。
 * @param {Function} request 本次运行专用的飞书请求函数。
 * @param {Object} resource 从入参解析的一张表及其视图。
 */
async function checkResource(request, resource) {
  // 先确认该标识在本 Base 中对应的表名。
  const table = await request("GET", resource.path, `核对${resource.name}`);
  if (!table || table.id !== resource.tableId || table.name !== resource.name) {
    throw new InitializationError(`${resource.name} 与实际表不符`);
  }
  // 在该表下精确查询业务视图，拒绝表单或分类视图。
  const view = await request(
    "GET",
    `${resource.path}/views/${resource.viewId}`,
    `核对${resource.name}视图`,
  );
  if (
    !view ||
    view.id !== resource.viewId ||
    view.name !== resource.viewName ||
    view.type !== FEISHU_CONFIG.viewType
  ) {
    throw new InitializationError(
      `${resource.name} 的视图不是「${resource.viewName}」`,
    );
  }
}

/**
 * 分页读取指定视图的中文列，列顺序可以变化，版本变化时停止。
 * @param {Function} request 本次运行专用的飞书请求函数。
 * @param {Object} resource 已核对的业务表和视图。
 * @param {{name: string, type?: string}[]} columns 业务方指定的列名和可选字段类型。
 * @param {Object} [options] 可指定服务端筛选 filter；withId 为真时同时保留记录标识。
 * @returns {Promise<Array>} 默认返回记录矩阵；带标识时返回按列名映射的记录。
 */
async function readRows(request, resource, columns, options = {}) {
  // 接口只接收列名，类型约束用于逐页核对返回结果。
  const names = columns.map((column) => column.name);
  // 仅在当前调用中保存需要的列。
  const rows = [];
  // 记录 ID 用于识别重复分页，不用于匹配业务字段。
  const seen = new Set();
  // 第一页版本号用于判断翻页期间数据是否发生变化。
  let revision;
  while (true) {
    // Base v3 的 field_id 查询参数支持直接传中文字段名。
    const query = queryString({
      view_id: resource.viewId,
      field_id: names,
      offset: rows.length,
      limit: FEISHU_CONFIG.pageSize,
      filter: options.filter && JSON.stringify(options.filter),
    });
    // 当前页包含列名、行矩阵、记录标识及版本号。
    const page = await request(
      "GET",
      `${resource.path}/records${query}`,
      `读取${resource.name}`,
    );
    if (
      !page ||
      !Array.isArray(page.data) ||
      !Array.isArray(page.fields) ||
      !Array.isArray(page.record_id_list) ||
      page.record_id_list.length !== page.data.length ||
      typeof page.has_more !== "boolean" ||
      (page.has_more && !page.data.length)
    ) {
      throw new InitializationError(`${resource.name} 分页数据不完整`);
    }
    if (revision == null) revision = page.rev;
    if (!Number.isSafeInteger(revision) || revision !== page.rev)
      throw new InitializationError(`${resource.name} 分页版本异常`);
    // 按每页实际字段名称定位，不依赖字段 ID 或固定列序。
    const indexes = names.map((name) => page.fields.indexOf(name));
    if (page.fields.length !== columns.length || indexes.includes(-1))
      throw new InitializationError(`${resource.name} 返回列不符`);
    // 类型跟随返回列的实际位置，不在公共分页逻辑中判断具体业务字段。
    for (const [index, column] of columns.entries()) {
      if (
        column.type &&
        page.field_type_list?.[indexes[index]] !== column.type
      ) {
        throw new InitializationError(
          `${resource.name} 的${column.name}字段类型异常`,
        );
      }
    }
    // 按请求顺序收集每行的业务值。
    for (const [index, row] of page.data.entries()) {
      // 当前记录的唯一标识。
      const id = page.record_id_list[index];
      if (!id || seen.has(id))
        throw new InitializationError(`${resource.name} 记录标识缺失或重复`);
      seen.add(id);
      if (!Array.isArray(row) || row.length !== columns.length)
        throw new InitializationError(`${resource.name} 行结构异常`);
      if (options.withId) {
        // 业务防重需要原记录标识，不能将字段值或行号当成记录标识。
        if (typeof id !== "string" || !ID_PATTERNS.record.test(id))
          throw new InitializationError("记录标识格式无效");
        rows.push({
          id,
          fields: Object.fromEntries(
            names.map((name, index) => [name, row[indexes[index]]]),
          ),
        });
      } else {
        rows.push(indexes.map((position) => row[position]));
      }
    }
    if (!page.has_more) return rows;
  }
}

/** 按记录 ID 精确读取当前任务；不下载附件。 */
async function readTask(request, path) {
  // 任务详情使用中文列名，工作流只传记录标识。
  const data = await request("GET", path, "读取任务记录");
  if (!data || !data.record)
    throw new InitializationError("任务记录不存在或不可读");
  return data.record;
}

/** 各阶段共用的业务范围校验，不能以任务记录本身代替受控配置。 */
function validateTaskScope(record, input) {
  // 任务类型和起止日都必须与工作流绑定值一致。
  const taskType = scalar(record[TASK_FIELDS.type]);
  if (taskType !== input.expectedTaskType)
    throw new InitializationError("任务类型与运行环境不一致");
  // 只取来源自然日，避免时区变化导致日期偏移。
  const from = dateOnly(record[TASK_FIELDS.from], "任务核算开始");
  // 截止日包含当天。
  const through = dateOnly(record[TASK_FIELDS.through], "任务核算结束");
  if (from !== input.periodFrom || through !== input.periodThrough)
    throw new InitializationError("任务核算日期与运行环境不一致");
  // 核对公式年份，月度冲突筛选沿用来源公式值。
  const year = numberText(scalar(record[TASK_FIELDS.year]));
  // 月份兼容一位或两位数字。
  const month = numberText(scalar(record[TASK_FIELDS.month]));
  if (year !== from.slice(0, 4) || month.padStart(2, "0") !== from.slice(5, 7))
    throw new InitializationError("任务年月公式值异常");
  return { taskType, from, through, year, month };
}

/** 处理、写入或推进前核对本轮归属；旧回调不能接管新任务。 */
function assertTaskOwner(record, input, phase) {
  validateTaskScope(record, input);
  if (
    scalar(record[TASK_FIELDS.status]) !== TASK_STATUS.running ||
    scalar(record[TASK_FIELDS.runId]) !== input.runId ||
    scalar(record[TASK_FIELDS.phase]) !== phase
  ) {
    throw new InitializationError("任务状态、阶段或运行编号已变化，停止处理");
  }
}

/** 01～05 只推进一格；在最后一次读取上复核本阶段的业务条件。 */
async function advanceTask(request, path, input, verify) {
  // 由脚本自身决定后继阶段，06 的完成逻辑不能走此分支。
  const index = TASK_PHASES.indexOf(CURRENT_PHASE);
  if (index < 0 || index >= TASK_PHASES.length - 1)
    throw new InitializationError("当前阶段不能推进");
  // 仅更新阶段，不再写入运行编号、任务状态等可能发生变化的值。
  const next = TASK_PHASES[index + 1];
  // 推进前重读任务，不使用阶段开始时的旧记录。
  const latest = await readTask(request, path);
  assertTaskOwner(latest, input, CURRENT_PHASE);
  verify(latest);
  await request("PATCH", path, "推进任务阶段", { [TASK_FIELDS.phase]: [next] });
  // 只核对交接，不直接调用下一个工作流。
  assertTaskOwner(await readTask(request, path), input, next);
}

/** 失败只允许修改本轮自己仍持有的阶段，保留运行编号、阶段和人工字段。 */
async function markTaskFailed(request, path, input, reason) {
  // 只使用最新归属，尤其不能在推进已成功但响应丢失时覆盖下一阶段。
  const latest = await readTask(request, path);
  assertTaskOwner(latest, input, CURRENT_PHASE);
  // 错误只写受控的脱敏说明，不透传接口返回或原始异常。
  const message = `${CURRENT_PHASE}：${reason}。请核对任务与执行日志后再全量重算。`;
  await request("PATCH", path, "登记任务失败", {
    [TASK_FIELDS.status]: [TASK_STATUS.failed],
    [TASK_FIELDS.error]: message,
  });
  // 校验失败写入；不重放写请求。
  const written = await readTask(request, path);
  if (
    scalar(written[TASK_FIELDS.runId]) !== input.runId ||
    scalar(written[TASK_FIELDS.phase]) !== CURRENT_PHASE ||
    scalar(written[TASK_FIELDS.status]) !== TASK_STATUS.failed ||
    scalar(written[TASK_FIELDS.error]) !== message
  ) {
    throw new InitializationError("失败状态回读不一致");
  }
}

/**
 * 发起任何请求前检查工作流传入的资源及任务范围。
 * @param {Object} args 当前工作流的参数对象。
 * @param {Object} [definitions] 脚本选择的资源清单，默认核对当前阶段全部固定资源。
 * @returns {Object} 当前运行的业务参数及仅供请求层使用的授权。
 */
function parseTaskArgs(args, definitions = RESOURCES) {
  // 访问令牌来自受保护授权，不从基础数据表读取。
  const accessToken = requireText(args, "access_token");
  if (/\s/.test(accessToken))
    throw new InitializationError("args.access_token 格式无效");
  // 配置来自上游同批查找结果，不再重复请求基础数据表的记录。
  const { resources, configCount } = parseConfig(args, definitions);
  // 只用工作流绑定的名单核对来源，不从中补充实际成本中心。
  const expectedCenters = readExpectedCenters(args);
  // 当前任务的飞书记录标识。
  const recordId = requireId(args, "record_id", ID_PATTERNS.record);
  // 本次核算的起始自然日，含当天。
  const periodFrom = requireDate(args, "period_from");
  // 截止日含当天；起止日期须符合任务表年月公式的同月约束。
  const periodThrough = requireDate(args, "period_through");
  if (periodFrom > periodThrough)
    throw new InitializationError("核算结束日期不能早于开始日期");
  if (periodFrom.slice(0, 7) !== periodThrough.slice(0, 7))
    throw new InitializationError("核算起止日期必须在同一自然月");
  // 类型由负责人在工作流侧固定，不能使用任务记录本身作为预期值。
  const expectedTaskType = requireText(args, "expected_task_type");
  if (!TASK_TYPES.includes(expectedTaskType))
    throw new InitializationError("args.expected_task_type 不是有效的任务类型");
  // 所有阶段共用只读默认值，字符串不能作为写入授权。
  if (args.apply !== undefined && typeof args.apply !== "boolean")
    throw new InitializationError("args.apply 必须为布尔值");
  return {
    accessToken,
    resources,
    configCount,
    expectedCenters,
    recordId,
    periodFrom,
    periodThrough,
    expectedTaskType,
    apply: args.apply === true,
  };
}

/**
 * 实际成本中心只从报销人对照表的指定视图读取，参数仅用于比对。
 * @param {Function} request 本次运行专用的飞书请求函数。
 * @param {Object} input 包含开发范围和来源视图的运行参数。
 * @returns {Promise<string[]>} 来源视图内通过核对的主体全名，不能用预期名单替代。
 */
async function readCostCenters(request, input) {
  // 不读取报销人或其他关联字段。
  const rows = await readRows(
    request,
    input.resources.cost_center,
    COST_CENTER_FIELDS,
  );
  // 每个允许的名称只匹配一次，不按顺序比较。
  const remaining = new Set(input.expectedCenters.map(normalize));
  // 来源主体逐项匹配并移除，空值、重复和越界一律停止。
  for (const [name] of rows) {
    if (!remaining.delete(normalize(name)))
      throw new InitializationError("成本中心来源存在空值、重复或范围外主体");
  }
  if (remaining.size)
    throw new InitializationError("成本中心来源缺少工作流指定的主体");
  return rows.map(([name]) => name);
}

/**
 * 从酒店账单字段检查附件元数据，文件名只用于判断扩展名，不参与核算期校验。
 * @param {Array} attachments 任务记录中的酒店账单附件数组。
 * @returns {{name: string, size: number}} 不含附件凭据的文件摘要。
 */
function validateAttachment(attachments) {
  // 任务表只支持一份完整账单，不允许静默忽略额外附件。
  const { count, extension } = ATTACHMENT_RULES;
  if (
    !Array.isArray(attachments) ||
    attachments.length !== count ||
    !attachments[0]
  ) {
    throw new InitializationError(`酒店账单必须包含 ${count} 个附件`);
  }
  // 扩展名不区分大小写，保留原名用于写入前复核。
  const { name, size } = attachments[0];
  if (
    typeof name !== "string" ||
    name.length <= extension.length ||
    !name.toLowerCase().endsWith(extension)
  ) {
    throw new InitializationError(`酒店账单必须是 ${extension} 文件`);
  }
  if (!Number.isSafeInteger(size) || size <= 0)
    throw new InitializationError("酒店账单附件大小无效");
  return { name, size };
}

/** 处理前和交接前均检查账单是否还是同一份文件，临时凭据不进入日志或返回值。 */
function assertSameAttachment(original, latest) {
  // 原始附件在预检时已验证。
  const before = original[TASK_FIELDS.attachment][0];
  // 重新确认附件仍为单份、非空工作簿。
  validateAttachment(latest[TASK_FIELDS.attachment]);
  // 比对附件标识，防止同名同大小文件被替换。
  const after = latest[TASK_FIELDS.attachment][0];
  if (
    !before.file_token ||
    before.file_token !== after.file_token ||
    before.name !== after.name ||
    before.size !== after.size
  ) {
    throw new InitializationError("酒店账单已变化或无法确认附件标识");
  }
}

// ==================== 业务逻辑函数 ====================

/** 将关联单元格转换为去重后的记录 ID 列表。 */
function linkIds(value) {
  // 未赋值、飞书回读的 null 与计划中的空数组代表同一个空集合。
  if (value == null || value === "") return [];
  if (!Array.isArray(value)) throw new InitializationError("关联字段格式异常");
  // 计划使用字符串 ID，飞书返回对象数组；非空的非法值不能当作空关联跳过。
  const ids = value.map((item) => (typeof item === "string" ? item : item?.id));
  if (ids.some((id) => typeof id !== "string" || !ID_PATTERNS.record.test(id)))
    throw new InitializationError("关联记录标识无效");
  if (new Set(ids).size !== ids.length)
    throw new InitializationError("关联记录标识重复");
  return ids.sort();
}

/** 规范化人员姓名，统一全半角、括号和空白后再匹配。 */
function normalizePersonName(value) {
  // 不使用包含匹配，防止同名或姓名附加文本误命中。
  return typeof value === "string"
    ? value
        .normalize("NFKC")
        .replace(/[()（）]/g, "")
        .replace(/\s+/g, "")
    : "";
}

/** 组合人员匹配键，成本中心必须参与唯一性判断。 */
function personKey(name, center) {
  // 使用不可见分隔符，避免姓名和主体边界混淆。
  return `${normalizePersonName(name)}\u001f${normalize(center)}`;
}

/** 返回自然日加减后的 YYYY-MM-DD 文本。 */
function shiftDate(date, offset) {
  // 使用 UTC 运算避免运行环境时区影响日期边界。
  const timestamp = Date.parse(`${date}T00:00:00Z`);
  if (!Number.isFinite(timestamp))
    throw new InitializationError("日期计算失败");
  return new Date(timestamp + offset * 86400000).toISOString().slice(0, 10);
}

/** 从任务关联字段读取并校验当前任务记录 ID。 */
function assertCurrentTaskLink(fields, input, resourceName) {
  // 关联任务必须是唯一的当前任务，不能用视图范围代替记录关联。
  const ids = linkIds(fields.计算任务);
  if (ids.length !== 1 || ids[0] !== input.recordId)
    throw new InitializationError(`${resourceName}关联任务不唯一或不符`);
}

/** 从指定结果表读取当前任务记录，并核对任务关联唯一性。 */
async function readTaskRows(request, input, resource, columns) {
  // 只读取当前任务的过程记录，不扫描其他任务或其他视图。
  const rows = await readRows(
    request,
    resource,
    Object.entries(columns).map(([name, type]) => ({ name, type })),
    {
      withId: true,
      filter: {
        logic: "and",
        conditions: [["计算任务", "intersects", [input.recordId]]],
      },
    },
  );
  for (const row of rows)
    assertCurrentTaskLink(row.fields, input, resource.name);
  return rows;
}

// ========== 核算阶段共用业务校验 ==========

/** 两个末端阶段只认真实交接事件；授权与配置仍由各自工作流绑定。 */
function parseArgs(args) {
  if (args.preview_pending !== undefined && args.preview_pending !== false)
    throw new InitializationError("核算阶段不支持待计算预览");
  if ("action" in args || "history_record_id" in args)
    throw new InitializationError("核算阶段不接收入口动作或历史任务标识");
  return {
    ...parseTaskArgs(args),
    runId: requireId(args, "run_id", ID_PATTERNS.run),
  };
}

/** 检查本轮归属和附件，不能在中途改挂月表。 */
async function checkOwner(context) {
  // 任务只按事件 ID 精确读取。
  const { request, input, path, original } = context;
  // 所有写入前均以最新状态为准。
  const task = await readTask(request, path);
  assertTaskOwner(task, input, CURRENT_PHASE);
  if (!original) {
    validateAttachment(task[TASK_FIELDS.attachment]);
    if (!task[TASK_FIELDS.attachment][0].file_token)
      throw new InitializationError("酒店账单缺少附件标识");
  } else {
    assertSameAttachment(original, task);
    if ((original.计算结果 || null) !== (task.计算结果 || null))
      throw new InitializationError("任务计算结果链接已变化，请复核");
  }
  return task;
}

/** 从本阶段配置的视图取记录，不依赖返回列序。 */
function readColumns(request, resource, columns) {
  return readRows(
    request,
    resource,
    Object.entries(columns).map(([name, type]) => ({ name, type })),
    { withId: true },
  );
}

/** 读取本轮人日、行程及异常。每项来源须能在授权主体内唯一定位。 */
async function readBasis(context, centers) {
  // 只在内存保留本次业务所需的人员与记录标识。
  const { request, input } = context;
  // 业务资源来自同一次基础配置查找。
  const { daily, exception, person, travel } = input.resources;
  // 查询过程表始终带当前任务过滤条件。
  const [days, issues, persons, trips] = await Promise.all([
    readTaskRows(request, input, daily, DAILY_COLUMNS),
    readTaskRows(request, input, exception, ISSUE_COLUMNS),
    readColumns(request, person, PERSON_COLUMNS),
    readTaskRows(request, input, travel, TRAVEL_SOURCE_COLUMNS),
  ]);
  // 授权范围只来自成本中心对照视图，不从人员表扩充。
  const allowed = new Set(centers.map(normalize));
  // 按姓名和主体复核 04 关联后，再用人员记录 ID 作为唯一身份。
  const identities = new Map();
  // 只保留授权范围内可唯一识别的人员。
  const people = new Map();
  for (const { id, fields } of persons) {
    // 姓名只用于核对，不作为月度合并依据。
    const name = scalar(fields.人员);
    // 查找引用必须只有一个完整主体。
    const center = scalar(fields.成本中心名称);
    if (
      !allowed.has(normalize(center)) ||
      !normalizePersonName(name) ||
      !Array.isArray(fields.人员) ||
      fields.人员.length !== 1 ||
      (Array.isArray(fields.成本中心名称) && fields.成本中心名称.length !== 1)
    )
      continue;
    // 同名同主体多个候选时作废全部候选，不任选一个。
    const key = personKey(name, center);
    if (identities.has(key)) people.delete(identities.get(key));
    else {
      identities.set(key, id);
      people.set(id, { id, name, center, fields, userId: fields.人员[0]?.id });
    }
  }
  // 行程只从当前任务反查；不信任人日携带的展示名称。
  const byTrip = new Map(trips.map((row) => [row.id, row]));
  // 同一人员同一自然日只允许一行，跨主体同一用户也不能重复计补。
  const seen = new Set();
  for (const day of days) {
    // 计算前核实人员、日期、行程归属。
    const fields = day.fields;
    // 一行只归属一名有效人员。
    const owners = linkIds(fields.关联人员);
    day.person = people.get(owners[0]);
    if (owners.length !== 1 || !day.person)
      throw new InitializationError(
        "人日关联人员不唯一或主体超出范围，请复核 04",
      );
    day.date = dateOnly(fields.核算日期, "核算");
    // 期前仅接受 04 有唯一凭证的晚到原夜，不能把任意期外人日当补发。
    day.late = day.date < input.periodFrom;
    if (
      day.date > input.periodThrough ||
      (day.late &&
        (scalar(fields.住宿状态) !== "有住宿" ||
          linkIds(fields.关联酒店行程).length !== 1))
    )
      throw new InitializationError("日明细超出范围或晚到住宿缺少唯一依据");
    // 仅用人员稳定标识判重，防止同名误合并。
    const key = JSON.stringify([day.person.userId || day.person.id, day.date]);
    if (seen.has(key))
      throw new InitializationError("存在重复人员日期或跨主体重复人日");
    seen.add(key);
    day.trips = linkIds(fields.关联差旅行程).map((id) => byTrip.get(id));
    if (
      !day.trips.length ||
      day.trips.some(
        (row) =>
          !row ||
          linkIds(row.fields.关联人员).join() !== day.person.id ||
          normalize(row.fields.同行人) ||
          personKey(row.fields.出差人, row.fields.成本中心) !==
            personKey(day.person.name, day.person.center),
      )
    )
      throw new InitializationError("人日关联行程、人员或主体不符，请复核 04");
  }
  // 03 只合并连续区间，04 只给无同行且已唯一认人的有效行程展开人日。
  const actual = new Map(
    days.map((day) => [day.person.id + ":" + day.date, day]),
  );
  // 与 04 采用相同的北京时间截止规则，未发生的住宿夜不能提前核算。
  const today = new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10);
  for (const trip of trips) {
    // 同一行程跨日、同一人日关联多个行程时，都要逐一对上。
    const owners = linkIds(trip.fields.关联人员);
    if (owners.length > 1 || (owners.length && !people.has(owners[0])))
      throw new InitializationError("行程人员关联不唯一或主体超出范围");
    if (!owners.length || normalize(trip.fields.同行人)) continue;
    // 只校验本期应有的人日；晚到夜不能按整段行程补齐。
    const start = dateOnly(trip.fields.开始时间, "行程开始");
    const end = dateOnly(trip.fields.结束时间, "行程结束");
    if (start > end) throw new InitializationError("行程起止日期倒置");
    for (
      let date = start < input.periodFrom ? input.periodFrom : start;
      date <= end && date <= input.periodThrough && date <= today;
      date = shiftDate(date, 1)
    ) {
      if (date === today && date < end) break;
      // 人日存在但少挂了一项原行程也会影响多城市定标。
      const day = actual.get(owners[0] + ":" + date);
      if (!day || !day.trips.includes(trip))
        throw new InitializationError("审批人日或关联行程不完整，请复核 04");
    }
  }
  // 测试补录仅是住宿证据；测试任务不得为期外日期生成补贴或并入月表。
  const inScope = days.filter(
    (day) => !day.late || input.expectedTaskType !== "测试",
  );
  return { days: inScope, sourceDays: days, issues, people, trips };
}

/** 空值与数字零分开；金额在内存中用整数分累计。 */
function cents(value) {
  if (value == null || value === "") return null;
  // 不接受布尔、数值文本或超过分精度的金额。
  const units = Math.round(value * 100);
  if (
    typeof value !== "number" ||
    value < 0 ||
    !Number.isSafeInteger(units) ||
    Math.abs(value * 100 - units) > 0.000001
  )
    throw new InitializationError("金额无效或超过人民币分精度");
  return units;
}

/** 比较标量和关联集合，生成最小补丁；空金额不得替换为零。 */
function changes(expected, current, columns) {
  // 只遍历本阶段生成的字段，不枚举飞书原行写回。
  const patch = {};
  for (const [name, value] of Object.entries(expected)) {
    // 中文字段的已声明类型决定写入格式。
    const type = columns[name];
    if (!type) throw new InitializationError("核算写入字段不在允许范围内");
    /** 关联展示顺序和选项包装不影响业务相等性。 */
    function comparable(cell) {
      if (type === "link") return linkIds(cell).join("\n");
      if (type === "user")
        return (cell || [])
          .map((item) => item.id)
          .sort()
          .join("\n");
      if (cell == null || cell === "") return null;
      if (type === "datetime") return dateOnly(cell, name);
      if (type === "select") return scalar(cell);
      return cell;
    }
    if (comparable(value) === comparable(current?.[name])) continue;
    if (type === "select") patch[name] = [scalar(value)];
    else if (type === "datetime") patch[name] = `${value} 00:00`;
    else patch[name] = value;
  }
  return patch;
}

/** 串行提交差异，每批重新核对归属，不重放结果不明的写请求。 */
async function writeBatches(context, resource, updates, creates, beforeWrite) {
  if (!context.input.apply) throw new InitializationError("预检禁止写入");
  for (const [action, rows] of [
    ["update", updates],
    ["create", creates],
  ]) {
    for (let offset = 0; offset < rows.length; offset += WRITE_BATCH_SIZE) {
      // 写前可额外复核人工确认状态。
      if (beforeWrite) await beforeWrite(action, offset);
      await checkOwner(context);
      // 每批只含此次需要写入的业务字段。
      const batch = rows.slice(offset, offset + WRITE_BATCH_SIZE);
      // 不携带公式、系统字段和人工核定内容。
      const result = await context.request(
        "POST",
        `${resource.path}/records/batch_${action}`,
        `写入${resource.name}`,
        action === "create"
          ? { create_records: batch }
          : { update_records: Object.fromEntries(batch) },
      );
      if (result?.ignored_fields && Object.keys(result.ignored_fields).length)
        throw new InitializationError(`${resource.name}存在被忽略字段`);
    }
  }
}

/** 索引短时延迟只重读，重新计算每次比较结果。 */
async function verifyReadback(context, label, matches) {
  for (let attempt = 0; attempt <= RETRY_POLICY.maxRetries; attempt++) {
    if (await matches()) return;
    if (attempt === RETRY_POLICY.maxRetries) break;
    // 不把记录原文或核定金额带入日志。
    const delay = RETRY_POLICY.baseDelayMs * 2 ** attempt;
    context.logger.info(`${label}尚未一致，${delay}ms 后只读复查`);
    await new Promise((resolve) => setTimeout(resolve, delay));
  }
  throw new InitializationError(`${label}回读不一致，请核对来源和已写入记录`);
}

/** 旧事件、预检或已交接的任务一律不写失败。 */
async function reportFailure(context, error, logger) {
  // 原始异常可能包含请求或凭据，只允许业务错误原样输出。
  const terminal =
    error instanceof InitializationError
      ? error
      : new InitializationError(`${CURRENT_PHASE}出现未预期错误`);
  if (context?.input.apply && context.original) {
    try {
      await markTaskFailed(
        context.request,
        context.path,
        context.input,
        terminal.message,
      );
    } catch {
      terminal.message += "；未确认失败登记，请复核任务归属";
    }
  }
  logger.error(terminal.message);
  throw terminal;
}

// ========== 核算阶段独立业务 ==========
/** 提取城市路径中的可比较城市片段。 */
function cityParts(value) {
  // 审批字段可能是中国/省/市/区路径，也可能包含多个逗号分隔路径。
  if (typeof value !== "string" || !value.trim()) return [];
  return value
    .normalize("NFKC")
    .split(/[\/、，,;；]/)
    .map((item) => item.trim())
    .filter((item) => item && item !== "中国")
    .map((item) => item.replace(/^中国/, ""))
    .filter(Boolean);
}

/** 只统一城市末尾的“市”，避免把城市名的片段或相似名称误认成同城。 */
function cityKey(value) {
  return normalize(value).replace(/市$/, "");
}

/** 判断酒店城市是否出现在审批的出发地或目的地路径中。 */
function cityMatches(hotelCity, origin, destination) {
  // 只做完整城市名称匹配，不用简称或人员信息猜测城市。
  const target = cityKey(hotelCity);
  if (!target) return false;
  return [...cityParts(origin), ...cityParts(destination)].some(
    (part) => cityKey(part) === target,
  );
}

/** 判断一条酒店住宿夜是否处于审批行程的住宿区间。 */
function travelCoversNight(travel, night) {
  // 入住夜包含审批开始日，不包含审批结束日；结束日通常是返程日。
  return travel.startDate <= night && night < travel.endDate;
}

/** 识别结构化单选；多值或非文本不能当作空配置或任意取第一项。 */
function policyOption(value) {
  if (Array.isArray(value) && value.length > 1) return null;
  // 单选也可能由飞书返回选项对象或空数组。
  const option = scalar(value);
  if (option == null) return "";
  return typeof option === "string" ? option.trim() : null;
}

/** 按人员记录校验一次待遇配置。只有实际涉及该人员时才登记配置异常。 */
function personPolicy(fields) {
  // 核心三项全部为空才按普通规则；不能根据备注或其他列自行推断待遇。
  const rule = policyOption(fields.适用规则);
  const meal = policyOption(fields.伙食补贴);
  const evidence = policyOption(fields.是否需要住宿凭证);
  if (rule === "" && meal === "" && evidence === "") return {};
  // 伙食待遇与住宿凭证要求分别读取，不按姓名或规则名硬编码金额。
  const values = ["正常核算", "不予补助"];
  if (!rule || !values.includes(meal) || !["需要", "无需"].includes(evidence))
    return {
      error: "适用规则、伙食补贴、是否需要住宿凭证未完整配置或存在无效选项。",
    };
  // 特殊城市仅用于路线、外派，不能与全程或双 BASE 条件混用。
  const origin = policyOption(fields.特殊出发城市);
  const destination = policyOption(fields.特殊目的城市);
  if (rule === "全程特殊" || rule === "双BASE地") {
    if (origin !== "" || destination !== "")
      return { error: `${rule}与特殊出发、目的城市配置冲突。` };
    if (rule === "全程特殊") return { rule, meal, evidence };
    // 多选必须明确两个不同城市，不截断为首项。
    const bases = fields["BASE 地"];
    const cities = Array.isArray(bases)
      ? bases.map((item) => cityKey(scalar(item)))
      : [];
    if (cities.length !== 2 || cities.includes("") || cities[0] === cities[1])
      return { error: "双BASE地需要在 BASE 地选择两个不同的城市。" };
    return { rule, meal, evidence, cities };
  }
  if (rule !== "外派人员" && rule !== "指定路线")
    return { error: "人员适用规则不是受支持的选项。" };
  // 外派作为两地集合，指定路线则保留配置的严格先后顺序。
  const cities = [cityKey(origin), cityKey(destination)];
  if (cities.includes("") || cities[0] === cities[1])
    return { error: `${rule}需要两个不同的特殊出发、目的城市。` };
  return { rule, meal, evidence, cities };
}

/** 对每条实际分段判断是否命中；多目的地不能因其中一城命中就排除全程。 */
function policyHits(policy, part, hotelCity) {
  if (policy.rule === "全程特殊") return [true];
  // 同一城市行政路径用斜杠分隔，多个路径分别判断，禁止把 BASE 出发地视作目的地。
  const destinations = part.destination.split(/[、,，;；]/);
  if (policy.rule !== "指定路线") {
    // 唯一住宿可定位当晚城市，无住宿时使用当天分段的目的城市。
    return (hotelCity ? [hotelCity] : destinations).map((place) =>
      policy.cities.some((city) => cityMatches(city, "", place)),
    );
  }
  // 指定路线必须同时命中原段起点、终点，反向行程不适用。
  const [from, to] = policy.cities;
  return part.origin
    .split(/[、,，;；]/)
    .flatMap((origin) =>
      destinations.map(
        (destination) =>
          cityMatches(from, origin, "") && cityMatches(to, "", destination),
      ),
    );
}

/** 审批编号逐行对应，兼容旧版 & 和不同平台的换行，不根据关联字段展示顺序推断。 */
function approvalKey(value) {
  return typeof value === "string" ? value.replace(/&|\r\n?/g, "\n") : value;
}

/** 保留审批原始时段，不把上午、下午换算成虚构的钟点。 */
function travelTime(value) {
  // 仅接收样本中的自然日、上下午或有效钟点。
  const text = value?.trim();
  if (
    !text ||
    !/^\d{4}-\d{2}-\d{2}(?:\s+(?:上午|下午|(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?))?$/.test(
      text,
    )
  )
    throw new InitializationError("审批行程时间无法解析，不能确定取数范围");
  return { text, date: dateOnly(text, "审批行程") };
}

/** 先解析所有段再取交集。无法确定日期时整批报错，不把未知记录当作期外。 */
function parseItinerary(value, input) {
  if (typeof value !== "string" || !value.trim())
    throw new InitializationError("审批缺少出差行程，无法核对核算期");
  // 仅在新一段的起始标记处分割，分号和换行均可作为分隔符。
  const parts = value
    .normalize("NFKC")
    .trim()
    .split(/(?:;\s*|\r?\n\s*)(?=开始时间\s*:)/);
  return parts.map((part, index) => {
    // 仅提取行程的必要字段，避免附带其他文本信息。
    const fields = new Map();
    for (const item of part.split("|")) {
      // 按首个冒号拆分，保留钟点的冒号。
      const match = item
        .trim()
        .match(/^(开始时间|结束时间|出发地|目的地)\s*:\s*(.*)$/);
      if (!match) continue;
      if (fields.has(match[1]))
        throw new InitializationError("审批行程分段不明确");
      fields.set(match[1], match[2].trim());
    }
    // 区间两端都包含当天，跨期保留来源时间，另算核算期内的边界。
    const start = travelTime(fields.get("开始时间"));
    // 结束日不能早于开始日。
    const end = travelTime(fields.get("结束时间"));
    if (start.date > end.date)
      throw new InitializationError("审批行程日期倒置");
    // 截取边界不用于改写来源段序号和完整行程。
    const from = start.date < input.periodFrom ? input.periodFrom : start.date;
    // 截止日也参与交集判断。
    const through =
      end.date > input.periodThrough ? input.periodThrough : end.date;
    return {
      sequence: index + 1,
      start: start.text,
      end: end.text,
      origin: fields.get("出发地")?.trim() || "",
      destination: fields.get("目的地")?.trim() || "",
      period: from <= through ? { from, through } : null,
      crossing:
        from <= through && (start.date !== from || end.date !== through),
    };
  });
}

/** batch_get 是按记录标识投影的只读接口；不重试 POST，不向同步表写任何内容。 */
async function readLinkedApprovals(request, resource, ids) {
  // 按审批记录 ID 存储，只在本次调用内复用，不能依赖接口返回顺序。
  const records = new Map();
  // 同轮多批读取不拼接不同版本的审批数据。
  let revision;
  // 只查复核和分段需要的字段。
  const names = Object.keys(APPROVAL_COLUMNS);
  for (let offset = 0; offset < ids.length; offset += FEISHU_CONFIG.pageSize) {
    // 批次控制在公共分页大小以内。
    const batch = ids.slice(offset, offset + FEISHU_CONFIG.pageSize);
    // 只读限定来源，不能按人员或日期扩大查询。
    const page = await request(
      "POST",
      `${resource.path}/records/batch_get`,
      "回查关联审批分段",
      { record_id_list: batch, select_fields: names },
    );
    if (offset === 0) revision = page?.rev;
    if (
      revision == null ||
      page?.rev !== revision ||
      page.has_more !== false ||
      !Array.isArray(page.data) ||
      page.data.length !== batch.length ||
      !Array.isArray(page.record_id_list) ||
      page.record_id_list.length !== batch.length ||
      !Array.isArray(page.fields) ||
      page.fields.length !== names.length
    )
      throw new InitializationError("审批详情缺失或版本变化，请重新预览");
    // 每批独立按中文列名定位，不能依赖返回列序。
    const positions = names.map((name) => page.fields.indexOf(name));
    if (
      positions.some(
        (position, index) =>
          position < 0 ||
          page.field_type_list?.[position] !== APPROVAL_COLUMNS[names[index]],
      )
    )
      throw new InitializationError("审批详情字段或类型不符");
    // 不接受重复、额外或越界的记录。
    const remaining = new Set(batch);
    for (const [index, values] of page.data.entries()) {
      // 原始记录 ID 仅用于按源行定位，不打印、不返回。
      const id = page.record_id_list[index];
      if (
        !remaining.delete(id) ||
        !Array.isArray(values) ||
        values.length !== names.length
      )
        throw new InitializationError("审批详情记录重复、错位或不完整");
      records.set(
        id,
        Object.fromEntries(
          names.map((name, column) => [name, values[positions[column]]]),
        ),
      );
    }
  }
  return records;
}

/** 用实际关联 ID 定位来源，文本列只作序号、业务键与归属核对。 */
async function loadTravelSegments(request, input, centers, travelRows) {
  // 先核对本批主体和两列文本与关联 ID 的对应关系，再发只读请求。
  const allowed = new Set(centers.map(normalize));
  // 同一审批跨区间重复出现时只请求一次。
  const ids = new Set();
  for (const row of travelRows) {
    // 保留 03 的编号顺序，不依赖飞书多关联的展示顺序。
    const fields = row.fields;
    const ordered = approvalKey(fields["原始审批记录 ID"] || "").split("\n");
    // 两列编号逐行对应，链接只需要集合相等。
    const numbers = approvalKey(fields.申请编号 || "").split("\n");
    const links = linkIds(fields.关联审批记录);
    if (
      !allowed.has(normalize(fields.成本中心)) ||
      !links.length ||
      ordered.length !== numbers.length ||
      ordered.length !== links.length ||
      [...ordered].sort().some((id, index) => id !== links[index])
    )
      throw new InitializationError(
        "行程成本中心或关联审批记录不符，请核对 03 结果",
      );
    // 仅保存在内存对象上，不向多维表格增加字段。
    row.sources = ordered.map((id, index) => ({ id, number: numbers[index] }));
    for (const id of links) ids.add(id);
  }
  // 03 与 04 独立执行，来源被撤回、删除或错链时不能继续计算。
  const records = await readLinkedApprovals(request, input.resources.approval, [
    ...ids,
  ]);
  for (const row of travelRows) {
    row.segments = travelSegments(row, records, input);
  }
  // 05 只在本次调用内按原记录核实加班日期，不持久化事由。
  return records;
}

/** 只使用本行连续区间中的有效段；缺失、变更或跨区间的来源不能按首尾城市兜底。 */
function travelSegments({ fields, sources }, records, input) {
  // 03 写入的完整展示区间，不按核算期截断，避免误舍跨期夜。
  const start = dateOnly(fields.开始时间, "行程开始");
  const end = dateOnly(fields.结束时间, "行程结束");
  // 原始段可能跨多张补充单，不能拿其他区间的城市匹配本段酒店。
  const parts = sources.flatMap(({ id, number }, index) => {
    // 原始申请编号可能是 Markdown 链接，只核对显示编号。
    const source = records.get(id);
    const text = String(source.申请编号 || "")
      .normalize("NFKC")
      .trim();
    const label =
      text.match(/^\[([^\]\r\n]+)\]\(https?:\/\/[^\s]+\)$/i)?.[1].trim() ||
      text;
    if (
      !number ||
      label !== number ||
      scalar(source.申请状态) !== "已通过" ||
      /测试|test|ceshi/i.test(
        String(source.出差事由 || "").normalize("NFKC"),
      ) ||
      source.发起人?.length !== 1 ||
      personKey(scalar(source.发起人), scalar(source.成本中心)) !==
        personKey(fields.出差人, fields.成本中心)
    )
      throw new InitializationError(
        "关联审批编号、人员、主体或有效状态变化，请复核 03 结果",
      );
    // 单张未合并审批按原始段序号精确定位，避免同日多段互串。
    const legs = parseItinerary(source.出差行程, input);
    const primary = legs[fields.行程段序号 - 1];
    if (
      sources.length === 1 &&
      primary?.start === fields.开始时间 &&
      primary.end === fields.结束时间 &&
      primary.origin === fields.出发城市 &&
      primary.destination === fields.目的城市
    )
      return [{ ...primary, number }];
    // 合并行的首个编号提供行程段序号；其他编号可能贡献多个分段。
    const selected = legs.filter(
      (leg) => leg.start.slice(0, 10) >= start && leg.end.slice(0, 10) <= end,
    );
    if (!selected.length || (index === 0 && !selected.includes(primary)))
      throw new InitializationError(
        "关联审批缺少本行对应的行程段，请复核 03 结果",
      );
    // 合并展示不代表原审批可以相互借用日期或城市。
    return selected.map((leg) => ({ ...leg, number }));
  });
  // 原始段须覆盖展示边界，日期出现空档时不得补齐。
  if (
    !parts.some(
      (part) =>
        part.start === fields.开始时间 && part.origin === fields.出发城市,
    ) ||
    !parts.some(
      (part) =>
        part.end === fields.结束时间 && part.destination === fields.目的城市,
    )
  )
    throw new InitializationError("关联审批起止时段或城市变化，请复核 03 结果");
  // 按时间核对完整区间，返回仅用于逐日匹配的日期和城市。
  let through = start;
  return parts
    .sort((left, right) => left.start.localeCompare(right.start))
    .map((part) => {
      // 日期已由与 03 一致的解析器校验。
      const startDate = part.start.slice(0, 10);
      const endDate = part.end.slice(0, 10);
      if (
        !part.origin ||
        !part.destination ||
        startDate > shiftDate(through, 1)
      )
        throw new InitializationError(
          "关联审批城市缺失或日期出现间隔，请复核 03 结果",
        );
      if (endDate > through) through = endDate;
      return {
        number: part.number,
        startDate,
        endDate,
        origin: part.origin,
        destination: part.destination,
      };
    });
}

// ========== 逐日核算 ==========

/** 公开 GET 不走带飞书授权的客户端，也不把普通 HTTP 错误当成飞书业务码。 */
async function downloadCalendar(year, logger) {
  if (!/^20\d{2}$/.test(year)) throw new InitializationError("日历年份无效");
  // 地址和请求选项独立构造，不转发审批、人员、任务或飞书授权。
  const url = CALENDAR_BASE + year + ".json";
  for (let attempt = 0; ; attempt++) {
    // 只对网络暂时故障、限流和服务暂不可用退避；文件内容错误不重试。
    let reason;
    try {
      const response = await axios.request({
        method: "GET",
        url,
        timeout: CALENDAR_TIMEOUT_MS,
        maxRedirects: 0,
        responseType: "json",
        maxContentLength: 128 * 1024,
        validateStatus: () => true,
      });
      if (response.status === 200) return response.data;
      reason = `HTTP ${response.status}`;
      if (
        response.status !== 429 &&
        !(response.status >= 500 && response.status < 600)
      )
        throw new InitializationError(`${year} 年日历下载失败：${reason}`);
    } catch (error) {
      if (error instanceof InitializationError) throw error;
      if (
        !RETRYABLE_NETWORK_CODES.has(error?.code) &&
        error?.code !== "EAI_AGAIN"
      )
        throw new InitializationError(
          `${year} 年日历下载失败，请检查外网访问或响应格式`,
        );
      reason = error.code;
    }
    if (attempt >= RETRY_POLICY.maxRetries)
      throw new InitializationError(
        `${year} 年日历下载失败：${reason}，已重试 ${attempt} 次`,
      );
    // 全部暂时性故障共用同一次数限制。
    const delay =
      RETRY_POLICY.baseDelayMs * 2 ** attempt +
      Math.floor(Math.random() * RETRY_POLICY.jitterMs);
    logger.error(
      `${year} 年日历：${reason}，${delay}ms 后重试（${attempt + 1}/${RETRY_POLICY.maxRetries}）`,
    );
    await new Promise((resolve) => setTimeout(resolve, delay));
  }
}

/** 拒绝错年、占位文件、重复日期和明显残缺的年度日历，不固定每年的放假天数。 */
function parseCalendar(year, doc) {
  if (
    doc?.$id !== CALENDAR_BASE + year + ".json" ||
    String(doc.year) !== year ||
    !Array.isArray(doc.days) ||
    !doc.days.length ||
    !Array.isArray(doc.papers) ||
    !doc.papers.length ||
    doc.papers.some(
      (link) =>
        typeof link !== "string" ||
        !/^https?:\/\/www\.gov\.cn\/[\w/.-]+$/.test(link),
    )
  )
    throw new InitializationError(`${year} 年日历来源、年份或通知依据无效`);
  // 名称仅用于检查缺失整组假期，不用来推断具体放假或调休日期。
  const holidays = ["元旦", "春节", "清明", "劳动", "端午", "中秋", "国庆"];
  // 特殊日期由来源的布尔值决定；false 明确代表调休上班。
  const days = new Map();
  for (const item of doc.days) {
    if (
      typeof item?.date !== "string" ||
      !item.date.startsWith(year + "-") ||
      dateOnly(item.date, "节假日") !== item.date ||
      days.has(item.date) ||
      typeof item.name !== "string" ||
      !item.name.trim() ||
      typeof item.isOffDay !== "boolean"
    )
      throw new InitializationError(`${year} 年日历含重复或无效日期记录`);
    days.set(item.date, item.isOffDay ? "节假日" : "调休工作日");
  }
  if (
    !holidays.every((name) =>
      doc.days.some((item) => item.isOffDay && item.name.includes(name)),
    )
  )
    throw new InitializationError(`${year} 年日历缺少主要假期，请核对来源`);
  return days;
}

/** 当前调用内按年度复用已验证的公开日历，不跨运行共享。 */
function createCalendar(logger) {
  // 年度与日期索引均只保留在本轮核算内。
  const years = new Map();
  // 返回本次实际使用的休班清单，供管理员核对重算差异。
  const versions = [];
  /** 核算期先加载；跨年原审批需要核实其他年份时才补查。 */
  async function loadDates(dates) {
    for (const year of new Set(dates.map((date) => date.slice(0, 4)))) {
      if (years.has(year)) continue;
      // 下载和校验均须先于本期任何日明细写入。
      const started = Date.now();
      const days = parseCalendar(year, await downloadCalendar(year, logger));
      years.set(year, days);
      // 只记录公开日期，不包含任何内部业务数据。
      const codes = [...days].map(
        ([date, type]) =>
          date.slice(5).replace("-", "") + (type === "节假日" ? "休" : "班"),
      );
      versions.push(year + ":" + codes.sort().join("|"));
      logger.info(
        `${year} 年日历：特殊日期=${days.size}，耗时=${Date.now() - started}ms`,
      );
    }
  }
  /** 只有年度文件已验证且该日期未列入时，才按自然星期分类。 */
  function dayType(date) {
    const days = years.get(date.slice(0, 4));
    if (!days) throw new InitializationError("核算所需年度日历缺失");
    const weekday = new Date(date + "T00:00:00Z").getUTCDay();
    return days.get(date) || ([0, 6].includes(weekday) ? "周末" : "工作日");
  }
  return { loadDates, dayType, versions };
}

/** 只从同一查找节点的两列读取关键词，按字面量匹配，不执行配置中的正则。 */
function readKeywords(args) {
  // parseArgs 已校验行位、空项和重名。
  const keys = readTextList(args, "config_keys");
  const values = readTextList(args, "config_values");
  /** 使用竖线分隔，不能与配置行分隔符混用。 */
  function words(key) {
    // 归一全半角、英文大小写和空格。
    const text = values[keys.indexOf(key)];
    if (!text) throw new InitializationError("基础配置缺少：" + key);
    const list = text
      .normalize("NFKC")
      .toLowerCase()
      .replace(/\s/g, "")
      .split("|");
    if (list.includes(""))
      throw new InitializationError("节假日差补关键词存在空项");
    return list;
  }
  // 否定短语须先于包含在其中的肯定词处理。
  const include = words("节假日差补 include_keywords");
  const exclude = words("节假日差补 exclude_keywords");
  if (include.some((word) => exclude.includes(word)))
    throw new InitializationError("节假日差补关键词冲突");
  return { include, exclude };
}

/** 只读取伙食定额，不让住宿标准、旺季或多城市影响伙食。 */
async function readPolicies({ request, input, logger }) {
  // 仅按任务核算年份访问公开日历，与飞书定额读取并行。
  const calendar = createCalendar(logger);
  const [rates] = await Promise.all([
    readColumns(request, input.resources.standard, STANDARD_COLUMNS),
    calendar.loadDates([input.periodFrom, input.periodThrough]),
  ]);
  // 缺少标准时保留应补数量，在实际需要计补的人日登记异常。
  const meals = rates.filter(
    ({ fields }) => policyOption(fields.费用类型) === "伙食补贴",
  );
  const rate = meals[0]?.fields;
  if (
    meals.length > 1 ||
    (rate &&
      (policyOption(rate.适用人员) !== "全体员工" ||
        policyOption(rate.计算单位) !== "元/人/天" ||
        policyOption(rate.地区类型) !== "全部地区" ||
        policyOption(rate.计算方式) !== "定额补贴"))
  )
    throw new InitializationError("伙食标准重复或适用范围、单位、计算方式不符");
  return { ...calendar, mealRate: cents(rate?.标准金额), ...input.keywords };
}

/** 解析明确的月日、同月日期范围及跨月范围；不推断其他自由格式。 */
function overtimeDates(text, dates) {
  // 允许 12月5日加班、12月5日至6日加班、2026-12-05加班。
  const pattern =
    /(?:(\d{4})[年./-])?(\d{1,2})[月./-](\d{1,2})[日号]?(?:[至到~—-](?:(\d{1,2})[月./-])?(\d{1,2})[日号]?)?/g;
  const spans = [...text.matchAll(pattern)];
  // 仅有星期、相对日期或无法解析的日号时，不按唯一休息日猜测。
  const remainder = text.replace(pattern, "");
  if (
    /\d+[年月日号]|\d{3,}|[上下本这]周|周[一二三四五六日天]|星期|明天|昨天|后天|今天/.test(
      remainder,
    )
  )
    return null;
  if (!spans.length) return undefined;
  // 日期必须与加班指示相邻，不能拿会议日期或出发日期充当加班日期。
  if (spans.length !== 1 || text.split("@").length !== 2) return null;
  const [span] = spans;
  const [, year, month, day, endMonth, endDay] = span;
  const before = text.slice(0, span.index);
  const after = text.slice(span.index + span[0].length);
  if (
    !/^(?:上午|下午|晚上|周末|全天|安排|需|需要|进行|现场|项目|出差|计划)*@/.test(
      after,
    ) &&
    !/@(?:日期|时间|安排|为|:|于)*$/.test(before)
  )
    return null;
  // 以原审批完整日期集为准，不把本期以外的休息日误当不存在。
  const candidates = (mm, dd) =>
    dates.filter(
      (date) =>
        Number(date.slice(5, 7)) === Number(mm) &&
        Number(date.slice(8)) === Number(dd),
    );
  const starts = candidates(month, day).filter(
    (date) => !year || date.startsWith(year + "-"),
  );
  const ends = endDay ? candidates(endMonth || month, endDay) : starts;
  if (starts.length !== 1 || ends.length !== 1 || starts[0] > ends[0])
    return null;
  return new Set(dates.filter((date) => date >= starts[0] && date <= ends[0]));
}

/** 按原审批判定休息日，仅在内存中读取事由，不记录原文。 */
async function overtimeRule(source, input, policies) {
  // 明确的否定、疑问及条件句优先处理，避免简单命中“加班”就计补。
  const text = String(source.出差事由 || "")
    .normalize("NFKC")
    .replace(/\s/g, "")
    .toLowerCase();
  if (!policies.include.some((word) => text.includes(word)))
    return { kind: "无加班说明" };
  if (
    /是否|可能|待定|视情况|如需|如果|预计|待确认|[?]|不确定|酌情|或需/.test(
      text,
    )
  )
    return { error: "加班事由为疑问或有条件的安排" };
  // 先剔除完整否定词，混合肯定和否定时交财务核实。
  let rest = text;
  for (const word of policies.exclude) rest = rest.split(word).join("");
  if (!policies.include.some((word) => rest.includes(word)))
    return { kind: "事由明确不加班", negative: true };
  if (
    (rest !== text && !/原计划.*现取消加班/.test(text)) ||
    /取消|不需|不用|没有|不再|未安排|不安排|无需|无须|并非|非加班|加班费|加班调休|补休|不予|不能|不涉及|不含|无加班|未进行|不要求/.test(
      rest,
    )
  )
    return { error: "加班事由存在冲突或非出勤表述" };
  if (/原计划.*现取消加班/.test(text))
    return { kind: "事由已取消加班", negative: true };
  // 计算整张原单各段日期的并集，不含行程间隔，也不把关联审批的日期算进来。
  const all = new Set();
  for (const leg of parseItinerary(source.出差行程, input)) {
    const through = leg.end.slice(0, 10);
    for (
      let date = leg.start.slice(0, 10);
      date <= through;
      date = shiftDate(date, 1)
    ) {
      all.add(date);
      if (all.size > 366)
        throw new InitializationError("原审批日期范围过长，请核实");
    }
  }
  // 标记只用于日期识别，不保留事由。
  let marked = text.replace(/@/g, "");
  for (const word of policies.include) marked = marked.split(word).join("@");
  const dates = [...all];
  const explicit = overtimeDates(marked, dates);
  if (explicit === null) return { error: "加班日期无法唯一对应原审批，请核实" };
  if (explicit) return { kind: "事由明确加班日期", dates: explicit };
  // 未指定具体日期时按原单完整范围判断是否只有一个休息日，不能只看本期。
  await policies.loadDates(dates);
  const off = dates.filter((date) =>
    ["周末", "节假日"].includes(policies.dayType(date)),
  );
  return off.length === 1
    ? { kind: "事由明确加班且原审批仅一个休息日", dates: new Set(off) }
    : { error: "原审批覆盖多个休息日，未明确加班日期" };
}

/** 原审批编号与 ID 一一对应，跨多段复用判断，不把事由保存到结果。 */
async function collectOvertime(trips, records, input, policies) {
  // 只在当前执行期间保留日期与判断类型。
  const rules = new Map();
  for (const trip of trips) {
    for (const { id, number } of trip.sources) {
      // 不能为编号相同的两条原审批任选其一。
      const known = rules.get(number);
      if (known && known.id !== id)
        throw new InitializationError("原审批编号重复，无法判断加班日期");
      if (!known)
        rules.set(number, {
          id,
          ...(await overtimeRule(records.get(id), input, policies)),
        });
    }
  }
  return rules;
}

/** 仅汇总当天由原审批实际覆盖的判断，一人一天最多计一次。 */
function restDayMeal(parts, date, policies) {
  // 同一天多张关联审批不因合并而互借事由。
  const rules = parts.map((part) => policies.overtime.get(part.number));
  if (rules.some((rule) => !rule))
    throw new InitializationError("原审批事由归属不明");
  const hit = rules.find((rule) => rule.dates?.has(date));
  const error = rules.find((rule) => rule.error);
  if (error) return { meals: null, error: error.error };
  if (hit && rules.some((rule) => rule.negative))
    return { meals: null, error: "当日关联审批的加班说明存在冲突" };
  return hit
    ? { meals: 1, reason: hit.kind }
    : {
        meals: 0,
        reason: rules.find((rule) => rule.negative)?.kind || "未明确当日加班",
      };
}

/** 原始分段与人员结构化待遇决定计补，不从 04 说明文本推断金额。 */
function calculateDay(day, policies) {
  // 同一日先分出当晚仍在行程中的原段，排除当天结束的上一段。
  const { date, person, fields } = day;
  // 一条日明细关联的每项行程必须确实覆盖该日。
  const parts = day.trips.flatMap(({ segments }) => {
    // 不允许合并单的首尾日期填补实际空档。
    const active = segments.filter(
      (part) => part.startDate <= date && date <= part.endDate,
    );
    if (!active.length)
      throw new InitializationError("人日与关联审批原段时间不符，请复核 04");
    return active;
  });
  // 每人每夜最多一次，返程日和当日往返没有住宿夜。
  const nights = parts.filter((part) => travelCoversNight(part, date));
  // 核对已发生边界，不按未来审批预发。
  const today = new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10);
  if (
    date > today ||
    (nights.length && date === today) ||
    (day.late && !nights.length)
  )
    throw new InitializationError("存在未发生或不符合晚到条件的审批人日");
  // 酒店有效夜数是事实，不作为建议金额乘数。
  const status = scalar(fields.住宿状态);
  if (
    !["有住宿", "无需住宿", "住宿缺失", "待核实"].includes(status) ||
    (status === "有住宿" && linkIds(fields.关联酒店行程).length !== 1)
  )
    throw new InitializationError("住宿事实或关联凭证无效，请复核 04");
  // 逐段复核双 BASE、全程、外派和指定路线，返程日仍算一个自然日。
  const policy = personPolicy(person.fields);
  // 仅用审批原段定方向与目的城市，不使用酒店所在城市替换。
  const hits = new Set(
    policy.rule
      ? (nights.length ? nights : parts).flatMap((part) =>
          policyHits(policy, part, null),
        )
      : [false],
  );
  // 先核人员待遇，再看日历和事由；休息日也保留酒店核查结果。
  const errors = [];
  const type = policies.dayType(date);
  // 只按实际核算日判断，不能按执行日或整张合并审批一概而论。
  let meals = 1;
  // 审计说明保留核算日期类型，不复制原审批事由。
  let reason = "按工作日计补";
  if (
    day.late ||
    (policy.meal === "不予补助" && hits.size === 1 && hits.has(true))
  ) {
    meals = 0;
    reason = day.late ? "期前住宿不重复计补" : "人员规则不享受伙食补贴";
  } else if (policy.error || (policy.meal === "不予补助" && hits.size > 1)) {
    meals = null;
    errors.push("伙食待遇在当日审批分段间冲突");
  } else if (["周末", "节假日"].includes(type)) {
    const result = restDayMeal(parts, date, policies);
    meals = result.meals;
    reason = result.reason || "加班待核";
    if (result.error) errors.push(result.error);
  }
  if (meals && policies.mealRate == null)
    errors.push("缺少全体员工定额伙食标准");
  // 数字零和待核金额分别处理，定额始终来自标准表。
  const mealAmount =
    meals === 0
      ? 0
      : meals && policies.mealRate != null
        ? policies.mealRate / 100
        : null;
  // 只替换系统自己的计算行，不重复追加或覆盖来源说明。
  const prior = String(fields.核算说明 || "")
    .split(/\r?\n/)
    .filter((line) => !line.startsWith(NOTE_PREFIX));
  // 明示实际计补数量、适用标准及缺口；不把酒店事实写成审批结论。
  const note = [
    `伙食${meals ?? "待核"}天，${mealAmount ?? "待核"}元`,
    type,
    reason,
    policy.error,
    ...errors,
  ]
    .filter(Boolean)
    .join("；");
  return {
    errors,
    invalidPolicy: !!policy.error,
    desired: {
      有效住宿夜数: status === "待核实" ? null : status === "有住宿" ? 1 : 0,
      应补伙食天数: meals,
      日期类型: type,
      建议伙食补贴: mealAmount,
      核算说明: [...prior, NOTE_PREFIX + note].filter(Boolean).join("\n"),
    },
  };
}

/** 05 自有 E12 只按当期人日标识定位，不接管 04 人员规则异常。 */
function dailyIssues(rows) {
  // 保存已存在异常，旧行不得删除、覆盖或重复创建。
  const indexed = new Map();
  for (const row of rows) {
    // 来源编号不是展示姓名，也不依赖行序。
    const key = row.fields.来源业务编号;
    if (
      scalar(row.fields.异常来源) !== "行程关联" ||
      scalar(row.fields.异常类型) !== "E12" ||
      !/^05:rec[\w-]{1,80}$/.test(key)
    )
      continue;
    if (indexed.has(key)) throw new InitializationError("存在重复每日核算异常");
    indexed.set(key, row);
  }
  return indexed;
}

/** 计算差异，按记录原 ID 更新人日，异常有旧结论时只读保留。 */
function planDaily(context, basis, policies) {
  // 人日的结果和原始关联一起回读，防止写入期间被改挂其他人员。
  const expected = new Map(basis.sourceDays.map((day) => [day.id, day.fields]));
  // 日明细仅更新，异常仅新增。
  const updates = [],
    creates = [];
  // 旧异常变更或失配时停止并核实，不照搬旧结论。
  const existing = dailyIssues(basis.issues);
  // 每日标准异常回读清单。
  const exceptions = new Map();
  // 以下数量都不含任何人员、订单或审批原文。
  const stats = {
    food_days: 0,
    approved_lodging_nights: 0,
    rest_days: 0,
    overtime_days: 0,
    effective_lodging_nights: 0,
    pending_amount_days: 0,
  };
  for (const day of basis.days) {
    // 逐日计算后只补齐 05 生成的列。
    const { desired, errors, invalidPolicy } = calculateDay(day, policies);
    // 不从 04 文字推测人员待遇，配置发生变化时要求重新关联。
    const policyIssue = basis.issues.some(
      ({ fields }) =>
        scalar(fields.异常类型) === "E12" &&
        scalar(fields.异常来源) === "行程关联" &&
        !String(fields.来源业务编号).startsWith("05:") &&
        linkIds(fields.涉及人员).includes(day.person.id) &&
        dateOnly(fields.异常日期, "异常") === day.date &&
        linkIds(fields.关联差旅行程).some((id) =>
          day.trips.some((trip) => trip.id === id),
        ),
    );
    if (invalidPolicy && !policyIssue)
      throw new InitializationError("人员规则与 04 结果不一致，请全量重算");
    if (policyIssue) {
      // 04 已发现人员待遇冲突，不再重复报错，也不绕开原异常生成建议。
      desired.应补伙食天数 = desired.建议伙食补贴 = day.late ? 0 : null;
      desired.核算说明 =
        desired.核算说明.split(NOTE_PREFIX)[0] +
        NOTE_PREFIX +
        "人员待遇待核，参见行程关联 E12。";
    }
    // 更新不变的记录时不发送写请求。
    const patch = changes(desired, day.fields, DAILY_COLUMNS);
    if (Object.keys(patch).length) updates.push([day.id, patch]);
    expected.set(day.id, { ...day.fields, ...desired });
    stats.food_days += desired.应补伙食天数 || 0;
    stats.approved_lodging_nights += Number(
      day.trips.some((row) =>
        row.segments.some((part) => travelCoversNight(part, day.date)),
      ),
    );
    if (["周末", "节假日"].includes(desired.日期类型)) {
      stats.rest_days++;
      if (desired.应补伙食天数 === 1) stats.overtime_days++;
    }
    stats.effective_lodging_nights += desired.有效住宿夜数 || 0;
    if (desired.建议伙食补贴 == null) stats.pending_amount_days++;
    if (!errors.length || policyIssue) continue;
    // 新异常以日明细关联 ID 定位，不复用 04 的行程业务键。
    const key = `05:${day.id}`;
    // 已处理记录仅在事实完全相同时保留。
    const old = existing.get(key);
    // 只链接真实存在的行程和住宿凭证。
    const fields = {
      计算任务: [{ id: context.input.recordId }],
      涉及人员: [{ id: day.person.id }],
      关联差旅行程: day.trips.map(({ id }) => ({ id })),
      关联酒店行程: linkIds(day.fields.关联酒店行程).map((id) => ({ id })),
      异常类型: "E12",
      异常来源: "行程关联",
      来源业务编号: key,
      异常日期: day.date,
      异常说明: `${day.date}：${errors.join("；")}。请核对原审批当日加班依据或伙食规则。`,
      处理状态: old ? scalar(old.fields.处理状态) : "待处理",
    };
    if (!old) creates.push(changes(fields, null, ISSUE_COLUMNS));
    else if (Object.keys(changes(fields, old.fields, ISSUE_COLUMNS)).length)
      throw new InitializationError("每日核算异常依据变化，请先复核原结论");
    exceptions.set(key, fields);
  }
  for (const [key, old] of existing) {
    if (exceptions.has(key)) continue;
    // 修复配置后，原人日与关联未变且财务已结案时保留旧记录供审计。
    const day = basis.days.find((item) => item.id === key.slice(3));
    if (
      !day ||
      !["已处理", "无需处理"].includes(scalar(old.fields.处理状态)) ||
      linkIds(old.fields.涉及人员).join() !== day.person.id ||
      dateOnly(old.fields.异常日期, "异常") !== day.date ||
      linkIds(old.fields.关联差旅行程).join() !==
        linkIds(day.fields.关联差旅行程).join() ||
      linkIds(old.fields.关联酒店行程).join() !==
        linkIds(day.fields.关联酒店行程).join()
    )
      throw new InitializationError(
        "旧每日核算异常已失配，请先复核，不能自动关闭",
      );
    exceptions.set(key, old.fields);
  }
  return { expected, exceptions, existing, updates, creates, stats };
}

/** 两张目标表回读一致后，只推进一个阶段。 */
async function commitDaily(context, plan) {
  // 两表独立验证，异常和金额均不得漏写。
  const { request, input, original, path } = context;
  await writeBatches(context, input.resources.daily, plan.updates, []);
  await writeBatches(context, input.resources.exception, [], plan.creates);
  await verifyReadback(context, "日明细与核算异常", async () => {
    // 每次回读都重新核对任务过滤和关联身份。
    const [days, issues] = await Promise.all([
      readTaskRows(request, input, input.resources.daily, DAILY_COLUMNS),
      readTaskRows(request, input, input.resources.exception, ISSUE_COLUMNS),
    ]);
    // 核算异常按独立业务键回读。
    const indexed = dailyIssues(issues);
    if (
      days.length !== plan.expected.size ||
      indexed.size !== plan.exceptions.size
    )
      return false;
    for (const row of days) {
      // 核对原记录 ID 和所有受控字段，零和空严格区分。
      const desired = plan.expected.get(row.id);
      if (
        !desired ||
        Object.keys(changes(desired, row.fields, DAILY_COLUMNS)).length
      )
        return false;
    }
    for (const [key, fields] of plan.exceptions) {
      // 旧记录 ID 和人工状态均须保留。
      const row = indexed.get(key);
      if (
        !row ||
        (plan.existing.has(key) && plan.existing.get(key).id !== row.id) ||
        Object.keys(changes(fields, row.fields, ISSUE_COLUMNS)).length
      )
        return false;
    }
    return true;
  });
  await advanceTask(request, path, input, (latest) =>
    assertSameAttachment(original, latest),
  );
}

// ==================== 主入口 ====================

/**
 * 05 每日核算。除方括号外均为必填且无默认值，不认领或发号。
 * @param {Object} args Aily 唯一对象入参，不接受字符串或 payload 包装。
 * @param {string} args.access_token 受保护 HTTP 节点的 tenant_access_token，不含 Bearer 前缀。
 * @param {string|string[]} args.config_keys 同一查找节点 param1，包含 Base、标准表等资源键及节假日差补 include_keywords、exclude_keywords，无需日历表。
 * @param {string|string[]} args.config_values 同批 param2，按原行位配对，两列支持英文逗号文本。
 * @param {string|string[]} args.expected_centers 固定六个成本中心全名，仅核对指定视图，可用英文逗号文本。
 * @param {string} args.expected_task_type 工作流固定日常类型，开发绑定测试。
 * @param {string} args.record_id 04 交接事件携带的任务记录 ID。
 * @param {string} args.run_id 04 交接事件携带的当前运行编号。
 * @param {string} args.period_from 工作流固定的同月核算开始日 YYYY-MM-DD，含当天。
 * @param {string} args.period_through 工作流固定的同月核算结束日 YYYY-MM-DD，含当天。
 * @param {boolean} [args.preview_pending=false] 只兼容 false，不支持未认领预览。
 * @param {boolean} [args.apply=false] 内部固定开关，仅 true 写入、回读并交接 06。
 * @returns {Promise<Object>} 只返回聚合数量和计划，不返回财务或人员明细。
 */
module.exports = async function main(args) {
  // 本次执行计时，日志和凭据不跨调用共享。
  const started = Date.now();
  // 参数校验前不展示任务标识。
  let logger = createLogger();
  // 未确认原始任务前不得回写失败。
  let context;
  try {
    if (!args || typeof args !== "object" || Array.isArray(args))
      throw new InitializationError("args 必须为对象");
    // 凭据只交给当前请求闭包。
    const { accessToken, ...input } = parseArgs(args);
    input.keywords = readKeywords(args);
    logger = createLogger(`[${input.recordId}][${input.runId}] `);
    // 当前运行的独立接口和资源。
    const request = createRequest(accessToken, logger);
    context = {
      request,
      input,
      logger,
      path: `${input.resources.task.path}/records/${input.recordId}`,
    };
    logger.info(input.apply ? "开始每日核算" : "开始每日核算只读预检");
    await Promise.all(
      Object.values(input.resources).map((resource) =>
        checkResource(request, resource),
      ),
    );
    context.original = await checkOwner(context);
    // 只按工作流固定的来源限定当前任务。
    const centers = await readCostCenters(request, input);
    // 原始审批仅通过当前行程的已知关联 ID 批读。
    const [basis, policies] = await Promise.all([
      readBasis(context, centers),
      readPolicies(context),
    ]);
    const records = await loadTravelSegments(
      request,
      input,
      centers,
      basis.trips,
    );
    // 跨年度晚到住宿可能需要额外的日期分类，但不会重复发放伙食。
    await policies.loadDates(basis.days.map((day) => day.date));
    policies.overtime = await collectOvertime(
      basis.trips,
      records,
      input,
      policies,
    );
    // 先完整规划、再写入，预检不改变任务和异常状态。
    const plan = planDaily(context, basis, policies);
    await checkOwner(context);
    if (input.apply) await commitDaily(context, plan);
    // 本轮只输出脱敏统计。
    const durationMs = Date.now() - started;
    logger.info(
      `日明细=${basis.days.length}，伙食=${plan.stats.food_days}天，审批住宿=${plan.stats.approved_lodging_nights}晚，待核金额=${plan.stats.pending_amount_days}人日，写入=${input.apply}，耗时=${durationMs}ms`,
    );
    return {
      ok: true,
      mode: input.apply ? RUN_MODE.apply : RUN_MODE.preflight,
      record_id: input.recordId,
      run_id: input.runId,
      from: input.periodFrom,
      through: input.periodThrough,
      cost_center_count: centers.length,
      daily_count: basis.days.length,
      calendar_versions: policies.versions,
      ...plan.stats,
      write_plan: {
        daily: {
          update: plan.updates.length,
          unchanged: basis.days.length - plan.updates.length,
        },
        exception: {
          create: plan.creates.length,
          unchanged: plan.existing.size,
        },
      },
      state_written: input.apply,
      durationMs,
    };
  } catch (error) {
    return reportFailure(context, error, logger);
  }
};
