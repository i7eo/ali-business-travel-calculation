// ==================== 依赖库 ====================
// Aily 环境提供的 HTTP 客户端，直接调用飞书 Base v3 接口。
const axios = require("axios");
// 04 独立复核原始酒店预订和跨期退款，不依赖 02 的内存。
const ExcelJS = require("exceljs");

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
  hotel: ["酒店行程明细表", "表格"],
  approval: ["阿里商旅-差旅审批", "阿里商旅-差旅审批"],
  travel: ["差旅行程明细表", "表格"],
  daily: ["差旅日明细表", "表格"],
  exception: ["差旅异常记录表", "表格"],
  cost_center: ["差旅计算报销人对照表", "表格"],
  person: ["差旅计算人员信息总表", "表格"],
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
// 04 只接受本阶段事件，不从上游接收阶段名。
const CURRENT_PHASE = TASK_PHASES[3];
// 只检查一份非空工作簿的元数据，不从文件名推断核算期。
const ATTACHMENT_RULES = Object.freeze({ count: 1, extension: ".xlsx" });
// 每轮均由 01 生成新编号，禁止沿用上一轮编号。
const RUN_ID_PREFIX = "run";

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

// 启用时刻由同批基础配置提供，仅 04 需要，不作为资源 ID。
const APPROVAL_START_KEY = "差旅审批 start_time";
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
// 酒店来源字段包含 02 生成的关联值，04 只更新人员和行程关联。
const HOTEL_SOURCE_COLUMNS = Object.freeze({
  订单号: "text",
  "来源账单 ID": "text",
  入住人: "text",
  成本中心: "text",
  酒店城市: "text",
  预订日期: "datetime",
  审批单号: "text",
  计算任务: "link",
  关联人员: "link",
  关联差旅行程: "link",
  原入住日期: "datetime",
  原离店日期: "datetime",
  有效住宿日期明细: "text",
  退款处理结果: "select",
});
// 审批来源字段包含 03 生成的关联值，04 只更新人员和酒店关联。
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
// 酒店关联字段只写明确匹配的人员和差旅行程。
const HOTEL_WRITE_COLUMNS = Object.freeze({
  关联人员: "link",
  关联差旅行程: "link",
});
// 差旅行程关联字段只写明确匹配的人员和酒店行程。
const TRAVEL_WRITE_COLUMNS = Object.freeze({
  关联人员: "link",
  关联酒店行程: "link",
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
});
// 04 只登记匹配和住宿事实异常，不覆盖人工处理字段。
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
// 04 可能产生的异常类型及脱敏说明。
const MATCH_ISSUES = Object.freeze({
  E02: "人员姓名或成本中心无法唯一匹配，请核对人员总表。",
  E04: "审批的开始或结束日期无效，无法确定住宿区间。",
  E05: "审批包含同行人，不能自动复制发起人的差旅待遇，请逐人核实。",
  E07: "同日有多个不同核算城市，请按原始行程核实当晚所在城市。",
  E08: "同一人员同一夜有多笔预订账单，请核对换房、改订或重复预订。",
  E09: "该夜需要住宿依据，本期及历史酒店扣除退款后均无有效覆盖，请核实当晚住宿或其他出行凭证。",
});
// 批量接口单次最多处理 200 条，写入结果不明时不自动重放。
const WRITE_BATCH_SIZE = 200;

// 独立复核补录时只读酒店凭证，绝不把补录作为日常任务推进。
const ARCHIVE_STATUS = Object.freeze({
  running: "补录中",
  completed: "补录完成",
  failed: "补录失败",
});
// 复算使用与 02 相同的异常来源，不由 04 重新生成退款异常。
const HOTEL_ISSUE_SOURCE = "酒店账单";
// 仅核对本阶段维护的列，不投影人员、行程、处理结论和证明等内容。
const HOTEL_COLUMNS = Object.freeze({
  计算任务: "link",
  订单号: "text",
  预订日期: "datetime",
  审批单号: "text",
  入住人: "text",
  房间序号: "text",
  "来源账单 ID": "text",
  成本中心: "text",
  酒店名称: "text",
  酒店城市: "text",
  原入住日期: "datetime",
  原离店日期: "datetime",
  有效入住日期: "datetime",
  有效离店日期: "datetime",
  有效住宿日期明细: "text",
  退款处理结果: "select",
  实际住宿金额: "number",
});
// 仅从飞书素材接口取得本条任务附件的签名地址，不能通过入参指定下载地址。
const DOWNLOAD = Object.freeze({
  path: "/open-apis/drive/v1/medias/batch_get_tmp_download_url",
  timeout: 60000,
  hostSuffix: ".feishu.cn",
});
// 酒店导出文件的固定结构。日期范围、成本中心和资源标识仍由工作流绑定。
const HOTEL_SHEET = Object.freeze({
  name: "国内酒店记账数据",
  headerRow: 3,
  columns: [
    "成本中心",
    "入账时间",
    "账单ID",
    "订单号",
    "预订日期",
    "审批单号",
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
  ],
});
// 日期已按业务自然日标准化，用 UTC 逐日展开以避免时区和夏令时偏移。
const DAY_MS = 24 * 60 * 60 * 1000;
// 原始费用类型：服务费计入账单总数，但不参与住宿归集。
const BILL_TYPES = Object.freeze({
  booking: "酒店预订",
  fee: "酒店预订服务费",
  refund: "酒店退款",
});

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

/** 解析 04 的阶段事件参数；本阶段不支持未认领任务的独立预览。 */
function parseArgs(args) {
  if ("history_record_id" in args)
    throw new InitializationError(
      "请移除 history_record_id，补录按环境和账单月自动定位",
    );
  // 先解析公共参数、配置和开发范围。
  const input = parseTaskArgs(args);
  // 公共解析已保证同批两列等长、无空项和重名；仅按原行位读取业务时间。
  const index = readTextList(args, "config_keys").indexOf(APPROVAL_START_KEY);
  if (index < 0)
    throw new InitializationError(`基础配置缺少：${APPROVAL_START_KEY}`);
  // 配置必须是北京时间的实际自然日和完整秒值，禁止省秒、时区换算或默认值。
  const approvalStart = readTextList(args, "config_values")[index];
  if (bookingTime(approvalStart) !== approvalStart)
    throw new InitializationError(
      "差旅审批 start_time 必须为有效北京时间 YYYY-MM-DD HH:mm:ss",
    );
  // 兼容工作流显式传入 false，但禁止把待计算预览当作 04 阶段事件。
  if (args.preview_pending !== undefined && args.preview_pending !== false)
    throw new InitializationError(
      "04 不支持待计算预览，请将 preview_pending 设为 false",
    );
  // 04 必须由 03 推进后的真实阶段事件携带运行编号。
  const runId = requireId(args, "run_id", ID_PATTERNS.run);
  // 中国自然日尚未结束的住宿夜不能提前核算；批次截止日仍是本次上限。
  const today = new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10);
  // 住宿以夜晚开始日归属核算期，必须等到次日才能确认。
  const lastNight =
    input.periodThrough < today ? input.periodThrough : shiftDate(today, -1);
  return { ...input, previewPending: false, runId, lastNight, approvalStart };
}

/** 读取并校验当前 04 任务，写入前后均确认任务仍由本轮持有。 */
async function readMatchTask(request, input, original) {
  // 任务记录始终按事件中的 record_id 精确读取。
  const task = await readTask(
    request,
    `${input.resources.task.path}/records/${input.recordId}`,
  );
  // 真实阶段事件必须处于计算中和 04 阶段。
  assertTaskOwner(task, input, CURRENT_PHASE);
  // 酒店附件仍是本轮任务的输入边界，不能在关联过程中被替换。
  if (original) assertSameAttachment(original, task);
  else validateAttachment(task[TASK_FIELDS.attachment]);
  return task;
}

/** 仅接受飞书返回的 HTTPS 临时链接；禁止向下载域传递租户授权。 */
async function getDownloadUrl(request, attachment) {
  // 附件令牌只取自已校验的任务记录，不接受外部文件参数。
  const token = attachment.file_token;
  if (typeof token !== "string" || !token.trim())
    throw new InitializationError("酒店账单缺少附件标识");
  // 通过受保护的公共请求获取一份附件的临时下载地址。
  const result = await request(
    "GET",
    DOWNLOAD.path + queryString({ file_tokens: token }),
    "获取酒店账单临时链接",
  );
  // 拒绝空结果、多个结果及与原附件标识不一致的结果。
  const items = result?.tmp_download_urls;
  if (
    !Array.isArray(items) ||
    items.length !== 1 ||
    items[0]?.file_token !== token
  ) {
    throw new InitializationError(
      "未取得匹配的酒店账单临时链接，请检查应用的素材读取权限和任务表访问范围",
    );
  }
  // 只校验地址，不打印带签名的 URL，也不将其作为返回结果交给其他节点。
  let address;
  try {
    address = new URL(items[0].tmp_download_url);
  } catch {
    throw new InitializationError("酒店账单临时链接无效");
  }
  if (
    address.protocol !== "https:" ||
    !address.hostname.endsWith(DOWNLOAD.hostSuffix) ||
    address.username ||
    address.password ||
    address.port
  ) {
    throw new InitializationError("酒店账单临时链接不是受信任的飞书地址");
  }
  return address.href;
}

/** 将文件和 JSON 错误响应适配到公共重试逻辑；只在内存中读取，不落盘。 */
async function downloadWorkbook(request, attachment, logger) {
  // 短时签名地址不附加 Authorization，不能跟随重定向。
  const url = await getDownloadUrl(request, attachment);
  // 二进制下载与其他 GET 采用同一退避和业务错误码规则。
  const buffer = await callWithRetry(
    async () => {
      // 按元数据大小限制文件响应，为小附件的接口报错保留 JSON 空间。
      const response = await axios.request({
        url,
        method: "GET",
        responseType: "arraybuffer",
        timeout: DOWNLOAD.timeout,
        maxRedirects: 0,
        maxContentLength: Math.max(attachment.size, 4096),
        validateStatus: () => true,
      });
      // XLSX 工作簿为 ZIP 文件。拒绝把登录页、权限报错或截断内容交给 ExcelJS。
      const bytes = Buffer.from(response.data);
      if (
        response.status === 200 &&
        bytes.length >= 4 &&
        bytes.readUInt32LE(0) === 0x04034b50
      ) {
        return { status: response.status, data: { code: 0, data: bytes } };
      }
      // 飞书可能以 HTTP 200 返回业务错误；只提取错误码，不透传原文。
      let code;
      try {
        code = JSON.parse(bytes.toString("utf8"))?.code;
      } catch {
        // 非 JSON 响应保留 HTTP 状态供公共层判断是否重试。
      }
      return {
        status: response.status,
        data: { code: Number(code) === 0 ? undefined : code },
      };
    },
    { method: "GET", label: "下载酒店账单", logger },
  );
  if (buffer.length !== attachment.size)
    throw new InitializationError("酒店账单下载大小与附件元数据不一致");
  return buffer;
}

/** 根据第三行列名定位读取位置，允许调整列顺序，不接受缺列或重复列。 */
function hotelColumns(sheet) {
  // 统一表头空白、全半角及 ID 大小写，保留业务字段原始值。
  const headers = new Map();
  sheet.getRow(HOTEL_SHEET.headerRow).eachCell((cell, index) => {
    // 空白列不参与索引。
    const key = normalize(cell.text).toLowerCase();
    if (!key) return;
    if (headers.has(key))
      throw new InitializationError(`酒店账单表头重复：第 ${index} 列`);
    headers.set(key, index);
  });
  // 仅用声明过的列名输出错误，不打印原始表头。
  const columns = {};
  for (const name of HOTEL_SHEET.columns) {
    columns[name] = headers.get(normalize(name).toLowerCase());
    if (!columns[name])
      throw new InitializationError(`酒店账单缺少列：${name}`);
  }
  return columns;
}

/** 解析 Excel 原始墙上时间或飞书带时区时间。日期单独出现时不假设为零点。 */
function bookingTime(raw) {
  // ExcelJS 的日期对象按 UTC 分量保存表格中的当地读数，不再加八小时。
  if (raw instanceof Date && Number.isFinite(raw.getTime()))
    return raw.toISOString().slice(0, 19).replace("T", " ");
  // 文本秒值可省略；有时区时统一换算成北京时间，无时区按北京时间解释。
  const match =
    typeof raw === "string" &&
    raw
      .trim()
      .match(
        /^(\d{4}-\d{2}-\d{2})[ T]([01]\d|2[0-3]):([0-5]\d)(?::([0-5]\d)(?:\.\d{1,3})?)?(Z|[+-]\d\d:\d\d)?$/,
      );
  if (!match) return null;
  // 先排除不存在的自然日，防止日期解析器自动进位。
  const day = Date.parse(`${match[1]}T00:00:00Z`);
  if (
    !Number.isFinite(day) ||
    new Date(day).toISOString().slice(0, 10) !== match[1]
  )
    return null;
  // 有偏移量的时间先转成绝对时刻，再按北京时间生成比较值。
  const instant = Date.parse(
    `${match[1]}T${match[2]}:${match[3]}:${match[4] || "00"}${match[5] || "+08:00"}`,
  );
  return Number.isFinite(instant)
    ? new Date(instant + 8 * 3600000)
        .toISOString()
        .slice(0, 19)
        .replace("T", " ")
    : null;
}

/** 只接受完整文本或安全整数，精度丢失时不能当作缺号回退匹配。 */
function approvalNumber(raw, source) {
  if (raw == null || raw === "") return null;
  if (Number.isSafeInteger(raw) && raw >= 0) return String(raw);
  if (
    typeof raw !== "string" ||
    /[\r\n]|^\d+(?:\.\d+)?e[+-]?\d+$/i.test(raw.trim())
  )
    throw new InitializationError(`${source}审批单号格式或精度异常`);
  return raw.trim() || null;
}

/** 账单日期按自然日处理，Excel 日期单元格使用 UTC 日期，文本不得携带任意后缀。 */
function hotelDate(value, label) {
  if (value instanceof Date && Number.isFinite(value.getTime()))
    return value.toISOString().slice(0, 10);
  // 兼容商旅导出的时间及上下午标识，进一步检查月份和日期是否合法。
  const text = typeof value === "string" ? value.trim() : "";
  if (
    !/^\d{4}-\d{2}-\d{2}(?:\s+(?:上午|下午|(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?))?$/.test(
      text,
    )
  ) {
    throw new InitializationError(`${label}格式无效`);
  }
  return dateOnly(text.slice(0, 10), label);
}

/** 结算金额按原符号转为整数分，拒绝空值、超过两位的小数和方向错误。 */
function settlementCents(raw, source, booking) {
  // 只解析金额列的数字或十进制文本，不以订单金额兜底。
  const text = typeof raw === "string" ? raw.trim() : String(raw);
  // 分开解析元和角分，避免浮点数乘百截断。
  const parts = /^(-?)(\d+)(?:\.(\d{1,2}))?$/.exec(text);
  if (!parts) throw new InitializationError(`${source}结算金额格式无效`);
  // 保留退款负号，后续归集不再扣第二次。
  const cents =
    Number(parts[2] + (parts[3] || "").padEnd(2, "0")) * (parts[1] ? -1 : 1);
  if (!Number.isSafeInteger(cents) || (booking ? cents <= 0 : cents >= 0))
    throw new InitializationError(`${source}结算金额精度或方向异常`);
  return cents;
}

/** 读取一笔非服务费住宿记录，按入住人而非预订人查找退款候选。 */
function hotelStay(value, source, order, center, booking, billId) {
  // 标识和维度字段不允许缺失，名称按项目约定归一化。
  function required(name) {
    // 房间序号允许安全整数，其余名称仅接受文本。
    const raw = value(name);
    // 纯数字房间序号归一化为文本；不将科学计数法订单号转回字符串。
    const text =
      name === "房间序号" && Number.isSafeInteger(raw)
        ? String(raw)
        : normalize(raw);
    if (!text) throw new InitializationError(`${source}${name}缺失或格式无效`);
    return text;
  }
  // 日期按入住日含、离店日不含比较。仅经核实的提前离店行表示剩余住宿区间。
  const arrival = hotelDate(value("入住日期"), `${source}入住`);
  // 离店日是区间右边界，不产生住宿夜。
  const departure = hotelDate(value("离店日期"), `${source}离店`);
  if (arrival >= departure)
    throw new InitializationError(`${source}住宿区间异常`);
  // 预订间夜为正；零间夜退款缺少差价证据时转人工，不当作退夜。
  const nights = value("间夜");
  if (!Number.isSafeInteger(nights) || (booking ? nights <= 0 : nights > 0)) {
    throw new InitializationError(`${source}间夜数或方向异常`);
  }
  // 预订的原始夜数须可核对；退款跨度不符是 E11，不阻断其他订单。
  const span = (Date.parse(departure) - Date.parse(arrival)) / DAY_MS;
  if (booking && span !== nights)
    throw new InitializationError(`${source}预订间夜与住宿日期不符`);
  // 原单归集与同名同夜提示使用不同的键，后者不能用于合并订单。
  const guest = required("入住人名称");
  // 房间序号是同订单下的住宿标识之一。
  const room = required("房间序号");
  // 组合键只缩小退款候选范围，不能代替原预订账单 ID 防重。
  const key = JSON.stringify([order, guest, room]);
  // 城市与酒店只用于核对和生成本次内存中的明细。
  const city = required("入住城市");
  // 保留酒店名称，不使用模糊匹配。
  const hotel = required("酒店名称");
  // 维度单独复核，冲突时不强行匹配。
  const dimensions = JSON.stringify([center, city, hotel]);
  return {
    bookedAt: booking ? bookingTime(value("预订日期")) : null,
    approval: booking ? approvalNumber(value("审批单号"), source) : null,
    billId,
    order,
    guest,
    room,
    center,
    city,
    hotel,
    key,
    dimensions,
    arrival,
    departure,
    span,
    nights,
    cents: settlementCents(value("结算金额"), source, booking),
    early: normalize(value("是否提前离店")) === "是",
  };
}

/** 每笔原预订单独归集。多候选仅在维度一致且区间完整覆盖的原单唯一时归入。 */
function allocateRefunds(bookings, refunds, totals) {
  // 即使三项候选条件相同，也不合并不同账单 ID 的预订。
  const orders = bookings.map((booking) => ({
    booking,
    refunds: [],
    reasons: new Set(),
  }));
  for (const refund of refunds) {
    // 先核对成本中心、城市及酒店，再对多候选核对原预订区间。
    const same = orders.filter(
      ({ booking }) => booking.dimensions === refund.dimensions,
    );
    // 单一候选也必须完整覆盖；不能因候选只有一笔而跳过区间校验。
    const candidates = same.filter(
      ({ booking }) =>
        booking.arrival <= refund.arrival &&
        refund.departure <= booking.departure,
    );
    if (candidates.length === 1) {
      candidates[0].refunds.push(refund);
      if (!refund.historical) totals.matched_refunds++;
      continue;
    }
    // 每笔歧义退款只统计一次；受影响的原单各自待核，绝不任选、分摊或抵扣。
    if (!refund.historical) totals.ambiguous_refunds++;
    // 仅说明冲突的判断条件，不将原账单内容写入异常说明。
    const reason = !same.length
      ? "退款的成本中心、酒店名称或城市与原预订不一致"
      : !candidates.length
        ? "没有候选原预订完整覆盖退款行的入住离店区间"
        : "多笔原预订均符合退款维度和日期，无法唯一确定原单";
    // 保留待核依据，未进入歧义范围的其他预订照常核算。
    const affected = candidates.length
      ? candidates
      : same.length
        ? same
        : orders;
    for (const order of affected) {
      order.reasons.add(reason);
      order.refunds.push(refund);
    }
  }
  return orders;
}

/** 只核验已唯一归属的退款。返回具体待核原因，不能用备注或金额推算日期。 */
function reviewRefunds(booking, refunds, totals) {
  if (!refunds.length) return null;
  // 按负间夜累计，先检查超退，再检查单笔退夜的证据。
  const refundedNights = refunds.reduce((sum, row) => sum - row.nights, 0);
  if (refundedNights > booking.nights) {
    totals.over_refunded_orders++;
    return "累计退款间夜超过原预订间夜";
  }
  if (!refundedNights) return "退款间夜为零，缺少仅退差价的证明";
  if (refundedNights === booking.nights)
    return "退回全部间夜，但缺少全部取消或未入住的证明";
  // 多笔普通退夜可按互不重叠的完整区间核对；混合提前离店不猜测退款顺序。
  if (booking.cents + refunds.reduce((sum, item) => sum + item.cents, 0) < 0)
    return "退款金额超过原预订结算金额";
  if (refunds.length > 1) {
    // 只排序副本，不改变来源记录顺序。
    const sorted = refunds
      .slice()
      .sort((left, right) => left.arrival.localeCompare(right.arrival));
    if (
      sorted.some(
        (item, index) =>
          item.early ||
          item.span !== -item.nights ||
          (index > 0 && item.arrival < sorted[index - 1].departure),
      )
    )
      return "多笔退款存在提前离店、区间重叠或间夜不符，无法确认有效住宿夜晚";
    return null;
  }
  // 提前离店行表示实际保留区间，普通退款行表示被剔除的区间。
  const refund = refunds[0];
  if (refund.early) {
    if (refund.arrival !== booking.arrival)
      return "提前离店退款行的入住日与原预订不一致";
    if (refund.span !== booking.nights + refund.nights)
      return "提前离店退款行的住宿跨度与剩余间夜不符（剩余间夜＝原预订间夜＋退款负间夜）";
  } else {
    if (
      refund.arrival < booking.arrival ||
      refund.departure > booking.departure
    )
      return "退订夜晚超出原预订入住离店区间";
    if (refund.span !== refundedNights)
      return "退订区间的日期跨度与退款间夜数的绝对值不符";
  }
  return null;
}

/** 逐夜生成单笔酒店明细。待核订单保留原始依据，但不提供可计夜日期和金额。 */
function previewHotelRow(booking, refunds, pending, input, seen, overlap) {
  // 待核订单保留所有来源，但不抵扣或计夜。
  const deductions = pending ? [] : refunds;
  // 按原日期顺序保留完整有效夜晚，不补齐中间退订的日期。
  const dates = [];
  // 已核实住宿的完整日期清单与核算期内的候选夜数分开统计。
  let periodNights = 0;
  // 有效离店日取最后一个保留夜晚的次日，待核实不填。
  let effectiveDeparture = null;
  // 同名同夜仅作预警，人员身份由 04 核实，绝不因此将另一笔订单挂起。
  const firstDay = Date.parse(booking.arrival);
  for (let offset = 0; offset < booking.span; offset++) {
    // 以夜晚起始日计数，离店当天不计。
    const day = new Date(firstDay + offset * DAY_MS).toISOString().slice(0, 10);
    // 只统计本期的原始重叠和候选间夜。
    const inPeriod = day >= input.periodFrom && day <= input.periodThrough;
    if (inPeriod) {
      // 原始重叠包含待核订单，每个相同维度的夜晚只提示一次。
      const nightKey = JSON.stringify([booking.dimensions, booking.guest, day]);
      if (seen.has(nightKey)) overlap.add(nightKey);
      seen.add(nightKey);
    }
    if (pending) continue;
    if (
      deductions.some((refund) => {
        // 提前离店只保留退款区间；普通退夜只剔除退款区间，中间缺口不补回。
        const inRefund = refund.arrival <= day && day < refund.departure;
        return refund.early ? !inRefund : inRefund;
      })
    )
      continue;
    dates.push(day);
    if (inPeriod) periodNights++;
    effectiveDeparture = new Date(firstDay + (offset + 1) * DAY_MS)
      .toISOString()
      .slice(0, 10);
  }
  // 待核时保留原单和关联退款来源，避免将未核实净额误作零元。
  const cents = pending
    ? null
    : deductions.reduce((sum, item) => sum + item.cents, booking.cents);
  // 金额只在表字段边界转为元。待核时用 null 整体清除上次的有效值。
  const fields = {
    订单号: booking.order,
    预订日期: booking.bookedAt,
    审批单号: booking.approval,
    // 首项恒为原预订，后续退款依据按 ID 排序；换行格式供 04 追溯。
    "来源账单 ID": [
      booking.billId,
      ...refunds.map((row) => row.billId).sort(),
    ].join("\n"),
    入住人: booking.guest,
    成本中心: booking.center,
    房间序号: booking.room,
    酒店名称: booking.hotel,
    酒店城市: booking.city,
    原入住日期: booking.arrival,
    原离店日期: booking.departure,
    有效入住日期: dates[0] || null,
    有效离店日期: effectiveDeparture,
    有效住宿日期明细: dates.join("\n") || null,
    退款处理结果: pending
      ? "待核实"
      : deductions.length
        ? "部分退款"
        : "无退款",
    实际住宿金额: cents === null ? null : cents / 100,
  };
  return { fields, cents, periodNights, fullNights: dates.length };
}

/** 用原始账单标识追溯：E10 每笔退款一行，E11 每笔待核原单一行。 */
function refundIssue(code, source, refunds, reason) {
  // 异常日期取退款首次入账日，不将退款区间猜作实际离店日。
  const posted = refunds.map((row) => row.posted).sort()[0];
  return {
    异常类型: code,
    异常来源: HOTEL_ISSUE_SOURCE,
    来源业务编号: source.billId,
    异常日期: posted,
    异常说明: `${reason}。${code === "E10" ? "本次不抵扣，请核对原预订。" : "本次暂不计夜或计额，请核对退款凭证。"}`,
  };
}

/** 定位同环境同月已占用的补录；失败可能留下部分明细，不能另建一份绕过。 */
async function archiveRows(request, owner) {
  // 按 01 的公式年月过滤，不扫描其他月份原件或日常任务。
  const rows = await readRows(
    request,
    owner.resources.task,
    [
      { name: TASK_FIELDS.type, type: "select" },
      { name: TASK_FIELDS.status, type: "select" },
      { name: TASK_FIELDS.runId, type: "text" },
    ],
    {
      withId: true,
      filter: {
        logic: "and",
        conditions: [
          [TASK_FIELDS.type, "intersects", [owner.expectedTaskType]],
          [TASK_FIELDS.year, "==", owner.periodFrom.slice(0, 4)],
          [
            TASK_FIELDS.month,
            "==",
            String(Number(owner.periodFrom.slice(5, 7))),
          ],
          [TASK_FIELDS.status, "intersects", Object.values(ARCHIVE_STATUS)],
        ],
      },
    },
  );
  if (rows.length > 1)
    throw new InitializationError("同环境同月补录重复，请核实来源");
  for (const { fields } of rows) {
    if (
      scalar(fields[TASK_FIELDS.type]) !== owner.expectedTaskType ||
      !Object.values(ARCHIVE_STATUS).includes(
        scalar(fields[TASK_FIELDS.status]),
      )
    )
      throw new InitializationError("补录查询结果与指定环境或状态不符");
  }
  return rows[0];
}

/** 认领前不应命中任何占用；认领后唯一命中记录、状态和编号必须全部一致。 */
async function uniqueArchive(request, owner) {
  // 查询不是原子锁，工作流仍须按环境和月份串行。
  const row = await archiveRows(request, owner);
  if (!owner.archiveStatus && !row) return;
  if (
    !row ||
    row.id !== owner.recordId ||
    !owner.archiveStatus ||
    scalar(row.fields[TASK_FIELDS.status]) !== owner.archiveStatus ||
    scalar(row.fields[TASK_FIELDS.runId]) !== owner.runId
  )
    throw new InitializationError("同环境同月补录已占用、重复或归属发生变化");
}

/** 精确回读任务，禁止把普通任务、重算或不同补录运行混入。 */
async function readArchive(request, owner, original) {
  // 单条记录包含附件元数据，不使用查找结果中的附件副本。
  const record = await readTask(
    request,
    owner.resources.task.path + "/records/" + owner.recordId,
  );
  validateTaskScope(record, owner);
  // 表单状态允许为空或沿用待计算默认值，阶段始终留空。
  const status = scalar(record[TASK_FIELDS.status]);
  // 只有补录脚本独立发出的编号可作为凭证来源。
  const runId = scalar(record[TASK_FIELDS.runId]);
  if (
    scalar(record[TASK_FIELDS.phase]) ||
    scalar(record["计算结果"]) ||
    (owner.archiveStatus
      ? status !== owner.archiveStatus ||
        typeof runId !== "string" ||
        !ID_PATTERNS.run.test(runId) ||
        !runId.startsWith("import-") ||
        runId !== owner.runId
      : (status && status !== TASK_STATUS.pending) || runId)
  )
    throw new InitializationError("补录状态、阶段或运行编号不符，禁止接管");
  validateAttachment(record[TASK_FIELDS.attachment]);
  if (original) assertSameAttachment(original, record);
  return record;
}

/** 以补录月的入账日全量选择原预订，不按入住日期或下月交集裁剪。 */
function historicalSelection(sheet, columns, allowed, input) {
  // 行号仅用于选择原预订，不作为写入主键。
  const selected = new Set();
  // 关联退款采用与本期相同的订单、入住人、房间序号。
  const keys = new Set();
  /** 提取与 hotelStay 一致的候选键，不要求范围外无关行提供完整字段。 */
  function keyOf(value) {
    return JSON.stringify([
      String(value("订单号") ?? "").trim(),
      normalize(value("入住人名称")),
      normalize(String(value("房间序号") ?? "")),
    ]);
  }
  sheet.eachRow((row, number) => {
    if (number <= HOTEL_SHEET.headerRow) return;
    // 只核对授权主体的入账日期，关联退款可先于原预订出现在文件里。
    const value = (name) => row.getCell(columns[name]).value;
    if (
      !allowed.has(normalize(value("成本中心"))) ||
      normalize(value("费用类型")) !== BILL_TYPES.booking
    )
      return;
    // 账单所属月使用表单的受控起止日，不向前再推一个月。
    const posted = hotelDate(value("入账时间"), "补录入账");
    if (posted < input.periodFrom || posted > input.periodThrough) return;
    selected.add(number);
    keys.add(keyOf(value));
  });
  // 只有命中原预订的关联退款可跨日期保留，服务费不作为历史证据。
  return (number, value) =>
    selected.has(number) ||
    (normalize(value("费用类型")) === BILL_TYPES.refund &&
      keys.has(keyOf(value)));
}

/** 本期入账的所有预订均入表，原住宿交集和有效夜交集仅作统计。 */
function summarizeHotels(groups, totals, input) {
  // 两张表的候选记录与可返回的汇总分开，禁止输出明细。
  const hotels = [];
  // 异常按当前任务来源归集，不按姓名合并。
  const issues = [];
  // 原始重叠只作统计，不作为人员唯一标识或自动退订依据。
  const seen = new Set();
  // 相同成本中心、酒店、城市、姓名和日期的重叠集合。
  const overlap = new Set();
  // 可交给 04 匹配的订单结算净额，全程使用整数分。
  let readyCents = 0;
  for (const { bookings, refunds } of groups.values()) {
    if (!bookings.length) {
      // 仅在授权范围内查找原单，不因住宿在期外而误报无原单。
      const reason = input.historyChecked
        ? "本期及已核对的授权历史中，未找到订单号、入住人和房间序号均匹配的原单"
        : "仅预览当期文件，未找到订单号、入住人和房间序号均匹配的原单，尚未核对历史";
      for (const refund of refunds)
        issues.push(refundIssue("E10", refund, [refund], reason));
      totals.unmatched_refunds += refunds.length;
      totals.e10_count += refunds.length;
      continue;
    }
    // 一笔原预订一行。未唯一归属的退款只作为待核依据，不参与计算。
    for (const order of allocateRefunds(bookings, refunds, totals)) {
      // 只使用本笔预订的退款依据，不把同组其他原单的退款重复算入。
      const { booking, refunds: related, reasons } = order;
      // 交集按原始入住夜统计，不能用待核或退款后的日期反推。
      if (
        booking.arrival <= input.periodThrough &&
        booking.departure > input.periodFrom
      )
        totals.intersecting_bookings++;
      else totals.outside_bookings++;
      // 每笔原预订只建一个 E11，多条歧义原因排序去重，避免随附件行序变化。
      const reason = reasons.size
        ? Array.from(reasons).sort().join("；")
        : reviewRefunds(booking, related, totals);
      if (reason) {
        issues.push(refundIssue("E11", booking, related, reason));
        totals.e11_count++;
      }
      // 完整保留有效夜和净额，另按夜晚起始日统计期内候选间夜。
      const row = previewHotelRow(
        booking,
        related,
        Boolean(reason),
        input,
        seen,
        overlap,
      );
      hotels.push(row.fields);
      if (reason) {
        totals.pending_bookings++;
        continue;
      }
      totals.ready_bookings++;
      totals.full_ready_nights += row.fullNights;
      totals.ready_nights += row.periodNights;
      readyCents += row.cents;
      if (!Number.isSafeInteger(readyCents))
        throw new InitializationError("住宿结算合计超出安全精度");
    }
  }
  totals.overlap_nights = overlap.size;
  totals.ready_settlement_amount = readyCents / 100;
  return { totals, hotels, issues };
}

/** 限定来源视图和入账窗口，先去重再分类，完整保留范围内跨期预订的核对数量。 */
function inspectSheet(sheet, centers, input, historical) {
  // 表头位置映射、实际授权主体、首见账单行号及退款候选按本次调用隔离。
  const columns = hotelColumns(sheet);
  // 不用 args 中的预期名单直接筛选账单。
  const allowed = new Map(centers.map((name) => [normalize(name), name]));
  // 历史只能按原单选择；本期仍取全部在本期入账的预订。
  const selected = historical
    ? historicalSelection(sheet, columns, allowed, input)
    : null;
  // 只保存首行号；同 ID 时在原工作簿中对比整行内容。
  const firstRows = new Map();
  // 每组仅保留判断预订和退款关系必需的维度。
  const groups = new Map();
  // 仅返回范围内汇总，绝不返回员工、订单号、附件信息或原始行。
  const totals = {
    bills: 0,
    duplicates: 0,
    bookings: 0,
    fees: 0,
    refunds: 0,
    intersecting_bookings: 0,
    outside_bookings: 0,
    ready_bookings: 0,
    pending_bookings: 0,
    // 完整有效夜含期外；原 ready_nights 仍仅统计核算期内的候选夜晚。
    full_ready_nights: 0,
    ready_nights: 0,
    overlap_nights: 0,
    ready_settlement_amount: 0,
    e10_count: 0,
    e11_count: 0,
    matched_refunds: 0,
    unmatched_refunds: 0,
    ambiguous_refunds: 0,
    early_departure_refunds: 0,
    over_refunded_orders: 0,
    missing_booking_time: 0,
    bookings_with_approval: 0,
  };
  sheet.eachRow((row, number) => {
    if (number <= HOTEL_SHEET.headerRow) return;
    // 读取原始值而非显示文本，避免长订单号精度丢失后被误接受。
    const value = (name) => row.getCell(columns[name]).value;
    // 先匹配主体，再判断入账日期，范围外数据不参与去重、异常或统计。
    const center = allowed.get(normalize(value("成本中心")));
    if (!center) return;
    if (selected && !selected(number, value)) return;
    // 错误信息只定位行号，不暴露字段内容。
    const source = `酒店第 ${number} 行：`;
    // 半月账单开发基线使用入账日，而非入住日。
    const posted = hotelDate(value("入账时间"), `${source}入账`);
    if (
      !historical &&
      (posted < input.periodFrom || posted > input.periodThrough)
    )
      return;
    // 账单标识可以是安全整数或文本；长订单号必须从源文件起就是数字文本。
    const bill = value("账单ID");
    if (
      !Number.isSafeInteger(bill) &&
      !(typeof bill === "string" && bill.trim())
    ) {
      throw new InitializationError(`${source}账单 ID 缺失或精度异常`);
    }
    // 订单号不经 Number 转换。
    const order = value("订单号");
    if (typeof order !== "string" || !/^\d+$/.test(order.trim()))
      throw new InitializationError(`${source}订单号必须为数字文本`);
    // 账单 ID 不得自带 02、04 用于分隔多条来源的字符。
    const id = String(bill).trim();
    if (/[\r\n,，]/.test(id))
      throw new InitializationError(`${source}账单 ID 含来源分隔符`);
    // 相同 ID 且整行相同只保留一次，冲突时中止并提示核对两行。
    const first = firstRows.get(id);
    if (first) {
      if (
        JSON.stringify(sheet.getRow(first).values) !==
        JSON.stringify(row.values)
      ) {
        throw new InitializationError(
          `${source}账单 ID 与第 ${first} 行内容冲突`,
        );
      }
      totals.duplicates++;
      return;
    }
    firstRows.set(id, number);
    totals.bills++;
    // 服务费不生成住宿，也不要求提供间夜。
    const type = normalize(value("费用类型"));
    if (type === BILL_TYPES.fee) {
      totals.fees++;
      return;
    }
    // 预订、退款分别归集，不能依赖两者在文件中的行序。
    const booking = type === BILL_TYPES.booking;
    if (!booking && type !== BILL_TYPES.refund)
      throw new InitializationError(`${source}未知费用类型`);
    // 仅把核对所需字段传入分组。
    const stay = hotelStay(value, source, order.trim(), center, booking, id);
    // 只用于异常日期，不将原始工作簿行交给写入层。
    stay.posted = posted;
    stay.historical = historical;
    // 分组保留所有候选，存在多个原单时不得取第一条。
    const group = groups.get(stay.key) || { bookings: [], refunds: [] };
    groups.set(stay.key, group);
    if (booking) {
      group.bookings.push(stay);
      totals.bookings++;
      if (!stay.bookedAt) totals.missing_booking_time++;
      if (stay.approval) totals.bookings_with_approval++;
    } else {
      group.refunds.push(stay);
      totals.refunds++;
      if (stay.early) totals.early_departure_refunds++;
    }
  });
  if (!totals.bills)
    throw new InitializationError(
      "酒店账单在指定成本中心和入账日期范围内没有有效记录",
    );
  return { groups, totals };
}

/** 只在内存中解析指定工作表，底层解压或 XML 错误不可携带文件内容进入日志。 */
async function inspectWorkbook(buffer, centers, input, historical = false) {
  // 不将工作簿写入文件系统或作为下游节点输出。
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    throw new InitializationError(
      "酒店工作簿解析失败，请检查文件是否损坏或加密",
    );
  }
  // 只接受指定工作表，不回退到第一张表。
  const sheet = workbook.getWorksheet(HOTEL_SHEET.name);
  if (!sheet)
    throw new InitializationError(`酒店账单缺少工作表：${HOTEL_SHEET.name}`);
  return inspectSheet(sheet, centers, input, historical);
}

/** 首项必须是原预订账单 ID，兼容历史逗号分隔；不凭订单、姓名或房间猜测缺失的来源。 */
function hotelBillIds(fields) {
  // 与 04 使用同一分隔约定，保留原始账单文本及前导零。
  const source = fields["来源账单 ID"];
  // 空项、重复项或缺失的首项均无法安全定位原记录。
  const ids =
    typeof source === "string"
      ? source.split(/\r?\n|[,，]/).map((id) => id.trim())
      : [];
  if (!ids.length || ids.includes("") || new Set(ids).size !== ids.length)
    throw new InitializationError("酒店行程来源账单 ID 缺失或重复，请人工核对");
  return ids;
}

/** 04 只读验证 00 的全部原单及来源身份，不生成历史写入计划。 */
async function planTarget(request, owner, target) {
  // 当前任务和补录任务使用不同的关联筛选，不能相互替代。
  const rows = await readTaskRows(
    request,
    owner,
    target.resource,
    target.columns,
  );
  // 原预订是第一项，后续退款 ID 和顺序也必须与原附件一致。
  const existing = new Map(
    rows.map((row) => [hotelBillIds(row.fields)[0], row]),
  );
  if (existing.size !== rows.length || rows.length !== target.rows.length)
    throw new InitializationError("补录酒店不完整或原预订重复，请核对 00");
  for (const expected of target.rows) {
    // 单选、日期和空值按飞书回读类型归一化，预订日期保留秒。
    const row = existing.get(hotelBillIds(expected)[0]);
    if (
      !row ||
      Object.entries(expected).some(([name, value]) => {
        // 非空但无效的预订时间不能视作原件中的空值。
        const actual = row.fields[name];
        if (name === "预订日期" && actual != null && actual !== "")
          return !bookingTime(actual) || bookingTime(actual) !== value;
        return comparableValue(actual, target.columns[name], name) !== value;
      })
    )
      throw new InitializationError("补录酒店与原件不一致，请核对 00");
  }
  return { existing, creates: [], updates: [] };
}

/** 使用原件完整重建补录月，并核对酒店行；不能把不完整读取当作空历史。 */
async function loadArchive(request, owner, centers, logger, original) {
  await uniqueArchive(request, owner);
  // 原附件是归集旧退款的依据，不能用已扣过退款的净额代替。
  const source = await readArchive(request, owner, original);
  // 原件只在本次调用的内存中处理。
  const buffer = await downloadWorkbook(
    request,
    source[TASK_FIELDS.attachment][0],
    logger,
  );
  // 整月核对，不按下个核算窗口缩减待验证的导入记录。
  const archive = await inspectWorkbook(buffer, centers, owner, true);
  // 复算并保留原始计数以便后续按当前窗口重新归集。
  const expected = summarizeHotels(
    archive.groups,
    { ...archive.totals },
    owner,
  );
  // 只比较 00 写入的字段，严禁修改历史人工结论或关联。
  const plan = await planTarget(request, owner, {
    resource: owner.resources.hotel,
    isIssue: false,
    columns: HOTEL_COLUMNS,
    rows: expected.hotels,
  });
  if (plan.updates.length)
    throw new InitializationError(
      "历史酒店与原始附件不一致，请核对来源，禁止覆盖",
    );
  if (owner.archiveStatus === ARCHIVE_STATUS.completed && plan.creates.length)
    throw new InitializationError(
      "历史酒店尚未完整导入，请先核对 00 的补录结果",
    );
  await readArchive(request, owner, source);
  return { source, owner, plan, archive, expected };
}

/** 本次试算只授权以核算上月为补录来源；不按文件名、行序或运行号猜测。 */
async function priorArchive(request, input, centers, logger) {
  // 仅七项配置的待计算预览只读当前文件。
  if (!input.resources.hotel && input.previewPending) return null;
  // 按核算月月初减一天定位上月，支持一月跨年。
  const first = Date.parse(input.periodFrom.slice(0, 7) + "-01T00:00:00Z");
  // 上月末日也是补录任务的截止日。
  const through = new Date(first - DAY_MS).toISOString().slice(0, 10);
  // 环境仅取工作流固定绑定的普通任务类型，不从表单自由映射。
  const scope = {
    ...input,
    expectedTaskType: input.expectedTaskType + "补录",
    periodFrom: through.slice(0, 7) + "-01",
    periodThrough: through,
  };
  // 缺少已完成补录时仅允许独立单文件预览，真实阶段不得误报无原单。
  const row = await archiveRows(request, scope);
  if (!row && input.previewPending) return null;
  if (
    !row ||
    row.id === input.recordId ||
    scalar(row.fields[TASK_FIELDS.status]) !== ARCHIVE_STATUS.completed
  )
    throw new InitializationError(
      "未找到同环境上月唯一已完成补录，请先核实 00",
    );
  // 与日常认领完全分离，保留补录行自己的编号和原附件。
  const owner = {
    ...scope,
    recordId: row.id,
    archiveStatus: ARCHIVE_STATUS.completed,
    runId: scalar(row.fields[TASK_FIELDS.runId]),
  };
  return loadArchive(request, owner, centers, logger);
}

/** 按原始账单事实比较跨文件的重复行，入账月份不同不重复计退款。 */
function sameEvidence(left, right) {
  return [
    "key",
    "dimensions",
    "arrival",
    "departure",
    "nights",
    "cents",
    "early",
    "approval",
    "bookedAt",
  ].every((field) => left[field] === right[field]);
}

/** 计算本期结果和历史酒店的只读有效夜投影。投影只供独立复算和校验，绝不作为本期新预订写入。 */
function reconcileHotels(current, history, input) {
  // 未找到补录的独立预览不作正式无原单裁定。
  if (!history) {
    // 仅预览文件本身，明确标识范围，禁止将结果用于真实调度。
    const preview = summarizeHotels(current.groups, current.totals, input);
    preview.totals.history_checked = false;
    return preview;
  }
  if (history.plan.creates.length)
    throw new InitializationError("历史酒店尚未完整导入，请先完成 00 并回读");
  // 复制归集数组，不修改旧附件的解析结果或 00 的核对计划。
  const prior = new Map();
  // 全文件按账单 ID 查重，跨组冲突同样不能静默忽略。
  const known = new Map();
  for (const [key, group] of history.archive.groups) {
    prior.set(key, {
      bookings: group.bookings,
      refunds: group.refunds.slice(),
    });
    for (const item of [...group.bookings, ...group.refunds])
      known.set(item.billId, item);
  }
  // 本期有候选时仍由本期分流，不因维度冲突改找另一张历史单。
  const local = new Map();
  // 精确记录本期退款移至历史核对的旧异常业务键，不接受仅凭同订单号认领旧行。
  const priorRefunds = new Set();
  // 独立计数，避免将历史预订或退款重复计入本期账单基线。
  let duplicateRefunds = 0;
  for (const [key, group] of current.groups) {
    if (group.bookings.some((item) => known.has(item.billId)))
      throw new InitializationError(
        "本期预订账单 ID 与历史来源重复，请核对，禁止重复入账",
      );
    // 已见退款只在证据完全一致时跳过，冲突时不扣减。
    const refunds = group.refunds.filter((item) => {
      // 首次出现的本期退款仍按本期优先规则处理。
      const previous = known.get(item.billId);
      if (!previous) return true;
      if (!sameEvidence(previous, item))
        throw new InitializationError("跨期账单 ID 相同但退款证据冲突");
      duplicateRefunds++;
      return false;
    });
    if (!group.bookings.length && prior.has(key)) {
      prior.get(key).refunds.push(...refunds);
      for (const refund of group.refunds)
        priorRefunds.add(JSON.stringify(["E10", refund.billId, refund.posted]));
    } else local.set(key, { bookings: group.bookings, refunds });
  }
  // 只把本期订单放入 02 写计划；历史关联仍保留原记录 ID。
  const result = summarizeHotels(local, current.totals, {
    ...input,
    historyChecked: true,
  });
  result.priorRefunds = priorRefunds;
  // 全月证据均参与查重；仅本期相交的原单或本期退款涉及的订单组进入本次复算。
  const relevant = new Map(
    [...prior].filter(
      ([, group]) =>
        group.refunds.some((refund) => !refund.historical) ||
        group.bookings.some(
          (booking) =>
            booking.arrival <= input.periodThrough &&
            booking.departure > input.periodFrom,
        ),
    ),
  );
  // 复用同一套完整区间、累计退款和提前离店规则，仅生成历史住宿证据。
  const carried = summarizeHotels(
    relevant,
    {
      ...history.archive.totals,
      matched_refunds: 0,
      ambiguous_refunds: 0,
      e11_count: 0,
    },
    input,
  );
  // 按已去重的退款账单确定本期归属。历史原单不等于本期没有新退款。
  const currentRefunds = new Map();
  for (const group of relevant.values()) {
    for (const refund of group.refunds) {
      if (!refund.historical) currentRefunds.set(refund.billId, refund.posted);
    }
  }
  // 历史既有异常不复制；仅为本期新增退款实际涉及的待核原单保留 E11。
  const conflicts = new Map(
    carried.issues
      .filter((issue) => issue.异常类型 === "E11")
      .map((issue) => [issue.来源业务编号, issue]),
  );
  result.evidence = carried.hotels.map((fields) => {
    // 首项为历史原单，后续是已分配到该原单的退款凭据。
    const [bill, ...refunds] = hotelBillIds(fields);
    const currentIds = refunds.filter((id) => currentRefunds.has(id));
    const conflict = conflicts.get(bill);
    if (conflict && currentIds.length) {
      // 异常日期取触发本轮复核的首个本期入账日，不沿用旧退款日期。
      const posted = currentIds.map((id) => currentRefunds.get(id)).sort()[0];
      result.issues.push({ ...conflict, 异常日期: posted });
      result.totals.e11_count++;
    }
    // 当前退款标识只供 04 判定异常归属，不回写旧酒店行。
    return {
      id: history.plan.existing.get(bill).id,
      fields,
      historical: true,
      currentIds,
    };
  });
  // 历史订单仅作凭证，不并入本期酒店新增数。
  Object.assign(result.totals, {
    history_checked: true,
    historical_bookings: history.expected.totals.bookings,
    historical_referenced_bookings: carried.hotels.length,
    historical_ready_nights: carried.totals.ready_nights,
    historical_matched_refunds: carried.totals.matched_refunds,
    historical_duplicate_refunds: duplicateRefunds,
  });
  return result;
}

/** 先核对上月补录与原件，再合并本期退款，只保留本次涉及的历史引用。 */
async function readSupplement(
  request,
  input,
  original,
  centers,
  logger,
  hotelRows,
) {
  // 02 与 04 分开调度，不能把上游计数或补录行的旧有效夜直接当作最新结果。
  const archive = await priorArchive(request, input, centers, logger);
  // 本期原单和退款也必须重新查重、归集，不能只读历史酒店表面值。
  const buffer = await downloadWorkbook(
    request,
    original[TASK_FIELDS.attachment][0],
    logger,
  );
  // 复算仅供本轮引用，日常酒店写入仍归 02 负责。
  const current = await inspectWorkbook(buffer, centers, input);
  // 包括待核原单以便定位 E11；实际可计夜数仍由本期有效夜和已发生条件限制。
  const { evidence, hotels } = reconcileHotels(current, archive, input);
  // 每张本期原单都要能定位到 02 的行；有号或时间丢失时不能按无号、时间不明降级。
  const byBill = new Map(
    hotelRows.map(({ fields }) => [hotelBillIds(fields)[0], fields]),
  );
  if (byBill.size !== hotelRows.length)
    throw new InitializationError("本期酒店原预订账单重复，请核对 02");
  for (const booking of hotels) {
    // 比较北京时间完整秒值，而不是视图显示的分钟或入住日期。
    const row = byBill.get(hotelBillIds(booking)[0]);
    if (
      !row ||
      approvalNumber(row.审批单号, "酒店行程") !== booking.审批单号 ||
      bookingTime(row.预订日期) !== booking.预订日期
    )
      throw new InitializationError(
        "本期酒店原单、审批单号或预订时间与原件不一致，请核对 02",
      );
  }
  await readArchive(request, archive.owner, archive.source);
  logger.info(
    `补录核对预订=${archive.expected.totals.bookings}，本期引用候选=${evidence.length}`,
  );
  return { evidence, owner: archive.owner, source: archive.source };
}

/** 将关联单元格转换为去重后的记录 ID 列表。 */
function linkIds(value) {
  // 未赋值、飞书回读的 null 与计划中的空数组代表同一个空集合。
  if (value == null || value === "") return [];
  if (!Array.isArray(value)) throw new InitializationError("关联字段格式异常");
  // 计划使用字符串 ID，飞书返回对象数组；非空的非法值不能当作空关联跳过。
  const ids = value.map((item) => (typeof item === "string" ? item : item?.id));
  if (ids.some((id) => typeof id !== "string" || !ID_PATTERNS.record.test(id)))
    throw new InitializationError("关联记录标识无效");
  return Array.from(new Set(ids)).sort();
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

/** 生成闭区间自然日列表，不从酒店起止日期补回已退夜晚。 */
function dateRange(from, through) {
  // 空区间表示当日往返没有住宿夜，但仍可能有一个出差自然日。
  if (from > through) return [];
  const dates = [];
  let current = from;
  while (current <= through) {
    dates.push(current);
    current = shiftDate(current, 1);
  }
  return dates;
}

/** 从文本中读取审批行程的自然日，无法解析时返回空值供异常分流。 */
function tryDate(value) {
  // 03 保留了上午、下午和钟点文本，04 只需要其中的自然日。
  if (typeof value !== "string" || !value.trim()) return null;
  try {
    return dateOnly(value.trim(), "行程时间");
  } catch {
    return null;
  }
}

/** 将酒店的有效住宿日期明细解析为去重升序的自然日列表。 */
function parseHotelNights(value) {
  // 待核实酒店的有效日期按规则留空，不能从原入住离店日期倒推。
  if (typeof value !== "string" || !value.trim()) return [];
  const dates = value
    .split(/\s+/)
    .filter(Boolean)
    .map((item) => dateOnly(item, "有效住宿日期明细"));
  return Array.from(new Set(dates)).sort();
}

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

/** 生成日明细展示城市，保留审批原始路径，不虚构具体钟点或城市顺序。 */
function displayCity(origin, destination) {
  // 目的城市优先；为空时才回退到出发城市。
  const value =
    typeof destination === "string" && destination.trim()
      ? destination.trim()
      : typeof origin === "string"
        ? origin.trim()
        : "";
  return value || null;
}

/** 判断一条酒店住宿夜是否处于审批行程的住宿区间。 */
function travelCoversNight(travel, night) {
  // 入住夜包含审批开始日，不包含审批结束日；结束日通常是返程日。
  return travel.startDate <= night && night < travel.endDate;
}

/** 读取已结束同类任务在本期到期的原始住宿；仅按当前来源范围取数，绝不写历史任务。 */
async function readCarryOver(
  request,
  input,
  centers,
  currentHotels,
  supplement,
) {
  // 同类、已封存任务才可作为稳定证据，测试/正式相互隔离。
  const states = [TASK_STATUS.completed, TASK_STATUS.confirmed];
  const tasks = await readRows(
    request,
    input.resources.task,
    [
      { name: TASK_FIELDS.type, type: "select" },
      { name: TASK_FIELDS.status, type: "select" },
      { name: TASK_FIELDS.through, type: "datetime" },
    ],
    {
      withId: true,
      filter: {
        logic: "and",
        conditions: [
          [TASK_FIELDS.type, "intersects", [input.expectedTaskType]],
          [TASK_FIELDS.status, "intersects", states],
        ],
      },
    },
  );
  // 只取已结束的前期任务，不跨入其他运行中的批次。
  const priorIds = tasks
    .filter(
      ({ id, fields }) =>
        id !== input.recordId &&
        scalar(fields[TASK_FIELDS.type]) === input.expectedTaskType &&
        states.includes(scalar(fields[TASK_FIELDS.status])) &&
        dateOnly(fields[TASK_FIELDS.through], "历史任务结束日") <
          input.periodFrom,
    )
    .map(({ id }) => id);
  // 来源、人员日期只在本次调用内保留，不能把历史记录加入当前表的更新计划。
  const carried = [...supplement.evidence];
  // 历史日明细以人员记录和自然日查重，不能再为同一天另建一行。
  const settled = new Set();
  // 只采用对照视图内的完整主体名。
  const allowed = new Set(centers.map(normalize));
  // 本批有晚到的住宿时，再核对历史日明细，避免重复产生已结算的人日。
  const lateDates = new Set(
    currentHotels.flatMap(({ fields }) =>
      parseHotelNights(fields.有效住宿日期明细).filter(
        (date) => date < input.periodFrom && date <= input.lastNight,
      ),
    ),
  );
  // 按短批次限定记录关联，避免长查询串；回读后再次检查归属。
  for (let offset = 0; offset < priorIds.length; offset += 30) {
    // 限制本批允许引用的历史任务。
    const ids = priorIds.slice(offset, offset + 30);
    /** 历史记录必须唯一归属于已核对的指定任务。 */
    async function history(resource, columns, conditions) {
      // 条件同时限定任务归属和日期。
      const rows = await readRows(
        request,
        resource,
        Object.entries(columns).map(([name, type]) => ({ name, type })),
        {
          withId: true,
          filter: {
            logic: "and",
            conditions: [["计算任务", "intersects", ids], ...conditions],
          },
        },
      );
      for (const row of rows) {
        // 不信任多任务共享的来源明细。
        const owners = linkIds(row.fields.计算任务);
        if (owners.length !== 1 || !ids.includes(owners[0]))
          throw new InitializationError("跨期明细归属不符，停止关联");
      }
      return rows;
    }
    // 起止日仅减少候选量，实际夜晚必须来自有效住宿日期明细。
    if (input.periodFrom <= input.lastNight) {
      // 旧预订区间只作粗筛，不能据此直接计夜。
      const rows = await history(input.resources.hotel, HOTEL_SOURCE_COLUMNS, [
        ["原离店日期", ">", `ExactDate(${input.periodFrom})`],
        ["原入住日期", "<", `ExactDate(${shiftDate(input.lastNight, 1)})`],
      ]);
      for (const row of rows) {
        // 仅复用本期有有效住宿夜的旧行。
        const fields = row.fields;
        if (!allowed.has(normalize(fields.成本中心))) continue;
        // 待核实或全退不继承旧清单。
        if (!["无退款", "部分退款"].includes(scalar(fields.退款处理结果)))
          continue;
        const nights = parseHotelNights(fields.有效住宿日期明细);
        if (
          nights.some(
            (date) => date >= input.periodFrom && date <= input.lastNight,
          )
        )
          carried.push({ ...row, historical: true });
      }
    }
    if (lateDates.size) {
      // 只为晚到账单查询最早相关日期以后的历史人日。
      const past = await history(
        input.resources.daily,
        { 计算任务: "link", 关联人员: "link", 核算日期: "datetime" },
        [
          [
            "核算日期",
            ">",
            `ExactDate(${shiftDate(Array.from(lateDates).sort()[0], -1)})`,
          ],
          ["核算日期", "<", `ExactDate(${input.periodFrom})`],
        ],
      );
      for (const row of past) {
        // 历史同人同日不重复计发，无需读取旧金额。
        const people = linkIds(row.fields.关联人员);
        if (people.length !== 1)
          throw new InitializationError("历史日明细人员不唯一");
        settled.add(dailyKey(row.fields));
      }
    }
  }
  // 同一原预订账单重复出现仅使用一次；内容不一致不能任意择一。
  const seen = new Map();
  // 以当前记录优先，防止写回已封存的酒店。
  const hotels = [];
  for (const row of [...currentHotels, ...carried]) {
    // 原预订账单 ID 固定为第一项。
    const fields = row.fields;
    const bill = splitSourceBillIds(fields["来源账单 ID"])[0];
    if (!bill) throw new InitializationError("酒店缺少预订来源账单 ID");
    // 同一账单的主体、人员、城市及有效夜必须一致。
    const evidence = JSON.stringify([
      fields.订单号,
      fields.入住人,
      fields.成本中心,
      fields.酒店城市,
      approvalNumber(fields.审批单号, "酒店行程"),
      bookingTime(fields.预订日期),
      scalar(fields.退款处理结果),
      parseHotelNights(fields.有效住宿日期明细),
    ]);
    if (seen.has(bill)) {
      if (seen.get(bill) !== evidence)
        throw new InitializationError(
          "跨期同一预订账单的住宿证据不一致，请核对退款或改订",
        );
      continue;
    }
    seen.set(bill, evidence);
    hotels.push(row);
  }
  return { hotels, settled };
}

/** 从任务关联字段读取并校验当前任务记录 ID。 */
function assertCurrentTaskLink(fields, input, resourceName) {
  // 关联任务必须是唯一的当前任务，不能用视图范围代替记录关联。
  const ids = linkIds(fields.计算任务);
  if (ids.length !== 1 || ids[0] !== input.recordId)
    throw new InitializationError(`${resourceName}关联任务不唯一或不符`);
}

/** 读取报销人对照表对应的人员总表记录，并建立姓名加成本中心索引。 */
async function readPeople(request, input, logger) {
  // 人员记录 ID 由关联人员目标表提供，不能使用报销人对照表记录 ID。
  const rows = await readRows(
    request,
    input.resources.person,
    Object.entries(PERSON_COLUMNS).map(([name, type]) => ({ name, type })),
    { withId: true },
  );
  const peopleByKey = new Map();
  for (const row of rows) {
    // 人员字段和成本中心查找字段缺失时不参与自动匹配，不能猜测人员归属。
    const name = scalar(row.fields.人员);
    const center = scalar(row.fields.成本中心名称);
    if (!name || !center) continue;
    const key = personKey(name, center);
    const matched = peopleByKey.get(key) || [];
    matched.push({
      id: row.id,
      name,
      center,
      policy: personPolicy(row.fields),
    });
    peopleByKey.set(key, matched);
  }
  logger.info(`人员索引=${peopleByKey.size}，人员记录=${rows.length}`);
  return peopleByKey;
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

/** 从人员索引中取唯一人员；零个或多个候选均返回不可自动匹配。 */
function findUniquePerson(peopleByKey, name, center) {
  // 姓名为空、主体为空或同名同主体多人均不能兜底。
  const candidates = peopleByKey.get(personKey(name, center)) || [];
  return candidates.length === 1 ? candidates[0] : null;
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

/** 归并同一人日的分段依据，04 只记录分项决定，不覆盖 05 的天数或金额。 */
function dailyPolicy(entry) {
  // 优先采用精确命中的原审批段；否则以应过夜的分段判断，返程日只留日间段。
  const policy = entry.person.policy;
  if (policy.error) return policy;
  // 普通人员不需要额外的规则条件。
  if (!policy.rule)
    return { note: "标准规则：伙食正常核算，需要住宿凭证。", needsHotel: true };
  // 多笔、冲突住宿不能任选一家作为待遇依据。
  const unique = entry.hotels.size === 1 && !entry.conflicts.size;
  const hotelCity = unique ? [...entry.hotels.values()][0] : null;
  const parts = unique
    ? entry.matchedParts
    : entry.parts.filter(
        (part) => !entry.overnight || travelCoversNight(part, entry.date),
      );
  // 命中条件不同不能擅取待遇更高或更低的一段。
  const decisions = new Set(
    parts.flatMap((part) => policyHits(policy, part, hotelCity)),
  );
  if (decisions.size !== 1)
    return {
      error: `${policy.rule}在当日分段的适用范围不一致，请核实实际路线。`,
    };
  const hit = decisions.has(true);
  // 记录判断所用的城市或方向，便于财务从日明细反查原始依据。
  const routes = [
    ...new Set(parts.map((part) => `${part.origin}→${part.destination}`)),
  ];
  const scene =
    policy.rule === "指定路线"
      ? routes.join("、")
      : hotelCity ||
        [...new Set(parts.map((part) => part.destination))].join("、");
  const meal = hit ? policy.meal : "正常核算";
  const evidence = hit ? policy.evidence : "需要";
  /** 已排除的项目明确为零，正常核算项目交由后续标准核对。 */
  function decision(value) {
    return value === "不予补助" ? "不予补助（0）" : value;
  }
  return {
    note: `${policy.rule}（${scene}）${hit ? "命中" : "未命中"}：伙食${decision(meal)}，${evidence}住宿凭证。`,
    needsHotel: evidence === "需要",
  };
}

/** 判断入住人是否包含多个姓名，避免把合住订单分配给第一位人员。 */
function hasMultiplePeople(value) {
  // 仅识别常见分隔符；普通中文姓名不受影响。
  return (
    typeof value === "string" &&
    value.split(/[、,，\/\n]/).filter((item) => item.trim()).length > 1
  );
}

/** 将酒店来源账单字段拆成去重后的原始账单标识。 */
function splitSourceBillIds(value) {
  // 02 使用换行保存预订和退款账单标识，兼容逗号分隔的历史值。
  const text = scalar(value);
  if (typeof text !== "string" || !text.trim()) return [];
  return Array.from(
    new Set(
      text
        .split(/[\n,，]/)
        .map((item) => item.trim())
        .filter(Boolean),
    ),
  );
}

/** 将审批自然日裁剪到当前任务核算期内。 */
function clipDateRange(from, through, scopeFrom, scopeThrough) {
  // 核算期外的审批日不生成日明细，但仍保留原始行程用于酒店匹配。
  const clippedFrom = from > scopeFrom ? from : scopeFrom;
  const clippedThrough = through < scopeThrough ? through : scopeThrough;
  return dateRange(clippedFrom, clippedThrough);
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

/** 异常关联按记录 ID 去重，不清空人工结论、附件或处理状态。 */
function issueLinks(ids) {
  return linkIds(ids).map((id) => ({ id }));
}

/** 判断酒店异常是否只关联历史补录记录，避免把历史异常重复带入当前任务。 */
function isHistoricalOnlyHotelIssue(fields, hotelRows) {
  // 只有酒店退款异常且能唯一定位到历史酒店时才执行隔离。
  if (
    issueOrigin(fields) !== "酒店账单" ||
    !["E10", "E11"].includes(scalar(fields.异常类型))
  )
    return false;
  const source = scalar(fields.来源业务编号);
  if (!source) return false;
  const matched = hotelRows.filter(({ fields: hotel }) =>
    splitSourceBillIds(hotel["来源账单 ID"]).includes(source),
  );
  // 原单在上月、本期新入账退款产生的 E11 仍须人工复核；不能因原单月份自动关单。
  return (
    matched.length > 0 &&
    matched.every(
      (row) =>
        row.historical &&
        !(scalar(fields.异常类型) === "E11"
          ? row.currentIds?.length
          : row.currentIds?.includes(source)),
    )
  );
}

/** 对历史异常的旧复制行保留审计记录，但不再要求当前财务处理。 */
function normalizeHistoricalOnlyHotelIssue(fields, hotelRows) {
  // 已经有人工结论的记录不得自动改判或覆盖。
  if (
    !isHistoricalOnlyHotelIssue(fields, hotelRows) ||
    scalar(fields.处理状态) !== "待处理"
  )
    return fields;
  const description = scalar(fields.异常说明) || "历史酒店异常";
  return {
    ...fields,
    处理状态: "无需处理",
    异常说明: `${description}。历史补录异常保留在原补录任务，本任务不重复处理。`,
  };
}

/** 按账单或申请编号补齐上游异常的可点击来源，缺少原单时不猜测关联。 */
function upstreamIssues(rows, hotelRows, travelRows, hotelLinks, travelLinks) {
  // 04 的旧结果通过本轮重建比较；上游异常只能补充链接，不覆盖业务说明。
  const issues = new Map();
  for (const { fields } of rows) {
    // 异常类型和来源业务编号必须一并核对。
    const type = scalar(fields.异常类型);
    const source = scalar(fields.来源业务编号);
    // E10/E11 的来源唯一；其他旧行不可凭说明文案猜归属。
    const origin = issueOrigin(fields);
    const refund = origin === "酒店账单";
    if (!refund && origin !== "差旅审批") continue;
    // 仅按完整来源编号反查，不按姓名或编号片段关联。
    const hotels = refund
      ? hotelRows.filter(({ fields: hotel }) =>
          splitSourceBillIds(hotel["来源账单 ID"]).includes(source),
        )
      : [];
    // 分段审批可能对应多条独立行程，全部保留。
    const travels = refund
      ? []
      : travelRows.filter(({ fields: travel }) => {
          // 旧版整组异常和单张原审批都能精确定位，不做子串匹配。
          const numbers = approvalKey(travel.申请编号 || "");
          return (
            numbers === approvalKey(source) ||
            numbers.split("\n").includes(source)
          );
        });
    // 只补充同一来源唯一确认的人员，不用订单尾号或姓名模糊查询。
    const people = new Set([
      ...hotels.flatMap((row) => hotelLinks.get(row.id)?.人员 || []),
      ...travels.flatMap((row) => travelLinks.get(row.id)?.人员 || []),
    ]);
    const normalized = normalizeHistoricalOnlyHotelIssue(fields, hotelRows);
    issues.set(issueKey(normalized), {
      ...normalized,
      异常来源: refund ? "酒店账单" : "差旅审批",
      关联酒店行程: issueLinks(hotels.map((row) => row.id)),
      关联差旅行程: issueLinks(travels.map((row) => row.id)),
      涉及人员:
        people.size === 1 ? issueLinks([...people]) : normalized.涉及人员,
    });
  }
  return issues;
}

/** 同一业务键保留所有命中来源，已存在的上游异常仍归原阶段负责。 */
function pushIssue(
  issues,
  input,
  type,
  source,
  date,
  description,
  people,
  hotels,
  travels,
) {
  // 日期由实际冲突夜提供，不能一律填首个入住日。
  const fields = {
    计算任务: [{ id: input.recordId }],
    异常来源: "行程关联",
    异常类型: type,
    来源业务编号: source,
    异常日期: date,
    异常说明: description || MATCH_ISSUES[type],
  };
  // 相同来源的同一冲突允许补齐多条可点击链接。
  const key = issueKey(fields);
  const existing = issues.get(key);
  const issue = existing || fields;
  for (const [name, ids] of [
    ["涉及人员", people],
    ["关联酒店行程", hotels],
    ["关联差旅行程", travels],
  ]) {
    issue[name] = issueLinks([...linkIds(issue[name]), ...ids]);
  }
  issues.set(key, issue);
  return issue;
}

/** 没有有效审批时只用原预订时间解释制度边界，不推断出差起止日期。 */
function missingApproval(hotel, approvalStart) {
  // 已有号码不能用其他审批替代；查不到不等于同步源一定缺单。
  const evidence = hotel.approval
    ? "酒店审批单号未在本任务的有效行程中找到，未改配其他审批。"
    : "酒店账单未提供审批单号，该夜也没有同人同主体的有效审批覆盖。";
  // 即使明确免补证，也须保留实际切换时点的分类，不能抹去缺证事实。
  const timing = !hotel.bookedAt
    ? "预订时间缺失或无效，无法判断是否属于启用前订单。"
    : hotel.bookedAt < approvalStart
      ? "属强制审批启用前订单。"
      : "属强制审批启用后订单。";
  if (exemptWithoutTravel(hotel))
    return `${evidence}${timing}${hotel.person.policy.rule}：伙食不予补助，无需补证。`;
  if (!hotel.bookedAt) return `${evidence}${timing}请核实原预订时间。`;
  if (hotel.bookedAt < approvalStart)
    return `${evidence}${timing}无须补造审批；如需核算，请财务核实实际出差及起止日期。`;
  return `${evidence}${timing}请核对账单编号、审批状态和同步情况。`;
}

/** 每晚先限定原审批编号，再核实人、主体、日期和城市；只有无号时才按其他维度匹配。 */
function matchNight(hotel, night, travels, approvalStart) {
  // 与号码相符的原始段必须独立覆盖该夜，不能借用同一合并行内其他编号的路线。
  const numbered = hotel.approval
    ? travels.filter((travel) =>
        travel.parts.some((part) => part.number === hotel.approval),
      )
    : travels;
  // 人员记录由姓名及成本中心唯一确定，不跨主体配对。
  const owned = numbered.filter(
    (travel) => travel.person.id === hotel.person.id,
  );
  if (hotel.approval && numbered.length && !owned.length)
    return {
      code: "E07",
      reason: "酒店审批单号对应的出差人或成本中心与酒店不符，未改配其他审批。",
      candidates: numbered,
    };
  // 每个合并行仍只计一个候选，同时保留本夜实际命中的原始分段。
  const covered = owned
    .map(({ id, parts }) => ({
      id,
      parts: parts.filter(
        (part) =>
          (!hotel.approval || part.number === hotel.approval) &&
          travelCoversNight(part, night),
      ),
    }))
    .filter((row) => row.parts.length);
  if (!covered.length) {
    if (hotel.approval && owned.length)
      return {
        code: "E07",
        reason: "酒店审批单号对应的原始分段不覆盖该住宿夜，未借用其他分段。",
        candidates: owned,
      };
    return {
      code: "E04",
      reason: missingApproval(hotel, approvalStart),
      candidates: [],
    };
  }
  // 日期匹配后才核对城市，保留全部真实冲突来源供核实。
  const matched = covered
    .map(({ id, parts }) => ({
      id,
      parts: parts.filter((part) =>
        cityMatches(hotel.city, part.origin, part.destination),
      ),
    }))
    .filter((row) => row.parts.length);
  if (matched.length === 1) return { travel: matched[0] };
  if (matched.length > 1)
    return {
      code: "E07",
      reason: `该住宿夜同时匹配 ${matched.length} 条独立审批，无法唯一确定对应行程。`,
      candidates: matched,
    };
  // 原始路径用于财务核对，不写入运行日志。
  const routes = new Set(
    covered.flatMap((row) =>
      row.parts.map((part) => `${part.origin}→${part.destination}`),
    ),
  );
  return {
    code: "E07",
    reason: `酒店城市「${hotel.city || "未填写"}」与${hotel.approval ? "指定审批" : "当晚审批"}路线「${[...routes].sort().join("、")}」不匹配。`,
    candidates: covered,
  };
}

/** 缺少审批时只有全程或明确两地伙食不予补助且免凭证才无需补证；单看酒店不得推断路线方向。 */
function exemptWithoutTravel(hotel) {
  // 伙食免补且无需住宿凭证才可免除该笔补助的补证，不能据此确认出差事实。
  const policy = hotel.person.policy;
  if (policy.meal !== "不予补助" || policy.evidence !== "无需") return false;
  return (
    policy.rule === "全程特殊" ||
    (["双BASE地", "外派人员"].includes(policy.rule) &&
      policy.cities.includes(cityKey(hotel.city)))
  );
}

/** 只为本次任务有资格核算的夜晚建立匹配，历史酒店引用不得写回旧任务。 */
function buildMatchModel(
  input,
  peopleByKey,
  hotelRows,
  travelRows,
  existingIssueRows,
  logger,
  settled = new Set(),
) {
  // 两个更新计划只供当前任务双向关联使用。
  const hotelLinks = new Map();
  // 差旅行程编号到人员、酒店关联的映射。
  const travelLinks = new Map();
  // 仅通过校验的分段行程与住宿进入匹配。
  const validTravels = [];
  const validHotels = [];
  // 上游异常与本阶段异常分来源保存。
  const issues = new Map();
  // 仅给新建的免凭证且无伙食补贴的缺证记录设置初始状态，不覆盖旧行人工状态。
  const exemptIssues = new Set();
  // 逐人逐夜索引；同一合并审批命中两段也只能作为一条候选。
  const dailyMap = new Map();
  // 区分未来待核算订单和本批晚到的人员日期。
  const deferred = new Set();
  const late = new Set();
  // 已由 03 登记的同行人异常仅补链接，跨期时也不得另建一条。
  const companionIssues = new Set(
    existingIssueRows
      .filter(
        ({ fields }) =>
          scalar(fields.异常类型) === "E05" &&
          issueOrigin(fields) === "差旅审批",
      )
      .map(({ fields }) => approvalKey(scalar(fields.来源业务编号))),
  );
  /** 分别说明缺少人员还是同名多候选。 */
  function personReason(name, center, role) {
    // 只说明匹配数量，不向日志或异常说明附加人员明细。
    const count = peopleByKey.get(personKey(name, center))?.length || 0;
    return count
      ? role + "在该成本中心匹配到 " + count + " 条人员记录，无法唯一确定。"
      : role + "在该成本中心的人员总表中没有匹配记录，请核对姓名和成本中心。";
  }
  // 人员关联可预先完成，未来夜不登记缺审批或人员异常。
  for (const { id, fields, historical } of hotelRows) {
    // 同订单可以有多笔不同预订，用原账单标识精确定位冲突。
    const order = splitSourceBillIds(fields["来源账单 ID"])[0];
    // 姓名和主体需共同唯一确定人员。
    const name = scalar(fields.入住人);
    const center = scalar(fields.成本中心);
    // 多人入住不能任选一人承担整笔住宿。
    const multiple = hasMultiplePeople(name);
    const person =
      name && center && !multiple
        ? findUniquePerson(peopleByKey, name, center)
        : null;
    hotelLinks.set(id, { 人员: person ? [person.id] : [], 行程: [] });
    // 待核实及全额退款不得参与核算，即使存在旧日期也不使用。
    if (!["无退款", "部分退款"].includes(scalar(fields.退款处理结果))) continue;
    const nights = parseHotelNights(fields.有效住宿日期明细).filter((night) => {
      if (historical && night < input.periodFrom) return false;
      if (night > input.lastNight) {
        if (!historical) deferred.add(id);
        return false;
      }
      return true;
    });
    if (!nights.length) continue;
    if (!person) {
      pushIssue(
        issues,
        input,
        multiple ? "E06" : "E02",
        order,
        nights[0],
        multiple
          ? "酒店订单含多位入住人，请逐人核实房间和住宿夜。"
          : personReason(name, center, "入住人"),
        [],
        [id],
        [],
      );
      continue;
    }
    // 历史已存在的人日不再生成第二份补助；新到凭证需要人工核对原单。
    const eligible = [];
    for (const night of nights) {
      // 与历史日明细的业务键保持一致。
      const key = JSON.stringify([person.id, night]);
      if (settled.has(key)) {
        pushIssue(
          issues,
          input,
          "E08",
          order,
          night,
          "历史任务已有该人员当日明细，晚到酒店账单不重复计补，请核对原结果。",
          [person.id],
          [id],
          [],
        );
        continue;
      }
      if (night < input.periodFrom) late.add(key);
      eligible.push(night);
    }
    validHotels.push({
      id,
      order,
      person,
      historical,
      approval: approvalNumber(fields.审批单号, "酒店行程"),
      bookedAt: bookingTime(fields.预订日期),
      city: scalar(fields.酒店城市),
      nights: eligible,
    });
  }
  // 读取审批日时使用各原始段的并集，不以展示的首末日期填补空档。
  for (const { id, fields, segments } of travelRows) {
    // 来源保留合并后的完整申请编号。
    const application = approvalKey(scalar(fields.申请编号)) || id;
    // 发起人和成本中心必须唯一匹配人员总表。
    const name = scalar(fields.出差人);
    const center = scalar(fields.成本中心);
    const person =
      name && center ? findUniquePerson(peopleByKey, name, center) : null;
    // 首末日期只校验显示区间，不代替原始分段。
    const start = tryDate(fields.开始时间);
    const end = tryDate(fields.结束时间);
    // 同行审批在核实前整体挂起。
    const companions = normalize(fields.同行人);
    travelLinks.set(id, { 人员: person ? [person.id] : [], 酒店: [] });
    if (!person || companions || !start || !end || start > end) {
      // 已登记的同行事项保留 03 确认的日期和说明。
      if (person && companions && companionIssues.has(application)) continue;
      const code = !person ? "E02" : companions ? "E05" : "E04";
      pushIssue(
        issues,
        input,
        code,
        application,
        start || input.periodFrom,
        !person ? personReason(name, center, "审批发起人") : MATCH_ISSUES[code],
        person ? [person.id] : [],
        [],
        [id],
      );
      continue;
    }
    // 原始城市和日期始终成对匹配。
    const parts = segments;
    validTravels.push({ id, person, parts });
    // 合并单的重叠日期按人去重，城市候选仅来自当天对应分段。
    for (const part of parts) {
      // 本期正常展开；期外只允许晚到住宿清单明确指向的夜晚。
      const dates = clipDateRange(
        part.startDate,
        part.endDate,
        input.periodFrom,
        input.periodThrough,
      );
      for (const key of late) {
        // 晚到依据不得跨人或延长原审批。
        const [owner, night] = JSON.parse(key);
        if (owner === person.id && travelCoversNight(part, night))
          dates.push(night);
      }
      for (const date of dates) {
        // 暂未发生的日期不生成可核算人日，今天只保留已结束的日间行程。
        if (
          date > input.lastNight &&
          (date < end || date > shiftDate(input.lastNight, 1))
        )
          continue;
        // 同人同日所有有效行程共用一个日明细。
        const key = JSON.stringify([person.id, date]);
        const entry = dailyMap.get(key) || {
          person,
          date,
          travel: new Set(),
          hotels: new Map(),
          cities: new Map(),
          parts: [],
          matchedParts: [],
          matchMethods: new Set(),
          overnight: false,
          conflicts: new Set(),
        };
        entry.travel.add(id);
        entry.parts.push(part);
        if (!entry.cities.has(id)) entry.cities.set(id, new Set());
        entry.cities.get(id).add(displayCity(part.origin, part.destination));
        if (travelCoversNight(part, date)) entry.overnight = true;
        dailyMap.set(key, entry);
      }
    }
  }
  // 上游异常的处理状态和说明优先，尤其不能重复创建同行人 E05。
  for (const [key, fields] of upstreamIssues(
    existingIssueRows,
    hotelRows,
    travelRows,
    hotelLinks,
    travelLinks,
  ))
    issues.set(key, fields);
  // 逐晚匹配，某夜未命中不会抹掉同一订单其他夜的已核实依据。
  for (const hotel of validHotels) {
    for (const night of hotel.nights) {
      // 有号不降级，按原审批分段保留逐夜命中依据。
      const match = matchNight(hotel, night, validTravels, input.approvalStart);
      // 无审批时只登记异常，不虚构日明细。
      const entry = dailyMap.get(JSON.stringify([hotel.person.id, night]));
      if (!match.travel) {
        // 只豁免伙食免补且免住宿凭证的缺证待办，不豁免编号或城市冲突。
        const exempt = match.code === "E04" && exemptWithoutTravel(hotel);
        const issue = pushIssue(
          issues,
          input,
          match.code,
          hotel.order,
          night,
          match.reason,
          [hotel.person.id],
          [hotel.id],
          match.candidates.map((travel) => travel.id),
        );
        if (exempt) exemptIssues.add(issueKey(issue));
        // 没有人日也不能把配置问题误判为标准待遇。
        if (!entry && hotel.person.policy.error)
          pushIssue(
            issues,
            input,
            "E12",
            hotel.order,
            night,
            hotel.person.policy.error,
            [hotel.person.id],
            [hotel.id],
            [],
          );
        if (entry) entry.conflicts.add(hotel.id);
        continue;
      }
      if (!entry)
        throw new InitializationError("匹配住宿缺少对应人日，请核对审批分段");
      // 只有唯一候选才允许建立关联。
      const travel = match.travel;
      entry.matchedParts.push(...travel.parts);
      entry.matchMethods.add(
        hotel.approval
          ? "审批单号精确匹配"
          : "无号，人员、主体、日期及城市唯一匹配",
      );
      entry.hotels.set(hotel.id, hotel.city);
      // 历史酒店仅在本批日明细与异常中单向引用，避免双向关联修改已确认结果。
      if (!hotel.historical) {
        hotelLinks.get(hotel.id).行程.push(travel.id);
        travelLinks.get(travel.id).酒店.push(hotel.id);
      }
    }
  }
  // 多城市的同一关联审批可由唯一酒店定位；独立审批之间仍须核对城市冲突。
  const dailyRows = [];
  for (const entry of dailyMap.values()) {
    // 每个人日只写一行；多订单或多城市冲突不直接判定有效住宿。
    const { date, person, overnight } = entry;
    const travelIds = [...entry.travel].sort();
    const hotelIds = [...entry.hotels.keys()];
    // 晚到夜必须有已核实的同人同主体住宿，不凭其他审批补出期前人日。
    if (date < input.periodFrom && !hotelIds.length) continue;
    // 住宿依据与待遇分开判断；无效规则不产生默认补贴或重复的缺证待办。
    const policy = dailyPolicy(entry);
    if (policy.error)
      pushIssue(
        issues,
        input,
        "E12",
        travelIds[0],
        date,
        policy.error,
        [person.id],
        [...hotelIds, ...entry.conflicts],
        travelIds,
      );
    // 多段合并单可由唯一酒店确定城市，不和自己产生冲突。
    const cities = new Set(
      [...entry.cities.values()].flatMap((values) => [...values]),
    );
    const cityConflict = entry.cities.size > 1 && cities.size > 1;
    const city =
      hotelIds.length === 1
        ? entry.hotels.get(hotelIds[0])
        : [...cities].sort().join("、");
    // 默认当天往返，再根据实际匹配结果修正。
    let status = "无需住宿";
    let note = "当日行程无需过夜。";
    if (cityConflict || hotelIds.length > 1) {
      // 说明具体城市或待核预订数量，保留全部来源链接。
      const code = cityConflict ? "E07" : "E08";
      status = "待核实";
      note = cityConflict
        ? `同日独立行程的核算城市不一致：${[...cities].sort().join("、")}。请核对当晚所在城市。`
        : `同一人当晚匹配到 ${hotelIds.length} 笔酒店预订，请核对换房、改订或重复预订。`;
      pushIssue(
        issues,
        input,
        code,
        travelIds[0],
        date,
        note,
        [person.id],
        [...hotelIds, ...entry.conflicts],
        travelIds,
      );
    } else if (entry.conflicts.size) {
      status = "待核实";
      note = "已有酒店依据但审批关联冲突，请核对当日关联异常。";
    } else if (hotelIds.length === 1) {
      status = "有住宿";
      note =
        date < input.periodFrom
          ? "晚到住宿仅核对该夜，不重复计发伙食补助。"
          : "已匹配酒店住宿依据。";
    } else if (overnight && policy.error) {
      status = "待核实";
      note = "该夜未匹配酒店，先核实适用待遇。";
    } else if (overnight && !policy.needsHotel) {
      // 缺凭证仍是事实，不把明确不予补助等同于当日往返。
      status = "住宿缺失";
      note = "该夜未匹配酒店，按人员规则无需补证。";
    } else if (overnight) {
      status = "住宿缺失";
      note = `${date}：${MATCH_ISSUES.E09}`;
      pushIssue(
        issues,
        input,
        "E09",
        travelIds[0],
        date,
        note,
        [person.id],
        [],
        travelIds,
      );
    }
    dailyRows.push({
      计算任务: [{ id: input.recordId }],
      关联人员: [{ id: person.id }],
      关联差旅行程: issueLinks(travelIds),
      关联酒店行程: issueLinks(hotelIds),
      核算日期: date,
      核算城市: city,
      核算说明: [
        note,
        ...entry.matchMethods,
        policy.note ||
          `${policy.error}伙食待遇及住宿凭证要求待核实，金额留空。`,
      ].join(" "),
      住宿状态: status,
    });
  }
  // 只统计本阶段登记的异常，不把 03 缺原单的 E04 混入酒店缺审批统计。
  const counts = { E04: 0, E07: 0, E09: 0, E12: 0 };
  for (const issue of issues.values()) {
    if (issue.异常来源 === "行程关联" && issue.异常类型 in counts)
      counts[issue.异常类型]++;
  }
  logger.info(
    `酒店候选=${hotelRows.length}，行程=${travelRows.length}，日明细=${dailyRows.length}，异常=${issues.size}，待后续核对酒店=${deferred.size}，E04=${counts.E04}，E07=${counts.E07}，E09=${counts.E09}，E12=${counts.E12}`,
  );
  return {
    hotelLinks,
    travelLinks,
    dailyRows,
    exemptIssues,
    issues: [...issues.values()],
    totals: {
      people: peopleByKey.size,
      hotels: hotelRows.length,
      travels: travelRows.length,
      daily: dailyRows.length,
      issues: issues.size,
      counts,
      deferred: deferred.size,
      carried: hotelRows.filter((row) => row.historical).length,
    },
  };
}

/** 将当前值归一化为可比较的业务值，关联字段按记录 ID 集合比较。 */
function comparableValue(value, type, name) {
  // 计划和写后复核共用集合比较，空关联必须先于普通空值处理。
  if (type === "link") return linkIds(value).join(",");
  // 空值保持为空，不将缺失金额或文本伪造成零。
  if (value == null || value === "") return null;
  if (type === "select") return scalar(value);
  if (type === "datetime") return dateOnly(value, name);
  return value;
}

/** 将业务字段转换成飞书批量写入所需的单元格格式。 */
function toPatchValue(value, type, name) {
  // 关联字段必须传目标表记录 ID，不能传展示名称。
  if (value == null || value === "") return null;
  if (type === "link") return linkIds(value).map((id) => ({ id }));
  if (type === "select") return [value];
  if (type === "datetime") return `${dateOnly(value, name)} 00:00`;
  return value;
}

/** 只生成本阶段拥有字段的差异，不覆盖 05 或人工维护的列。 */
function changedFields(expected, current, columns) {
  // 新增时 current 为空；更新时只返回值发生变化的字段。
  const patch = {};
  for (const [name, value] of Object.entries(expected)) {
    const type = columns[name];
    if (!type) throw new InitializationError(`04 写入包含未声明字段：${name}`);
    const expectedValue = comparableValue(value, type, name);
    const currentValue = comparableValue(current?.[name], type, name);
    if (expectedValue === currentValue) continue;
    patch[name] = toPatchValue(value, type, name);
  }
  return patch;
}

/** 关联字段按源记录 ID 规划更新，不新增或删除酒店、行程原始记录。 */
function planLinkUpdates(resource, sourceRows, desiredById, columns, logger) {
  // 只对已有酒店或行程记录生成更新计划。
  const expected = new Map();
  const updates = [];
  for (const row of sourceRows) {
    const desired = desiredById.get(row.id) || {};
    const patch = changedFields(desired, row.fields, columns);
    expected.set(row.id, desired);
    if (Object.keys(patch).length) updates.push([row.id, patch]);
  }
  logger.info(
    `${resource.name}关联计划更新=${updates.length}，不变=${sourceRows.length - updates.length}`,
  );
  return {
    resource,
    columns,
    expected,
    existing: new Map(sourceRows.map((row) => [row.id, row])),
    creates: [],
    updates,
    unchanged: sourceRows.length - updates.length,
    keyType: "record",
  };
}

/** 生成日明细或异常表的新增、更新计划，重算时不删除旧记录。 */
function planRecords(
  resource,
  columns,
  sourceRows,
  expectedRows,
  keyFn,
  logger,
  options = {},
) {
  // 先建立本次结果的业务键集合，禁止当前计算模型重复产出。
  const expected = new Map();
  for (const fields of expectedRows) {
    const key = keyFn(fields);
    if (!key || expected.has(key))
      throw new InitializationError(`${resource.name}本次来源重复`);
    expected.set(key, fields);
  }
  const existing = new Map();
  for (const row of sourceRows) {
    const key = keyFn(row.fields);
    if (!key || existing.has(key))
      throw new InitializationError(`${resource.name}存在重复业务标识`);
    existing.set(key, row);
  }
  // 只原样保留其他阶段的事项；已消失的关联冲突不允许带到 05，也不自动删除。
  for (const [key, row] of existing) {
    if (expected.has(key)) continue;
    // 05 的标准异常也使用现有「行程关联」来源，按日明细标识归 05 复核。
    const dailyIssue =
      scalar(row.fields.异常类型) === "E12" &&
      /^05:rec[\w-]{1,80}$/.test(row.fields.来源业务编号);
    if (
      options.isIssue &&
      (issueOrigin(row.fields) !== "行程关联" || dailyIssue)
    )
      expected.set(key, row.fields);
    else
      throw new InitializationError(
        `${resource.name}有旧行无法匹配本次来源，请先核实旧数据`,
      );
  }
  const creates = [];
  const updates = [];
  for (const [key, fields] of expected) {
    const current = existing.get(key);
    // 旧版免凭证 E04 只因术语调整而改写说明时，原样保留历史记录。其他字段仍逐项检查。
    if (
      options.isIssue &&
      current &&
      options.exemptIssues.has(key) &&
      scalar(fields.异常类型) === "E04" &&
      scalar(current.fields.处理状态) === "无需处理" &&
      fields.异常说明?.endsWith("伙食不予补助，无需补证。") &&
      current.fields.异常说明 ===
        fields.异常说明.replace(
          /伙食不予补助，无需补证。$/,
          "伙食、住宿均不予补助，无需补证。",
        )
    ) {
      fields.异常说明 = current.fields.异常说明;
    }
    const patch = changedFields(fields, current?.fields, columns);
    if (!current) {
      if (options.isIssue) {
        // 新行初始状态也要回读；后续重算不接管旧行的人工状态。
        patch.处理状态 = [
          options.exemptIssues.has(key) ? "无需处理" : "待处理",
        ];
        expected.set(key, { ...fields, 处理状态: patch.处理状态[0] });
      }
      creates.push(patch);
    } else if (Object.keys(patch).length) {
      // 已处理或免处理的旧事项不得用新的事实沿用旧结论，保留原行等待复核。
      if (
        options.isIssue &&
        issueOrigin(current.fields) === "行程关联" &&
        (scalar(current.fields.处理状态) !== "待处理" ||
          options.exemptIssues.has(key))
      )
        throw new InitializationError(
          "已存在的行程关联异常依据变化，请复核原处理状态及结论",
        );
      updates.push([current.id, patch]);
    }
  }
  const unchanged = expected.size - creates.length - updates.length;
  logger.info(
    `${resource.name}计划新增=${creates.length}，更新=${updates.length}，不变=${unchanged}`,
  );
  return {
    resource,
    columns,
    expected,
    existing,
    creates,
    updates,
    unchanged,
    keyType: "business",
  };
}

/** 生成日明细和异常记录的稳定业务键。 */
function dailyKey(fields) {
  // 日明细按人员记录 ID 和核算日期定位，不能用展示姓名。
  const personId = linkIds(fields.关联人员)[0];
  const date =
    fields.核算日期 == null ? "" : dateOnly(fields.核算日期, "核算日期");
  if (!personId || !date)
    throw new InitializationError("差旅日明细业务标识缺失");
  return JSON.stringify([personId, date]);
}

/** 只有历史 E10/E11 能从异常类型唯一还原来源，绝不通过说明文案猜测。 */
function issueOrigin(fields) {
  // 旧版本的退款类型由酒店阶段独占。
  const origin = scalar(fields.异常来源);
  if (!origin && ["E10", "E11"].includes(scalar(fields.异常类型)))
    return "酒店账单";
  if (!["酒店账单", "差旅审批", "行程关联"].includes(origin))
    throw new InitializationError(
      "差旅异常记录表存在未明确来源的旧异常，请先核实异常来源",
    );
  return origin;
}

/** 异常按来源阶段、类型、业务编号和日期匹配，保留人工处理状态。 */
function issueKey(fields) {
  const type = scalar(fields.异常类型);
  const source = scalar(fields.来源业务编号);
  const date =
    fields.异常日期 == null ? "" : dateOnly(fields.异常日期, "异常日期");
  if (!type || !source || !date)
    throw new InitializationError("差旅异常业务标识缺失");
  // 仅归一化分组审批编号，酒店凭证编号按原值核对。
  const origin = issueOrigin(fields);
  return JSON.stringify([
    origin,
    type,
    origin === "酒店账单" ? source : approvalKey(source),
    date,
  ]);
}

/** 写入目标计划，写请求不自动重放；每批前重新确认当前任务归属。 */
async function commitPlans(
  request,
  path,
  input,
  original,
  plans,
  logger,
  supplement,
) {
  // apply=true 且持有 04 阶段才允许进入写入。
  if (!input.apply || plans.length !== 4)
    throw new InitializationError("04 写入条件不满足");
  for (const plan of plans) {
    for (const [action, rows] of [
      ["update", plan.updates],
      ["create", plan.creates],
    ]) {
      for (let offset = 0; offset < rows.length; offset += WRITE_BATCH_SIZE) {
        // 每批写入前核对任务、编号、阶段和酒店附件未变化。
        await readMatchTask(request, input, original);
        await readArchive(request, supplement.owner, supplement.source);
        const batch = rows.slice(offset, offset + WRITE_BATCH_SIZE);
        const body =
          action === "create"
            ? { create_records: batch }
            : { update_records: Object.fromEntries(batch) };
        const data = await request(
          "POST",
          `${plan.resource.path}/records/batch_${action}`,
          `写入${plan.resource.name}`,
          body,
        );
        if (data?.ignored_fields && Object.keys(data.ignored_fields).length)
          throw new InitializationError(
            `${plan.resource.name}写入存在被忽略字段`,
          );
      }
    }
  }
  // 所有关联、日明细和异常均回读一致后才推进到 05。
  await verifyPlans(request, input, plans);
  await uniqueArchive(request, supplement.owner);
  await readArchive(request, supplement.owner, supplement.source);
  await advanceTask(request, path, input, (latest) =>
    assertSameAttachment(original, latest),
  );
  logger.info(`04 写入回读通过，已交接至${TASK_PHASES[4]}`);
}

/** 写入后重新读取四类目标，核对数量、原记录 ID 和本阶段字段。 */
async function verifyPlans(request, input, plans) {
  // 关联计划按记录 ID 复核；日明细和异常按业务键复核。
  for (const plan of plans) {
    // 关联计划的更新列不含「计算任务」，回读必须使用完整来源列才能再次校验任务归属。
    const readColumns =
      plan.keyType === "record"
        ? plan.resource.name === "酒店行程明细表"
          ? HOTEL_SOURCE_COLUMNS
          : TRAVEL_SOURCE_COLUMNS
        : plan.columns;
    const currentRows = await readTaskRows(
      request,
      input,
      plan.resource,
      readColumns,
    );
    const current =
      plan.keyType === "record"
        ? new Map(currentRows.map((row) => [row.id, row]))
        : new Map(
            currentRows.map((row) => [
              plan.resource.name === "差旅日明细表"
                ? dailyKey(row.fields)
                : issueKey(row.fields),
              row,
            ]),
          );
    if (current.size !== plan.expected.size)
      throw new InitializationError(`${plan.resource.name}回读数量不符`);
    for (const [key, fields] of plan.expected) {
      const row = current.get(key);
      const previous = plan.existing.get(key);
      if (!row || (previous && previous.id !== row.id))
        throw new InitializationError(`${plan.resource.name}回读记录不一致`);
      // 仅报告本阶段声明的差异列名，不输出记录内容或人员标识。
      const differences = Object.keys(
        changedFields(fields, row.fields, plan.columns),
      );
      if (differences.length)
        throw new InitializationError(
          `${plan.resource.name}回读字段不一致：${differences.join("、")}`,
        );
    }
  }
}

// ==================== 主入口 ====================

/**
 * 04 行程关联。除方括号内参数外均必填；apply=true 时写入关联、日明细和异常并推进到 05。
 * @param {Object} args Aily 节点唯一的对象入参，不接受 JSON 字符串或 payload 包装。
 * @param {string} args.access_token 受保护 HTTP 节点的 tenant_access_token，不含 Bearer 前缀。
 * @param {string|string[]} args.config_keys 同一次基础配置查找的 param1，必含 19 个资源键和「差旅审批 start_time」。
 * @param {string|string[]} args.config_values 同批 param2，按 config_keys 逐行对应；启用时间必填北京时间 YYYY-MM-DD HH:mm:ss，无默认值。
 * @param {string|string[]} args.expected_centers 工作流固定的六个成本中心全名，仅用于核对来源范围。
 * @param {string} args.record_id 04 阶段事件携带的任务记录 ID。
 * @param {string} args.run_id 04 阶段事件携带的当前运行编号，必须与任务表一致。
 * @param {string} args.period_from 工作流固定的核算起始日 YYYY-MM-DD，含当天。
 * @param {string} args.period_through 工作流固定的核算截止日 YYYY-MM-DD，含当天。
 * @param {string} args.expected_task_type 工作流固定的任务类型，开发期绑定「测试」。
 * @param {boolean} [args.preview_pending=false] 仅为兼容工作流参数，04 阶段必须为 false。
 * @param {boolean} [args.apply=false] 为 true 时写入并推进，为 false 时只做写入计划预检。
 * @returns {Promise<Object>} 返回聚合统计、四类写入计划和状态写入标志，不返回人员明细或原始行程文本。
 */
module.exports = async function main(args) {
  // 计时覆盖配置检查、分页读取、匹配、计划和回读。
  const started = Date.now();
  // 未确认任务前不使用外部标识作为日志前缀。
  let logger = createLogger();
  // 只有 apply=true 且仍持有 04 阶段时才允许登记失败。
  let owned;
  try {
    if (!args || typeof args !== "object" || Array.isArray(args))
      throw new InitializationError("args 必须为对象");
    // 凭据只交给当前调用的请求函数。
    const { accessToken, ...input } = parseArgs(args);
    logger = createLogger(`[${input.recordId}][${input.runId}] `);
    const request = createRequest(accessToken, logger);
    logger.info(input.apply ? "开始行程关联处理" : "开始行程关联只读预检");
    // 先核对本阶段声明的所有表和视图归属。
    await Promise.all(
      Object.values(input.resources).map((resource) =>
        checkResource(request, resource),
      ),
    );
    // 未确认任务归属前不读取过程表。
    const original = await readMatchTask(request, input);
    if (input.apply) {
      owned = {
        request,
        path: `${input.resources.task.path}/records/${input.recordId}`,
        input,
      };
    }
    // 成本中心只从报销人对照表指定视图读取并核对六个主体。
    const centers = await readCostCenters(request, input);
    // 人员记录 ID 来自独立人员总表，不使用报销人对照表记录 ID。
    const peopleByKey = await readPeople(request, input, logger);
    // 读取 02、03 生成的当前任务过程数据和已有异常。
    const hotelRows = await readTaskRows(
      request,
      input,
      input.resources.hotel,
      HOTEL_SOURCE_COLUMNS,
    );
    const travelRows = await readTaskRows(
      request,
      input,
      input.resources.travel,
      TRAVEL_SOURCE_COLUMNS,
    );
    // 分段仅在本次调用中使用，不能改写源审批或将原始文本写入行程表。
    await loadTravelSegments(request, input, centers, travelRows);
    const existingDailyRows = await readTaskRows(
      request,
      input,
      input.resources.daily,
      DAILY_COLUMNS,
    );
    const existingIssueRows = await readTaskRows(
      request,
      input,
      input.resources.exception,
      ISSUE_COLUMNS,
    );
    // 先将历史留存和当前账单按来源防重，再用当前任务的审批做匹配。
    const supplement = await readSupplement(
      request,
      input,
      original,
      centers,
      logger,
      hotelRows,
    );
    // 历史补录与正常任务的跨月留存按同一原预订账单 ID 防重。
    const history = await readCarryOver(
      request,
      input,
      centers,
      hotelRows,
      supplement,
    );
    await readMatchTask(request, input, original);
    const model = buildMatchModel(
      input,
      peopleByKey,
      history.hotels,
      travelRows,
      existingIssueRows,
      logger,
      history.settled,
    );
    // 规划酒店和行程双向关联，不创建或删除原始过程记录。
    const hotelDesired = new Map();
    for (const row of hotelRows) {
      const links = model.hotelLinks.get(row.id) || { 人员: [], 行程: [] };
      hotelDesired.set(row.id, {
        关联人员: links.人员,
        关联差旅行程: links.行程,
      });
    }
    const travelDesired = new Map();
    for (const row of travelRows) {
      const links = model.travelLinks.get(row.id) || { 人员: [], 酒店: [] };
      travelDesired.set(row.id, {
        关联人员: links.人员,
        关联酒店行程: links.酒店,
      });
    }
    const hotelPlan = planLinkUpdates(
      input.resources.hotel,
      hotelRows,
      hotelDesired,
      HOTEL_WRITE_COLUMNS,
      logger,
    );
    const travelPlan = planLinkUpdates(
      input.resources.travel,
      travelRows,
      travelDesired,
      TRAVEL_WRITE_COLUMNS,
      logger,
    );
    const dailyPlan = planRecords(
      input.resources.daily,
      DAILY_COLUMNS,
      existingDailyRows,
      model.dailyRows,
      dailyKey,
      logger,
    );
    const issuePlan = planRecords(
      input.resources.exception,
      ISSUE_COLUMNS,
      existingIssueRows,
      model.issues,
      issueKey,
      logger,
      { isIssue: true, exemptIssues: model.exemptIssues },
    );
    await readMatchTask(request, input, original);
    const plans = [hotelPlan, travelPlan, dailyPlan, issuePlan];
    if (input.apply)
      await commitPlans(
        owned.request,
        owned.path,
        input,
        original,
        plans,
        logger,
        supplement,
      );
    owned = null;
    const durationMs = Date.now() - started;
    logger.info(
      `酒店=${model.totals.hotels}，行程=${model.totals.travels}，日明细=${model.totals.daily}，异常=${model.totals.issues}，耗时=${durationMs}ms`,
    );
    return {
      ok: true,
      mode: input.apply ? "apply" : "preflight",
      record_id: input.recordId,
      run_id: input.runId,
      from: input.periodFrom,
      through: input.periodThrough,
      cost_center_count: centers.length,
      people_count: model.totals.people,
      hotel_count: model.totals.hotels,
      carried_hotel_count: model.totals.carried,
      deferred_hotel_count: model.totals.deferred,
      travel_count: model.totals.travels,
      daily_count: model.totals.daily,
      exception_count: model.totals.issues,
      match_issue_counts: model.totals.counts,
      write_plan: {
        hotel: {
          update: hotelPlan.updates.length,
          unchanged: hotelPlan.unchanged,
        },
        travel: {
          update: travelPlan.updates.length,
          unchanged: travelPlan.unchanged,
        },
        daily: {
          create: dailyPlan.creates.length,
          update: dailyPlan.updates.length,
          unchanged: dailyPlan.unchanged,
        },
        exception: {
          create: issuePlan.creates.length,
          update: issuePlan.updates.length,
          unchanged: issuePlan.unchanged,
        },
      },
      state_written: input.apply,
      durationMs,
    };
  } catch (error) {
    // 只记录脱敏错误；旧事件、错序或未认领时不回写任务失败。
    const terminal =
      error instanceof InitializationError
        ? error
        : new InitializationError("行程关联出现未预期错误");
    if (owned) {
      try {
        await markTaskFailed(
          owned.request,
          owned.path,
          owned.input,
          terminal.message,
        );
      } catch {
        terminal.message += "；未确认失败登记，请人工核对当前阶段和运行编号";
      }
    }
    logger.error(terminal.message);
    throw terminal;
  }
};
