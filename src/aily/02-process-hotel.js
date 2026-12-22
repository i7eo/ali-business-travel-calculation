// ==================== 依赖库 ====================
// Aily 环境提供的 HTTP 客户端，直接调用飞书 Base v3 接口。
const axios = require("axios");
// Aily 已验证的工作簿解析库，直接读取内存中的附件。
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
  task: ["差旅计算任务表", "全部任务"],
  cost_center: ["差旅计算报销人对照表", "表格"],
});
// 直至另行授权并完成串行、重复事件及交接验收，发布稿禁止任何线上写入。
const HOTEL_WRITE_ENABLED = false;
// 两张目标表必须成对配置；只提供原七项配置时仍支持独立账单预览。
const DESTINATIONS = Object.freeze({
  hotel: ["酒店行程明细表", "全部记录"],
  exception: ["差旅异常记录表", "全部记录"],
});
// 仅核对本阶段维护的列，不投影人员、行程、处理结论和证明等内容。
const HOTEL_COLUMNS = Object.freeze({
  计算任务: "link", 订单号: "text", 入住人: "text", 房间序号: "text",
  "来源账单 ID": "text", 成本中心: "text", 酒店名称: "text", 酒店城市: "text",
  原入住日期: "datetime", 原离店日期: "datetime", 有效入住日期: "datetime",
  有效离店日期: "datetime", 有效住宿日期明细: "text", 退款处理结果: "select", 实际住宿金额: "number",
});
// 异常状态仅新增时初始化；已有记录不回写处理状态。
const ISSUE_COLUMNS = Object.freeze({
  计算任务: "link", 异常类型: "select", 来源业务编号: "text", 异常日期: "datetime",
  异常说明: "text", 处理状态: "select",
});
// 02 只处理两类酒店退款异常；不接管后续阶段的其他异常。
const REFUND_ISSUES = Object.freeze({
  E10: "本期账单未找到原预订，请按退款账单核对原单。本次不抵扣。",
  E11: "原预订的退款依据不足，请核对退款间夜和实际住宿日期。本次暂不计夜或计额。",
});
// Base v3 新增和更新使用相同的批量上限，每批单独复核任务。
const WRITE_BATCH_SIZE = 200;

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
// 02 的阶段由脚本固定，不能通过外部参数指定。
const CURRENT_PHASE = TASK_PHASES[1];
// 只处理一份非空工作簿，不从文件名推断核算期。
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
  if (typeof value !== "string" || !value.trim()) throw new InitializationError(`缺少参数 args.${name}`);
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
  if (!pattern.test(value)) throw new InitializationError(`args.${name} 格式无效`);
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
  if (value && typeof value === "object" && typeof value.name === "string") return value.name;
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
  return typeof value === "string" ? value.normalize("NFKC").replace(/\s+/g, "") : "";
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
  if (new Set(keys).size !== centers.length) throw new InitializationError("args.expected_centers 存在重复主体");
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
  if (!Number.isFinite(timestamp) || !new Date(timestamp).toISOString().startsWith(date)) {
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
  if (dateOnly(value, `args.${name}`) !== value) throw new InitializationError(`args.${name} 必须为 YYYY-MM-DD`);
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
  if (!Array.isArray(items) || !items.length) throw new InitializationError(`args.${name} 必须为非空文本数组或英文逗号分隔的文本`);
  // Array.from 同时检查稀疏数组中的空位，只记录行号，不输出原文。
  return Array.from(items, (item, index) => {
    if (typeof item !== "string" || !item.trim()) {
      throw new InitializationError(`args.${name} 第 ${index + 1} 项必须为非空文本`);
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
  if (keys.length !== values.length) throw new InitializationError("基础配置名称和值的数量不一致");
  // 禁止同名项覆盖在先配置；外部键名不拼入日志。
  const config = new Map();
  for (const [index, key] of keys.entries()) {
    if (config.has(key)) throw new InitializationError(`基础配置第 ${index + 1} 项名称重复`);
    config.set(key, values[index]);
  }
  // 只按脚本声明的受控键名取值，不依赖 Base 或资源的行号。
  function getId(key, pattern) {
    // 资源路径拼接前拒绝缺项和类型不符的标识。
    const value = config.get(key);
    if (!value) throw new InitializationError(`基础配置缺少：${key}`);
    if (!pattern.test(value)) throw new InitializationError(`基础配置标识格式无效：${key}`);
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
    info(message) { runtime.info(`${prefix}${message}`); },
    // 仅接受脱敏后的错误描述，不传入原始异常对象。
    error(message) { runtime.error(`${prefix}${message}`); },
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
    return { retryable, reason: retryable ? `网络错误 ${networkCode}` : "未收到有效响应" };
  }
  // HTTP 成功和业务成功必须同时成立。
  const status = response.status;
  // 兼容数字文本，不能把 null、空串或缺失的 code 转为成功码 0。
  const rawCode = response.data?.code;
  // 飞书返回的数字错误码，用于分类和脱敏日志。
  const code = typeof rawCode === "string" && /^\d+$/.test(rawCode) ? Number(rawCode) : rawCode;
  if (status >= 200 && status < 300 && code === 0) return null;

  // 权限不足或额度耗尽优先停止，不因 HTTP 限流而重复调用。
  const blocked = status === 401 || status === 403 || code === QUOTA_EXHAUSTED;
  // HTTP 与业务码共用一次重试决策。
  const retryable = !blocked && (status === 429 || (status >= 500 && status < 600) || RETRYABLE_FEISHU_CODES.has(code));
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
  const maxRetries = method === RETRY_POLICY.method ? RETRY_POLICY.maxRetries : 0;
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
    const delayMs = RETRY_POLICY.baseDelayMs * 2 ** attempt + Math.floor(Math.random() * RETRY_POLICY.jitterMs);
    logger.error(`${label}：${issue.reason}，${delayMs}ms 后重试（${attempt + 1}/${maxRetries}）`);
    await new Promise(resolve => setTimeout(resolve, delayMs));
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
    return callWithRetry(() => axios.request({
      method,
      url: `${FEISHU_CONFIG.baseURL}${path}`,
      headers: { Authorization: `Bearer ${accessToken}` },
      data,
      timeout: FEISHU_CONFIG.timeout,
      maxRedirects: FEISHU_CONFIG.maxRedirects,
      validateStatus: () => true,
    }), { method, label, logger });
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
  const view = await request("GET", `${resource.path}/views/${resource.viewId}`, `核对${resource.name}视图`);
  if (!view || view.id !== resource.viewId || view.name !== resource.viewName || view.type !== FEISHU_CONFIG.viewType) {
    throw new InitializationError(`${resource.name} 的视图不是「${resource.viewName}」`);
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
  const names = columns.map(column => column.name);
  // 仅在当前调用中保存需要的列。
  const rows = [];
  // 记录 ID 用于识别重复分页，不用于匹配业务字段。
  const seen = new Set();
  // 第一页版本号用于判断翻页期间数据是否发生变化。
  let revision;
  while (true) {
    // Base v3 的 field_id 查询参数支持直接传中文字段名。
    const query = queryString({ view_id: resource.viewId, field_id: names, offset: rows.length,
      limit: FEISHU_CONFIG.pageSize, filter: options.filter && JSON.stringify(options.filter) });
    // 当前页包含列名、行矩阵、记录标识及版本号。
    const page = await request("GET", `${resource.path}/records${query}`, `读取${resource.name}`);
    if (!page || !Array.isArray(page.data) || !Array.isArray(page.fields) ||
        !Array.isArray(page.record_id_list) || page.record_id_list.length !== page.data.length ||
        typeof page.has_more !== "boolean" || (page.has_more && !page.data.length)) {
      throw new InitializationError(`${resource.name} 分页数据不完整`);
    }
    if (revision == null) revision = page.rev;
    if (!Number.isSafeInteger(revision) || revision !== page.rev) throw new InitializationError(`${resource.name} 分页版本异常`);
    // 按每页实际字段名称定位，不依赖字段 ID 或固定列序。
    const indexes = names.map(name => page.fields.indexOf(name));
    if (page.fields.length !== columns.length || indexes.includes(-1)) throw new InitializationError(`${resource.name} 返回列不符`);
    // 类型跟随返回列的实际位置，不在公共分页逻辑中判断具体业务字段。
    for (const [index, column] of columns.entries()) {
      if (column.type && page.field_type_list?.[indexes[index]] !== column.type) {
        throw new InitializationError(`${resource.name} 的${column.name}字段类型异常`);
      }
    }
    // 按请求顺序收集每行的业务值。
    for (const [index, row] of page.data.entries()) {
      // 当前记录的唯一标识。
      const id = page.record_id_list[index];
      if (!id || seen.has(id)) throw new InitializationError(`${resource.name} 记录标识缺失或重复`);
      seen.add(id);
      if (!Array.isArray(row) || row.length !== columns.length) throw new InitializationError(`${resource.name} 行结构异常`);
      if (options.withId) {
        // 业务防重需要原记录标识，不能将字段值或行号当成记录标识。
        if (typeof id !== "string" || !ID_PATTERNS.record.test(id)) throw new InitializationError("记录标识格式无效");
        rows.push({ id, fields: Object.fromEntries(names.map((name, index) => [name, row[indexes[index]]])) });
      } else {
        rows.push(indexes.map(position => row[position]));
      }
    }
    if (!page.has_more) return rows;
  }
}

/** 按记录 ID 精确读取当前任务；不下载附件。 */
async function readTask(request, path) {
  // 任务详情使用中文列名，工作流只传记录标识。
  const data = await request("GET", path, "读取任务记录");
  if (!data || !data.record) throw new InitializationError("任务记录不存在或不可读");
  return data.record;
}

/** 各阶段共用的业务范围校验，不能以任务记录本身代替受控配置。 */
function validateTaskScope(record, input) {
  // 任务类型和起止日都必须与工作流绑定值一致。
  const taskType = scalar(record[TASK_FIELDS.type]);
  if (taskType !== input.expectedTaskType) throw new InitializationError("任务类型与运行环境不一致");
  // 只取来源自然日，避免时区变化导致日期偏移。
  const from = dateOnly(record[TASK_FIELDS.from], "任务核算开始");
  // 截止日包含当天。
  const through = dateOnly(record[TASK_FIELDS.through], "任务核算结束");
  if (from !== input.periodFrom || through !== input.periodThrough) throw new InitializationError("任务核算日期与运行环境不一致");
  // 核对公式年份，月度冲突筛选沿用来源公式值。
  const year = numberText(scalar(record[TASK_FIELDS.year]));
  // 月份兼容一位或两位数字。
  const month = numberText(scalar(record[TASK_FIELDS.month]));
  if (year !== from.slice(0, 4) || month.padStart(2, "0") !== from.slice(5, 7)) throw new InitializationError("任务年月公式值异常");
  return { taskType, from, through, year, month };
}

/** 处理、写入或推进前核对本轮归属；旧回调不能接管新任务。 */
function assertTaskOwner(record, input, phase) {
  validateTaskScope(record, input);
  if (scalar(record[TASK_FIELDS.status]) !== TASK_STATUS.running ||
      scalar(record[TASK_FIELDS.runId]) !== input.runId || scalar(record[TASK_FIELDS.phase]) !== phase) {
    throw new InitializationError("任务状态、阶段或运行编号已变化，停止处理");
  }
}

/** 01～05 只推进一格；在最后一次读取上复核本阶段的业务条件。 */
async function advanceTask(request, path, input, verify) {
  // 由脚本自身决定后继阶段，06 的完成逻辑不能走此分支。
  const index = TASK_PHASES.indexOf(CURRENT_PHASE);
  if (index < 0 || index >= TASK_PHASES.length - 1) throw new InitializationError("当前阶段不能推进");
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
    [TASK_FIELDS.status]: [TASK_STATUS.failed], [TASK_FIELDS.error]: message,
  });
  // 校验失败写入；不重放写请求。
  const written = await readTask(request, path);
  if (scalar(written[TASK_FIELDS.runId]) !== input.runId || scalar(written[TASK_FIELDS.phase]) !== CURRENT_PHASE ||
      scalar(written[TASK_FIELDS.status]) !== TASK_STATUS.failed || scalar(written[TASK_FIELDS.error]) !== message) {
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
  if (/\s/.test(accessToken)) throw new InitializationError("args.access_token 格式无效");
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
  if (periodFrom > periodThrough) throw new InitializationError("核算结束日期不能早于开始日期");
  if (periodFrom.slice(0, 7) !== periodThrough.slice(0, 7)) throw new InitializationError("核算起止日期必须在同一自然月");
  // 类型由负责人在工作流侧固定，不能使用任务记录本身作为预期值。
  const expectedTaskType = requireText(args, "expected_task_type");
  if (!TASK_TYPES.includes(expectedTaskType)) throw new InitializationError("args.expected_task_type 不是有效的任务类型");
  // 所有阶段共用只读默认值，字符串不能作为写入授权。
  if (args.apply !== undefined && typeof args.apply !== "boolean") throw new InitializationError("args.apply 必须为布尔值");
  return { accessToken, resources, configCount, expectedCenters, recordId, periodFrom, periodThrough, expectedTaskType,
    apply: args.apply === true };
}

/**
 * 实际成本中心只从报销人对照表的指定视图读取，参数仅用于比对。
 * @param {Function} request 本次运行专用的飞书请求函数。
 * @param {Object} input 包含开发范围和来源视图的运行参数。
 * @returns {Promise<string[]>} 来源视图内通过核对的主体全名，不能用预期名单替代。
 */
async function readCostCenters(request, input) {
  // 不读取报销人或其他关联字段。
  const rows = await readRows(request, input.resources.cost_center, COST_CENTER_FIELDS);
  // 每个允许的名称只匹配一次，不按顺序比较。
  const remaining = new Set(input.expectedCenters.map(normalize));
  // 来源主体逐项匹配并移除，空值、重复和越界一律停止。
  for (const [name] of rows) {
    if (!remaining.delete(normalize(name))) throw new InitializationError("成本中心来源存在空值、重复或范围外主体");
  }
  if (remaining.size) throw new InitializationError("成本中心来源缺少工作流指定的主体");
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
  if (!Array.isArray(attachments) || attachments.length !== count || !attachments[0]) {
    throw new InitializationError(`酒店账单必须包含 ${count} 个附件`);
  }
  // 扩展名不区分大小写，保留原名用于写入前复核。
  const { name, size } = attachments[0];
  if (typeof name !== "string" || name.length <= extension.length || !name.toLowerCase().endsWith(extension)) {
    throw new InitializationError(`酒店账单必须是 ${extension} 文件`);
  }
  if (!Number.isSafeInteger(size) || size <= 0) throw new InitializationError("酒店账单附件大小无效");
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
  if (!before.file_token || before.file_token !== after.file_token || before.name !== after.name || before.size !== after.size) {
    throw new InitializationError("酒店账单已变化或无法确认附件标识");
  }
}

// ==================== 业务逻辑函数 ====================

/** 独立的待计算附件预览不等于阶段事件，不能借此接管已认领任务。 */
function parseArgs(args) {
  if (args.apply === true && (!HOTEL_WRITE_ENABLED || args.preview_pending === true))
    throw new InitializationError("02 未开放写入或处于待计算预览，请保持 apply=false");
  // 一旦传入任一目标键就要求两表四个标识齐全，不静默降级为附件预检。
  const keys = readTextList(args, "config_keys");
  // 使用同一查找节点原始两列，资源值及归属仍由公共逻辑统一校验。
  const planWrites = args.apply === true || Object.values(DESTINATIONS).some(([name]) =>
    keys.includes(`${name} ${CONFIG_KEYS.tableId}`) || keys.includes(`${name} ${CONFIG_KEYS.viewId}`),
  );
  // 仅在明确开启目标核对时读取目标表。
  const input = parseTaskArgs(args, planWrites ? { ...RESOURCES, ...DESTINATIONS } : RESOURCES);
  if (
    args.preview_pending !== undefined &&
    typeof args.preview_pending !== "boolean"
  ) {
    throw new InitializationError("args.preview_pending 必须为布尔值");
  }
  // 必须主动开启测试预览；不允许缺失运行编号时自动降级。
  const previewPending = args.preview_pending === true;
  if (
    previewPending &&
    (input.expectedTaskType !== "测试" ||
      (args.run_id != null && args.run_id !== ""))
  ) {
    throw new InitializationError("待计算预览仅限测试任务，不能传入运行编号");
  }
  // 正常阶段只用触发事件携带的编号，绝不自行发号或从当前任务补号。
  const runId = previewPending
    ? null
    : requireId(args, "run_id", ID_PATTERNS.run);
  return { ...input, previewPending, runId };
}

/** 每次回读都检查任务范围和归属，确认附件仍是同一份工作簿。 */
async function readHotelTask(request, path, input, original) {
  // 只按记录标识读取，不通过任务名称、文件名或表格行序查找。
  const record = await readTask(request, path);
  if (input.previewPending) {
    validateTaskScope(record, input);
    if (
      scalar(record[TASK_FIELDS.status]) !== TASK_STATUS.pending ||
      scalar(record[TASK_FIELDS.phase]) ||
      scalar(record[TASK_FIELDS.runId])
    ) {
      throw new InitializationError("预览仅允许未认领的待计算测试任务");
    }
  } else {
    assertTaskOwner(record, input, CURRENT_PHASE);
  }
  // 首次调用由入口在确认归属后校验元数据；后续回读还要复核文件标识。
  if (original) assertSameAttachment(original, record);
  return record;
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

/** 读取一笔非服务费住宿记录，按入住人而非预订人建立业务键。 */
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
  // 日期按入住日含、离店日不含比较。退款日期不能直接当成剩余住宿区间。
  const arrival = hotelDate(value("入住日期"), `${source}入住`);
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
  // 使用组合键防止同一订单不同房间或不同入住人之间误抵扣。
  const key = JSON.stringify([order, guest, room]);
  // 城市与酒店只用于核对和生成本次内存中的明细。
  const city = required("入住城市");
  // 保留酒店名称，不使用模糊匹配。
  const hotel = required("酒店名称");
  // 维度单独复核，冲突时不强行匹配。
  const dimensions = JSON.stringify([center, city, hotel]);
  return {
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

/** 同一订单、入住人、房间内归集退款。匹配原单不等于能确定退掉的夜晚。 */
function reviewRefunds(bookings, refunds, totals) {
  if (!refunds.length) return null;
  if (!bookings.length) {
    totals.unmatched_refunds += refunds.length;
    return "E10";
  }
  // 本轮样本无多候选，不对有歧义的原单自动分摊或抵扣。
  const booking = bookings[0];
  if (
    bookings.length !== 1 ||
    refunds.some((row) => row.dimensions !== booking.dimensions)
  ) {
    totals.ambiguous_refunds += refunds.length;
    return "E11";
  }
  totals.matched_refunds += refunds.length;
  // 保留原预检的超退组数统计。未覆盖的多笔退款不自动修改住宿。
  const refundedNights = refunds.reduce((sum, row) => sum - row.nights, 0);
  if (refundedNights > booking.nights) totals.over_refunded_orders++;
  // 当前附件没有足以证明全部取消或仅退差价的独立字段。
  if (
    refunds.length !== 1 ||
    !refundedNights ||
    refundedNights >= booking.nights
  ) return "E11";
  // 只按原始区间及结构化字段判断，不读取备注或用金额倒推日期。
  const refund = refunds[0];
  if (
    refund.arrival < booking.arrival ||
    refund.departure > booking.departure ||
    refund.span !== refundedNights ||
    booking.cents + refund.cents < 0 ||
    (refund.early && refund.departure !== booking.departure)
  ) return "E11";
  return null;
}

/** 逐夜生成单笔酒店明细。待核订单保留原始依据，但不提供可计夜日期和金额。 */
function previewHotelRow(booking, refunds, pending, input, seen, overlap) {
  // 仅通过证据核验的单笔退款可抵扣。
  const refund = pending ? null : refunds[0];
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
    if (pending || (refund && refund.arrival <= day && day < refund.departure))
      continue;
    dates.push(day);
    if (inPeriod) periodNights++;
    effectiveDeparture = new Date(firstDay + (offset + 1) * DAY_MS).toISOString().slice(0, 10);
  }
  // 待核时保留原单和关联退款来源，避免将未核实净额误作零元。
  const cents = pending ? null : booking.cents + (refund ? refund.cents : 0);
  // 金额只在表字段边界转为元。待核时用 null 整体清除上次的有效值。
  const fields = {
    订单号: booking.order,
    "来源账单 ID": [booking.billId, ...refunds.map((row) => row.billId)].join("\n"),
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
    退款处理结果: pending ? "待核实" : refund ? "部分退款" : "无退款",
    实际住宿金额: cents === null ? null : cents / 100,
  };
  return { fields, cents, periodNights };
}

/** 用原始账单标识追溯：E10 每笔退款一行，E11 每笔待核原单一行。 */
function refundIssue(code, source, refunds) {
  // 异常日期取退款首次入账日，不将退款区间猜作实际离店日。
  const posted = refunds.map((row) => row.posted).sort()[0];
  return { 异常类型: code, 来源业务编号: source.billId, 异常日期: posted, 异常说明: REFUND_ISSUES[code] };
}

/** 先按原单归集，再筛选住宿交集。明细及异常仅供本次查重、写入和回读。 */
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
    // 此分组不包含其他订单，即使同名同夜也不会互相抵扣。
    const issue = reviewRefunds(bookings, refunds, totals);
    if (issue === "E10") {
      for (const refund of refunds) issues.push(refundIssue(issue, refund, [refund]));
      totals.e10_count += refunds.length;
      continue;
    }
    // 仅完全期外的预订不进入明细，保留原附件用于追溯。
    const inScope = bookings.filter(
      (row) => row.arrival <= input.periodThrough && row.departure > input.periodFrom,
    );
    totals.outside_bookings += bookings.length - inScope.length;
    if (inScope.length > 1) throw new InitializationError("酒店预订业务标识重复，请核对原单后再处理");
    if (issue === "E11" && inScope.length) {
      issues.push(refundIssue(issue, inScope[0], refunds));
      totals.e11_count++;
    }
    for (const booking of inScope) {
      // 同一订单、入住人、房间只生成一行，包含完整的有效日期清单。
      const row = previewHotelRow(
        booking, refunds, issue === "E11", input, seen, overlap,
      );
      hotels.push(row.fields);
      totals.intersecting_bookings++;
      if (row.fields.退款处理结果 === "待核实") {
        totals.pending_bookings++;
        continue;
      }
      totals.ready_bookings++;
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
function inspectSheet(sheet, centers, input) {
  // 表头位置映射、实际授权主体、首见账单行号及退款候选按本次调用隔离。
  const columns = hotelColumns(sheet);
  // 不用 args 中的预期名单直接筛选账单。
  const allowed = new Map(centers.map((name) => [normalize(name), name]));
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
  };
  sheet.eachRow((row, number) => {
    if (number <= HOTEL_SHEET.headerRow) return;
    // 读取原始值而非显示文本，避免长订单号精度丢失后被误接受。
    const value = (name) => row.getCell(columns[name]).value;
    // 先匹配主体，再判断入账日期，范围外数据不参与去重、异常或统计。
    const center = allowed.get(normalize(value("成本中心")));
    if (!center) return;
    // 错误信息只定位行号，不暴露字段内容。
    const source = `酒店第 ${number} 行：`;
    // 半月账单开发基线使用入账日，而非入住日。
    const posted = hotelDate(value("入账时间"), `${source}入账`);
    if (posted < input.periodFrom || posted > input.periodThrough) return;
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
    // 相同 ID 且整行相同只保留一次，冲突时中止并提示核对两行。
    const id = String(bill).trim();
    // 首次出现的行号只在本次工作簿内使用。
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
    // 分组保留所有候选，存在多个原单时不得取第一条。
    const group = groups.get(stay.key) || { bookings: [], refunds: [] };
    groups.set(stay.key, group);
    if (booking) {
      group.bookings.push(stay);
      totals.bookings++;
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
  return summarizeHotels(groups, totals, input);
}

/** 只在内存中解析指定工作表，底层解压或 XML 错误不可携带文件内容进入日志。 */
async function inspectWorkbook(buffer, centers, input) {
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
  return inspectSheet(sheet, centers, input);
}

/** 只在当前任务范围内定位记录；运行编号不是防重键。 */
function businessKey(fields, isIssue) {
  // 02 尚未匹配人员，以原始账单定位异常，不凭姓名覆盖人员关联。
  const parts = isIssue
    ? [fields.异常类型, fields.来源业务编号, fields.异常日期]
    : [fields.订单号, fields.入住人, fields.房间序号];
  if (parts.some((value) => typeof value !== "string" || !value.trim()))
    throw new InitializationError("酒店或异常记录缺少唯一业务标识，请人工核对");
  return JSON.stringify(parts);
}

/** 将飞书回读值转换为可与内存结果逐列比较的自然日、单选名称和基础值。 */
function comparableValue(value, type, name) {
  if (value == null || value === "") return null;
  if (type === "datetime") return dateOnly(value, name);
  if (type === "select") {
    if (Array.isArray(value) && value.length !== 1)
      throw new InitializationError(`${name}不是唯一选项`);
    return scalar(value);
  }
  return value;
}

/** 筛选本任务并独立复核关联；不依赖视图默认条件隔离不同任务。 */
async function readTarget(request, input, target) {
  // 酒店与异常分别投影受控字段，逐页校验类型、列序与版本。
  const { resource, isIssue, columns } = target;
  // 异常只查询酒店退款的两个编码，其他阶段的异常不参与本阶段防重。
  const conditions = [["计算任务", "intersects", [input.recordId]]];
  if (isIssue) conditions.push(["异常类型", "intersects", Object.keys(REFUND_ISSUES)]);
  // 同时保留记录 ID，更新不能通过订单号直接拼接记录路径。
  const rows = await readRows(request, resource,
    Object.entries(columns).map(([name, type]) => ({ name, type })),
    { withId: true, filter: { logic: "and", conditions } },
  );
  // 不能任选一条重复记录覆盖；归属不明也不得写入。
  const index = new Map();
  for (const { id, fields } of rows) {
    // 只认关联记录标识，不按任务显示名称匹配。
    const links = fields.计算任务;
    if (!Array.isArray(links) || links.length !== 1 || links[0]?.id !== input.recordId)
      throw new InitializationError(`${resource.name}关联任务不唯一或不符`);
    for (const [name, type] of Object.entries(columns)) {
      if (type !== "link") fields[name] = comparableValue(fields[name], type, name);
    }
    // 来源和日期均须匹配，不能将不同异常或不同任务的人工结论相互覆盖。
    const key = businessKey(fields, isIssue);
    if (index.has(key)) throw new InitializationError(`${resource.name}存在重复业务标识，请人工核对`);
    index.set(key, { id, fields });
  }
  return index;
}

/** 只生成 02 负责的变更列，日期写为自然日零点，单选使用 Base v3 数组格式。 */
function changedFields(expected, current, columns) {
  // 新增时写全部计算列，更新时不传未变更的字段。
  const patch = {};
  for (const [name, value] of Object.entries(expected)) {
    if (current && current[name] === value) continue;
    // 保持 null 语义，不能将待核实金额写为零或将空日期拼成字符串。
    const type = columns[name];
    if (!type || type === "link" || name === "处理状态")
      throw new InitializationError("酒店写入包含非本阶段维护的字段");
    if (value == null) patch[name] = null;
    else if (type === "select") patch[name] = [value];
    else if (type === "datetime") patch[name] = `${value} 00:00`;
    else patch[name] = value;
  }
  return patch;
}

/** 比较完整来源和已有记录。两张表都完成查重后才能发送第一批写入。 */
async function planTarget(request, input, target) {
  // 原行索引保留至写后回读，防止同键记录被删除重建。
  const existing = await readTarget(request, input, target);
  // 期望值单独保存，不混入批量请求的关联和单选包装。
  const expected = new Map();
  // 新增行与按记录 ID 更新的差异分开提交。
  const creates = [];
  // 每项为记录 ID 和变动列，后续按批构造映射。
  const updates = [];
  for (const fields of target.rows) {
    // 本次输入本身也必须唯一。
    const key = businessKey(fields, target.isIssue);
    if (expected.has(key)) throw new InitializationError(`${target.resource.name}本次来源重复`);
    expected.set(key, fields);
    // 找不到相同业务标识时才新增，禁止清空重建。
    const current = existing.get(key);
    // 只覆盖本阶段生成的字段；关联人员、行程、结论、证明和系统字段不参与。
    const patch = changedFields(fields, current?.fields, target.columns);
    if (!current) {
      patch.计算任务 = [{ id: input.recordId }];
      if (target.isIssue) patch.处理状态 = ["待处理"];
      creates.push(patch);
    } else if (Object.keys(patch).length) {
      updates.push([current.id, patch]);
    }
  }
  for (const key of existing.keys()) {
    if (!expected.has(key)) throw new InitializationError(`${target.resource.name}有旧行无法匹配本次来源，请人工核对`);
  }
  return { ...target, existing, expected, creates, updates };
}

/** 两张目标表均限定在同一个任务内；不将真实字段值写入日志或返回给工作流。 */
async function planHotelWrites(request, input, result, logger) {
  // 兼容仅预览附件的七项配置；写入模式在参数解析时已强制要求两个目标。
  if (!input.resources.hotel) return [];
  // 先完整核对两表，再允许执行写入，避免第二张表存在冲突时先改酒店表。
  const plans = await Promise.all([
    planTarget(request, input, { resource: input.resources.hotel, isIssue: false,
      columns: HOTEL_COLUMNS, rows: result.hotels }),
    planTarget(request, input, { resource: input.resources.exception, isIssue: true,
      columns: ISSUE_COLUMNS, rows: result.issues }),
  ]);
  for (const plan of plans) {
    // 仅记录计划数量，不等于已经写入。
    const { create, update, unchanged } = writeCounts(plan);
    logger.info(`${plan.resource.name}计划新增=${create}，更新=${update}，不变=${unchanged}`);
  }
  return plans;
}

/** 只提取可公开的写入计划计数。 */
function writeCounts(plan) {
  return { create: plan.creates.length, update: plan.updates.length,
    unchanged: plan.expected.size - plan.creates.length - plan.updates.length };
}

/** 不能只看 HTTP 成功；按业务标识复核数量、原记录 ID、逐项计算结果和新异常初始状态。 */
async function verifyTarget(request, input, plan) {
  // 重新按任务筛选，查重和归属校验与写前相同。
  const written = await readTarget(request, input, plan);
  if (written.size !== plan.expected.size) throw new InitializationError(`${plan.resource.name}回读数量不符`);
  for (const [key, fields] of plan.expected) {
    // 新行必须可见，旧行仍须是原 ID。
    const row = written.get(key);
    // 对已有异常不要求重置人工状态。
    const previous = plan.existing.get(key);
    if (!row || (previous && previous.id !== row.id) ||
        (!previous && plan.isIssue && row.fields.处理状态 !== "待处理") ||
        Object.keys(changedFields(fields, row.fields, plan.columns)).length) {
      throw new InitializationError(`${plan.resource.name}回读内容不一致`);
    }
  }
}

/** 执行两表写入并交接；独立预览、未授权或缺少完整计划时禁止进入。 */
async function commitHotels(request, path, input, original, plans, logger) {
  if (!HOTEL_WRITE_ENABLED || !input.apply || input.previewPending || !input.runId || plans.length !== 2)
    throw new InitializationError("酒店写入条件不满足");
  for (const plan of plans) {
    // 更新与新增分批串行，写入错误或结果不明时停止，不重放、不自动回滚。
    for (const [action, rows] of [["update", plan.updates], ["create", plan.creates]]) {
      for (let offset = 0; offset < rows.length; offset += WRITE_BATCH_SIZE) {
        // 每批发送前重新校验范围、运行编号、阶段和同一份附件。
        await readHotelTask(request, path, input, original);
        // 批量更新按记录 ID 映射，批量新增按行提供字段。
        const batch = rows.slice(offset, offset + WRITE_BATCH_SIZE);
        // 不写公式、附件、创建人、创建时间等字段。
        const body = action === "create" ? { create_records: batch } : { update_records: Object.fromEntries(batch) };
        // 飞书可能在成功响应中报告被忽略的字段，不能将其视作成功。
        const data = await request("POST", `${plan.resource.path}/records/batch_${action}`,
          `写入${plan.resource.name}`, body);
        if (data?.ignored_fields && Object.keys(data.ignored_fields).length)
          throw new InitializationError(`${plan.resource.name}写入存在被忽略字段`);
      }
    }
  }
  // 两表全部回读通过才推进一格，绝不直接调用 03。
  await Promise.all(plans.map((plan) => verifyTarget(request, input, plan)));
  await advanceTask(request, path, input, (latest) => assertSameAttachment(original, latest));
  logger.info(`酒店明细和异常回读通过，已交接至${TASK_PHASES[2]}`);
}

// ==================== 主入口 ====================

/**
 * 酒店账单处理。除方括号内参数外均必填且无默认值。不认领、不发号；本版锁定只读。
 * @param {Object} args Aily 唯一的对象入参，不接受 JSON 字符串或 payload 包装。
 * @param {string} args.access_token 受保护 HTTP 节点返回的 tenant_access_token，不含 Bearer 前缀。
 * @param {string|string[]} args.config_keys 基础配置查找节点 param1 字段名称列，英文逗号分隔文本或文本数组。
 * @param {string|string[]} args.config_values 同批 param2 值列，逐行对应 Base、基础数据、任务及报销人对照表标识；预览写入计划或执行写入还需酒店及异常表的表和视图标识。
 * @param {string|string[]} args.expected_centers 工作流固定的六个主体全名，英文逗号分隔文本或文本数组，仅用于核对来源视图。
 * @param {string} args.record_id 事件中的任务记录 ID；独立预览由负责人指定已获准测试记录。
 * @param {string} args.period_from 工作流固定的起始日 YYYY-MM-DD，含当天。
 * @param {string} args.period_through 工作流固定的同月截止日 YYYY-MM-DD，含当天。
 * @param {string} args.expected_task_type 工作流固定的任务类型，开发期仅绑定「测试」。
 * @param {string} [args.run_id] 阶段事件的当时运行编号，正常路径必填且无默认值；待计算附件预览不传。
 * @param {boolean} [args.preview_pending=false] 只在独立调试时显式开启，限未认领的待计算测试任务，阶段工作流不得开启。
 * @param {boolean} [args.apply=false] 工作流内部布尔开关；待计算预览或发布锁关闭时拒绝 true。
 * @returns {Promise<Object>} 返回账单汇总、可选的两表写入计划计数和状态写入标志，不含文件或业务明细。
 */
module.exports = async function main(args) {
  // 计时包含校验、网络、下载和工作簿处理。
  const started = Date.now();
  // 未通过参数验证时不打印外部传入的标识。
  let logger = createLogger();
  // 只有授权写入且已确认本轮持有 02 的调用才有资格登记失败。
  let owned;
  try {
    if (!args || typeof args !== "object" || Array.isArray(args))
      throw new InitializationError("args 必须为对象");
    // 令牌只交给受保护的接口请求函数。
    const { accessToken, ...input } = parseArgs(args);
    logger = createLogger(
      `[${input.recordId}][${input.runId || "待计算预览"}] `,
    );
    // 不调用初始化入口，也不从任务当前值补取运行编号。
    const request = createRequest(accessToken, logger);
    logger.info(input.apply ? "开始酒店账单处理" : "开始酒店账单只读预检");
    await checkResource(request, input.resources.config);
    await checkResource(request, input.resources.task);
    // 下载前校验归属，下载后及返回前再次核对以丢弃过期结果。
    const path = `${input.resources.task.path}/records/${input.recordId}`;
    // 原始记录只在本次调用中用于比对文件身份和归属。
    const original = await readHotelTask(request, path, input);
    if (input.apply) owned = { request, path, input };
    // 归属已确认的任务若缺少有效附件，须进入本轮失败处理，不能停留在计算中。
    validateAttachment(original[TASK_FIELDS.attachment]);
    // 仅核对本模式实际需要的来源与目标表、视图归属。
    await Promise.all([input.resources.cost_center, input.resources.hotel, input.resources.exception]
      .filter(Boolean).map((resource) => checkResource(request, resource)));
    // 使用报销人对照表真实名单筛选工作簿。
    const centers = await readCostCenters(request, input);
    // 不向外暴露任何下载参数或原始响应。
    const buffer = await downloadWorkbook(
      request,
      original[TASK_FIELDS.attachment][0],
      logger,
    );
    await readHotelTask(request, path, input, original);
    logger.info(`酒店附件下载及复核完成，成本中心=${centers.length}`);
    // 区分内部明细和允许输出的聚合结果。
    const result = await inspectWorkbook(buffer, centers, input);
    // 在读取目标表前再次确认本次输入仍有效。
    await readHotelTask(request, path, input, original);
    // 两表配置齐全时，预览与写入使用同一套查重、差异计算逻辑。
    const plans = await planHotelWrites(request, input, result, logger);
    if (plans.length) await readHotelTask(request, path, input, original);
    if (input.apply) await commitHotels(request, path, input, original, plans, logger);
    owned = null;
    // 不展开 result 或 plans，避免传出明细和原始凭证。
    const { totals } = result;
    // 只打印数量，不输出个人明细、金额或原始凭证。
    const durationMs = Date.now() - started;
    logger.info(
      `酒店明细预览=${totals.intersecting_bookings}，期外=${totals.outside_bookings}，可匹配=${totals.ready_bookings}，待核=${totals.pending_bookings}，候选间夜=${totals.ready_nights}，E10=${totals.e10_count}，E11=${totals.e11_count}`,
    );
    logger.info(
      `酒店${input.apply ? "处理" : "预检"}完成，账单=${totals.bills}，预订=${totals.bookings}，服务费=${totals.fees}，退款=${totals.refunds}，耗时=${durationMs}ms`,
    );
    return {
      ok: true,
      mode: input.apply ? "apply" : "preflight",
      preview_pending: input.previewPending,
      record_id: input.recordId,
      run_id: input.runId,
      from: input.periodFrom,
      through: input.periodThrough,
      cost_center_count: centers.length,
      ...totals,
      ...(plans.length ? { write_plan: { hotel: writeCounts(plans[0]), exception: writeCounts(plans[1]) } } : {}),
      state_written: input.apply,
      durationMs,
    };
  } catch (error) {
    // 仅记录受控错误一次，切勿输出底层异常、签名地址或单元格内容。
    const terminal =
      error instanceof InitializationError
        ? error
        : new InitializationError("酒店账单处理出现未预期错误");
    if (owned) {
      try {
        // 公共函数先回读归属；旧事件、已交接或结果不明时禁止覆盖下一阶段。
        await markTaskFailed(owned.request, owned.path, owned.input, terminal.message);
      } catch {
        terminal.message += "；未确认失败登记，请人工核对当前阶段和运行编号";
      }
    }
    logger.error(terminal.message);
    throw terminal;
  }
};
