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
  person: ["差旅计算人员信息总表", "表格"],
  travel: ["差旅行程明细表", "表格"],
  hotel: ["酒店行程明细表", "表格"],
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
// 06 的阶段由脚本固定，不能通过外部参数指定。
const CURRENT_PHASE = TASK_PHASES[5];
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

// 月度汇总只读取人员身份和主体，不二次判断待遇。
const PERSON_COLUMNS = Object.freeze({
  人员: "user",
  成本中心名称: "lookup",
});
// 只核对行程归属及同行状态，不能从审批编号的数量反推出差次数。
const TRAVEL_SOURCE_COLUMNS = Object.freeze({
  开始时间: "text",
  结束时间: "text",
  计算任务: "link",
  关联人员: "link",
  出差人: "text",
  成本中心: "text",
  同行人: "text",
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
// 月表由 06 负责的字段；审核状态只初始化，不替财务确认。
const MONTH_COLUMNS = Object.freeze({
  姓名: "text",
  成本中心: "text",
  计算任务: "link",
  差旅行程明细: "link",
  酒店行程明细: "link",
  差旅日明细: "link",
  异常记录: "link",
  报销负责人: "user",
  出差次数: "number",
  出差天数: "number",
  应补伙食天数: "number",
  建议伙食补贴: "number",
  审核状态: "select",
});
// 人工值只能读取和回读核对，不能进入批量请求。
const MANUAL_COLUMNS = Object.freeze({
  核定伙食补贴: "number",
  财务备注: "text",
});
// 按字段名核对整张月表，字段 ID 随月份动态变化。
const MONTH_SCHEMA = Object.freeze({
  ...MONTH_COLUMNS,
  ...MANUAL_COLUMNS,
  核算批次: "formula",
  任务类型: "formula",
  最终补助合计: "formula",
  创建人: "created_by",
  创建时间: "created_at",
});
// 写入分批执行，读索引延迟仅重查，不重放写请求。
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

/** 以自然日推进日期，不引入本机时区偏移。 */
function shiftDate(date, offset) {
  // 使用 UTC 运算避免运行环境时区影响日期边界。
  const timestamp = Date.parse(`${date}T00:00:00Z`);
  if (!Number.isFinite(timestamp))
    throw new InitializationError("日期计算失败");
  return new Date(timestamp + offset * 86400000).toISOString().slice(0, 10);
}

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

/** 按成本中心全名查唯一负责人，不使用人员的姓名或单位推测。 */
async function readManagers(context, centers) {
  // 对照表与范围校验使用同一视图。
  const rows = await readColumns(
    context.request,
    context.input.resources.cost_center,
    { 成本中心名称: "lookup", 报销负责人: "user" },
  );
  // 两次读取之间发生了范围变化时终止。
  const remaining = new Set(centers.map(normalize));
  // 人员字段只写飞书人员 ID。
  const managers = new Map();
  for (const { fields } of rows) {
    // 主体只允许来自指定对照表。
    const key = normalize(fields.成本中心名称);
    if (!remaining.delete(key))
      throw new InitializationError("报销人对照范围变化");
    // 不按姓名猜测缺失的报销人。
    const users = fields.报销负责人;
    if (
      Array.isArray(users) &&
      users.length === 1 &&
      typeof users[0]?.id === "string" &&
      users[0].id
    )
      managers.set(key, users[0].id);
  }
  if (remaining.size) throw new InitializationError("报销人对照表缺少成本中心");
  return managers;
}

/** 按分汇总已明确的日建议，单独返回缺项标志，不能用小计判断是否可以确认。 */
function sumMeals(days) {
  // 未定金额保留空值，明确为零的日建议仍参与合计。
  const values = days.map(({ fields }) => cents(fields.建议伙食补贴));
  // 只有异常没有人日，或应补部分全部待核时，不用周末等无需计补的零元填平。
  const incomplete = !values.length || values.includes(null);
  if (
    incomplete &&
    !days.some(
      ({ fields }, index) => fields.应补伙食天数 === 1 && values[index] != null,
    )
  )
    return { amount: null, incomplete };
  // 分项独立累加，金额未确定的日明细不改写为零。
  const units = values
    .filter((value) => value != null)
    .reduce((total, value) => total + value, 0);
  if (!Number.isSafeInteger(units))
    throw new InitializationError("月度合计超出精度");
  return { amount: units / 100, incomplete };
}

/** 按人日和已认领异常的关联人员汇总，禁止按姓名合并。 */
function summarize(input, basis, managers) {
  // 月表以人员记录 ID 建索引，旧行通过日明细和异常链接反查。
  const groups = new Map();
  // 无法定位人员的待处理事项保留在异常表，不虚构汇总行。
  let unassigned = 0;
  // 只有可追溯到本人当天的标准或待遇异常，才能解释 05 留空的建议金额。
  const unresolvedDays = new Set();
  for (const { fields } of basis.issues) {
    if (
      scalar(fields.异常类型) !== "E12" ||
      scalar(fields.异常来源) !== "行程关联"
    )
      continue;
    const owner = linkIds(fields.涉及人员);
    if (owner.length === 1 && fields.异常日期)
      unresolvedDays.add(`${owner[0]}:${dateOnly(fields.异常日期, "异常")}`);
  }
  /** 一人每月只有一个容器，姓名以当前人员记录为准。 */
  function groupFor(person) {
    if (!groups.has(person.id))
      groups.set(person.id, { person, days: [], issues: [] });
    return groups.get(person.id);
  }
  for (const day of basis.days) {
    // 复核 05 是否执行完毕，不能把没跑过 05 的空金额当待核。
    const fields = day.fields;
    if (
      !String(fields.核算说明 || "")
        .split(/\r?\n/)
        .some((line) => line.startsWith(NOTE_PREFIX))
    )
      throw new InitializationError("日明细缺少 05 核算依据");
    for (const name of ["应补伙食天数", "有效住宿夜数"]) {
      if (fields[name] != null && ![0, 1].includes(fields[name]))
        throw new InitializationError("人日天数或夜数不在允许范围");
    }
    // 旧版自然日核算没有日期类型，不能直接移入新版月表。
    if (
      !["工作日", "周末", "节假日", "调休工作日"].includes(
        scalar(fields.日期类型),
      )
    )
      throw new InitializationError("日明细缺少日期类型，请重新执行 05");
    // 未知金额必须有当日异常；明确不计补必须为数字零。
    const amount = cents(fields.建议伙食补贴);
    if (amount == null && !unresolvedDays.has(`${day.person.id}:${day.date}`))
      throw new InitializationError(
        "日明细存在无核算异常依据的空金额，请复核 05",
      );
    if (
      (fields.应补伙食天数 === 0 && amount !== 0) ||
      (fields.应补伙食天数 == null && amount != null)
    )
      throw new InitializationError("人日建议金额与应补伙食天数不一致");
    groupFor(day.person).days.push(day);
  }
  for (const issue of basis.issues) {
    // 仅依据已核实的人员关联，不用展示文本模糊连人。
    const ids = linkIds(issue.fields.涉及人员);
    // 明确的单一人员才允许在月表中呈现。
    const owner = ids.length === 1 && basis.people.get(ids[0]);
    if (!owner) {
      if (ids.length) throw new InitializationError("异常人员归属无效或不唯一");
      if (!["已处理", "无需处理"].includes(scalar(issue.fields.处理状态)))
        unassigned++;
      continue;
    }
    groupFor(owner).issues.push(issue);
  }
  // 仅输出已匹配的人员，每人保留全部可下钻来源。
  const expected = new Map();
  for (const { person, days, issues } of groups.values()) {
    // 负责人缺失不能用任意人员替代。
    const manager = managers.get(normalize(person.center));
    if (!manager)
      throw new InitializationError("涉及的成本中心缺少唯一报销负责人");
    // 关联审批已由 03 合并，以独立行程 ID 去重，不数原单编号。
    const trips = new Set(
      days.flatMap((day) => day.trips.map((row) => row.id)),
    );
    // 出差天数按审批日去重；晚到住宿不扩大当期出差天数。
    const count = days.filter((day) => !day.late).length;
    // 只有审批确认的人日计出差次数；单独归属的异常链接仅供查阅。
    const sources = [...days, ...issues];
    /** 单向关联只收集当事人的已有来源，按记录 ID 去重，不按姓名推断。 */
    function sourceLinks(name) {
      // 顺序固定，避免重算只因 API 排序变化而产生差异。
      const ids = new Set(
        sources.flatMap(({ fields }) => linkIds(fields[name])),
      );
      return [...ids].sort().map((id) => ({ id }));
    }
    // 月建议取已明确的伙食小计，未核人日不填零。
    const meals = sumMeals(days);
    // 全部应补数量未知时留空；全部明确免补时显示零。
    const known = days.filter(({ fields }) => fields.应补伙食天数 != null);
    const paid = known.filter(({ fields }) => fields.应补伙食天数 === 1).length;
    // 未解决异常禁止进入财务确认，不能阻断其他人员的试算。
    const pending =
      meals.incomplete ||
      issues.some(
        ({ fields }) =>
          !["已处理", "无需处理"].includes(scalar(fields.处理状态)),
      );
    expected.set(person.id, {
      姓名: person.name,
      成本中心: person.center,
      计算任务: [{ id: input.recordId }],
      差旅日明细: days.map(({ id }) => ({ id })),
      异常记录: issues.map(({ id }) => ({ id })),
      报销负责人: [{ id: manager }],
      出差次数: trips.size,
      出差天数: count,
      应补伙食天数:
        paid || (days.length && known.length === days.length ? 0 : null),
      差旅行程明细: sourceLinks("关联差旅行程"),
      酒店行程明细: sourceLinks("关联酒店行程"),
      建议伙食补贴: meals.amount,
      审核状态: pending ? "待核实" : "待确认",
    });
  }
  return { expected, unassigned };
}

/** 当前 Base 的规范链接由元数据提供，不依赖固定租户域名或用户输入的 URL。 */
async function resultDirectory({ request, input }) {
  // 资源路径由公共配置解析器在同一 Base 内创建。
  const path = input.resources.task.path.split("/tables/")[0];
  // 只读元数据，不以外部链接发起请求。
  const base = await request("GET", path, "读取多维表格地址");
  if (
    base?.base_token !== path.split("/").pop() ||
    !/^https:\/\/[a-z0-9-]+\.feishu\.cn\/base\/[\w-]+\/?$/i.test(base.url) ||
    !base.url.replace(/\/$/, "").endsWith(`/base/${base.base_token}`)
  )
    throw new InitializationError("多维表格地址与配置不符");
  // 表名严格区分测试与正式；月表不随运行编号重新命名。
  const name = `${input.periodFrom.slice(0, 7)} 差旅补助汇总表${input.expectedTaskType === "测试" ? "（测试）" : ""}`;
  return { path: `${path}/tables`, url: base.url.replace(/\/$/, ""), name };
}

/** 读取完整的表、视图或字段清单，无法证明完整时不推断为零项。 */
async function metadata(request, path, key) {
  // 当前接口返回集合及 total，不在缺页时重复创建同名表。
  const data = await request("GET", path, "核对月表资源清单");
  if (
    !Array.isArray(data?.[key]) ||
    data.total !== data[key].length ||
    data.has_more
  )
    throw new InitializationError("月表资源清单不完整");
  return data[key];
}

/** 校验现有表或仅用于结构复制的模板，不读取模板记录。 */
async function inspectMonthly(context, directory, table) {
  if (!ID_PATTERNS.table.test(table.id))
    throw new InitializationError("月表标识异常");
  // 目录和单表详情交叉核对，禁止使用其他 Base 或同名伪链接。
  const path = `${directory.path}/${table.id}`;
  // 正式表与测试表都只允许无筛选的默认网格。
  const [views, fields] = await Promise.all([
    metadata(context.request, `${path}/views`, "views"),
    metadata(context.request, `${path}/fields`, "fields"),
  ]);
  if (
    views.length !== 1 ||
    !ID_PATTERNS.view.test(views[0].id) ||
    views[0]._meta?.filter != null
  )
    throw new InitializationError("月表需要唯一且无筛选的表格视图");
  // 动态 ID 以当前表回读为准。
  const resource = {
    path,
    name: table.name,
    tableId: table.id,
    viewId: views[0].id,
    viewName: "表格",
  };
  await checkResource(context.request, resource);
  // 关联必须指向本批查找的真实过程表，不复制硬编码字段 ID。
  const links = {
    计算任务: "task",
    差旅行程明细: "travel",
    酒店行程明细: "hotel",
    差旅日明细: "daily",
    异常记录: "exception",
  };
  // 校验已配置的字段类型和关联目标。
  const indexed = new Map(fields.map((field) => [field.name, field]));
  for (const [name, type] of Object.entries(MONTH_SCHEMA)) {
    // 只按字段名校验，不依赖字段列表排列顺序。
    const field = indexed.get(name);
    if (
      field?.type !== type ||
      (type === "link" &&
        (field.bidirectional ||
          field.link_table !== context.input.resources[links[name]].tableId)) ||
      (type === "formula" && !field.expression)
    )
      throw new InitializationError(`月表结构不符：${name}`);
  }
  for (const name of ["核算批次", "任务类型"]) {
    // 两列必须引用唯一的关联任务。
    const expression = `IF(COUNTA([计算任务])=1,[计算任务].[${name}].ARRAYJOIN(""),"")`;
    if (indexed.get(name).expression.replace(/\s/g, "") !== expression)
      throw new InitializationError(`月表${name}公式不符`);
  }
  // 最终金额由审核公式控制，不以建议值直加代替。
  const formula = indexed.get("最终补助合计").expression;
  if (
    ![
      "[审核状态]",
      "[计算任务].[任务状态]",
      "[异常记录].[处理状态]",
      "[核定伙食补贴]",
      "[建议伙食补贴]",
      "[差旅日明细]",
      "[财务备注]",
    ].every((field) => formula.includes(field)) ||
    /住宿补助/.test(formula)
  )
    throw new InitializationError("请核实月表最终补助合计审核条件");
  return resource;
}

/** 校验任务中已有的裸链接或 Markdown 超链接，拒绝错月、错表和重复参数。 */
function verifyLink(value, directory, resource) {
  // 不接受用户提供的任意外部 URL 或表 ID。
  const text = typeof value === "string" ? value.trim() : "";
  // 飞书超链接字段可能按 Markdown 回读。
  const url = text.match(/^\[[^\]]*\]\((https:\/\/[^\s]+)\)$/)?.[1] || text;
  if (!url.startsWith(`${directory.url}?`))
    throw new InitializationError("计算结果并非本 Base 的月表链接");
  // 表号必须唯一且等于当前月表；可省略视图，不允许错链或多值。
  const query = new URLSearchParams(url.slice(directory.url.length + 1));
  if (
    query.getAll("table").join() !== resource.tableId ||
    (query.has("view") && query.getAll("view").join() !== resource.viewId)
  )
    throw new InitializationError("计算结果与本任务月表不符");
}

/** 复用类型和年月完全一致的月表；正式缺表时仅复制结构，不读取或复制测试记录。 */
async function resolveMonthly(context, directory, create = false) {
  // 完整枚举后再判断是否缺表。
  const tables = await metadata(context.request, directory.path, "tables");
  // 正好一张同名表才可复用。
  const targets = tables.filter((item) => item.name === directory.name);
  if (targets.length > 1)
    throw new InitializationError("存在重名月表，禁止任选或重复创建");
  if (targets.length) {
    // 每次定位都核实表结构和已有链接。
    const resource = await inspectMonthly(context, directory, targets[0]);
    if (context.original.计算结果)
      verifyLink(context.original.计算结果, directory, resource);
    return resource;
  }
  if (context.original.计算结果 || context.input.expectedTaskType !== "正式")
    throw new InitializationError(
      "未找到指定的测试月表或既有计算结果目标，禁止重建",
    );
  // 只允许唯一的测试结构模板，不从多个历史月份中擅自选择。
  const templates = tables.filter((item) =>
    /^\d{4}-(0[1-9]|1[0-2]) 差旅补助汇总表（测试）$/.test(item.name),
  );
  if (templates.length !== 1)
    throw new InitializationError("无法唯一确定月表结构模板");
  // 模板校验只读元数据，预检不创建任何资源。
  const template = await inspectMonthly(context, directory, templates[0]);
  if (!create || !context.input.apply) return null;
  await checkOwner(context);
  await context.request("POST", `${template.path}/copy`, "复制正式月表结构", {
    name: directory.name,
    range: "schema",
  });
  // 复制结果不明时只读重查，不再次提交创建。
  let result;
  await verifyReadback(context, "新建月表", async () => {
    result = await resolveMonthly(context, directory);
    return !!result;
  });
  return result;
}

/** 月表为同月单任务专表，读全表检查孤行、跨任务行和字段显示顺序。 */
async function readMonth(context, resource) {
  // 从当前视图取表头，字段元数据的返回顺序不代表视图列序。
  const header = await context.request(
    "GET",
    `${resource.path}/records${queryString({
      view_id: resource.viewId,
      limit: 1,
      offset: 0,
    })}`,
    "核对月表可见列",
  );
  // 系统列必须可见，但后续新增业务字段可能排在创建时间之后。
  const names = header?.fields;
  if (!Array.isArray(names))
    throw new InitializationError("未取得月表可见字段清单");
  // 只报告脚本要求的字段，不输出接口原文。
  const missing = Object.keys(MONTH_SCHEMA).filter(
    (name) => !names.includes(name),
  );
  if (missing.length)
    throw new InitializationError(`月表缺少可见列：${missing.join("、")}`);
  // 仅约束多级分组所需的三列相邻且有序。
  const position = names.indexOf("计算任务");
  if (names[position + 1] !== "核算批次" || names[position + 2] !== "任务类型")
    throw new InitializationError(
      "月表分组列须依次相邻：计算任务、核算批次、任务类型",
    );
  // 先只查关联列，避免将另一任务的人员和财务值读作本轮结果。
  const owners = await readColumns(context.request, resource, {
    计算任务: "link",
  });
  for (const row of owners)
    assertCurrentTaskLink(row.fields, context.input, resource.name);
  // 所有金额读取再次限定目标任务。
  const rows = await readTaskRows(context.request, context.input, resource, {
    ...MONTH_COLUMNS,
    ...MANUAL_COLUMNS,
  });
  if (rows.length !== owners.length)
    throw new InitializationError("月表任务关联范围变化");
  return rows;
}

/** 用原始关联反查唯一身份；旧关联失配不得按同名人员覆盖或新增。 */
function indexMonthly(rows, expected) {
  // 一条来源只能属于一个人。
  const owners = new Map();
  for (const [personId, fields] of expected) {
    for (const name of ["差旅日明细", "异常记录"]) {
      for (const id of linkIds(fields[name]))
        owners.set(`${name}:${id}`, personId);
    }
  }
  // 每个月每人最多一行。
  const indexed = new Map();
  for (const row of rows) {
    // 已确认结果不能覆盖；不清空已有核定金额。
    const status = scalar(row.fields.审核状态);
    if (status === "已确认")
      throw new InitializationError("月表存在已确认记录，禁止重算");
    if (!["待核实", "待确认"].includes(status))
      throw new InitializationError("月表审核状态异常");
    // 异常独立行可通过唯一的涉及人员回查，不能使用姓名兜底。
    const candidates = new Set();
    for (const name of ["差旅日明细", "异常记录"]) {
      for (const id of linkIds(row.fields[name]))
        candidates.add(owners.get(`${name}:${id}`));
    }
    // 旧行失配、多人员或重复行均需人工核对。
    const [personId] = candidates;
    if (
      candidates.size !== 1 ||
      !personId ||
      indexed.has(personId) ||
      personKey(row.fields.姓名, row.fields.成本中心) !==
        personKey(expected.get(personId).姓名, expected.get(personId).成本中心)
    )
      throw new InitializationError(
        "月表有旧行失配、重复或人员归属变化，禁止覆盖",
      );
    indexed.set(personId, row);
  }
  return indexed;
}

/** 按原记录生成最小写入计划，人工核定和备注不参与更新。 */
function planMonthly(rows, expected) {
  // 先完成查重再创建写入数组。
  const existing = indexMonthly(rows, expected);
  // 月表差异计划不包含公式、创建人和创建时间。
  const creates = [],
    updates = [];
  for (const [id, fields] of expected) {
    // 旧审核状态只允许退回待核实，不自动替财务升级。
    const current = existing.get(id);
    if (current) {
      // 除非需要复核，否则保持原审核状态。
      const previous = scalar(current.fields.审核状态);
      // 保留人工调整，依据变化需重新核实。
      const adjusted = Object.keys(MANUAL_COLUMNS).some(
        (name) => current.fields[name] != null,
      );
      if (
        previous === "待核实" ||
        (adjusted &&
          Object.keys(changes(fields, current.fields, MONTH_COLUMNS)).length)
      )
        fields.审核状态 = "待核实";
    }
    // 只计算系统受控金额和链接的差异。
    const patch = changes(fields, current?.fields, MONTH_COLUMNS);
    if (!current) creates.push(patch);
    else if (Object.keys(patch).length) updates.push([current.id, patch]);
  }
  return {
    existing,
    expected,
    creates,
    updates,
    counts: {
      create: creates.length,
      update: updates.length,
      unchanged: existing.size - updates.length,
    },
  };
}

/** 每批前检查审核状态、人工内容及来源关联，禁止覆盖运行期间新增的确认。 */
async function guardMonthly(context, resource, plan) {
  // 月表记录按原始关联重新索引。
  const rows = await readTaskRows(context.request, context.input, resource, {
    ...MONTH_COLUMNS,
    ...MANUAL_COLUMNS,
  });
  // 识别已确认记录、重复行和跨人错链。
  const actual = indexMonthly(rows, plan.expected);
  for (const [id, old] of plan.existing) {
    // 核定值、备注和记录 ID 均需与原读取一致。
    const row = actual.get(id);
    if (
      row?.id !== old.id ||
      Object.keys(MANUAL_COLUMNS).some(
        (name) => (old.fields[name] ?? null) !== (row.fields[name] ?? null),
      )
    )
      throw new InitializationError("月表人工内容或原记录已变化，请重新核实");
  }
  return actual;
}

/** 完成前验证当前任务所有来源仍一致，禁止把变动中的金额登记完成。 */
async function verifySources(context, basis) {
  // 日明细和异常重读，按 ID 与关联关系比较，不使用原行序。
  for (const [resource, columns, source] of [
    [context.input.resources.daily, DAILY_COLUMNS, basis.sourceDays],
    [context.input.resources.exception, ISSUE_COLUMNS, basis.issues],
  ]) {
    // 每轮重新核对任务筛选。
    const rows = await readTaskRows(
      context.request,
      context.input,
      resource,
      columns,
    );
    // 原 ID、原始日金额、异常处理状态和关联都必须稳定。
    const actual = new Map(rows.map(({ id, fields }) => [id, fields]));
    if (
      actual.size !== source.length ||
      source.some(
        ({ id, fields }) =>
          !actual.has(id) ||
          Object.keys(changes(fields, actual.get(id), columns)).length,
      )
    )
      throw new InitializationError("日明细或异常在汇总期间变化，请复核");
  }
}

/** 写后回读整月、校验目标链接、再置计算完成，绝不自动财务确认。 */
async function commitMonthly(context, directory, resource, basis, plan) {
  // 仅本轮真实阶段可进入写入。
  const { input, request, path } = context;
  if (!input.apply || !resource)
    throw new InitializationError("月表写入条件不满足");
  await verifySources(context, basis);
  await writeBatches(
    context,
    resource,
    plan.updates,
    plan.creates,
    async (action, offset) => {
      // 一批写入后只允许出现此前已提交的人员，不能覆盖并发新增的月表行。
      const actual = await guardMonthly(context, resource, plan);
      const pending = [...plan.expected.keys()].filter(
        (id) => !plan.existing.has(id),
      );
      if (
        pending
          .slice(action === "create" ? offset : 0)
          .some((id) => actual.has(id))
      )
        throw new InitializationError("月表已并发新增待写人员，禁止重复创建");
    },
  );
  await verifyReadback(context, "月表日月合计及关联", async () => {
    // 所有人员的伙食建议、数量和关联分别与日汇总逐项核对。
    const actual = await guardMonthly(context, resource, plan);
    if (actual.size !== plan.expected.size) return false;
    for (const [id, fields] of plan.expected) {
      // 回读必须按关联人员归位，不允许仅比较月度总和。
      const row = actual.get(id);
      if (
        !row ||
        Object.keys(changes(fields, row.fields, MONTH_COLUMNS)).length
      )
        return false;
    }
    return true;
  });
  await verifySources(context, basis);
  // 回读表名和归属，不能把旧链接指向的错误表登记为成功。
  const latest = await resolveMonthly(context, directory);
  if (latest?.tableId !== resource.tableId || latest.viewId !== resource.viewId)
    throw new InitializationError("结果表或视图在核算期间发生变化");
  await checkOwner(context);
  // 先保存并核实完整链接，链接回读失败不能宣告完成。
  const url = `${directory.url}?table=${resource.tableId}&view=${resource.viewId}`;
  if (!context.original.计算结果) {
    await request("PATCH", path, "保存月表链接", { 计算结果: url });
    // 超链接可能被飞书包装为 Markdown，后续比较以实际回读为准。
    const linked = await readTask(request, path);
    assertTaskOwner(linked, input, CURRENT_PHASE);
    assertSameAttachment(context.original, linked);
    verifyLink(linked.计算结果, directory, resource);
    context.original = linked;
  }
  await checkOwner(context);
  await request("PATCH", path, "登记计算完成", {
    [TASK_FIELDS.status]: [TASK_STATUS.completed],
  });
  // 最终状态只代表本轮计算成功，不代表财务审核或发放。
  const finished = await readTask(request, path);
  validateTaskScope(finished, input);
  assertSameAttachment(context.original, finished);
  verifyLink(finished.计算结果, directory, resource);
  if (
    scalar(finished[TASK_FIELDS.status]) !== TASK_STATUS.completed ||
    scalar(finished[TASK_FIELDS.phase]) !== CURRENT_PHASE ||
    scalar(finished[TASK_FIELDS.runId]) !== input.runId
  )
    throw new InitializationError("计算完成状态回读不一致");
}

// ==================== 主入口 ====================

/**
 * 06 月度汇总。除方括号外均为必填且无默认值，不认领、不发号、不确认发放。
 * @param {Object} args Aily 唯一对象入参，不接受字符串或 payload 包装。
 * @param {string} args.access_token 受保护 HTTP 节点的 tenant_access_token，不含 Bearer 前缀。
 * @param {string|string[]} args.config_keys 同一查找节点 param1，包含 Base 及本阶段各表和视图键。
 * @param {string|string[]} args.config_values 同批 param2，按原行位配对，两列支持英文逗号文本。
 * @param {string|string[]} args.expected_centers 固定六个成本中心全名，仅核对指定视图，可用英文逗号文本。
 * @param {string} args.expected_task_type 工作流固定日常类型，开发绑定测试。
 * @param {string} args.record_id 05 交接事件携带的任务记录 ID。
 * @param {string} args.run_id 05 交接事件携带的当前运行编号。
 * @param {string} args.period_from 工作流固定的同月核算开始日 YYYY-MM-DD，含当天。
 * @param {string} args.period_through 工作流固定的同月核算结束日 YYYY-MM-DD，含当天。
 * @param {boolean} [args.preview_pending=false] 只兼容 false，不支持未认领预览。
 * @param {boolean} [args.apply=false] 内部固定开关，仅 true 按计划写入并完成任务。
 * @returns {Promise<Object>} 返回聚合数量、月表计划和任务完成标识。
 */
module.exports = async function main(args) {
  // 调用级耗时包含所有复核操作。
  const started = Date.now();
  // 未校验的入参不进入日志。
  let logger = createLogger();
  // 仅本轮任务归属确认后，才可登记失败。
  let context;
  try {
    if (!args || typeof args !== "object" || Array.isArray(args))
      throw new InitializationError("args 必须为对象");
    // 受保护授权不传给业务函数。
    const { accessToken, ...input } = parseArgs(args);
    logger = createLogger(`[${input.recordId}][${input.runId}] `);
    // 各阶段独立请求，不调用前序脚本。
    const request = createRequest(accessToken, logger);
    context = {
      request,
      input,
      logger,
      path: `${input.resources.task.path}/records/${input.recordId}`,
    };
    logger.info(input.apply ? "开始月度汇总" : "开始月度汇总只读预检");
    await Promise.all(
      Object.values(input.resources).map((resource) =>
        checkResource(request, resource),
      ),
    );
    context.original = await checkOwner(context);
    // 先汇总并验证来源，再决定是否需要正式建表。
    const centers = await readCostCenters(request, input);
    // 目录、报销人与日明细相互独立。
    const [directory, managers, basis] = await Promise.all([
      resultDirectory(context),
      readManagers(context, centers),
      readBasis(context, centers),
    ]);
    // 异常无唯一归属时只统计，不虚构人员。
    const summary = summarize(input, basis, managers);
    // 已有表优先复用，禁止预检建表。
    let resource = await resolveMonthly(context, directory);
    // 缺表时先检查来源，再次查重后才允许复制结构。
    const needsTable = !resource;
    if (needsTable && input.apply)
      resource = await resolveMonthly(context, directory, true);
    // 人工内容和已确认行受保护。
    const rows = resource ? await readMonth(context, resource) : [];
    // 实际写入与预检共用同一个生成器。
    const plan = planMonthly(rows, summary.expected);
    await checkOwner(context);
    if (input.apply)
      await commitMonthly(context, directory, resource, basis, plan);
    // 仅汇报人数、待核实数和未归属事项，不将敏感信息送出节点。
    const pending = [...summary.expected.values()].filter(
      (item) => item.审核状态 === "待核实",
    ).length;
    // 计算完成不代表最终金额已获财务确认。
    const durationMs = Date.now() - started;
    logger.info(
      `日明细=${basis.days.length}，月表人数=${summary.expected.size}，待核实=${pending}，未归属待办=${summary.unassigned}，写入=${input.apply}，耗时=${durationMs}ms`,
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
      people_count: summary.expected.size,
      pending_people: pending,
      unassigned_pending: summary.unassigned,
      write_plan: { create_table: needsTable, monthly: plan.counts },
      state_written: input.apply,
      durationMs,
    };
  } catch (error) {
    return reportFailure(context, error, logger);
  }
};
