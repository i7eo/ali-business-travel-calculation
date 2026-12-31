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
  hotel: ["酒店行程明细表", "表格"],
  travel: ["差旅行程明细表", "表格"],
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
// 03 只接受本阶段事件，不从上游接收阶段名。
const CURRENT_PHASE = TASK_PHASES[2];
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

// 首轮核对成本中心，排除测试和撤回，再按实际行程判断核算期交集。
const SCOPE_COLUMNS = Object.freeze([
  { name: "成本中心", type: "select" },
  { name: "出差事由", type: "text" },
  { name: "申请状态", type: "select" },
  { name: "出差行程", type: "text" },
]);
// 事由任意位置命中即忽略整条审批，英文不区分大小写。
const TEST_REASON_PATTERN = /测试|test|ceshi/i;
// 仅为核算期命中的候选审批补取详情，事由原文不进入明细和日志。
const DETAIL_COLUMNS = Object.freeze({
  申请编号: "text",
  发起人: "user",
  同行人: "user",
  关联审批: "text",
});
// 03 只维护标准化行程字段，不覆盖 04 产生的人员和酒店关联。
const TRAVEL_COLUMNS = Object.freeze({
  计算任务: "link",
  申请编号: "text",
  "原始审批记录 ID": "text",
  关联审批记录: "link",
  出差人: "text",
  成本中心: "text",
  出发城市: "text",
  目的城市: "text",
  同行人: "text",
  行程段序号: "number",
  开始时间: "text",
  结束时间: "text",
});
// 03 只登记审批状态和行程证据不足，不重置已有人工字段。
const ISSUE_COLUMNS = Object.freeze({
  计算任务: "link",
  异常来源: "select",
  异常类型: "select",
  来源业务编号: "text",
  异常日期: "datetime",
  异常说明: "text",
  处理状态: "select",
});
// 共享异常表按来源区分归属，说明文案不是业务标识。
const APPROVAL_SOURCE = "差旅审批";
// 只核对审批依据不足和同行人两类异常。
const TRAVEL_ISSUES = Object.freeze(["E04", "E05"]);
// 自然日按 UTC 零点比较，跨月、跨年及本地时区变化都不影响连续性。
const DAY_MS = 86400000;
// 批量接口单次最多处理 200 条；仅供后续授权写入使用。
const WRITE_BATCH_SIZE = 200;
// 飞书写入后索引可能短暂延迟；回读最多额外等待三次，不重放任何写请求。
const READBACK_POLICY = Object.freeze({
  maxRetries: 3,
  baseDelayMs: 500,
  jitterMs: 300,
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

/** 待计算仅用于负责人独立调试，真实事件必须自带编号；apply=true 时执行本阶段写入。 */
function parseArgs(args) {
  // 表与视图全部来自同一次配置查找的键值列。
  const input = parseTaskArgs(args);
  if (
    args.preview_pending !== undefined &&
    typeof args.preview_pending !== "boolean"
  )
    throw new InitializationError("args.preview_pending 必须为布尔值");
  if (input.apply && args.preview_pending === true)
    throw new InitializationError(
      "待计算预览不允许写入，请将 apply 设为 false",
    );
  // 不接受无编号的真实事件，也不允许正式任务使用预览入口。
  const previewPending = args.preview_pending === true;
  if (
    previewPending &&
    (input.expectedTaskType !== "测试" ||
      (args.run_id != null && args.run_id !== ""))
  )
    throw new InitializationError("待计算预览仅限未传运行编号的测试任务");
  // 绝不补发编号或从任务当前值接管其他运行。
  const runId = previewPending
    ? null
    : requireId(args, "run_id", ID_PATTERNS.run);
  return { ...input, previewPending, runId };
}

/** 查询前、读取相交审批详情前和返回前，确认任务范围、运行归属及附件未变。 */
async function readTravelTask(request, input, original) {
  // 只读本条事件对应的任务，不使用表中第一行，也不再下载酒店文件。
  const task = await readTask(
    request,
    `${input.resources.task.path}/records/${input.recordId}`,
  );
  if (input.previewPending) {
    validateTaskScope(task, input);
    if (
      scalar(task[TASK_FIELDS.status]) !== TASK_STATUS.pending ||
      scalar(task[TASK_FIELDS.phase]) ||
      scalar(task[TASK_FIELDS.runId])
    )
      throw new InitializationError("预览仅允许未认领的待计算测试任务");
  } else {
    assertTaskOwner(task, input, CURRENT_PHASE);
  }
  if (original) assertSameAttachment(original, task);
  else validateAttachment(task[TASK_FIELDS.attachment]);
  return task;
}

/** 用来源视图的名称匹配单选原值。选项缺失只报告差额，绝不用审批表扩充主体。 */
async function approvalScope(request, resource, centers) {
  // 按名称定位单选字段，不硬编码字段 ID；字段列表不完整时不得放宽查询。
  const schema = await request(
    "GET",
    `${resource.path}/fields${queryString({ offset: 0, limit: FEISHU_CONFIG.pageSize })}`,
    "读取审批成本中心选项",
  );
  if (!Array.isArray(schema?.fields) || schema.fields.length !== schema.total)
    throw new InitializationError("审批字段列表不完整");
  // 校验单选配置，过滤时使用审批表实际拼写。
  const field = schema.fields.find((column) => column.name === "成本中心");
  if (
    field?.type !== "select" ||
    field.multiple !== false ||
    !Array.isArray(field.options)
  )
    throw new InitializationError("审批成本中心单选字段异常");
  // 对照表的原始全名用于标准化行程，而不是使用单选或参数的展示值。
  const allowed = new Map(centers.map((name) => [normalize(name), name]));
  // 选项原值与全名严格一一对应，出现歧义时停止。
  const choices = new Map();
  for (const option of field.options) {
    // 全名比较只统一空白及全半角，不做简称或包含匹配。
    const key = normalize(option?.name);
    if (!allowed.has(key)) continue;
    choices.set(option.name, allowed.get(key));
    allowed.delete(key);
  }
  if (!choices.size)
    throw new InitializationError("审批成本中心无匹配选项，禁止无条件查询");
  return choices;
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

/** 将飞书人员单元格标准化为展示姓名，不输出用户 ID 或原始对象。 */
function peopleNames(value) {
  // 缺失人员不被猜测为发起人或同行人。
  if (value == null) return [];
  if (!Array.isArray(value))
    throw new InitializationError("审批人员字段结构异常");
  return value.map((person) => {
    // 缺姓名保留空位，交给本单登记 E04，不过滤成看似唯一的其他人员。
    return typeof person?.name === "string" ? person.name.trim() : "";
  });
}

/** 与 04 用相同的姓名规则核对晚到住宿，不能按姓名片段补查。 */
function guestName(value) {
  return typeof value === "string"
    ? value.normalize("NFKC").replace(/[()（）\s]/g, "")
    : "";
}

/** 只读取 02 已核实的本任务凭证，不把整段历史日期扩为本期。 */
async function readLateStays(request, input, centers) {
  // 按主体、已结束的住宿夜和入住人限制补查范围。
  const stays = new Map();
  // 独立预览尚无 02 交接，不复用未认领任务的旧行。
  if (input.previewPending) return stays;
  // 北京时间当天的住宿夜尚未结束。
  const today = new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10);
  // 酒店名称、订单、金额等均不参与审批取数。
  const rows = await readRows(
    request,
    input.resources.hotel,
    [
      { name: "计算任务", type: "link" },
      { name: "入住人", type: "text" },
      { name: "成本中心", type: "text" },
      { name: "退款处理结果", type: "select" },
      { name: "有效住宿日期明细", type: "text" },
    ],
    {
      withId: true,
      filter: {
        logic: "and",
        conditions: [["计算任务", "intersects", [input.recordId]]],
      },
    },
  );
  for (const { fields } of rows) {
    if (
      fields.计算任务?.length !== 1 ||
      fields.计算任务[0]?.id !== input.recordId
    )
      throw new InitializationError("晚到住宿关联任务不唯一或不符");
    if (!["无退款", "部分退款"].includes(scalar(fields.退款处理结果))) continue;
    // 仅采用对照表内的完整名称，日期清单不补齐缺口。
    const center = centers.find(
      (name) => normalize(name) === normalize(fields.成本中心),
    );
    // 姓名仅用于本次内存匹配，不进入日志或返回值。
    const guest = guestName(fields.入住人);
    if (!center || !guest) continue;
    for (const item of (fields.有效住宿日期明细 || "")
      .split(/\s+/)
      .filter(Boolean)) {
      // 晚到只指已在核算起始日前结束的住宿夜。
      const night = dateOnly(item, "有效住宿日期明细");
      if (night >= input.periodFrom || night >= today) continue;
      if (!stays.has(center)) stays.set(center, new Map());
      // 同一夜可以有多位不同员工，不能覆盖前一位。
      const nights = stays.get(center);
      if (!nights.has(night)) nights.set(night, new Set());
      nights.get(night).add(guest);
    }
  }
  return stays;
}

/** 仅检查有实际凭证的夜晚；返程日不作为住宿夜。 */
function lateNight(leg, nights, guest) {
  if (!nights) return null;
  // 同一段只需要最早命中的夜晚定位异常；04 按有效清单逐夜核对。
  return (
    [...nights.keys()]
      .sort()
      .find(
        (night) =>
          leg.start.slice(0, 10) <= night &&
          night < leg.end.slice(0, 10) &&
          (guest === undefined || nights.get(night).has(guest)),
      ) || null
  );
}

/** 先按主体及日期筛选，本期以外仅补查有晚到住宿夜的候选。 */
async function findApprovals(request, input, choices, stays) {
  // 记录同步表版本，用于二次读取时拦截跨版本拼接。
  let revision;
  // 复用公共分页和列类型校验；它同时保证所有页版本一致。
  async function readPage(method, path, label) {
    // 版本只在本次运行内保存。
    const page = await request(method, path, label);
    revision = page?.rev;
    return page;
  }
  // 空选项在构建范围时即停止，不允许去掉筛选条件。
  const filter = {
    logic: "or",
    conditions: Array.from(choices.keys(), (name) => ["成本中心", "==", name]),
  };
  // 首轮仅请求范围筛选所需的四列，不读取人员、关联审批或编号。
  const rows = await readRows(
    readPage,
    input.resources.approval,
    SCOPE_COLUMNS,
    { withId: true, filter },
  );
  if (!rows.length)
    throw new InitializationError("审批来源查询为空，请核对可见范围和筛选条件");
  // 命中审批按原始记录标识唯一定位，保留全部段用于后续匹配。
  const matched = new Map();
  for (const { id, fields } of rows) {
    // 二次核对服务端过滤，不接受超范围或多选行。
    const choice = fields.成本中心;
    if (
      !Array.isArray(choice) ||
      choice.length !== 1 ||
      !choices.has(choice[0])
    )
      throw new InitializationError("审批返回范围外或无法唯一确认的成本中心");
    // 事由为空时照常处理；命中测试标记时连同行程解析、详情补查和异常生成一起跳过。
    const reason = fields.出差事由;
    if (reason != null && typeof reason !== "string")
      throw new InitializationError("审批出差事由字段格式异常");
    if (reason && TEST_REASON_PATTERN.test(reason.normalize("NFKC"))) continue;
    // 撤回单可能根本没有行程。此处直接忽略，不补查、不登记异常，也不作为原单。
    const status =
      Array.isArray(fields.申请状态) && fields.申请状态.length !== 1
        ? ""
        : normalize(scalar(fields.申请状态));
    if (status === "已撤回" || status === "撤回") continue;
    // 行程范围来自原始时段，不使用申请时间。
    const legs = parseItinerary(fields.出差行程, input);
    // 期外候选必须有同主体的实际住宿日期依据。
    const center = choices.get(choice[0]);
    if (legs.some((leg) => leg.period || lateNight(leg, stays.get(center))))
      matched.set(id, { center, status, legs });
  }
  return { revision, matched };
}

/** 详情返回后排除同日其他人员，普通本期审批仍不要求先有酒店。 */
function restrictLateApprovals(matched, stays) {
  for (const [id, approval] of matched) {
    // 只有唯一的审批发起人才能定位期外住宿。
    const names = peopleNames(approval.fields.发起人);
    if (names.length === 1) {
      for (const leg of approval.legs) {
        if (!leg.period)
          leg.late = lateNight(
            leg,
            stays.get(approval.center),
            guestName(names[0]),
          );
      }
    }
    if (!approval.legs.some((leg) => leg.period || leg.late))
      matched.delete(id);
  }
}

/** batch_get 是按记录标识投影的只读接口；不重试 POST，不向同步表写任何内容。 */
async function readApprovalDetails(request, resource, selection) {
  // 每个批次只允许返回当前请求的标识，不能依赖接口返回顺序。
  const ids = Array.from(selection.matched.keys());
  // 只向日期已命中的行请求人员、申请编号和关联信息。
  const names = Object.keys(DETAIL_COLUMNS);
  for (let offset = 0; offset < ids.length; offset += FEISHU_CONFIG.pageSize) {
    // 批次控制在公共分页大小以内。
    const batch = ids.slice(offset, offset + FEISHU_CONFIG.pageSize);
    // 返回数据与第一次行程查询必须属于同一版本。
    const page = await request(
      "POST",
      `${resource.path}/records/batch_get`,
      "读取相交审批详情",
      { record_id_list: batch, select_fields: names },
    );
    if (
      page?.rev !== selection.revision ||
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
          page.field_type_list?.[position] !== DETAIL_COLUMNS[names[index]],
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
      selection.matched.get(id).fields = Object.fromEntries(
        names.map((name, column) => [name, values[positions[column]]]),
      );
    }
  }
}

/** 只认链接展示文字或纯文本编号，绝不从链接地址、姓名或时间中搜索数字。 */
function approvalNumber(value, related = false) {
  // 关联审批可能是「12 位编号-人员-事由-时间」，普通模拟编号本身也可含连字符。
  const text = typeof value === "string" ? value.normalize("NFKC").trim() : "";
  // 先剥除整个 Markdown 链接，避免把 URL 中的参数当作其他审批。
  const label =
    text.match(/^\[([^\]\r\n]+)\]\(https?:\/\/[^\s]+\)$/i)?.[1].trim() || text;
  if (related && /^\d{12}-/.test(label)) {
    // 只拒绝多项关联，不把后缀里的紧凑时间戳或事由数字当成第二个申请编号。
    if (/[\r\n]|[,;、&|]\s*\d{12}(?:-|$)/.test(label)) return "";
    return label.slice(0, 12);
  }
  // 保留编号前导零，单个编号不得含换行或旧版分隔符。
  return /^[\w.\u3400-\u9fff-]+$/.test(label) ? label : "";
}

/** 沿补充单向原单回溯；只缓存本轮已核实的归属，不递归、不跨范围补查。 */
function resolveApproval(approval, byNumber) {
  // 当前路径同时用于查环和逆序分配深度，保证补充单排在原单之前。
  const path = new Set();
  // 已验证的原单直接复用；无效的补充单不影响其独立有效的原单。
  let current = approval;
  while (!current.problem && !current.root) {
    if (path.has(current)) {
      current.problem = "关联审批存在环路或自关联，无法确认原单";
      break;
    }
    if (!current.related) {
      current.root = current.number;
      current.depth = 0;
      break;
    }
    // 同一个编号必须唯一定位到核算期命中的非测试、非撤回审批。
    const parent = byNumber.get(current.related);
    if (!parent) {
      current.problem = byNumber.has(current.related)
        ? "关联原单申请编号重复，无法唯一确认"
        : "本期有效取数范围内找不到关联原单，请核对原单编号、状态和行程日期";
      break;
    }
    // 同名但人员标识不同也不能合并，双方均无人员标识时才仅按名称核对。
    if (current.center !== parent.center) {
      current.problem = "关联审批跨成本中心，补充单与原单主体不一致";
      break;
    }
    if (
      current.applicant !== parent.applicant ||
      current.personId !== parent.personId
    ) {
      current.problem = "关联审批跨人员，补充单与原单发起人不一致或无法确认";
      break;
    }
    path.add(current);
    current = parent;
  }
  // 无效节点的所有下游补充单都不计入；缓存最初的原因，防止重复拼接说明。
  if (current.problem) {
    const cause = current.cause || current.problem;
    for (const child of path) {
      child.cause = cause;
      child.problem = `关联原单无效：${cause}`;
    }
    return;
  }
  // 仅对完整回溯到有效原单的路径分配组号。
  for (const child of Array.from(path).reverse()) {
    child.root = current.root;
    child.depth = current.depth + 1;
    current = child;
  }
}

/** 仅生成排序键；日期、上午、下午和精确钟点各自保留原始精度，不补写钟点。 */
function timeOrder(text, isEnd) {
  // 同一自然日内，宽时段按开始或结束边界包住其中的具体时刻。
  const [date, time] = text.split(/\s+/);
  if (!time) return date + (isEnd ? "3" : "0");
  // 上午、下午各自覆盖的准确钟点按原文本比较。
  const half =
    time === "上午" || (time.includes(":") && time.slice(0, 2) < "12")
      ? "1"
      : "2";
  return date + half + (time.includes(":") ? time : isEnd ? "~" : "");
}

/** 仅在已核实的关联组内合并重叠或相邻自然日，未关联审批仍按原段独立输出。 */
function travelBlocks(group) {
  // 每个片段携带所属审批，跨期段保留起止原值，不能先裁剪再合并。
  const parts = group.flatMap((approval) =>
    approval.legs.map((leg) => ({
      approval,
      leg,
      start: timeOrder(leg.start, false),
      end: timeOrder(leg.end, true),
    })),
  );
  // 稳定排序也决定相同时段的城市及原始明细顺序，不依赖同步表分页顺序。
  parts.sort((left, right) => {
    if (left.start !== right.start) return left.start < right.start ? -1 : 1;
    if (left.end !== right.end) return left.end < right.end ? -1 : 1;
    if (left.approval.number !== right.approval.number)
      return left.approval.number < right.approval.number ? -1 : 1;
    return left.leg.sequence - right.leg.sequence;
  });
  // 比较整个区间最晚结束日，不能让嵌套短段提前截断长段。
  const blocks = [];
  for (const part of parts) {
    // 单独审批不参与相邻合并；关联组在出现至少一个空白自然日时断开。
    const last = blocks[blocks.length - 1];
    if (
      !last ||
      group.length === 1 ||
      Date.parse(part.leg.start.slice(0, 10)) >
        Date.parse(last.latest.leg.end.slice(0, 10)) + DAY_MS
    ) {
      blocks.push({ parts: [part], latest: part });
    } else {
      last.parts.push(part);
      if (part.end > last.latest.end) last.latest = part;
    }
  }
  // 完全期外且与命中段断开的区间不形成当期行程。
  return blocks.filter((block) =>
    block.parts.some(({ leg }) => leg.period || leg.late),
  );
}

/** 每个连续区间仅写一行；来源分段通过单向关联回查，不再存储副本。 */
function travelRow(block, input) {
  // 同一审批在一个区间中可能贡献多个原始段，编号和记录 ID 均只列一次。
  const sources = Array.from(
    new Set(block.parts.map(({ approval }) => approval)),
  );
  // 同层补充单按编号倒序，确保换序重算不改变业务键。
  sources.sort((left, right) => {
    if (left.depth !== right.depth) return right.depth - left.depth;
    if (left.number === right.number) return 0;
    return left.number < right.number ? 1 : -1;
  });
  // 按贡献来源汇总同行人，不把同行人复制为出差人。
  const companions = new Set(sources.flatMap((source) => source.companions));
  // 展示区间起点采用按时间排序的首段，不一定属于主编号。
  const first = block.parts[0].leg;
  // 主编号的首个贡献段作为防重序号，不用跨审批的临时排序位置代替源段号。
  const primary = sources[0];
  return {
    计算任务: [{ id: input.recordId }],
    // 同一来源数组保证两列逐行对应，单向关联只引用该段实际涉及的审批。
    申请编号: sources.map((source) => source.number).join("\n"),
    "原始审批记录 ID": sources.map((source) => source.recordId).join("\n"),
    关联审批记录: sources.map((source) => ({ id: source.recordId })),
    出差人: primary.applicant,
    成本中心: primary.center,
    出发城市: first.origin,
    目的城市: block.latest.leg.destination,
    同行人: Array.from(companions).join("\n") || null,
    行程段序号: block.parts.find((part) => part.approval === primary).leg
      .sequence,
    开始时间: first.start,
    结束时间: block.latest.leg.end,
  };
}

/** 先建立范围内的唯一编号索引，再判断每条关联链，不依赖原单先于补充单返回。 */
function summarizeTravel(matched, input) {
  // 只汇总核算期命中的审批，关联和同行人均为交叉统计。
  const totals = {
    approvals: matched.size,
    full_legs: 0,
    intersecting_legs: 0,
    late_legs: 0,
    multi_leg_approvals: 0,
    partial_approvals: 0,
    crossing_legs: 0,
    approved: 0,
    // 撤回在日期核对之前已排除，不把全视图撤回数混入本期统计。
    withdrawn: 0,
    other_status: 0,
    linked_approvals: 0,
    linked_approved: 0,
    companion_approvals: 0,
    incomplete_approvals: 0,
    valid_rows: 0,
  };
  // 标准化行程行和异常行只在本次调用内保留，返回边界仅返回计划数量。
  const rows = [];
  // 同一重号或同行人事项只登记一次，按最早命中日定位，保留可追溯的业务编号。
  const issues = new Map();
  // 单独封装异常来源，确保计划与回读使用相同业务键。
  function addIssue(type, number, date, message) {
    // 不同异常类型即使来源相同也必须分别核对。
    const key = JSON.stringify([type, number]);
    if (issues.has(key) && issues.get(key).异常日期 <= date) return;
    issues.set(key, {
      计算任务: [{ id: input.recordId }],
      异常来源: APPROVAL_SOURCE,
      异常类型: type,
      来源业务编号: number,
      异常日期: date,
      异常说明: message,
    });
  }
  // 记录重复编号为 null，不得择一作为原单。
  const byNumber = new Map();
  // 缺编号和重复编号的审批也需要逐一校验，不能由索引覆盖。
  const approvals = [];
  for (const [
    recordId,
    { center, status, fields, legs },
  ] of matched.entries()) {
    // 文本编号与 Markdown 展示编号使用同一精确匹配口径。
    const number = approvalNumber(fields.申请编号);
    // 关联非空但无法解析时必须挂起，不得降级成无关联审批。
    const related = approvalNumber(fields.关联审批, true);
    // 非文本值不能被误判为无关联。
    const linked =
      fields.关联审批 != null &&
      (typeof fields.关联审批 !== "string" || !!fields.关联审批.trim());
    // 不使用其他人员字段猜测发起人，也不为同行人复制行程。
    const applicants = peopleNames(fields.发起人);
    // 同行人只作核实提示。
    const companions = peopleNames(fields.同行人);
    // 一个来源必须有且仅有一个发起人。
    const applicant = applicants.length === 1 ? applicants[0] : "";
    // 人员标识仅在本次关联核对中使用，不写入行程或日志。
    const person = fields.发起人?.[0];
    // 优先采用同一来源人员对象中的稳定标识。
    const personId = person?.id || person?.open_id || person?.user_id || "";
    if (companions.length) totals.companion_approvals++;
    // 只有能确认范围、状态、身份和全部段的审批才可参与关联。
    let problem = "";
    if (!number) problem = "申请编号缺失或格式不明，请按原始审批记录 ID 核对";
    else if (!applicant) problem = "发起人缺失或不唯一，请核对出差人";
    else if (companions.includes(""))
      problem = "同行人缺少姓名，请核对审批人员信息";
    else if (legs.some((leg) => !leg.origin || !leg.destination))
      problem = "行程缺少出发地或目的地，请补全原始行程";
    else if (linked && !related)
      problem = "关联审批编号无法唯一解析，请核对关联原单";
    if (problem) totals.incomplete_approvals++;
    if (status === "已通过") totals.approved++;
    else {
      totals.other_status++;
      if (!problem) problem = `审批状态为${status || "未知"}，未确认通过`;
    }
    if (linked) {
      totals.linked_approvals++;
      if (status === "已通过") totals.linked_approved++;
    }
    // 相交段与命中审批的完整段分别计数，不为期外段增加本期天数。
    const hits = legs.filter((leg) => leg.period);
    // 晚到凭证命中段单列，不增加期内段数。
    const late = legs.filter((leg) => leg.late);
    totals.late_legs += late.length;
    totals.full_legs += legs.length;
    totals.intersecting_legs += hits.length;
    totals.crossing_legs += hits.filter((leg) => leg.crossing).length;
    if (legs.length > 1) totals.multi_leg_approvals++;
    if (hits.length < legs.length) totals.partial_approvals++;
    // 异常定位使用最早的本期命中日，不能取完全期外的首段。
    const date = [...hits, ...late]
      .map((leg) => leg.period?.from || leg.late)
      .sort()[0];
    // 批次内保留行程和归属，不保留完整人员对象。
    const approval = {
      recordId,
      number,
      related,
      applicant,
      personId,
      companions,
      center,
      legs,
      date,
      problem,
    };
    approvals.push(approval);
    if (number) byNumber.set(number, byNumber.has(number) ? null : approval);
  }
  // 只有同一有效原单下、逐级同人同主体的审批才能共享合并组。
  const groups = new Map();
  for (const approval of approvals) {
    if (byNumber.get(approval.number) === null)
      approval.problem = "申请编号重复，无法唯一确认有效审批";
    resolveApproval(approval, byNumber);
    if (approval.problem) {
      addIssue(
        "E04",
        approval.number || approval.recordId,
        approval.date,
        `${approval.problem}，本单不计入行程。`,
      );
      continue;
    }
    if (!groups.has(approval.root)) groups.set(approval.root, []);
    groups.get(approval.root).push(approval);
  }
  for (const group of groups.values()) {
    for (const block of travelBlocks(group)) {
      // 同行异常必须与本行合并后的申请编号完全一致，便于 04 反查。
      const row = travelRow(block, input);
      rows.push(row);
      if (row.同行人) {
        // 已按时间排序，首个相交段的交集起点即本期异常日期。
        const hit = block.parts.find(({ leg }) => leg.period || leg.late);
        addIssue(
          "E05",
          row.申请编号,
          hit.leg.period?.from || hit.leg.late,
          "审批包含同行人，请逐人核对出差资格及行程，不自动复制发起人的差旅待遇。",
        );
      }
      totals.valid_rows++;
    }
  }
  return { totals, rows, issues: Array.from(issues.values()) };
}

/** 将已有值转换为可比较的业务键和单元格值，不依赖字段 ID 或字段顺序。 */
function comparableValue(value, type, name) {
  // 空值保留为空，不把待处理结果伪造成数字零。
  if (value == null || value === "") return null;
  if (type === "datetime") return dateOnly(value, name);
  if (type === "select") return scalar(value);
  return value;
}

/** 仅在匹配业务键时兼容旧分隔符，保留原值才能发现待换行的旧记录。 */
function approvalKey(value) {
  return typeof value === "string" ? value.replace(/&|\r\n?/g, "\n") : value;
}

/** 多关联的返回顺序及展示名称不是业务信息，只按真实审批记录 ID 核对。 */
function approvalLinksKey(value) {
  if (value == null) return "";
  if (!Array.isArray(value))
    throw new InitializationError("关联审批记录格式异常");
  // 单个来源只能关联一次，不能把缺少 ID 的回读当成空关联。
  const ids = value.map((link) => link?.id);
  if (
    ids.some((id) => typeof id !== "string" || !ID_PATTERNS.record.test(id)) ||
    new Set(ids).size !== ids.length
  )
    throw new InitializationError("关联审批记录标识无效或重复");
  return ids.sort().join("\n");
}

/** 03 以原始审批记录 ID 和行程段序号防重，不能用申请编号单独覆盖变更记录。 */
function travelKey(fields, isIssue) {
  // 异常按来源、类型、编号和日期区分，酒店与审批的同号异常相互独立。
  const parts = isIssue
    ? [
        fields.异常来源,
        fields.异常类型,
        approvalKey(fields.来源业务编号),
        fields.异常日期,
      ]
    : [
        approvalKey(fields["原始审批记录 ID"]),
        fields.行程段序号 ? String(fields.行程段序号) : "",
      ];
  if (parts.some((part) => typeof part !== "string" || !part.trim()))
    throw new InitializationError("差旅行程业务标识缺失");
  return JSON.stringify(parts);
}

/** 读取当前任务的既有标准化行程或 03 异常，人工维护列只读保留。 */
async function readTarget(request, input, resource, columns, isIssue) {
  // 只按计算任务关联查询，不读取其他任务记录。
  const names = Object.keys(columns);
  const conditions = [["计算任务", "intersects", [input.recordId]]];
  if (isIssue) conditions.push(["异常类型", "intersects", TRAVEL_ISSUES]);
  const rows = await readRows(
    request,
    resource,
    names.map((name) => ({ name, type: columns[name] })),
    {
      withId: true,
      filter: { logic: "and", conditions },
    },
  );
  const result = new Map();
  for (const row of rows) {
    // 关联任务必须只有当前任务，防止跨任务覆盖。
    const links = row.fields.计算任务;
    if (
      !Array.isArray(links) ||
      links.length !== 1 ||
      links[0]?.id !== input.recordId
    )
      throw new InitializationError(`${resource.name}关联任务不唯一或不符`);
    // 旧异常缺少来源时不得猜测归属或另建同键行；其他来源由对应阶段自己维护。
    if (isIssue) {
      const source = row.fields.异常来源;
      if (
        (Array.isArray(source) && source.length !== 1) ||
        !normalize(scalar(source))
      )
        throw new InitializationError(
          `${resource.name}有旧行无法匹配本次来源，请核实异常来源`,
        );
      if (scalar(source) !== APPROVAL_SOURCE) continue;
    }
    for (const [name, type] of Object.entries(columns)) {
      if (type !== "link")
        row.fields[name] = comparableValue(row.fields[name], type, name);
    }
    const key = travelKey(row.fields, isIssue);
    if (result.has(key))
      throw new InitializationError(`${resource.name}存在重复业务标识`);
    result.set(key, row);
  }
  return result;
}

/** 只生成 03 自己负责的字段差异，不触碰人员关联和人工处理字段。 */
function changedFields(expected, current, columns) {
  // 新增和更新均只传计算字段，系统字段和人工字段不在此列。
  const patch = {};
  for (const [name, value] of Object.entries(expected)) {
    if (current && current[name] === value) continue;
    const type = columns[name];
    // 计算任务只在创建时写入；审批关联由 03 创建、补齐并在回读时复核。
    if (type === "link") {
      if (
        name === "关联审批记录" &&
        approvalLinksKey(value) !== approvalLinksKey(current?.[name])
      )
        patch[name] = value;
      continue;
    }
    if (!type) throw new InitializationError("差旅行程写入包含非本阶段字段");
    if (value == null) patch[name] = null;
    else if (type === "select") patch[name] = [value];
    else if (type === "datetime") patch[name] = `${value} 00:00`;
    else patch[name] = value;
  }
  return patch;
}

/** 两张目标表先查重和规划，发现旧来源无法匹配时不发送任何写请求。 */
async function planTarget(
  request,
  input,
  resource,
  columns,
  rows,
  isIssue,
  logger,
) {
  // 先建立本轮审批业务键，防止相同来源被重复写入。
  const expected = new Map();
  const creates = [];
  const updates = [];
  for (const fields of rows) {
    // 当前来源本身重复时停止，不择一覆盖。
    const key = travelKey(fields, isIssue);
    if (expected.has(key))
      throw new InitializationError(`${resource.name}本次来源重复`);
    expected.set(key, fields);
  }
  // 只对归属本阶段的记录规划写入，保留其他阶段的异常及人工处理状态。
  const existing = await readTarget(request, input, resource, columns, isIssue);
  for (const [key, fields] of expected) {
    const current = existing.get(key);
    const patch = changedFields(fields, current?.fields, columns);
    if (!current) {
      patch.计算任务 = [{ id: input.recordId }];
      if (isIssue) patch.处理状态 = ["待处理"];
      creates.push(patch);
    } else if (Object.keys(patch).length) updates.push([current.id, patch]);
  }
  // 旧行没有对应来源时不能删除或静默保留为本轮结果。
  for (const key of existing.keys()) {
    if (!expected.has(key))
      throw new InitializationError(`${resource.name}有旧行无法匹配本次来源`);
  }
  const unchanged = expected.size - creates.length - updates.length;
  logger.info(
    `${resource.name}计划新增=${creates.length}，更新=${updates.length}，不变=${unchanged}`,
  );
  return {
    resource,
    columns,
    rows,
    isIssue,
    existing,
    expected,
    creates,
    updates,
    unchanged,
  };
}

/** 只返回新增、更新、不变数量，避免把标准化人员和行程送出节点。 */
function writeCounts(plan) {
  // 计划数量用于 Aily 只读调试，不能等同实际写入。
  return {
    create: plan.creates.length,
    update: plan.updates.length,
    unchanged: plan.unchanged,
  };
}

/** 检查目标表回读结果，返回可安全重试的脱敏差异说明。 */
function getReadbackMismatch(plan, written) {
  // 先核对记录数量，避免在索引尚未完整可见时误判具体业务键。
  if (written.size !== plan.expected.size)
    return `${plan.resource.name}回读数量不符`;
  for (const [key, fields] of plan.expected) {
    // 新行必须可见，旧行必须沿用原记录 ID，防止删后重建。
    const row = written.get(key);
    const previous = plan.existing.get(key);
    if (
      !row ||
      (previous && previous.id !== row.id) ||
      (plan.isIssue &&
        row.fields.处理状态 !==
          (previous ? previous.fields.处理状态 : "待处理")) ||
      Object.keys(changedFields(fields, row.fields, plan.columns)).length
    ) {
      return `${plan.resource.name}回读内容不一致`;
    }
  }
  // 空字符串表示数量、业务键、记录 ID 和字段均已通过回读。
  return "";
}

/** 不能只看 HTTP 成功；索引延迟时只重复读取，最终按业务标识复核。 */
async function verifyTarget(request, input, plan, logger) {
  // 记录最后一次回读差异，超过等待上限后一次性终止本阶段。
  let mismatch = "";
  for (let attempt = 0; attempt <= READBACK_POLICY.maxRetries; attempt += 1) {
    // 每次回读都重新按任务筛选，确认没有跨任务记录或重复业务标识。
    const written = await readTarget(
      request,
      input,
      plan.resource,
      plan.columns,
      plan.isIssue,
    );
    // 记录当前回读结果，数量只用于日志，不输出业务明细。
    mismatch = getReadbackMismatch(plan, written);
    if (!mismatch) return;
    if (attempt === READBACK_POLICY.maxRetries) break;
    // 使用递增等待处理飞书写入后的索引延迟，绝不重放写入请求。
    const delayMs =
      READBACK_POLICY.baseDelayMs * 2 ** attempt +
      Math.floor(Math.random() * READBACK_POLICY.jitterMs);
    logger.info(
      `${plan.resource.name}回读暂未一致：计划=${plan.expected.size}，已读=${written.size}，${delayMs}ms后复核（${attempt + 1}/${READBACK_POLICY.maxRetries}）`,
    );
    await new Promise((resolve) => setTimeout(resolve, delayMs));
  }
  // 多次只读回查仍不一致，保留原错误语义并交给主入口登记失败。
  throw new InitializationError(mismatch);
}

/** 执行差旅行程和异常两表写入，回读通过后只推进到 04。 */
async function commitTravel(request, path, input, original, plans, logger) {
  // apply=true 且非待计算预览时才允许进入；两个目标表必须同时完成规划。
  if (
    !input.apply ||
    input.previewPending ||
    !input.runId ||
    plans.length !== 2
  )
    throw new InitializationError("差旅行程写入条件不满足");
  for (const plan of plans) {
    // 更新和新增分批串行发送，写入结果不明时不自动重放。
    for (const [action, rows] of [
      ["update", plan.updates],
      ["create", plan.creates],
    ]) {
      for (let offset = 0; offset < rows.length; offset += WRITE_BATCH_SIZE) {
        // 每批发送前重新确认任务归属和附件未变化。
        await readTravelTask(request, input, original);
        const batch = rows.slice(offset, offset + WRITE_BATCH_SIZE);
        // 批量更新需要记录 ID 映射，批量新增直接提交字段集合。
        const body =
          action === "create"
            ? { create_records: batch }
            : { update_records: Object.fromEntries(batch) };
        // 不写公式、创建人、创建时间或其他阶段维护字段。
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
  // 两张目标表全部回读一致后才推进一格，不直接调用 04。
  await Promise.all(
    plans.map((plan) => verifyTarget(request, input, plan, logger)),
  );
  await advanceTask(request, path, input, (latest) =>
    assertSameAttachment(original, latest),
  );
  logger.info(`差旅行程和异常回读通过，已交接至${TASK_PHASES[3]}`);
}

// ==================== 主入口 ====================

/**
 * 03 审批处理。除方括号内参数外均必填且无默认值。不认领、不发号；apply=true 且非待计算预览时执行写入并推进阶段。
 * @param {Object} args Aily 节点唯一的对象入参，不接受 JSON 字符串或 payload 包装。
 * @param {string} args.access_token 受保护 HTTP 节点的 tenant_access_token，不含 Bearer 前缀。
 * @param {string|string[]} args.config_keys 同一次基础配置查找的 param1 字段名称，英文逗号文本或数组。
 * @param {string|string[]} args.config_values 同批 param2 字段值，逐行对应 Base、基础配置、任务、报销人对照、酒店、审批、行程、异常表及视图。
 * @param {string|string[]} args.expected_centers 工作流固定的六个主体全名，英文逗号文本或数组，仅作范围核对。
 * @param {string} args.record_id 事件携带的任务记录 ID；独立预览绑定负责人指定的测试记录。
 * @param {string} args.period_from 工作流固定的核算起始日 YYYY-MM-DD，含当天。
 * @param {string} args.period_through 工作流固定的同月核算截止日 YYYY-MM-DD，含当天。
 * @param {string} args.expected_task_type 工作流固定的任务类型，开发期绑定「测试」。
 * @param {string} [args.run_id] 真实阶段必填，取自触发事件的当时编号，无默认值；独立预览不传。
 * @param {boolean} [args.preview_pending=false] 负责人独立调试时显式开启，仅允许未认领的待计算测试任务。
 * @param {boolean} [args.apply=false] 工作流内部布尔开关；为 true 且 preview_pending=false 时写入两张目标表并推进阶段，为 false 时只做预检。
 * @returns {Promise<Object>} 返回范围、聚合统计、写入计划和状态写入标志，不返回原始审批、人员、编号或行程文本。
 */
module.exports = async function main(args) {
  // 计时覆盖配置检查、分页读取、解析及最终复核。
  const started = Date.now();
  // 未确认任务前不使用外部标识作为日志前缀。
  let logger = createLogger();
  // 只有 apply=true 且已确认持有 03 阶段时才允许登记本轮失败。
  let owned;
  try {
    if (!args || typeof args !== "object" || Array.isArray(args))
      throw new InitializationError("args 必须为对象");
    // 凭据仅交给本次调用的请求函数。
    const { accessToken, ...input } = parseArgs(args);
    logger = createLogger(
      `[${input.recordId}][${input.runId || "待计算预览"}] `,
    );
    // 不复用其他工作流的凭据或运行上下文。
    const request = createRequest(accessToken, logger);
    logger.info(input.apply ? "开始差旅审批处理" : "开始差旅审批只读预检");
    await Promise.all(
      Object.values(input.resources).map((resource) =>
        checkResource(request, resource),
      ),
    );
    // 未确认任务归属前不读取审批记录。
    const original = await readTravelTask(request, input);
    if (input.apply) {
      owned = {
        request,
        path: `${input.resources.task.path}/records/${input.recordId}`,
        input,
      };
    }
    // 只认报销人对照表指定视图的全名。
    const centers = await readCostCenters(request, input);
    // 审批表单选只用于构建等值筛选，不扩展来源名单。
    const choices = await approvalScope(
      request,
      input.resources.approval,
      centers,
    );
    logger.info(
      `来源主体=${centers.length}，匹配审批选项=${choices.size}，缺少选项=${centers.length - choices.size}`,
    );
    // 分两步读取，先判定日期范围，再按相交的原记录标识读取详情。
    const stays = await readLateStays(request, input, centers);
    // 本期正常审批与有实据的晚到住宿共用同一版本的审批来源。
    const selection = await findApprovals(request, input, choices, stays);
    await readTravelTask(request, input, original);
    await readApprovalDetails(request, input.resources.approval, selection);
    restrictLateApprovals(selection.matched, stays);
    // 仅输出通过末次任务复核的汇总指标。
    const result = summarizeTravel(selection.matched, input);
    // 两张目标表先查重并生成计划；apply=true 时复用同一计划执行写入。
    const travelPlan = await planTarget(
      request,
      input,
      input.resources.travel,
      TRAVEL_COLUMNS,
      result.rows,
      false,
      logger,
    );
    const issuePlan = await planTarget(
      request,
      input,
      input.resources.exception,
      ISSUE_COLUMNS,
      result.issues,
      true,
      logger,
    );
    await readTravelTask(request, input, original);
    const plans = [travelPlan, issuePlan];
    if (input.apply)
      await commitTravel(
        owned.request,
        owned.path,
        input,
        original,
        plans,
        logger,
      );
    owned = null;
    // 日志不包含审批编号、行程和人员信息。
    const durationMs = Date.now() - started;
    logger.info(
      `审批=${result.totals.approvals}，相交段=${result.totals.intersecting_legs}，完整段=${result.totals.full_legs}，跨期段=${result.totals.crossing_legs}`,
    );
    logger.info(
      `已通过=${result.totals.approved}，有效行程=${result.totals.valid_rows}，关联审批=${result.totals.linked_approvals}，同行=${result.totals.companion_approvals}，耗时=${durationMs}ms`,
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
      matched_center_options: choices.size,
      missing_center_options: centers.length - choices.size,
      ...result.totals,
      write_plan: {
        travel: writeCounts(travelPlan),
        exception: writeCounts(issuePlan),
      },
      state_written: input.apply,
      durationMs,
    };
  } catch (error) {
    // 只记录明确允许的错误描述；认领后仅在仍持有本阶段时登记失败。
    const terminal =
      error instanceof InitializationError
        ? error
        : new InitializationError("差旅审批处理出现未预期错误");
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
