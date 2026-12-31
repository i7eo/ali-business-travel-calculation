  // ==================== 依赖库 ====================
  // 仅请求公开日历，不使用飞书接口和授权信息。
  const axios = require("axios");

  // ==================== 静态变量 ====================
  // 固定来源，只允许用已校验的四位年份拼接文件名。
  const SOURCE = "https://raw.githubusercontent.com/NateScarlet/holiday-cn/master/";
  // 单次探测不重试，便于测量 Aily 访问外网的实际耗时。
  const TIMEOUT_MS = 10000;

  // ==================== 工具函数 ====================
  /** 校验自然日，防止系统把不存在的日期自动进位到下月。 */
  function validDate(date) {
    if (typeof date !== "string" || !/^20\d{2}-\d{2}-\d{2}$/.test(date)) return false;
    // 按 UTC 零点读取日期本身，不受运行环境时区影响。
    const value = new Date(date + "T00:00:00Z");
    return Number.isFinite(value.getTime()) && value.toISOString().slice(0, 10) === date;
  }

  // ==================== 公共函数 ====================
  /** 只发送一次公开 GET，不转发参数、凭据或重定向。 */
  async function download(year) {
    return axios.request({
      method: "GET",
      url: SOURCE + year + ".json",
      timeout: TIMEOUT_MS,
      maxRedirects: 0,
      maxContentLength: 128 * 1024,
      responseType: "json",
      validateStatus: () => true,
    });
  }

  // ==================== 业务逻辑函数 ====================
  /** 先校验公开日历，再区分放假、调休和普通星期。 */
  function inspectCalendar(doc, year, dates) {
    if (doc?.$id !== SOURCE + year + ".json" || String(doc.year) !== year ||
        !Array.isArray(doc.days) || !doc.days.length || !Array.isArray(doc.papers) || !doc.papers.length)
      throw new Error("INVALID_CALENDAR");
    // 仅在本次执行内保存特殊日期。
    const special = new Map();
    for (const item of doc.days) {
      if (!validDate(item?.date) || !item.date.startsWith(year + "-") ||
          typeof item.isOffDay !== "boolean" || special.has(item.date))
        throw new Error("INVALID_CALENDAR");
      special.set(item.date, item.isOffDay);
    }
    // 显式的 false 是调休上班，不能当作未命中。
    const results = dates.map((date) => {
      // 未列入日历时才以星期六、星期日判断休息日。
      const weekend = [0, 6].includes(new Date(date + "T00:00:00Z").getUTCDay());
      const type = special.has(date)
        ? (special.get(date) ? "节假日" : "调休工作日")
        : (weekend ? "周末" : "工作日");
      return { date, type };
    });
    return { special_days: special.size, results };
  }

  // ==================== 主入口 ====================
  /**
   * @param {Object} args Aily JS 节点唯一对象入参，必填，无默认值。
   * @param {string} args.dates 调试时指定同年的 YYYY-MM-DD 日期，多个用英文逗号分隔，必填，无默认值。
   * @returns {Promise<Object>} 仅返回连通性、日期分类或脱敏错误，不计算或写入补贴。
   */
  module.exports = async function main(args) {
    // 计时覆盖单次请求和校验。
    const started = Date.now();
    // 未收到响应时不虚构 HTTP 状态。
    let http_status = null;
    try {
      if (!args || typeof args !== "object" || Array.isArray(args) || typeof args.dates !== "string")
        throw new Error("INVALID_DATES");
      // 日期值仅供本地判断，不发送到外部服务。
      const dates = args.dates.split(",").map((date) => date.trim());
      const year = dates[0].slice(0, 4);
      if (!dates.every((date) => validDate(date) && date.startsWith(year + "-")))
        throw new Error("INVALID_DATES");
      logger.info(`开始直连测试：年份=${year}，日期数=${dates.length}`);
      const response = await download(year);
      http_status = response.status;
      if (http_status !== 200) throw new Error("HTTP_ERROR");
      const result = inspectCalendar(response.data, year, dates);
      const durationMs = Date.now() - started;
      logger.info(`日历解析成功：特殊日期=${result.special_days}，耗时=${durationMs}ms`);
      return { ok: true, http_status, year, ...result, durationMs };
    } catch (error) {
      // 不打印原始异常、响应正文或请求头，只保留排查所需的短错误码。
      const code = error?.code || error?.message;
      const error_code = typeof code === "string" && /^[A-Z][A-Z0-9_]{1,60}$/.test(code) ? code : "REQUEST_FAILED";
      const durationMs = Date.now() - started;
      logger.error(`日历直连失败：${error_code}，HTTP=${http_status}，耗时=${durationMs}ms`);
      return { ok: false, http_status, error_code, durationMs };
    }
  };
