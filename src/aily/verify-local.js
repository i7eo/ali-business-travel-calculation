const { readFile, readdir } = require("node:fs/promises");
// 仅本地校验器使用文件路径工具，部署脚本不读取其他文件。
const { join } = require("node:path");
const { execFile } = require("node:child_process");
const { promisify } = require("node:util");
const main = require("./verify-sources.js");
const runCli = promisify(execFile);

async function readWithCli(path, params) {
  const args = [
    "api",
    "GET",
    path,
    "--params",
    JSON.stringify(params),
    "--as",
    "user",
    "--format",
    "json",
  ];
  try {
    const { stdout } = await runCli("lark-cli", args, { timeout: 30000 });
    const result = JSON.parse(stdout);
    if (result.ok && result.data) return result.data;
  } catch (error) {
    if (error.code === "ENOENT") throw new Error("未找到 lark-cli");
  }
  throw new Error("lark-cli 查询失败，请检查用户登录状态、权限及网络");
}

/** 按分区核对六个独立部署脚本，公共函数以 01 为准，不自动改写源码。 */
async function verifySharedCode() {
  // 只查编号业务脚本，排除本地工具和只读探针。
  const files = (await readdir(__dirname))
    .filter((name) => /^0[0-6]-.+\.js$/.test(name))
    .sort();
  // 统一行尾并消除等价格式差异后比较工具函数和公共函数，不比较各阶段业务代码与参数。
  async function sharedSection(file) {
    // 保持注释同步，缺少任一分区时中止。
    const source = (await readFile(join(__dirname, file), "utf8")).replace(
      /\r\n/g,
      "\n",
    );
    // 工具函数开始到业务函数开始之间为完整共享区。
    const start = source.indexOf("// ==================== 工具函数");
    // 公共函数区必须在两个分区之间。
    const middle = source.indexOf("// ==================== 公共函数");
    // 业务函数及主入口由各脚本独立维护。
    const end = source.indexOf("// ==================== 业务逻辑函数");
    if (start < 0 || middle <= start || end <= middle)
      throw new Error(`${file} 缺少标准分区`);
    return source
      .slice(start, end)
      .replace(/\s+/g, "")
      .replace(/,([\)\]}])/g, "$1")
      .replace(/\(([A-Za-z_$][\w$]*)\)=>/g, "$1=>");
  }
  // 不把未来尚未实现的业务阶段视为已通过比对。
  const baseline = await sharedSection("01-initialize.js");
  for (const file of files) {
    if (
      file !== "01-initialize.js" &&
      (await sharedSection(file)) !== baseline
    ) {
      throw new Error(`${file} 的工具或公共函数与 01 不一致`);
    }
  }
  // 三个独立部署稿逐字共享原件筛选与归集，避免按阶段改变补录范围。
  const [archive, hotel, match, daily, monthly] = await Promise.all(
    [
      "00-import-historical-hotel.js",
      "02-process-hotel.js",
      "04-match-itinerary.js",
      "05-calculate-daily.js",
      "06-summarize-monthly.js",
    ].map(async (name) =>
      (await readFile(join(__dirname, name), "utf8")).replace(/\r\n/g, "\n"),
    ),
  );
  /** 从下载到历史核验结束；不比较不同入口的调度与写入。 */
  function evidenceSection(source) {
    // 用命名函数和返回对象限定共同的只读证据处理区。
    const start = source.indexOf("async function getDownloadUrl(");
    const end = source.indexOf(
      "return { source, owner, plan, archive, expected };",
      start,
    );
    if (start < 0 || end < start) throw new Error("历史酒店核对分区缺失");
    return source.slice(start, end).replace(/\r\n/g, "\n");
  }
  if (evidenceSection(archive) !== evidenceSection(hotel))
    throw new Error("00、02 历史酒店核对区不一致");
  // 04 不写酒店源字段，跳过专属的目标表读写逻辑，仅比对解析、定位与退款复算。
  for (const [start, end] of [
    ["async function getDownloadUrl(", "return ids;\n}"],
    [
      "async function loadArchive(",
      "historical_duplicate_refunds: duplicateRefunds,",
    ],
  ]) {
    // 从明确的函数起点截取，不允许缺失或空片段通过比较。
    const begin = hotel.indexOf(start);
    const through = hotel.indexOf(end, begin);
    if (
      begin < 0 ||
      through <= begin ||
      !match.includes(hotel.slice(begin, through + end.length))
    )
      throw new Error(`02、04 历史酒店规则不一致：${start}`);
  }
  // 独立部署不允许本地模块，逐函数比对重复维护的人员待遇和审批分段。
  for (const name of ["cityParts", "cityKey", "cityMatches", "travelCoversNight", "policyOption",
    "personPolicy", "policyHits", "approvalKey", "travelTime", "parseItinerary", "readLinkedApprovals",
    "loadTravelSegments", "travelSegments"]) {
    const start = match.indexOf(`function ${name}(`);
    const end = match.indexOf("\n}", start);
    if (start < 0 || end <= start || !daily.includes(match.slice(start, end + 2)))
      throw new Error(`04、05 的 ${name} 实现不一致`);
  }
  // 两个核算节点的任务、人日和写入校验不得各自漂移。
  const begin = daily.indexOf("function parseArgs(");
  const through = daily.indexOf("// ========== 核算阶段独立业务", begin);
  if (begin < 0 || through <= begin || !monthly.includes(daily.slice(begin, through)))
    throw new Error("05、06 核算共用校验不一致");
  console.log(`公共区基准：01-initialize.js，其他已比对脚本：${files.length - 1} 个；00/02/04 酒店、04/05 审批待遇、05/06 核算校验一致`);
}

async function run() {
  const [mode = "params", file] = process.argv.slice(2);
  if (mode === "common") return verifySharedCode();
  const args = {
    mode,
    base_token: "BzvsbannMaJFnQs6AQFc4f4snOh",
    config_table_id: "tblBUbWW8Mr5rzCg",
    approval_table_id: "tblV3Ddr6hy9x2Ol",
    cost_center_table_id: "tblfkeZBwaGAxUxl",
    cost_center_view_id: "vewgSjRwCp",
    record_id: "local-probe",
    run_id: `local-${Date.now()}`,
  };
  if (mode === "approvals-cli" || mode === "hotel") {
    args.readWithCli = readWithCli;
  }
  if (mode === "approvals") {
    args.access_token = process.env.FEISHU_ACCESS_TOKEN;
  }
  if (mode === "hotel") {
    if (!file) throw new Error("请指定本地酒店 Excel 的绝对路径");
    try {
      args.hotel_buffer = await readFile(file);
    } catch {
      throw new Error("酒店 Excel 无法读取，请检查路径和文件权限");
    }
  }
  const result = await main(args);
  console.log(JSON.stringify(result, null, 2));
}

run().catch((error) => {
  console.error(`本地验证失败：${error.message}`);
  process.exitCode = 1;
});
