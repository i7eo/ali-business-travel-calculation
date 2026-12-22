const { readFile, readdir } = require("node:fs/promises");
// 仅本地校验器使用文件路径工具，部署脚本不读取其他文件。
const { join } = require("node:path");
const { execFile } = require("node:child_process");
const { promisify } = require("node:util");
const main = require("./verify-sources.js");
const runCli = promisify(execFile);

async function readWithCli(path, params) {
  const args = ["api", "GET", path, "--params", JSON.stringify(params), "--as", "user", "--format", "json"];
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
  const files = (await readdir(__dirname)).filter(name => /^0[1-6]-.+\.js$/.test(name)).sort();
  // 统一行尾后比较工具函数和公共函数，不比较各阶段的业务代码与参数。
  async function sharedSection(file) {
    // 保持注释同步，缺少任一分区时中止。
    const source = (await readFile(join(__dirname, file), "utf8")).replace(/\r\n/g, "\n");
    // 工具函数开始到业务函数开始之间为完整共享区。
    const start = source.indexOf("// ==================== 工具函数");
    // 公共函数区必须在两个分区之间。
    const middle = source.indexOf("// ==================== 公共函数");
    // 业务函数及主入口由各脚本独立维护。
    const end = source.indexOf("// ==================== 业务逻辑函数");
    if (start < 0 || middle <= start || end <= middle) throw new Error(`${file} 缺少标准分区`);
    return source.slice(start, end);
  }
  // 不把未来尚未实现的业务阶段视为已通过比对。
  const baseline = await sharedSection("01-initialize.js");
  for (const file of files) {
    if (file !== "01-initialize.js" && await sharedSection(file) !== baseline) {
      throw new Error(`${file} 的工具或公共函数与 01 不一致`);
    }
  }
  console.log(`公共区基准：01-initialize.js，其他已比对脚本：${files.length - 1} 个`);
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

run().catch(error => {
  console.error(`本地验证失败：${error.message}`);
  process.exitCode = 1;
});
