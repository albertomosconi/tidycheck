/* eslint-disable no-undef */
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const urlDev = "https://localhost:3000/";

/**
 * Production URL where dist/ is hosted (must end with "/"), e.g. https://<user>.github.io/<repo>/
 * Set ADDIN_BASE_URL when building; the GitHub Pages workflow does this automatically.
 */
function productionUrl() {
  let url = process.env.ADDIN_BASE_URL || "";
  if (!url) {
    console.warn("\n[tidycheck] ADDIN_BASE_URL is not set - the production manifest will contain a placeholder URL.\n");
    url = "https://YOUR-GITHUB-USER.github.io/tidycheck/";
  }
  return url.endsWith("/") ? url : url + "/";
}

/** The Windows+R box ignores everything after this many characters. */
const RUN_BOX_MAX = 259;

/**
 * One-line install / remove commands for end users to paste into Windows+R (shown on the start page).
 * Install = download the manifest to %APPDATA% (roams with HKCU on roaming profiles) and register it under
 * HKCU\...\WEF\Developer, which Word reads at startup: no admin rights, no network share, no Trust Center.
 * Tested in Word for Microsoft 365: the value name can be anything, but the data must be a local path
 * (an https URL there doesn't load the add-in).
 */
function endUserCommands(baseUrl) {
  const key = String.raw`HKCU\Software\Microsoft\Office\16.0\WEF\Developer`;
  const file = String.raw`"%APPDATA%\TidyCheck.xml"`;
  const core = `cmd /k curl -fsSo ${file} ${baseUrl}manifest.xml && reg add ${key} /f /v TidyCheck /d ${file}`;
  const done = "Done! Close Word and open it again.";
  // With a long base URL, fall back to reg's own success message rather than a command the box would cut off.
  const variants = [
    { install: `${core} >nul && echo ${done}`, done },
    { install: core, done: "The operation completed successfully." },
  ];
  const fit = variants.find((v) => v.install.length <= RUN_BOX_MAX);
  if (!fit) {
    throw new Error(
      `[tidycheck] Install command is ${core.length} characters, the Windows+R box takes ${RUN_BOX_MAX}: use a shorter ADDIN_BASE_URL.`
    );
  }
  const uninstall = `cmd /k reg delete ${key} /f /v TidyCheck >nul && del ${file} && echo TidyCheck is removed. Close Word and open it again.`;
  return { ...fit, uninstall };
}

const escapeHtml = (s) =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Link to INSTALL.md on GitHub when building in GitHub Actions (which sets these variables), else "". */
function guideUrl() {
  const { GITHUB_SERVER_URL: server, GITHUB_REPOSITORY: repo } = process.env;
  return server && repo ? `${server}/${repo}/blob/HEAD/INSTALL.md` : "";
}

async function getHttpsOptions() {
  const devCerts = require("office-addin-dev-certs");
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const baseUrl = dev ? urlDev : productionUrl();
  const version = require("./package.json").version;

  const config = {
    devtool: dev ? "source-map" : false,
    entry: {
      taskpane: "./src/taskpane/index.tsx",
      commands: "./src/commands/commands.ts",
    },
    output: {
      clean: true,
      filename: dev ? "[name].js" : "[name].[contenthash:8].js",
    },
    resolve: {
      extensions: [".ts", ".tsx", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: { loader: "ts-loader", options: { transpileOnly: true } },
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          generator: { filename: "assets/[name][ext][query]" },
        },
      ],
    },
    performance: { hints: false },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["taskpane"],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["commands"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          { from: "assets/*", to: "assets/[name][ext]" },
          {
            from: "manifest.xml",
            to: "manifest.xml",
            transform(content) {
              return dev ? content : content.toString().replace(new RegExp(urlDev, "g"), baseUrl);
            },
          },
          {
            // Start page of the hosted site: the end-user installer (copy a command, paste it into Windows+R).
            from: "site/index.html",
            to: "index.html",
            transform(content) {
              const cmd = endUserCommands(baseUrl);
              const guide = guideUrl();
              let html = content.toString();
              if (!guide) html = html.replace(/<!--guide-->[\s\S]*?<!--\/guide-->/g, "");
              return html
                .replace(/%INSTALL_CMD%/g, escapeHtml(cmd.install))
                .replace(/%UNINSTALL_CMD%/g, escapeHtml(cmd.uninstall))
                .replace(/%DONE_MESSAGE%/g, escapeHtml(cmd.done))
                .replace(/%GUIDE_URL%/g, guide)
                .replace(/%BASE_URL%/g, baseUrl)
                .replace(/%VERSION%/g, version);
            },
          },
        ],
      }),
    ],
    devServer: {
      hot: false,
      headers: { "Access-Control-Allow-Origin": "*" },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
