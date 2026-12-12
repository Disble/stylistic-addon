/** Development HTTPS certificates for the Office add-in dev server. */
const devCerts = require("office-addin-dev-certs");
/** Copies the manifest and static assets into the build output. */
const CopyWebpackPlugin = require("copy-webpack-plugin");
/** Generates the HTML pages that load each bundle. */
const HtmlWebpackPlugin = require("html-webpack-plugin");
/** Webpack runtime, used here for its built-in plugins. */
const webpack = require("webpack");
/** Add-in version published in the manifest and exposed to the code at build time. */
const { version } = require("./package.json");
/** Helpers and constants that rewrite the manifest for a hub or signed-module build. */
const {
  HUB_BASE_URL,
  MODULE_BASE_URL,
  PRODUCTION_ADDIN_ID,
  transformManifest,
} = require("./scripts/release/addinManifest.cjs");

/** Base URL of the production deployment, used by the manifest transform of a plain production build. */
const urlProd = "https://www.contoso.com/"; // CHANGE THIS TO YOUR PRODUCTION DEPLOYMENT LOCATION

/** Reads the dev-server HTTPS options from the installed Office dev certificates. */
async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return {
    ca: httpsOptions.ca,
    key: httpsOptions.key,
    cert: httpsOptions.cert,
  };
}

module.exports = async function createWebpackConfig(env, options) {
  const dev = options.mode === "development";
  // `--env hub`: production build served by the local Stylistic Hub at its root (HUB_BASE_URL).
  // `--env module`: production build released as the signed Stylistic Hub module.
  const hubBuild = Boolean(env && env.hub);
  const moduleBuild = Boolean(env && env.module);
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      react: ["react", "react-dom"],
      taskpane: {
        import: ["./src/taskpane/main.tsx", "./src/taskpane/taskpane.html"],
        dependOn: "react",
      },
      commands: "./src/commands/commands.ts",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".js"],
    },
    module: {
      // A missing export is a broken bundle, never a warning (1.3.1 shipped one).
      strictExportPresence: true,
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
          },
        },
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: ["ts-loader"],
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|ttf|woff|woff2|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane", "react"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (moduleBuild) {
                return transformManifest(content, {
                  version,
                  baseUrl: MODULE_BASE_URL,
                  id: PRODUCTION_ADDIN_ID,
                });
              }
              if (hubBuild) {
                return transformManifest(content, { version, baseUrl: HUB_BASE_URL });
              }
              if (dev) {
                return transformManifest(content, { version });
              }
              return transformManifest(content, { version, baseUrl: urlProd });
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"],
      }),
      new webpack.DefinePlugin({
        __ADDIN_VERSION__: JSON.stringify(version),
      }),
    ],
    devServer: {
      hot: true,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options:
          env.WEBPACK_BUILD || options.https !== undefined
            ? options.https
            : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
