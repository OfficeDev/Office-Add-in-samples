const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

module.exports = async (env = {}) => ({
  devtool: "source-map",
  entry: {
    taskpane: "./src/taskpane/taskpane.ts",
    dialog: "./src/auth/dialog.ts",
    callback: "./src/auth/callback.ts",
    "popup-relay": "./src/auth/popup-relay.ts",
  },
  output: { clean: true },
  resolve: { extensions: [".ts", ".js"] },
  module: {
    rules: [
      {
        test: /\.ts$/,
        exclude: /node_modules/,
        use: {
          loader: "babel-loader",
          options: { presets: ["@babel/preset-typescript"] },
        },
      },
      {
        test: /\.html$/,
        use: { loader: "html-loader", options: { sources: false } },
      },
    ],
  },
  plugins: [
    new HtmlWebpackPlugin({
      filename: "taskpane.html",
      template: "./src/taskpane/taskpane.html",
      chunks: ["taskpane"],
    }),
    new HtmlWebpackPlugin({
      filename: "auth.html",
      template: "./src/auth/auth.html",
      chunks: ["callback"],
    }),
    new HtmlWebpackPlugin({
      filename: "popup-relay.html",
      template: "./src/auth/popup-relay.html",
      chunks: ["popup-relay"],
    }),
    new HtmlWebpackPlugin({
      filename: "dialog.html",
      template: "./src/auth/dialog.html",
      chunks: ["dialog"],
    }),
    new CopyWebpackPlugin({
      patterns: [
        { from: "assets/icon-*.png", to: "assets/[name][ext]" },
        { from: "assets/outline.png", to: "assets/outline.png" },
        { from: "assets/color.png", to: "assets/color.png" },
        { from: "src/taskpane/taskpane.css", to: "taskpane.css" },
        { from: "manifest.json", to: "manifest.json" },
      ],
    }),
  ],
  devServer: {
    headers: {
      "Access-Control-Allow-Origin": "*",
      "Cache-Control": "no-store",
    },
    server: {
      type: "https",
      options: env.WEBPACK_SERVE ? await devCerts.getHttpsServerOptions() : {},
    },
    port: process.env.npm_package_config_dev_server_port || 3000,
  },
});
