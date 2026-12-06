
/* eslint-disable no-undef */

const path = require("path");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

/** Сборка страницы предпросмотра панели с демо-данными (без бэкенда). */
module.exports = {
    mode: "development",
    devtool: false,

    entry: {
        preview: "./src/mock/preview.ts",
    },

    output: {
        // Служебная папка предпросмотра: не в dist, чтобы не попасть в деплой.
        path: path.resolve(__dirname, ".preview-build"),
        filename: "[name].js",
        clean: true,
    },

    resolve: {
        extensions: [".ts", ".js"],
    },

    module: {
        rules: [
            {
                test: /\.ts$/,
                exclude: /node_modules/,
                use: "babel-loader",
            },
            {
                test: /\.css$/,
                type: "asset/resource",
                generator: { filename: "[name][ext]" },
            },
        ],
    },

    plugins: [
        new HtmlWebpackPlugin({
            filename: "preview.html",
            template: "./src/mock/preview.html",
            chunks: ["preview"],
        }),
        new CopyWebpackPlugin({
            patterns: [{ from: "src/taskpane/taskpane.css", to: "taskpane.css" }],
        }),
    ],
};
