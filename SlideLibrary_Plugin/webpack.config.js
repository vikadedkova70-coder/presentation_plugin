
/* eslint-disable no-undef */

const webpack = require("webpack");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const urlDev = "https://localhost:3000";
const urlProd = "https://slidoteka.duckdns.org";

async function getHttpsOptions() {
    const httpsOptions = await devCerts.getHttpsServerOptions();

    return {
        ca: httpsOptions.ca,
        key: httpsOptions.key,
        cert: httpsOptions.cert,
    };
}

module.exports = async (env = {}, options = {}) => {
    const dev = options.mode === "development";

    if (!dev && !urlProd.startsWith("https://")) {
        throw new Error(
            "Для production задайте ADDIN_BASE_URL с HTTPS-адресом."
        );
    }

    const config = {
        devtool: "source-map",

        entry: {
            polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
            taskpane: [
                "./src/taskpane/powerpoint.ts",
                "./src/taskpane/taskpane.html",
            ],
            commands: "./src/commands/commands.ts",
        },

        output: {
            clean: true,
        },

        resolve: {
            extensions: [".ts", ".html", ".js"],
        },

        module: {
            rules: [
                {
                    test: /\.ts$/,
                    exclude: /node_modules/,
                    use: {
                        loader: "babel-loader",
                    },
                },
                {
                    test: /\.html$/,
                    exclude: /node_modules/,
                    use: "html-loader",
                },
                {
                    test: /\.(png|jpg|jpeg|gif|ico)$/,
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
                chunks: ["polyfill", "taskpane"],
            }),

            new CopyWebpackPlugin({
                patterns: [
                    {
                        from: "assets/*",
                        to: "assets/[name][ext][query]",
                    },
                    {
                        from: "manifest*.xml",
                        to: "[name][ext]",
                        transform(content) {
                            if (dev) {
                                return content;
                            }

                            return content.toString().replace(
                                new RegExp(urlDev.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g"),
                                urlProd.endsWith("/") ? urlProd : `${urlProd}/`,
                            );
                        },
                    },
                ],
            }),

            new HtmlWebpackPlugin({
                filename: "commands.html",
                template: "./src/commands/commands.html",
                chunks: ["polyfill", "commands"],
            }),
        ],

        devServer: {
            proxy: [
                {
                    context: ["/api", "/health"],
                    target: "http://localhost:8000",
                    changeOrigin: true,
                },
            ],

            headers: {
                "Access-Control-Allow-Origin": "*",
            },

            server: {
                type: "https",
                options: env.WEBPACK_BUILD || options.https !== undefined
                    ? options.https
                    : await getHttpsOptions(),
            },

            port: process.env.npm_package_config_dev_server_port || 3000,
        },
    };

    return config;
};
