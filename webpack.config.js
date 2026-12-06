/**
 * Builds the QRA web app: a plain web page with no server behind it.
 *
 *   npm start       serves it at http://localhost:3100 while you work on it
 *   npm run build   writes the finished page to dist/ (open index.html, or host the folder anywhere)
 */
import path from "node:path";
import { fileURLToPath } from "node:url";
import HtmlWebpackPlugin from "html-webpack-plugin";

const here = path.dirname(fileURLToPath(import.meta.url));

export default (_env, argv) => {
  const dev = argv.mode !== "production";
  return {
    entry: { qra: "./src/app/index.tsx" },
    output: {
      path: path.resolve(here, "dist"),
      filename: "[name].js",
      chunkFilename: "[name].js",
      // Relative to the page, so the folder works from any address, or straight from disk.
      publicPath: "auto",
      clean: true,
    },
    resolve: { extensions: [".ts", ".tsx", ".js"] },
    module: {
      rules: [
        { test: /\.tsx?$/, exclude: /node_modules/, use: { loader: "ts-loader", options: { transpileOnly: true } } },
        { test: /\.css$/, use: ["style-loader", "css-loader"] },
      ],
    },
    plugins: [new HtmlWebpackPlugin({ filename: "index.html", template: "./src/app/index.html", chunks: ["qra"] })],
    devtool: dev ? "source-map" : false,
    performance: { hints: false },
    devServer: dev ? { port: 3100, host: "localhost", hot: false, liveReload: true } : undefined,
  };
};
