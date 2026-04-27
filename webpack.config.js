// Custom webpack config merged on top of pcf-scripts' default config.
// Enabled via featureconfig.json (pcfAllowCustomWebpack).
//
// Unlike the Univer build, FortuneSheet doesn't need module replacements or
// loader stubs. The only reason this file exists is to keep an on-demand
// bundle-analyzer entry point for future size investigations.

const { BundleAnalyzerPlugin } = require("webpack-bundle-analyzer");

module.exports = {
    plugins: process.env.FORTUNE_PCF_ANALYZE === "1"
        ? [new BundleAnalyzerPlugin({
              analyzerMode: "static",
              openAnalyzer: false,
              reportFilename: "bundle-report.html",
          })]
        : [],
};
