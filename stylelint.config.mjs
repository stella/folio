import { createUiStylesStylelintConfig } from "@stll/oxlint-plugin/stylelint-ui-styles";

const standalone = "packages/react/src/styles/standalone.css";

const uiStyles = createUiStylesStylelintConfig({
  ownerFiles: {
    // The one place for the shared blur of floating chrome.
    backdropFilter: [
      standalone,
      "packages/core/src/styles/toolbar-overlay.css",
    ],
    shadow: [standalone],
    fontSize: [standalone],
    easing: [standalone],
  },
});

export default {
  ignoreFiles: [
    "**/dist/**",
    "**/generated/**",
    "**/vendor/**",
    "**/*.min.css",
  ],
  plugins: uiStyles.plugins,
  rules: uiStyles.rules,
  overrides: uiStyles.overrides,
};
