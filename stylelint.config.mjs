import { createUiStylesStylelintConfig } from "@stll/oxlint-plugin/stylelint-ui-styles";

const uiStyles = createUiStylesStylelintConfig({
  ownerFiles: ["packages/react/src/styles/standalone.css"],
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
