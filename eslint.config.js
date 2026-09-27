const appsScriptGlobals = {
  BT: "writable",
  console: "readonly",
  DriveApp: "readonly",
  LockService: "readonly",
  PropertiesService: "readonly",
  ScriptApp: "readonly",
  SpreadsheetApp: "readonly",
  Sheets: "readonly",
  Utilities: "readonly",
  MimeType: "readonly",
  BT_BUILD_ID: "readonly",
  BT_BUILD_ENVIRONMENT: "readonly",
  BT_INSTALLATION_CONFIG: "readonly"
};

export default [
  {
    ignores: ["archive/**", "node_modules/**", "coverage/**", "src/GeneratedBuild.gs", "src/GeneratedInstallationConfig.gs"]
  },
  {
    files: ["src/**/*.gs"],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: "script",
      globals: appsScriptGlobals
    },
    rules: {
      "eqeqeq": "error",
      "no-eval": "error",
      "no-implicit-globals": "off",
      "no-undef": "error",
      "no-unused-vars": ["error", { "argsIgnorePattern": "^_" }],
      "no-var": "off",
      "prefer-const": "error"
    }
  },
  {
    files: ["tests/**/*.js", "tests/**/*.mjs", "scripts/**/*.mjs", "eslint.config.js"],
    languageOptions: {
      ecmaVersion: 2024,
      sourceType: "module",
      globals: {
        Buffer: "readonly",
        console: "readonly",
        process: "readonly"
      }
    },
    rules: {
      "eqeqeq": "error",
      "no-eval": "error",
      "no-undef": "error",
      "no-unused-vars": ["error", { "argsIgnorePattern": "^_" }],
      "prefer-const": "error"
    }
  }
];
