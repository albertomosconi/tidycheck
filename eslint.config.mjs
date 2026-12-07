// Used by `npm run lint` (office-addin-lint picks up this file instead of its built-in config).
import officeAddins from "eslint-plugin-office-addins";
import tsParser from "@typescript-eslint/parser";

export default [
  ...officeAddins.configs.react,
  {
    plugins: { "office-addins": officeAddins },
    languageOptions: { parser: tsParser },
  },
  {
    files: ["**/*.ts", "**/*.tsx"],
    rules: {
      // The TypeScript compiler already checks these (noUnusedLocals/Parameters, undefined names, DOM types);
      // the base rules misfire on TypeScript syntax such as parameter names in function types.
      "no-undef": "off",
      "no-unused-vars": "off",
    },
  },
];
