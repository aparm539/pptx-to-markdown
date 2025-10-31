import typescript from "@rollup/plugin-typescript";
import { nodeResolve } from "@rollup/plugin-node-resolve";
import commonjs from "@rollup/plugin-commonjs";

export default {
  input: "src/main.ts",
  output: {
    file: "main.js",
    format: "cjs",
    exports: "default",
    sourcemap: true
  },
  external: ["obsidian", "fs", "path", "child_process"],
  plugins: [typescript(), nodeResolve({ browser: true }), commonjs()]
};

