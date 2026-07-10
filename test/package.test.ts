import { describe, expect, it } from "bun:test";
import * as packageEntry from "../src";

describe("package entry", () => {
  it("loads as an environment-neutral module", () => {
    expect(packageEntry).toBeDefined();
  });
});
