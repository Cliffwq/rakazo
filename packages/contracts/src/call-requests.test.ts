import { describe, expect, it } from "vitest";
import { callRequestDate, callRequestInput, callRequestWithdrawalInput } from "./call-requests.js";

describe("call request input", () => {
  const input = { corpId: "ADA-01", date: "2026-11-30", kind: "no_call" };

  it("accepts the five request types with a target date and canonical Corp ID", () => {
    for (const kind of ["no_duty", "no_call", "no_round", "prefer_call", "prefer_round"]) {
      expect(callRequestInput.parse({ ...input, corpId: "  ada-01 ", kind })).toEqual({
        ...input,
        kind,
      });
    }
  });

  it("rejects nonexistent dates, invalid IDs, Leave, old kinds, or old edit and authentication fields", () => {
    expect(callRequestDate.safeParse("2026-02-29").success).toBe(false);
    expect(callRequestDate.safeParse("2028-02-29").success).toBe(true);
    for (const invalid of [
      { ...input, corpId: " " },
      { ...input, corpId: "A B" },
      { ...input, corpId: "A\u0000a" },
      { ...input, corpId: "a".repeat(49) },
      { ...input, name: "Ada Chan" },
      { ...input, kind: "leave" },
      { ...input, kind: "other" },
      { ...input, id: "existing" },
      { ...input, email: "doctor@example.test" },
    ])
      expect(callRequestInput.safeParse(invalid).success).toBe(false);
  });

  it("requires the withdrawal capability", () => {
    expect(callRequestWithdrawalInput.safeParse({}).success).toBe(false);
    expect(callRequestWithdrawalInput.safeParse({ withdrawalToken: "a".repeat(64) }).success).toBe(
      true,
    );
  });
});
