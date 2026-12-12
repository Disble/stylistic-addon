import { describe, expect, it } from "vitest";

import { enqueueWordTask, whenWordTasksIdle } from "../ResolutionQueueStore";

describe("whenWordTasksIdle", () => {
  it("waits for a job queued while it was already waiting", async () => {
    const order: string[] = [];
    let queuedLate: Promise<void> | undefined;
    void enqueueWordTask(async () => {
      order.push("first");
      queuedLate = enqueueWordTask(async () => {
        await Promise.resolve();
        order.push("late");
      });
    });

    await whenWordTasksIdle();

    expect(order).toEqual(["first", "late"]);
    await queuedLate;
  });
});
