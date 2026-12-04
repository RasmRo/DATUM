/**
 * Runs PowerPoint batches one after another.
 *
 * The task pane starts batches from several places at once: selection
 * changes, live Excel updates, the editor and the ribbon. PowerPoint handles
 * overlapping batches that add, group and delete shapes badly (it has
 * crashed on them), so every batch goes through this queue.
 */

let tail: Promise<unknown> = Promise.resolve();

/**
 * Queues a task behind all earlier ones.
 *
 * Args:
 *   task: Work to run once the queue is free. Must not queue more work and
 *     wait for it, or the queue stalls.
 *
 * Returns:
 *   The task's result.
 */
export function serial<T>(task: () => Promise<T>): Promise<T> {
  const run = tail.then(task, task);
  tail = run.catch(() => undefined);
  return run;
}

/**
 * `PowerPoint.run` through the queue.
 *
 * Args:
 *   batch: The batch, as for `PowerPoint.run`.
 *
 * Returns:
 *   The batch's result.
 */
export function inPowerPoint<T>(batch: (ctx: PowerPoint.RequestContext) => Promise<T>): Promise<T> {
  return serial(() => PowerPoint.run(batch));
}
