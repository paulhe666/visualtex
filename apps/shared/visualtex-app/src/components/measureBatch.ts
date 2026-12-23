/** A measurement that has to change the element first (e.g. remove its scale) to read its natural size. */
export interface BatchedMeasurement {
  prepare: () => void;
  read: () => void;
  apply: () => void;
}

const pending = new Set<BatchedMeasurement>();
let frame = 0;

function run() {
  frame = 0;
  const batch = [...pending];
  pending.clear();
  for (const measurement of batch) measurement.prepare();
  for (const measurement of batch) measurement.read();
  for (const measurement of batch) measurement.apply();
}

/**
 * Measures in the next animation frame together with everything else scheduled for it: all writes, then all
 * reads, then all writes. Measured one by one, each of the toolbar's hundreds of previews costs a layout of its own.
 */
export function scheduleBatchedMeasurement(measurement: BatchedMeasurement) {
  pending.add(measurement);
  if (!frame) frame = requestAnimationFrame(run);
}

export function cancelBatchedMeasurement(measurement: BatchedMeasurement) {
  pending.delete(measurement);
}
