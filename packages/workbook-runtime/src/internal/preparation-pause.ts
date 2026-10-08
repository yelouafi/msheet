import type {WorkbookPreparationScheduler} from "../preparation-scheduler";

interface Delivery {resolve?: () => void; reject?: (error: unknown) => void}
function observe(promise: Promise<void>, delivery: Delivery) {
  void promise.then(() => {
    const resolve = delivery.resolve;
    delivery.resolve = undefined; delivery.reject = undefined;
    resolve?.();
  }, error => {
    const reject = delivery.reject;
    delivery.resolve = undefined; delivery.reject = undefined;
    reject?.(error);
  });
}

/** Cancellation clears the relay even when a host pause never settles. */
export function startPreparationPause(schedule: WorkbookPreparationScheduler) {
  const delivery: Delivery = {};
  const result = new Promise<void>((resolve, reject) => {delivery.resolve = resolve; delivery.reject = reject;});
  try {observe(Promise.resolve(schedule()), delivery);}
  catch (error) {delivery.reject?.(error); delivery.resolve = undefined; delivery.reject = undefined;}
  return {result, cancel() {
    const reject = delivery.reject;
    delivery.resolve = undefined; delivery.reject = undefined;
    reject?.(new Error("Workbook preparation canceled."));
  }};
}
