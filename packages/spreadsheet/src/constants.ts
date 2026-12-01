const COLUMN_COUNT = 50;
const ROW_COUNT = 10_000;
const COLUMN_WIDTH = 100;

/**
 * Maximum number of consecutive `change` events caused by `edit()` called in `change` event listeners. Beyond it,
 * `edit()` throws, as the listeners are likely editing each other forever.
 */
const CHANGE_EVENT_LOOP_LIMIT = 100;

export { CHANGE_EVENT_LOOP_LIMIT, COLUMN_COUNT, COLUMN_WIDTH, ROW_COUNT };
