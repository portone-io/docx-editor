import { afterEach } from "vitest";

// jsdom holds every document it builds in a `WeakRef`, which V8 keeps alive until the current job
// ends, and Vitest runs synchronous tests inside one job. See docs/testing.md.
afterEach(() => new Promise<void>((resolve) => setImmediate(resolve)));
