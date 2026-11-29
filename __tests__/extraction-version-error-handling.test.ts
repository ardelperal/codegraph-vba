import { describe, expect, it } from 'vitest';
import { EXTRACTION_VERSION } from '../src/extraction/extraction-version';

describe('VBA error-handling extraction wave version', () => {
  it('requires existing indexes to be rebuilt for the completed metadata and edge wave', () => {
    // 30 = max(fork 27, upstream 29) + 1 after the upstream v1.6.5 sync
    // (see the fork policy in extraction-version.ts).
    expect(EXTRACTION_VERSION).toBe(30);
  });
});
