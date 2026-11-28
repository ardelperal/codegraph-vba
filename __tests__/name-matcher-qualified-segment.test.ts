/**
 * Issue #334: `endsWithQualifiedSegment` — the VBA-only suffix match that
 * requires a separator before the matched segment, so `a.Registrar` never
 * reaches `Otra.Registrar` ("Otr" + "a.Registrar").
 *
 * Non-VBA references keep the loose `endsWith` suffix in `matchReference`:
 * Expo's `Haptics.fn` must still reach `ExpoHaptics.fn`. That path is covered
 * end to end by `__tests__/expo-modules.test.ts`; the last case below pins
 * why it cannot use this helper.
 */
import { describe, it, expect } from 'vitest';
import { endsWithQualifiedSegment } from '../src/resolution/name-matcher';

describe('endsWithQualifiedSegment (#334)', () => {
  it('rejects a suffix that does not start on a segment boundary', () => {
    expect(endsWithQualifiedSegment('Otra.Registrar', 'a.Registrar')).toBe(false);
  });

  it('accepts an identical qualified name', () => {
    expect(endsWithQualifiedSegment('Anexo.Registrar', 'Anexo.Registrar')).toBe(true);
  });

  it('accepts a suffix after a `::` scope', () => {
    expect(endsWithQualifiedSegment('ns::C::m', 'C::m')).toBe(true);
  });

  it('accepts suffixes after `.`, `/`, `\\` and `#` separators', () => {
    expect(endsWithQualifiedSegment('Lib.Anexo.Registrar', 'Anexo.Registrar')).toBe(true);
    expect(endsWithQualifiedSegment('pkg/Anexo.Registrar', 'Anexo.Registrar')).toBe(true);
    expect(endsWithQualifiedSegment('pkg\\Anexo.Registrar', 'Anexo.Registrar')).toBe(true);
    expect(endsWithQualifiedSegment('Anexo#Registrar', 'Registrar')).toBe(true);
  });

  it('rejects the Expo-style prefix suffix that non-VBA resolution keeps via the loose match', () => {
    expect(endsWithQualifiedSegment('ExpoHaptics.fn', 'Haptics.fn')).toBe(false);
  });
});
