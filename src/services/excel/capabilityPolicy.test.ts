import { describe, expect, it } from 'vitest';
import {
  describeCapability,
  getCapabilityAccess,
  isWorkbookCapability,
  requiresConfirmation,
} from './capabilityPolicy';

describe('workbook capability policy', () => {
  it('allows known read capabilities without confirmation', () => {
    expect(isWorkbookCapability('read_range')).toBe(true);
    expect(getCapabilityAccess('read_range')).toBe('read');
    expect(requiresConfirmation('read_range')).toBe(false);
  });

  it('requires confirmation for workbook mutations', () => {
    expect(getCapabilityAccess('write_range')).toBe('write');
    expect(requiresConfirmation('write_range')).toBe(true);
    expect(requiresConfirmation('add_worksheet')).toBe(true);
  });

  it('rejects capabilities outside the allowlist', () => {
    expect(isWorkbookCapability('execute_excel_code')).toBe(false);
    expect(isWorkbookCapability('fetch')).toBe(false);
  });

  it('describes the target when one is present', () => {
    expect(describeCapability('write_range', { address: 'A1:B2' }))
      .toBe('write range on A1:B2');
  });
});
