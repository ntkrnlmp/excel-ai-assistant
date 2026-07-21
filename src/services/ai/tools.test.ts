import { describe, expect, it, vi } from 'vitest';
import { authorizeCapability } from './tools';

describe('tool authorization', () => {
  it('does not ask for confirmation before a read', async () => {
    const confirmMutation = vi.fn(() => false);
    const result = await authorizeCapability('read_range', { address: 'A1' }, { confirmMutation });

    expect(result).toEqual({ allowed: true });
    expect(confirmMutation).not.toHaveBeenCalled();
  });

  it('runs an approved mutation', async () => {
    const confirmMutation = vi.fn(() => true);
    const result = await authorizeCapability('write_range', { address: 'A1' }, { confirmMutation });

    expect(result).toEqual({ allowed: true });
    expect(confirmMutation).toHaveBeenCalledWith('Allow Excel Assistant to write range on A1?');
  });

  it('returns a clear result when the user declines', async () => {
    const result = await authorizeCapability(
      'clear_filters',
      { tableName: 'Sales' },
      { confirmMutation: () => false },
    );

    expect(result.allowed).toBe(false);
    expect(result.reason).toContain('User declined');
  });
});
