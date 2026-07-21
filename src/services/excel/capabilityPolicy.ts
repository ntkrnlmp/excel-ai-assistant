export const workbookCapabilities = [
  'get_workbook_context',
  'read_range',
  'get_table_data',
  'write_range',
  'set_formula',
  'create_table',
  'sort_range',
  'filter_table',
  'clear_filters',
  'format_range',
  'create_chart',
  'add_worksheet',
  'autofit_columns',
  'analyze_formulas',
  'fix_formula',
  'suggest_formula',
  'list_charts',
] as const;

export type WorkbookCapability = (typeof workbookCapabilities)[number];
export type CapabilityAccess = 'read' | 'write';

const accessByCapability: Record<WorkbookCapability, CapabilityAccess> = {
  get_workbook_context: 'read',
  read_range: 'read',
  get_table_data: 'read',
  write_range: 'write',
  set_formula: 'write',
  create_table: 'write',
  sort_range: 'write',
  filter_table: 'write',
  clear_filters: 'write',
  format_range: 'write',
  create_chart: 'write',
  add_worksheet: 'write',
  autofit_columns: 'write',
  analyze_formulas: 'read',
  fix_formula: 'write',
  suggest_formula: 'read',
  list_charts: 'read',
};

export function isWorkbookCapability(value: string): value is WorkbookCapability {
  return workbookCapabilities.includes(value as WorkbookCapability);
}

export function getCapabilityAccess(capability: WorkbookCapability): CapabilityAccess {
  return accessByCapability[capability];
}

export function requiresConfirmation(capability: WorkbookCapability): boolean {
  return getCapabilityAccess(capability) === 'write';
}

export function describeCapability(
  capability: WorkbookCapability,
  input: Record<string, unknown>,
): string {
  const target = [input.sheet, input.address, input.tableName, input.dataRange]
    .find((value): value is string => typeof value === 'string' && value.length > 0);
  const action = capability.replace(/_/g, ' ');
  return target ? `${action} on ${target}` : action;
}
