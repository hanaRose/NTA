import {
  readJourneyEmployeeType,
  readEligibilityFlag,
  readTaskEmployeeTypeOptions,
  taskMatchesEmployeeType,
  taskMatchesJourneyEligibility
} from './employeeTypeEligibility';

describe('employee type task eligibility', () => {
  it.each([
    [['Type A', 'Type B'], ['Type A', 'Type B']],
    [{ results: ['Type A', 'Type B'] }, ['Type A', 'Type B']],
    [{ value: ['Type A'] }, ['Type A']],
    [null, []]
  ])('reads SharePoint multichoice values %#', (rawValue, expected) => {
    expect(readTaskEmployeeTypeOptions(rawValue)).toEqual(expected);
  });

  it('requires an exact employee type option match, ignoring case and whitespace', () => {
    expect(taskMatchesEmployeeType(' type a ', ['Type A', 'Type B'])).toBe(true);
    expect(taskMatchesEmployeeType('Type C', ['Type A', 'Type B'])).toBe(false);
    expect(taskMatchesEmployeeType(undefined, ['Type A'])).toBe(false);
    expect(taskMatchesEmployeeType('Type A', [])).toBe(false);
  });

  it('reads an unset journey employee type as unavailable', () => {
    expect(readJourneyEmployeeType(null)).toBeUndefined();
    expect(readJourneyEmployeeType(' Type A ')).toBe('Type A');
  });

  it('reads yes/no fields and treats unset flags as false', () => {
    expect(readEligibilityFlag(true, 'HasACar')).toBe(true);
    expect(readEligibilityFlag(false, 'SensitiveRole')).toBe(false);
    expect(readEligibilityFlag(undefined, 'HasACar')).toBe(false);
  });

  it('requires users to match only the true task flags', () => {
    const task = { employeeTypeOptions: ['Type A'], hasACar: true, sensitiveRole: true };
    expect(taskMatchesJourneyEligibility({
      employeeType: 'Type A',
      hasACar: true,
      sensitiveRole: true
    }, task)).toBe(true);
    expect(taskMatchesJourneyEligibility({
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: true
    }, task)).toBe(false);
    expect(taskMatchesJourneyEligibility({
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: false
    }, { employeeTypeOptions: ['Type A'], hasACar: false, sensitiveRole: false })).toBe(true);
  });
});
