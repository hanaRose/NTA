export interface IJourneyTaskEligibility {
  employeeType?: string;
  hasACar: boolean;
  sensitiveRole: boolean;
}

export interface ITaskEligibilityRequirements {
  employeeTypeOptions?: string[];
  hasACar?: boolean;
  sensitiveRole?: boolean;
}

export function readJourneyEmployeeType(value: unknown): string | undefined {
  if (value === null || value === undefined) {
    return undefined;
  }
  if (typeof value !== 'string') {
    throw new Error('The EmployeeType field on a journey contains an invalid value.');
  }
  return value.trim() || undefined;
}

export function readTaskEmployeeTypeOptions(value: unknown): string[] {
  if (value === null || value === undefined) {
    return [];
  }

  let choices: unknown = value;
  if (typeof choices === 'object' && choices !== null && !Array.isArray(choices)) {
    if ('results' in choices) {
      choices = choices.results;
    } else if ('value' in choices) {
      choices = choices.value;
    }
  }
  if (typeof choices === 'string') {
    choices = [choices];
  }
  if (!Array.isArray(choices)) {
    throw new Error('The EmployeeType field on a task contains an invalid value.');
  }
  return choices
    .map((choice: unknown) => {
      if (typeof choice !== 'string') {
        throw new Error('The EmployeeType field on a task contains an invalid value.');
      }
      return choice.trim();
    })
    .filter((choice: string) => choice.length > 0);
}

export function readEligibilityFlag(value: unknown, fieldName: string): boolean {
  if (value === null || value === undefined) {
    return false;
  }
  if (typeof value === 'boolean') {
    return value;
  }
  if (value === 1) {
    return true;
  }
  if (value === 0) {
    return false;
  }
  throw new Error(`The ${fieldName} field contains an invalid yes/no value.`);
}

export function taskMatchesEmployeeType(
  journeyEmployeeType: string | undefined,
  taskEmployeeTypeOptions: string[] | undefined
): boolean {
  const normalizedJourneyType: string | undefined = journeyEmployeeType
    ?.trim()
    .toLowerCase();
  if (!normalizedJourneyType) {
    return false;
  }
  return (taskEmployeeTypeOptions || []).some(
    (option: string) => option.trim().toLowerCase() === normalizedJourneyType
  );
}

export function taskMatchesJourneyEligibility(
  journey: IJourneyTaskEligibility,
  task: ITaskEligibilityRequirements
): boolean {
  return taskMatchesEmployeeType(journey.employeeType, task.employeeTypeOptions) &&
    (!task.hasACar || journey.hasACar) &&
    (!task.sensitiveRole || journey.sensitiveRole);
}
