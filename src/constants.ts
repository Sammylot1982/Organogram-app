export type EnergyScore = '++' | '+' | '+/-' | '-' | '--' | '?';

export interface Task {
  id: string;
  name: string;
  owner: string;
  energy: EnergyScore;
  functionId: string | null; // This now refers to a FunctionInstance ID
}

export interface Function {
  id: string;
  name: string;
}

export interface FunctionInstance {
  id: string;
  functionId: string; // Reference to the Function definition
  x: number;
  y: number;
  parentId: string | null; // Reference to another FunctionInstance ID
}

export const ENERGY_COLORS: Record<EnergyScore, string> = {
  '++': '#15803d', // dark green
  '+': '#4ade80',  // light green
  '+/-': '#f97316', // orange
  '-': '#f87171',  // light red
  '--': '#b91c1c', // dark red
  '?': '#94a3b8',  // grey
};

export const INITIAL_FUNCTIONS: string[] = [
  "Bestuurder",
  "HR",
  "Beleid",
  "Finance",
  "Juridische zaken",
  "opleidingen",
  "administratie",
  "uitvoerende teams",
  "Teamleiders",
  "Uitvoerende teams",
  "Facilities",
  "Operantioneel Management"
];

export const INITIAL_TASKS: Omit<Task, 'id' | 'functionId'>[] = [];
