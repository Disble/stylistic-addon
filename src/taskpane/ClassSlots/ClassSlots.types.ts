/**
 * Griffel class slots for one component: one generated class name per named
 * slot. Components declare their slots as a union instead of repeating a
 * `name: string` field list.
 */
export type ClassSlots<Slot extends string> = Readonly<Record<Slot, string>>;
