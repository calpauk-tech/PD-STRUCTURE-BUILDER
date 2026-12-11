import type { CurrentStructure, Department, Section, StructureReviewItem } from '../types';

export type ValidationFieldType = 'department' | 'employeeGroup' | 'section' | 'revenueUnit';
export type ValidationKind = 'enum' | 'number' | 'date' | 'regex' | 'unique';

export interface AllowedTargetOption {
    value: string;
    label: string;
    badge?: string;
    source?: 'portal' | 'file';
    departmentName?: string;
}

export interface RecommendedMatch {
    value: string;
    score: number;
}

export interface ValidationError {
    rowIndex: number;
    recordLabel: string;
    actionType: string;
    field: string;
    fieldKey: ValidationFieldType;
    value: string;
    originalValue?: string;
    validationKind: ValidationKind;
    allowed: string[];
    allowedOptions: AllowedTargetOption[];
    recommendedMatch: RecommendedMatch | null;
    message: string;
}

// Backwards-compatible alias
export type ItemValidationError = ValidationError;

export interface ErrorGroup {
    groupKey: string; // `${actionType}::${fieldKey}::${value}`
    actionType: string;
    field: string;
    fieldKey: ValidationFieldType;
    value: string;
    matchCount: number;
    rowIndices: number[];
    allowed: string[];
    allowedOptions: AllowedTargetOption[];
    recommendedMatch: RecommendedMatch | null;
    sampleMessage: string;
}

export interface ValidationSummary {
    errors: ValidationError[];
    errorsByIndex: Map<number, ValidationError[]>;
    groupedErrors: ErrorGroup[];
    errorItemCount: number;
    missingDepartments: Map<string, { display: string; count: number }>;
    missingEmployeeGroups: Map<string, { display: string; count: number }>;
    missingSections: Map<string, { display: string; departmentName: string; count: number }>;
    missingRevenueUnits: Map<string, { display: string; departmentName: string; count: number }>;
}

const norm = (val: unknown): string => String(val ?? '').trim().toLowerCase();
const trimStr = (val: unknown): string => String(val ?? '').trim();

/**
 * Normalizes strings for character-similarity comparison:
 * lowercase, NFD diacritic stripping, collapsed whitespace, trimmed.
 */
export const normalizeForSimilarity = (val: string): string =>
    val
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/\s+/g, ' ')
        .trim();

/**
 * Standard Levenshtein edit distance between two strings.
 */
export const levenshtein = (a: string, b: string): number => {
    if (a === b) return 0;
    if (!a.length) return b.length;
    if (!b.length) return a.length;

    let prev = new Array<number>(b.length + 1);
    let curr = new Array<number>(b.length + 1);

    for (let j = 0; j <= b.length; j++) {
        prev[j] = j;
    }

    for (let i = 1; i <= a.length; i++) {
        curr[0] = i;
        const charA = a.charCodeAt(i - 1);
        for (let j = 1; j <= b.length; j++) {
            const cost = charA === b.charCodeAt(j - 1) ? 0 : 1;
            curr[j] = Math.min(
                prev[j] + 1,      // deletion
                curr[j - 1] + 1,  // insertion
                prev[j - 1] + cost // substitution
            );
        }
        const tmp = prev;
        prev = curr;
        curr = tmp;
    }

    return prev[b.length];
};

/**
 * Computes similarity in [0, 1] between input and candidate:
 * - >= 0.85 when one normalized string starts with the other
 * - Otherwise max of Levenshtein ratio and word-token fuzzy overlap
 */
export const getSimilarity = (input: string, candidate: string): number => {
    const a = normalizeForSimilarity(input);
    const b = normalizeForSimilarity(candidate);

    if (!a || !b) return 0;
    if (a === b) return 1;

    if (a.startsWith(b) || b.startsWith(a)) {
        const minLen = Math.min(a.length, b.length);
        const maxLen = Math.max(a.length, b.length);
        return Math.min(0.99, 0.85 + 0.14 * (minLen / maxLen));
    }

    const maxLen = Math.max(a.length, b.length);
    const levScore = Math.max(0, 1 - levenshtein(a, b) / maxLen);

    const tokensA = a.split(/[\s\-_/.,:&()]+/).filter(Boolean);
    const tokensB = b.split(/[\s\-_/.,:&()]+/).filter(Boolean);

    let tokenScore = 0;
    if (tokensA.length > 0 && tokensB.length > 0) {
        const avgBest = (fromTokens: string[], toTokens: string[]) => {
            let total = 0;
            for (const ft of fromTokens) {
                let best = 0;
                for (const tt of toTokens) {
                    if (ft === tt) {
                        best = 1;
                        break;
                    }
                    if (ft.startsWith(tt) || tt.startsWith(ft)) {
                        const s = 0.85 + 0.14 * (Math.min(ft.length, tt.length) / Math.max(ft.length, tt.length));
                        if (s > best) best = s;
                    } else {
                        const s = Math.max(0, 1 - levenshtein(ft, tt) / Math.max(ft.length, tt.length));
                        if (s > best) best = s;
                    }
                }
                total += best;
            }
            return total / fromTokens.length;
        };

        const covA = avgBest(tokensA, tokensB);
        const covB = avgBest(tokensB, tokensA);
        tokenScore = Math.min(0.96, (covA + covB) / 2);
    }

    return Math.max(levScore, tokenScore);
};

/**
 * Recommends the closest matching allowed candidate if similarity >= minScore (default 0.7).
 */
export const getBestMatch = (
    input: string,
    allowed: string[],
    minScore = 0.7
): RecommendedMatch | null => {
    const cleanInput = normalizeForSimilarity(input);
    if (!cleanInput || allowed.length === 0) return null;

    const seen = new Set<string>();
    let bestValue = '';
    let bestScore = -1;

    for (const candidate of allowed) {
        const cleanCand = trimStr(candidate);
        if (!cleanCand) continue;
        const key = cleanCand.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);

        const score = getSimilarity(cleanInput, cleanCand);
        if (score > bestScore) {
            bestScore = score;
            bestValue = cleanCand;
        }
    }

    if (bestValue && bestScore >= minScore) {
        return { value: bestValue, score: bestScore };
    }
    return null;
};

/**
 * Ranks and filters options for searchable dropdown pickers using substring + similarity scoring.
 */
export const filterAndRankOptions = (
    query: string,
    options: AllowedTargetOption[],
    recommendedValue?: string
): AllowedTargetOption[] => {
    const cleanQuery = normalizeForSimilarity(query);

    if (!cleanQuery) {
        if (!recommendedValue) return options;
        const recLower = recommendedValue.trim().toLowerCase();
        return [...options].sort((a, b) => {
            const aRec = a.value.trim().toLowerCase() === recLower ? 0 : 1;
            const bRec = b.value.trim().toLowerCase() === recLower ? 0 : 1;
            return aRec - bRec;
        });
    }

    const scored: { opt: AllowedTargetOption; rank: number; score: number }[] = [];
    for (const opt of options) {
        const valNorm = normalizeForSimilarity(opt.value);
        const labelNorm = normalizeForSimilarity(opt.label);
        const badgeNorm = normalizeForSimilarity(opt.badge || '');

        if (valNorm === cleanQuery || labelNorm === cleanQuery) {
            scored.push({ opt, rank: 3, score: 1 });
        } else if (valNorm.includes(cleanQuery) || labelNorm.includes(cleanQuery) || badgeNorm.includes(cleanQuery)) {
            const startsBoost = valNorm.startsWith(cleanQuery) ? 0.5 : 0;
            scored.push({ opt, rank: 2, score: getSimilarity(cleanQuery, opt.value) + startsBoost });
        } else {
            const sim = Math.max(
                getSimilarity(cleanQuery, opt.value),
                getSimilarity(cleanQuery, opt.label)
            );
            if (sim >= 0.45) {
                scored.push({ opt, rank: 1, score: sim });
            }
        }
    }

    scored.sort((a, b) => {
        if (b.rank !== a.rank) return b.rank - a.rank;
        if (b.score !== a.score) return b.score - a.score;
        return a.opt.label.localeCompare(b.opt.label);
    });

    return scored.map((s) => s.opt);
};

interface ValidationContext {
    currentStructure: CurrentStructure;
    activeSections: Section[];
    queuedDepts: StructureReviewItem[];
    queuedGroups: StructureReviewItem[];
    queuedSections: StructureReviewItem[];
    deptNameById: Map<number, string>;
    findPortalDept: (deptName: string, deptId?: number) => Department | undefined;
    findQueuedDept: (deptName: string) => StructureReviewItem | undefined;
}

interface FieldRuleOutcome {
    isValid: boolean;
    allowedOptions: AllowedTargetOption[];
    recommendedMatch: RecommendedMatch | null;
    errorMessage: string;
}

interface FieldValidationRule {
    field: string;
    fieldKey: ValidationFieldType;
    validationKind: ValidationKind;
    required: boolean;
    getValue: (item: StructureReviewItem) => string;
    evaluate: (item: StructureReviewItem, ctx: ValidationContext) => FieldRuleOutcome;
}

const buildDeptOptions = (
    ctx: ValidationContext,
    includeQueued: boolean
): AllowedTargetOption[] => {
    const portalOpts: AllowedTargetOption[] = ctx.currentStructure.departments.map((d) => ({
        value: d.name.trim(),
        label: d.name.trim(),
        source: 'portal',
    }));
    if (!includeQueued) return portalOpts;

    const portalSet = new Set(portalOpts.map((d) => d.value.toLowerCase()));
    const queuedOpts: AllowedTargetOption[] = [];
    const seenQueued = new Set<string>();
    for (const q of ctx.queuedDepts) {
        const name = trimStr(q.name);
        if (!name) continue;
        const lower = name.toLowerCase();
        if (portalSet.has(lower) || seenQueued.has(lower)) continue;
        seenQueued.add(lower);
        queuedOpts.push({
            value: name,
            label: name,
            badge: 'From File',
            source: 'file',
        });
    }
    return [...portalOpts, ...queuedOpts];
};

const buildGroupOptions = (
    ctx: ValidationContext,
    includeQueued: boolean
): AllowedTargetOption[] => {
    const portalOpts: AllowedTargetOption[] = ctx.currentStructure.employeeGroups.map((g) => ({
        value: g.name.trim(),
        label: g.name.trim(),
        source: 'portal',
    }));
    if (!includeQueued) return portalOpts;

    const portalSet = new Set(portalOpts.map((g) => g.value.toLowerCase()));
    const queuedOpts: AllowedTargetOption[] = [];
    const seenQueued = new Set<string>();
    for (const q of ctx.queuedGroups) {
        const name = trimStr(q.name);
        if (!name) continue;
        const lower = name.toLowerCase();
        if (portalSet.has(lower) || seenQueued.has(lower)) continue;
        seenQueued.add(lower);
        queuedOpts.push({
            value: name,
            label: name,
            badge: 'From File',
            source: 'file',
        });
    }
    return [...portalOpts, ...queuedOpts];
};

const departmentRule: FieldValidationRule = {
    field: 'Department',
    fieldKey: 'department',
    validationKind: 'enum',
    required: true,
    getValue: (item) => trimStr(item.updatePayload?.departmentName),
    evaluate: (item, ctx) => {
        const deptName = trimStr(item.updatePayload?.departmentName);
        const deptId = item.updatePayload?.departmentId as number | undefined;
        const portalDept = ctx.findPortalDept(deptName, deptId);
        const queuedDept = !portalDept && item.action === 'create' ? ctx.findQueuedDept(deptName) : undefined;

        if (portalDept || queuedDept) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        const allowedOptions = buildDeptOptions(ctx, item.action === 'create');
        const allowed = allowedOptions.map((o) => o.value);
        const recommendedMatch = getBestMatch(deptName, allowed);
        const errorMessage = deptName
            ? item.action === 'create'
                ? `Department '${deptName}' not found in portal or file`
                : `Department '${deptName}' not found in portal`
            : 'Missing Department';

        return {
            isValid: false,
            allowedOptions,
            recommendedMatch,
            errorMessage,
        };
    },
};

const employeeGroupRule: FieldValidationRule = {
    field: 'Employee Group',
    fieldKey: 'employeeGroup',
    validationKind: 'enum',
    required: true,
    getValue: (item) => trimStr(item.updatePayload?.employeeGroupName),
    evaluate: (item, ctx) => {
        const groupName = trimStr(item.updatePayload?.employeeGroupName);
        const groupId = item.updatePayload?.employeeGroupId as number | undefined;
        const groupLower = norm(groupName);

        const portalGroup = ctx.currentStructure.employeeGroups.find(
            (g) =>
                (groupId !== undefined && groupId !== null && g.id === groupId) ||
                (groupLower !== '' && (norm(g.name) === groupLower || String(g.id) === groupName))
        );
        const queuedGroup =
            !portalGroup && item.action === 'create' && groupLower !== ''
                ? ctx.queuedGroups.find((g) => norm(g.name) === groupLower)
                : undefined;

        if (portalGroup || queuedGroup) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        const allowedOptions = buildGroupOptions(ctx, item.action === 'create');
        const allowed = allowedOptions.map((o) => o.value);
        const recommendedMatch = getBestMatch(groupName, allowed);
        const errorMessage = groupName
            ? item.action === 'create'
                ? `Employee Group '${groupName}' not found in portal or file`
                : `Employee Group '${groupName}' not found in portal`
            : 'Missing Employee Group';

        return {
            isValid: false,
            allowedOptions,
            recommendedMatch,
            errorMessage,
        };
    },
};

const sectionRule: FieldValidationRule = {
    field: 'Section',
    fieldKey: 'section',
    validationKind: 'enum',
    required: false,
    getValue: (item) => trimStr(item.updatePayload?.sectionName),
    evaluate: (item, ctx) => {
        const sectionName = trimStr(item.updatePayload?.sectionName);
        if (!sectionName) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        const deptName = trimStr(item.updatePayload?.departmentName);
        const deptId = item.updatePayload?.departmentId as number | undefined;
        const portalDept = ctx.findPortalDept(deptName, deptId);
        const queuedDept = !portalDept && item.action === 'create' ? ctx.findQueuedDept(deptName) : undefined;
        const resolvedDeptName = portalDept?.name || queuedDept?.name || deptName;

        const secLower = sectionName.toLowerCase();
        const portalSec = portalDept
            ? ctx.activeSections.find(
                  (s) =>
                      s.departmentId === portalDept.id &&
                      (norm(s.name) === secLower || String(s.id) === sectionName)
              )
            : undefined;

        const queuedSec = !portalSec
            ? ctx.queuedSections.find((s) => {
                  if (norm(s.name) !== secLower) return false;
                  const secDeptName = trimStr(s.updatePayload?.departmentName);
                  const secDeptId = s.updatePayload?.departmentId as number | undefined;
                  if (portalDept && secDeptId !== undefined && secDeptId !== null) {
                      return secDeptId === portalDept.id;
                  }
                  if (resolvedDeptName && secDeptName) {
                      return norm(secDeptName) === norm(resolvedDeptName);
                  }
                  return !resolvedDeptName;
              })
            : undefined;

        if (portalSec || queuedSec) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        // Allowed sections scoped to resolved department when available
        const scopedOptions: AllowedTargetOption[] = [];
        const seenScoped = new Set<string>();

        if (portalDept || queuedDept) {
            if (portalDept) {
                for (const s of ctx.activeSections) {
                    if (s.departmentId !== portalDept.id) continue;
                    const name = s.name.trim();
                    const key = name.toLowerCase();
                    if (seenScoped.has(key)) continue;
                    seenScoped.add(key);
                    scopedOptions.push({
                        value: name,
                        label: name,
                        departmentName: portalDept.name,
                        source: 'portal',
                    });
                }
            }
            for (const qs of ctx.queuedSections) {
                const secDeptName = trimStr(qs.updatePayload?.departmentName);
                const secDeptId = qs.updatePayload?.departmentId as number | undefined;
                const matchesDept =
                    (portalDept && secDeptId === portalDept.id) ||
                    (resolvedDeptName && norm(secDeptName) === norm(resolvedDeptName));
                if (!matchesDept) continue;
                const name = trimStr(qs.name);
                const key = name.toLowerCase();
                if (!name || seenScoped.has(key)) continue;
                seenScoped.add(key);
                scopedOptions.push({
                    value: name,
                    label: name,
                    badge: 'From File',
                    departmentName: secDeptName || resolvedDeptName,
                    source: 'file',
                });
            }
        } else {
            for (const s of ctx.activeSections) {
                const name = s.name.trim();
                const dName = ctx.deptNameById.get(s.departmentId) || `Dept #${s.departmentId}`;
                scopedOptions.push({
                    value: name,
                    label: name,
                    badge: `Dept: ${dName}`,
                    departmentName: dName,
                    source: 'portal',
                });
            }
            for (const qs of ctx.queuedSections) {
                const name = trimStr(qs.name);
                if (!name) continue;
                const dName = trimStr(qs.updatePayload?.departmentName);
                scopedOptions.push({
                    value: name,
                    label: name,
                    badge: dName ? `Dept: ${dName} • From File` : 'From File',
                    departmentName: dName,
                    source: 'file',
                });
            }
        }

        // Only recommend a section when the position's department is resolved so we never suggest a wrong-dept section
        const recommendedMatch =
            portalDept || queuedDept
                ? getBestMatch(
                      sectionName,
                      scopedOptions.map((o) => o.value)
                  )
                : null;

        const existsElsewhere = ctx.activeSections.some((s) => norm(s.name) === secLower);
        let errorMessage: string;
        if (existsElsewhere && resolvedDeptName) {
            errorMessage = `Section '${sectionName}' not found in Department '${resolvedDeptName}' (exists in another department)`;
        } else if (resolvedDeptName) {
            errorMessage = `Section '${sectionName}' not found in Department '${resolvedDeptName}' (portal or file)`;
        } else {
            errorMessage = `Section '${sectionName}' not found in portal or file`;
        }

        return {
            isValid: false,
            allowedOptions: scopedOptions,
            recommendedMatch,
            errorMessage,
        };
    },
};

const revenueUnitRule: FieldValidationRule = {
    field: 'Revenue Unit',
    fieldKey: 'revenueUnit',
    validationKind: 'enum',
    required: false,
    getValue: (item) => trimStr(item.updatePayload?.revenueUnitName),
    evaluate: (item, ctx) => {
        const revUnitName = trimStr(item.updatePayload?.revenueUnitName);
        if (!revUnitName) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        const deptName = trimStr(item.updatePayload?.departmentName);
        const deptId = item.updatePayload?.departmentId as number | undefined;
        const portalDept = ctx.findPortalDept(deptName, deptId);
        const queuedDept = !portalDept && item.action === 'create' ? ctx.findQueuedDept(deptName) : undefined;
        const resolvedDeptName = portalDept?.name || queuedDept?.name || deptName;

        const revLower = revUnitName.toLowerCase();
        const allRevUnits = ctx.currentStructure.revenueUnits || [];
        const portalRevUnit = portalDept
            ? allRevUnits.find(
                  (r) =>
                      r.departmentId === portalDept.id &&
                      (norm(r.name) === revLower || String(r.id) === revUnitName)
              )
            : undefined;

        if (portalRevUnit) {
            return {
                isValid: true,
                allowedOptions: [],
                recommendedMatch: null,
                errorMessage: '',
            };
        }

        const scopedOptions: AllowedTargetOption[] = portalDept
            ? allRevUnits
                  .filter((r) => r.departmentId === portalDept.id)
                  .map((r) => ({
                      value: r.name.trim(),
                      label: r.name.trim(),
                      departmentName: portalDept.name,
                      source: 'portal' as const,
                  }))
            : allRevUnits.map((r) => {
                  const dName = ctx.deptNameById.get(r.departmentId) || `Dept #${r.departmentId}`;
                  return {
                      value: r.name.trim(),
                      label: r.name.trim(),
                      badge: `Dept: ${dName}`,
                      departmentName: dName,
                      source: 'portal' as const,
                  };
              });

        const recommendedMatch = portalDept
            ? getBestMatch(
                  revUnitName,
                  scopedOptions.map((o) => o.value)
              )
            : null;

        const existsElsewhere = allRevUnits.some((r) => norm(r.name) === revLower);
        let errorMessage: string;
        if (!portalDept && queuedDept) {
            errorMessage = `Revenue Unit '${revUnitName}' does not exist in portal for new Department '${resolvedDeptName}'`;
        } else if (existsElsewhere && resolvedDeptName) {
            errorMessage = `Revenue Unit '${revUnitName}' not found in Department '${resolvedDeptName}' (exists in another department)`;
        } else if (resolvedDeptName) {
            errorMessage = `Revenue Unit '${revUnitName}' not found in Department '${resolvedDeptName}'`;
        } else {
            errorMessage = `Revenue Unit '${revUnitName}' not found in portal`;
        }

        return {
            isValid: false,
            allowedOptions: scopedOptions,
            recommendedMatch,
            errorMessage,
        };
    },
};

/**
 * Rule schema map keyed by `${item.type}:${item.action}`.
 */
export const ACTION_VALIDATION_SCHEMAS: Record<string, FieldValidationRule[]> = {
    'section:create': [departmentRule],
    'section:update': [departmentRule],
    'position:create': [departmentRule, employeeGroupRule, sectionRule, revenueUnitRule],
    'position:update': [departmentRule, employeeGroupRule, sectionRule, revenueUnitRule],
};

export const formatActionTypeLabel = (actionType: string): string => {
    const [type, action] = actionType.split(':');
    const typeLabel =
        type === 'position'
            ? 'Position'
            : type === 'section'
            ? 'Section'
            : type === 'department'
            ? 'Department'
            : type === 'employee_group'
            ? 'Employee Group'
            : type;
    const actionLabel = action ? action.charAt(0).toUpperCase() + action.slice(1) : '';
    return actionLabel ? `${typeLabel} (${actionLabel})` : typeLabel;
};

export const validateReviewItems = (
    reviewItems: StructureReviewItem[],
    currentStructure: CurrentStructure,
    activeSections: Section[],
    appMode: 'import' | 'update' | 'delete',
    originalValuesMap?: Record<string, string>
): ValidationSummary => {
    const errors: ValidationError[] = [];
    const errorsByIndex = new Map<number, ValidationError[]>();
    const missingDepartments = new Map<string, { display: string; count: number }>();
    const missingEmployeeGroups = new Map<string, { display: string; count: number }>();
    const missingSections = new Map<string, { display: string; departmentName: string; count: number }>();
    const missingRevenueUnits = new Map<string, { display: string; departmentName: string; count: number }>();

    if (appMode === 'delete') {
        return {
            errors,
            errorsByIndex,
            groupedErrors: [],
            errorItemCount: 0,
            missingDepartments,
            missingEmployeeGroups,
            missingSections,
            missingRevenueUnits,
        };
    }

    const queuedDepts = reviewItems.filter((it) => it.type === 'department' && it.action === 'create');
    const queuedGroups = reviewItems.filter((it) => it.type === 'employee_group' && it.action === 'create');
    const queuedSections = reviewItems.filter((it) => it.type === 'section' && it.action === 'create');
    const deptNameById = new Map(currentStructure.departments.map((d) => [d.id, d.name]));

    const findPortalDept = (deptName: string, deptId?: number) => {
        const nameLower = norm(deptName);
        return currentStructure.departments.find(
            (d) =>
                (deptId !== undefined && deptId !== null && d.id === deptId) ||
                (nameLower !== '' && (norm(d.name) === nameLower || String(d.id) === trimStr(deptName)))
        );
    };

    const findQueuedDept = (deptName: string) => {
        const nameLower = norm(deptName);
        if (!nameLower) return undefined;
        return queuedDepts.find((d) => norm(d.name) === nameLower);
    };

    const ctx: ValidationContext = {
        currentStructure,
        activeSections,
        queuedDepts,
        queuedGroups,
        queuedSections,
        deptNameById,
        findPortalDept,
        findQueuedDept,
    };

    const addMissing = (
        map: Map<string, { display: string; count: number }>,
        rawValue: string
    ) => {
        const clean = trimStr(rawValue);
        if (!clean) return;
        const key = clean.toLowerCase();
        const existing = map.get(key);
        if (existing) {
            existing.count += 1;
        } else {
            map.set(key, { display: clean, count: 1 });
        }
    };

    reviewItems.forEach((item, idx) => {
        if (item.action !== 'create' && item.action !== 'update') return;

        const actionType = `${item.type}:${item.action}`;
        const rules = ACTION_VALIDATION_SCHEMAS[actionType];
        if (!rules || rules.length === 0) return;

        const itemErrors: ValidationError[] = [];

        for (const rule of rules) {
            const outcome = rule.evaluate(item, ctx);
            if (outcome.isValid) continue;

            const currentVal = rule.getValue(item);
            const origKey = `${idx}::${rule.fieldKey}`;
            const err: ValidationError = {
                rowIndex: idx,
                recordLabel: item.name,
                actionType,
                field: rule.field,
                fieldKey: rule.fieldKey,
                value: currentVal,
                originalValue: originalValuesMap ? originalValuesMap[origKey] : undefined,
                validationKind: rule.validationKind,
                allowed: outcome.allowedOptions.map((o) => o.value),
                allowedOptions: outcome.allowedOptions,
                recommendedMatch: outcome.recommendedMatch,
                message: outcome.errorMessage,
            };

            itemErrors.push(err);
            errors.push(err);

            // Track legacy/quick-create aggregate counts
            const deptName = trimStr(item.updatePayload?.departmentName);
            const portalDept = findPortalDept(deptName, item.updatePayload?.departmentId as number | undefined);
            const queuedDept = !portalDept && item.action === 'create' ? findQueuedDept(deptName) : undefined;
            const resolvedDeptName = portalDept?.name || queuedDept?.name || deptName;

            if (rule.fieldKey === 'department') {
                addMissing(missingDepartments, currentVal);
            } else if (rule.fieldKey === 'employeeGroup') {
                addMissing(missingEmployeeGroups, currentVal);
            } else if (rule.fieldKey === 'section') {
                const secKey = `${norm(resolvedDeptName)}:::${norm(currentVal)}`;
                const existingMissing = missingSections.get(secKey);
                if (existingMissing) {
                    existingMissing.count += 1;
                } else {
                    missingSections.set(secKey, {
                        display: currentVal,
                        departmentName: resolvedDeptName,
                        count: 1,
                    });
                }
            } else if (rule.fieldKey === 'revenueUnit') {
                const revKey = `${norm(resolvedDeptName)}:::${norm(currentVal)}`;
                const existingMissing = missingRevenueUnits.get(revKey);
                if (existingMissing) {
                    existingMissing.count += 1;
                } else {
                    missingRevenueUnits.set(revKey, {
                        display: currentVal,
                        departmentName: resolvedDeptName,
                        count: 1,
                    });
                }
            }
        }

        if (itemErrors.length > 0) {
            errorsByIndex.set(idx, itemErrors);
        }
    });

    // Group matching errors by `${err.actionType}::${err.fieldKey}::${err.value}`
    const groupMap = new Map<string, ValidationError[]>();
    for (const err of errors) {
        const groupKey = `${err.actionType}::${err.fieldKey}::${err.value}`;
        const list = groupMap.get(groupKey);
        if (list) {
            list.push(err);
        } else {
            groupMap.set(groupKey, [err]);
        }
    }

    const groupedErrors: ErrorGroup[] = [];
    for (const [groupKey, errs] of groupMap.entries()) {
        const first = errs[0];
        // Intersect allowedOptions across rows in this group so any bulk fix is valid for every row in the group
        let commonOptions = first.allowedOptions;
        if (errs.length > 1) {
            for (let i = 1; i < errs.length; i++) {
                const nextSet = new Set(errs[i].allowedOptions.map((o) => o.value.toLowerCase()));
                commonOptions = commonOptions.filter((o) => nextSet.has(o.value.toLowerCase()));
            }
            if (commonOptions.length === 0) {
                // Fallback to union if rows in different departments had disjoint sections/revenue units
                const seenUnion = new Set<string>();
                commonOptions = [];
                for (const e of errs) {
                    for (const o of e.allowedOptions) {
                        const k = o.value.toLowerCase();
                        if (!seenUnion.has(k)) {
                            seenUnion.add(k);
                            commonOptions.push(o);
                        }
                    }
                }
            }
        }

        const allowed = commonOptions.map((o) => o.value);
        const commonSet = new Set(allowed.map((a) => a.toLowerCase()));
        const groupRec =
            first.recommendedMatch && commonSet.has(first.recommendedMatch.value.toLowerCase())
                ? first.recommendedMatch
                : getBestMatch(first.value, allowed);

        groupedErrors.push({
            groupKey,
            actionType: first.actionType,
            field: first.field,
            fieldKey: first.fieldKey,
            value: first.value,
            matchCount: errs.length,
            rowIndices: errs.map((e) => e.rowIndex),
            allowed,
            allowedOptions: commonOptions,
            recommendedMatch: groupRec,
            sampleMessage: first.message,
        });
    }

    groupedErrors.sort((a, b) => {
        if (b.matchCount !== a.matchCount) return b.matchCount - a.matchCount;
        return a.groupKey.localeCompare(b.groupKey);
    });

    return {
        errors,
        errorsByIndex,
        groupedErrors,
        errorItemCount: errorsByIndex.size,
        missingDepartments,
        missingEmployeeGroups,
        missingSections,
        missingRevenueUnits,
    };
};
