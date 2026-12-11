export type MappingAppMode = 'import' | 'update' | 'delete';

export type MappingFieldKey =
    | 'deptColumn'
    | 'deptUpdateNameColumn'
    | 'deptNumberColumn'
    | 'groupColumn'
    | 'wageTypeColumn'
    | 'rateColumn'
    | 'salaryCodeColumn'
    | 'salaryCode2Column'
    | 'sectionNameColumn'
    | 'sectionDeptColumn'
    | 'sectionColorColumn'
    | 'sectionUpdateNameColumn'
    | 'posNameColumn'
    | 'posUpdateNameColumn'
    | 'posDeptColumn'
    | 'posSectionColumn'
    | 'posGroupColumn'
    | 'posColorColumn'
    | 'posValidFromColumn'
    | 'posValidToColumn'
    | 'posSkillsColumn'
    | 'posPayrollColumn'
    | 'posRevenueUnitColumn'
    | 'skillNameColumn'
    | 'skillDescColumn';

export type ColumnMappingResult = Record<MappingFieldKey, string>;

interface ParsedHeader {
    original: string;
    index: number;
    rawClean: string;
    normClean: string;
    tokenClean: string;
    isPositionScoped: boolean;
    isSectionScoped: boolean;
    isUpdateScoped: boolean;
}

const ALL_FIELDS: MappingFieldKey[] = [
    'deptColumn',
    'deptUpdateNameColumn',
    'deptNumberColumn',
    'groupColumn',
    'wageTypeColumn',
    'rateColumn',
    'salaryCodeColumn',
    'salaryCode2Column',
    'sectionNameColumn',
    'sectionDeptColumn',
    'sectionColorColumn',
    'sectionUpdateNameColumn',
    'posNameColumn',
    'posUpdateNameColumn',
    'posDeptColumn',
    'posSectionColumn',
    'posGroupColumn',
    'posColorColumn',
    'posValidFromColumn',
    'posValidToColumn',
    'posSkillsColumn',
    'posPayrollColumn',
    'posRevenueUnitColumn',
    'skillNameColumn',
    'skillDescColumn',
];

const parseHeader = (header: string, index: number): ParsedHeader => {
    const rawClean = header.trim().toLowerCase().replace(/\s+/g, ' ');
    const normClean = rawClean
        .replace(/\s*\((optional|opt|match by|to delete)\)\s*/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
    const tokenClean = normClean
        .replace(/[:\-_/.,]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

    return {
        original: header,
        index,
        rawClean,
        normClean,
        tokenClean,
        isPositionScoped: /\b(position|positions|pos)\b/.test(tokenClean),
        isSectionScoped: /\b(section|sections)\b/.test(tokenClean),
        isUpdateScoped: /\b(update|new)\b/.test(tokenClean),
    };
};

const isFieldEnabledForMode = (field: MappingFieldKey, mode: MappingAppMode): boolean => {
    if (mode === 'delete') {
        return (
            field === 'deptColumn' ||
            field === 'groupColumn' ||
            field === 'sectionNameColumn' ||
            field === 'sectionDeptColumn' ||
            field === 'posNameColumn' ||
            field === 'posDeptColumn' ||
            field === 'posGroupColumn'
        );
    }

    if (mode === 'import') {
        if (field === 'sectionUpdateNameColumn' || field === 'posUpdateNameColumn') {
            return false;
        }
    }

    return true;
};

const scoreExact = (
    h: ParsedHeader,
    exactNorms: [string, number][],
    exactTokens: [string, number][] = []
): number => {
    for (const [pattern, score] of exactNorms) {
        if (h.rawClean === pattern || h.normClean === pattern) {
            return score;
        }
    }
    for (const [pattern, score] of exactTokens) {
        if (h.tokenClean === pattern) {
            return score;
        }
    }
    return 0;
};

const scoreFieldHeader = (field: MappingFieldKey, h: ParsedHeader): number => {
    const { rawClean, normClean, tokenClean, isPositionScoped, isSectionScoped, isUpdateScoped } = h;

    switch (field) {
        case 'deptColumn': {
            if (isPositionScoped || isSectionScoped || isUpdateScoped) return 0;
            if (/\b(number|num|no|id|code)\b/.test(tokenClean) || rawClean.includes('#')) return 0;

            const exact = scoreExact(
                h,
                [
                    ['departments', 100],
                    ['department', 99],
                    ['department name', 98],
                    ['dept', 96],
                    ['dept name', 96],
                    ['current department', 95],
                    ['current department name', 95],
                    ['afdeling', 94],
                ],
                [
                    ['departments', 95],
                    ['department', 94],
                    ['department name', 93],
                    ['dept', 91],
                    ['dept name', 91],
                ]
            );
            return exact;
        }

        case 'deptUpdateNameColumn': {
            if (isPositionScoped || isSectionScoped) return 0;
            if (/\b(number|num|no|code)\b/.test(tokenClean)) return 0;

            const exact = scoreExact(
                h,
                [
                    ['update - department name', 100],
                    ['update department name', 99],
                    ['new department name', 98],
                    ['update - dept name', 97],
                    ['update dept name', 96],
                    ['new dept name', 95],
                    ['update - department', 94],
                    ['new department', 93],
                ],
                [
                    ['update department name', 96],
                    ['new department name', 95],
                    ['update dept name', 94],
                    ['new dept name', 93],
                    ['update department', 91],
                    ['new department', 90],
                ]
            );
            if (exact > 0) return exact;

            if (
                isUpdateScoped &&
                (/\bdepartment\b/.test(tokenClean) || /\bdept\b/.test(tokenClean))
            ) {
                return 80;
            }
            return 0;
        }

        case 'deptNumberColumn': {
            if (isPositionScoped || isSectionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['department number', 100],
                    ['dept number', 99],
                    ['update - department number', 98],
                    ['update department number', 97],
                    ['update - dept number', 96],
                    ['update dept number', 95],
                ],
                [
                    ['department number', 96],
                    ['dept number', 95],
                    ['department no', 93],
                    ['dept no', 92],
                    ['department #', 91],
                    ['dept #', 90],
                ]
            );
            if (exact > 0) return exact;

            if (
                rawClean.includes('department number') ||
                rawClean.includes('dept number')
            ) {
                return 84;
            }
            return 0;
        }

        case 'groupColumn': {
            if (isPositionScoped || isSectionScoped || isUpdateScoped) return 0;
            if (/\b(wage|rate|salary|code)\b/.test(tokenClean)) return 0;

            const exact = scoreExact(
                h,
                [
                    ['employee groups', 100],
                    ['employee group', 99],
                    ['employee group name', 97],
                    ['role', 92],
                    ['stilling', 92],
                    ['groups', 82],
                    ['group', 81],
                    ['group name', 80],
                ],
                [
                    ['employee groups', 96],
                    ['employee group', 95],
                    ['employee group name', 94],
                    ['groups', 78],
                    ['group', 77],
                ]
            );
            if (exact > 0) return exact;

            if (normClean.includes('employee group')) {
                return 72;
            }
            return 0;
        }

        case 'wageTypeColumn': {
            if (isPositionScoped || isSectionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['group: default wage type (hourlyrate/shiftrate)', 100],
                    ['default wage type (hourlyrate/shiftrate)', 99],
                    ['group: default wage type', 98],
                    ['default wage type', 97],
                    ['wage type', 96],
                ],
                [
                    ['group default wage type', 95],
                    ['default wage type', 94],
                    ['wage type', 93],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('default wage type') || rawClean.includes('wage type')) {
                return 84;
            }
            return 0;
        }

        case 'rateColumn': {
            if (isPositionScoped || isSectionScoped) return 0;
            if (rawClean.includes('wage type')) return 0;

            const exact = scoreExact(
                h,
                [
                    ['group: default rate', 100],
                    ['default rate', 98],
                    ['rate', 95],
                    ['hourly rate', 95],
                    ['shift rate', 95],
                ],
                [
                    ['group default rate', 96],
                    ['default rate', 95],
                    ['hourly rate', 92],
                    ['shift rate', 92],
                    ['rate', 90],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('default rate')) {
                return 82;
            }
            return 0;
        }

        case 'salaryCodeColumn': {
            if (isPositionScoped || isSectionScoped) return 0;
            if (rawClean.includes('2')) return 0;

            const exact = scoreExact(
                h,
                [
                    ['group: salary code', 100],
                    ['salary code', 98],
                    ['salarycode', 97],
                ],
                [
                    ['group salary code', 96],
                    ['salary code', 95],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('salary code') || rawClean.includes('salarycode')) {
                return 84;
            }
            return 0;
        }

        case 'salaryCode2Column': {
            if (isPositionScoped || isSectionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['group: salary code 2 (needs activation)', 100],
                    ['group: salary code 2', 99],
                    ['salary code 2', 98],
                    ['salarycode 2', 97],
                ],
                [
                    ['group salary code 2', 96],
                    ['salary code 2', 95],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('salary code 2') || rawClean.includes('salarycode 2')) {
                return 85;
            }
            return 0;
        }

        case 'sectionNameColumn': {
            if (isPositionScoped || isUpdateScoped) return 0;
            if (/\b(department|dept|color|colour)\b/.test(tokenClean)) return 0;

            const exact = scoreExact(
                h,
                [
                    ['section: name', 100],
                    ['section name', 99],
                    ['sections', 97],
                    ['section', 97],
                ],
                [
                    ['section name', 96],
                    ['sections', 94],
                    ['section', 94],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('section: name')) {
                return 84;
            }
            return 0;
        }

        case 'sectionDeptColumn': {
            if (isPositionScoped || isUpdateScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['section: department', 100],
                    ['section department', 99],
                    ['section: dept', 98],
                    ['section dept', 97],
                ],
                [
                    ['section department', 96],
                    ['section dept', 95],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('section: department') || rawClean.includes('section: dept')) {
                return 85;
            }
            return 0;
        }

        case 'sectionColorColumn': {
            if (isPositionScoped || isUpdateScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['section: color hex #', 100],
                    ['section: color', 99],
                    ['section color hex #', 98],
                    ['section color hex', 97],
                    ['section color', 96],
                ],
                [
                    ['section color hex #', 96],
                    ['section color hex', 95],
                    ['section color', 94],
                ]
            );
            if (exact > 0) return exact;

            if (
                rawClean.includes('section: color') ||
                rawClean.includes('section color')
            ) {
                return 84;
            }
            return 0;
        }

        case 'sectionUpdateNameColumn': {
            if (isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['update - section name', 100],
                    ['update section name', 99],
                    ['new section name', 98],
                    ['update - section', 97],
                    ['new section', 96],
                ],
                [
                    ['update section name', 96],
                    ['new section name', 95],
                    ['update section', 93],
                    ['new section', 92],
                ]
            );
            if (exact > 0) return exact;

            if (isUpdateScoped && isSectionScoped) {
                return 82;
            }
            return 0;
        }

        case 'posNameColumn': {
            if (isUpdateScoped) return 0;
            if (
                /\b(department|dept|section|group|color|colour|valid|skill|skills|payroll|affect|affectrevenue|revenue|rev)\b/.test(
                    tokenClean
                )
            ) {
                return 0;
            }

            const exact = scoreExact(
                h,
                [
                    ['position: name', 100],
                    ['positions', 99],
                    ['position name', 98],
                    ['position', 97],
                    ['pos. name', 96],
                    ['pos name', 96],
                ],
                [
                    ['position name', 96],
                    ['positions', 95],
                    ['position', 94],
                    ['pos name', 93],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('position: name')) {
                return 84;
            }
            return 0;
        }

        case 'posUpdateNameColumn': {
            const exact = scoreExact(
                h,
                [
                    ['update - position name', 100],
                    ['update position name', 99],
                    ['new position name', 98],
                    ['update - pos name', 97],
                    ['update pos name', 96],
                    ['new pos name', 95],
                    ['update - position', 94],
                    ['new position', 93],
                ],
                [
                    ['update position name', 96],
                    ['new position name', 95],
                    ['update pos name', 94],
                    ['new pos name', 93],
                    ['update position', 91],
                    ['new position', 90],
                ]
            );
            if (exact > 0) return exact;

            if (isUpdateScoped && isPositionScoped) {
                return 82;
            }
            return 0;
        }

        case 'posDeptColumn': {
            if (!isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['position: department', 100],
                    ['position department', 99],
                    ['position: dept', 98],
                    ['position dept', 97],
                    ['pos. dept', 96],
                    ['pos dept', 95],
                ],
                [
                    ['position department', 96],
                    ['position dept', 95],
                    ['pos department', 94],
                    ['pos dept', 93],
                ]
            );
            if (exact > 0) return exact;

            if (/\b(department|dept)\b/.test(tokenClean)) {
                return 85;
            }
            return 0;
        }

        case 'posSectionColumn': {
            if (!isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['position: section', 100],
                    ['position section', 99],
                    ['pos. section', 98],
                    ['pos section', 97],
                ],
                [
                    ['position section', 96],
                    ['pos section', 94],
                ]
            );
            if (exact > 0) return exact;

            if (isSectionScoped) {
                return 85;
            }
            return 0;
        }

        case 'posGroupColumn': {
            if (!isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['position: employee group', 100],
                    ['position employee group', 99],
                    ['position: group', 97],
                    ['position group', 96],
                    ['pos. employee group', 96],
                    ['pos employee group', 95],
                    ['pos. group', 95],
                    ['pos group', 94],
                ],
                [
                    ['position employee group', 97],
                    ['position group', 95],
                    ['pos employee group', 94],
                    ['pos group', 93],
                ]
            );
            if (exact > 0) return exact;

            if (/\b(employee group|group|groups)\b/.test(tokenClean)) {
                return 86;
            }
            return 0;
        }

        case 'posColorColumn': {
            if (!isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['position: color hex #', 100],
                    ['position: color', 99],
                    ['position color hex #', 98],
                    ['position color hex', 97],
                    ['position color', 96],
                    ['pos. color', 96],
                    ['pos color', 95],
                ],
                [
                    ['position color hex #', 96],
                    ['position color hex', 95],
                    ['position color', 94],
                    ['pos color', 93],
                ]
            );
            if (exact > 0) return exact;

            if (/\b(color|colour)\b/.test(tokenClean)) {
                return 85;
            }
            return 0;
        }

        case 'posValidFromColumn': {
            const exact = scoreExact(
                h,
                [
                    ['position: valid from', 100],
                    ['position valid from', 99],
                    ['pos. valid from', 98],
                    ['pos valid from', 97],
                    ['valid from', 72],
                ],
                [
                    ['position valid from', 96],
                    ['pos valid from', 95],
                    ['valid from', 70],
                ]
            );
            if (exact > 0) return exact;

            if (isPositionScoped && tokenClean.includes('valid from')) {
                return 85;
            }
            return 0;
        }

        case 'posValidToColumn': {
            const exact = scoreExact(
                h,
                [
                    ['position: valid to', 100],
                    ['position valid to', 99],
                    ['pos. valid to', 98],
                    ['pos valid to', 97],
                    ['valid to', 72],
                ],
                [
                    ['position valid to', 96],
                    ['pos valid to', 95],
                    ['valid to', 70],
                ]
            );
            if (exact > 0) return exact;

            if (isPositionScoped && tokenClean.includes('valid to')) {
                return 85;
            }
            return 0;
        }

        case 'posSkillsColumn': {
            if (!isPositionScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['position: skills', 100],
                    ['position skills', 99],
                    ['position: skill', 98],
                    ['position skill', 97],
                    ['pos. skills', 97],
                    ['pos skills', 96],
                ],
                [
                    ['position skills', 96],
                    ['position skill', 95],
                    ['pos skills', 94],
                    ['pos skill', 93],
                ]
            );
            if (exact > 0) return exact;

            if (/\b(skill|skills)\b/.test(tokenClean)) {
                return 85;
            }
            return 0;
        }

        case 'posPayrollColumn': {
            const exact = scoreExact(
                h,
                [
                    ['position: include in payroll % - true/false', 100],
                    ['position: include in payroll', 99],
                    ['include in payroll', 97],
                    ['affect revenue', 96],
                    ['affectrevenue', 96],
                    ['pos. in payroll', 96],
                    ['pos payroll', 95],
                ],
                [
                    ['position include in payroll', 96],
                    ['include in payroll', 94],
                    ['affect revenue', 93],
                    ['pos in payroll', 93],
                    ['pos payroll', 92],
                ]
            );
            if (exact > 0) return exact;

            if (
                rawClean.includes('include in payroll') ||
                rawClean.includes('affect revenue') ||
                rawClean.includes('affectrevenue') ||
                rawClean.includes('pos. in payroll') ||
                rawClean.includes('pos payroll')
            ) {
                return 84;
            }
            return 0;
        }

        case 'posRevenueUnitColumn': {
            const exact = scoreExact(
                h,
                [
                    ['position: revenue unit', 100],
                    ['position revenue unit', 99],
                    ['pos. revenue unit', 98],
                    ['pos revenue unit', 97],
                    ['pos. rev unit', 97],
                    ['pos rev unit', 96],
                    ['revenue unit', 72],
                    ['rev unit', 70],
                ],
                [
                    ['position revenue unit', 96],
                    ['pos revenue unit', 95],
                    ['pos rev unit', 94],
                    ['revenue unit', 70],
                    ['rev unit', 68],
                ]
            );
            if (exact > 0) return exact;

            if (
                isPositionScoped &&
                (tokenClean.includes('revenue unit') || tokenClean.includes('rev unit'))
            ) {
                return 85;
            }
            return 0;
        }

        case 'skillNameColumn': {
            if (isPositionScoped || isSectionScoped || isUpdateScoped) return 0;
            if (/\b(description|desc)\b/.test(tokenClean)) return 0;

            const exact = scoreExact(
                h,
                [
                    ['skill: name', 100],
                    ['skills', 99],
                    ['skill name', 98],
                    ['skill', 97],
                ],
                [
                    ['skill name', 96],
                    ['skills', 95],
                    ['skill', 94],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('skill: name')) {
                return 84;
            }
            return 0;
        }

        case 'skillDescColumn': {
            if (isPositionScoped || isSectionScoped || isUpdateScoped) return 0;

            const exact = scoreExact(
                h,
                [
                    ['skill: description', 100],
                    ['skill description', 99],
                    ['skill desc', 98],
                    ['description', 70],
                ],
                [
                    ['skill description', 96],
                    ['skill desc', 95],
                    ['description', 68],
                ]
            );
            if (exact > 0) return exact;

            if (rawClean.includes('skill: description') || rawClean.includes('skill description')) {
                return 85;
            }
            return 0;
        }
    }
};

/**
 * Automaps uploaded spreadsheet column headers to application fields using
 * closeness scoring and strict one-to-one assignment.
 *
 * Each uploaded column header can be automatically assigned to at most one
 * field (its closest match). Manual mapping in the UI remains unrestricted.
 */
export const autoMapColumns = (
    headers: string[],
    mode: MappingAppMode = 'import'
): ColumnMappingResult => {
    const result = ALL_FIELDS.reduce((acc, key) => {
        acc[key] = '';
        return acc;
    }, {} as ColumnMappingResult);

    const parsedHeaders = headers
        .map((h, idx) => parseHeader(h, idx))
        .filter((h) => h.rawClean.length > 0);

    const enabledFields = ALL_FIELDS.filter((field) => isFieldEnabledForMode(field, mode));

    interface CandidateMatch {
        field: MappingFieldKey;
        fieldOrder: number;
        header: ParsedHeader;
        score: number;
    }

    const candidates: CandidateMatch[] = [];

    enabledFields.forEach((field, fieldOrder) => {
        for (const header of parsedHeaders) {
            const score = scoreFieldHeader(field, header);
            if (score > 0) {
                candidates.push({ field, fieldOrder, header, score });
            }
        }
    });

    // Closest match first; break ties deterministically by field order, then header order
    candidates.sort((a, b) => {
        if (b.score !== a.score) return b.score - a.score;
        if (a.fieldOrder !== b.fieldOrder) return a.fieldOrder - b.fieldOrder;
        return a.header.index - b.header.index;
    });

    const assignedFields = new Set<MappingFieldKey>();
    const usedHeaders = new Set<string>();

    for (const candidate of candidates) {
        if (assignedFields.has(candidate.field)) continue;
        if (usedHeaders.has(candidate.header.original)) continue;

        result[candidate.field] = candidate.header.original;
        assignedFields.add(candidate.field);
        usedHeaders.add(candidate.header.original);
    }

    return result;
};
