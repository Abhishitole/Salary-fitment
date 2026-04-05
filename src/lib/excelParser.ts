import * as xlsx from 'xlsx';

export interface Component {
    id: string;
    name: string;
    value: number;
    originalFormula: string | null;
    customFormula: string;
    sortOrder: number | null;
    displayOrder: number | null;
    dependencies: string[];
}

// Helper functions for formula parsing
function expandRanges(formula: string): string {
    return formula.replace(/(\$?[A-Z]+\$?[0-9]+):(\$?[A-Z]+\$?[0-9]+)/g, (match, start, end) => {
        try {
            const startCell = xlsx.utils.decode_cell(start.replace(/\$/g, ''));
            const endCell = xlsx.utils.decode_cell(end.replace(/\$/g, ''));
            
            const cells = [];
            for (let r = startCell.r; r <= endCell.r; r++) {
                for (let c = startCell.c; c <= endCell.c; c++) {
                    cells.push(xlsx.utils.encode_cell({ r, c }));
                }
            }
            return cells.join(',');
        } catch (e) {
            return match;
        }
    });
}

function convertSum(str: string): string {
    let res = str;
    let sumIndex = res.indexOf('SUM(');
    let safety = 0;
    while (sumIndex !== -1 && safety < 100) {
        safety++;
        let openParens = 1;
        let i = sumIndex + 4;
        let args = [];
        let currentArg = '';

        while (i < res.length && openParens > 0) {
            let char = res[i];
            if (char === '(') {
                openParens++;
                currentArg += char;
            } else if (char === ')') {
                openParens--;
                if (openParens > 0) currentArg += char;
            } else if (char === ',' && openParens === 1) {
                args.push(currentArg);
                currentArg = '';
            } else {
                currentArg += char;
            }
            i++;
        }
        if (currentArg) args.push(currentArg);

        let replacement = `(${args.map(a => a.trim()).join(' + ')})`;
        res = res.substring(0, sumIndex) + replacement + res.substring(i);
        sumIndex = res.indexOf('SUM(');
    }
    return res;
}

function convertPercentages(str: string): string {
    let res = str;
    // Convert patterns like "* 30%" to "/ 100 * 30"
    res = res.replace(/\*\s*(\d+(?:\.\d+)?)%/g, ' / 100 * $1');
    // Convert patterns like "30% *" to "30 / 100 *"
    res = res.replace(/(\d+(?:\.\d+)?)%\s*\*/g, '$1 / 100 *');
    // Catch any remaining percentages, e.g., "30%" -> "(30 / 100)"
    res = res.replace(/(\d+(?:\.\d+)?)%/g, '($1 / 100)');
    return res;
}

function convertExcelFormulaToCustom(formula: string, cellToName: Record<string, string>, sheet: xlsx.WorkSheet): string {
    if (!formula) return '';
    let f = formula.startsWith('=') ? formula.substring(1) : formula;

    // Expand ranges like B2:B5 to B2,B3,B4,B5
    f = expandRanges(f);

    // Replace cell references (e.g., B2, $B$2) with component names
    f = f.replace(/\$?[A-Z]+\$?[0-9]+/g, (match) => {
        const cleanMatch = match.replace(/\$/g, '');
        if (cellToName[cleanMatch]) {
            return cellToName[cleanMatch];
        } else {
            const cell = sheet[cleanMatch];
            if (cell && cell.v !== undefined) {
                if (typeof cell.v === 'string') {
                    return `"${cell.v}"`;
                }
                return cell.v.toString();
            }
            return '0';
        }
    });

    // Convert percentages (e.g. * 30% -> / 100 * 30)
    f = convertPercentages(f);

    // Convert IF statements to CASE WHEN
    f = convertIfs(f);
    
    // Convert SUM(a,b,c) to (a + b + c)
    f = convertSum(f);
    
    return f;
}

function convertIfs(str: string): string {
    let res = str;
    let ifIndex = res.indexOf('IF(');
    let safety = 0;
    while (ifIndex !== -1 && safety < 100) {
        safety++;
        let openParens = 1;
        let i = ifIndex + 3;
        let args = [];
        let currentArg = '';

        while (i < res.length && openParens > 0) {
            let char = res[i];
            if (char === '(') {
                openParens++;
                currentArg += char;
            } else if (char === ')') {
                openParens--;
                if (openParens > 0) currentArg += char;
            } else if (char === ',' && openParens === 1) {
                args.push(currentArg);
                currentArg = '';
            } else {
                currentArg += char;
            }
            i++;
        }
        if (currentArg) args.push(currentArg);

        if (args.length >= 3) {
            let cond = args[0].trim();
            let trueVal = args[1].trim();
            let falseVal = args[2].trim();
            let replacement = `CASE WHEN ${cond} THEN ${trueVal} ELSE ${falseVal} END`;
            res = res.substring(0, ifIndex) + replacement + res.substring(i);
        } else {
            break;
        }
        ifIndex = res.indexOf('IF(');
    }
    return res;
}

function getDependencies(formula: string, cellToName: Record<string, string>): string[] {
    const deps = new Set<string>();
    const expanded = expandRanges(formula);
    const regex = /\$?[A-Z]+\$?[0-9]+/g;
    let match;
    while ((match = regex.exec(expanded)) !== null) {
        const cleanMatch = match[0].replace(/\$/g, '');
        if (cellToName[cleanMatch]) {
            deps.add(cellToName[cleanMatch]);
        }
    }
    return Array.from(deps);
}

function calculateSortOrders(components: any[]) {
    let order = 5;
    let sorted: string[] = [];
    let visited = new Set<string>();
    let visiting = new Set<string>();

    const firstBaseComp = components.find(c => c.dependencies.length === 0);

    function visit(compName: string) {
        if (visited.has(compName)) return;
        if (visiting.has(compName)) {
            throw new Error(`Circular dependency detected involving component: ${compName}. Calculations must follow a logical sort order.`);
        }
        visiting.add(compName);

        let comp = components.find(c => c.name === compName);
        if (comp && comp.dependencies.length > 0) {
            comp.dependencies.forEach((dep: string) => visit(dep));
        }

        visiting.delete(compName);
        visited.add(compName);
        
        // Add to sorted if it's NOT the first base component
        let c = components.find(c => c.name === compName);
        if (c && (!firstBaseComp || c.name !== firstBaseComp.name)) {
            sorted.push(compName);
        }
    }

    // Visit base components first to ensure they get lower sort orders
    components.filter(c => c.dependencies.length === 0).forEach(c => visit(c.name));
    // Then visit the rest
    components.forEach(c => visit(c.name));

    let sortOrders: Record<string, number> = {};
    sorted.forEach(name => {
        sortOrders[name] = order;
        order += 5;
    });

    return sortOrders;
}

export async function processExcelFile(file: File): Promise<Component[]> {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target?.result as ArrayBuffer);
                const workbook = xlsx.read(data, { type: 'array', cellFormula: true });
                const sheetName = workbook.SheetNames[0];
                const sheet = workbook.Sheets[sheetName];

                const range = xlsx.utils.decode_range(sheet['!ref'] || 'A1:B100');
                const components: any[] = [];
                const cellToName: Record<string, string> = {};

                // First pass: map cell addresses to component names (assuming Col A is Name)
                for (let R = range.s.r; R <= range.e.r; ++R) {
                    const nameCell = sheet[xlsx.utils.encode_cell({ c: 0, r: R })];
                    if (nameCell && nameCell.v) {
                        const name = nameCell.v.toString().trim();
                        const cellRef = xlsx.utils.encode_cell({ c: 1, r: R }); // The value/formula is in Col B
                        cellToName[cellRef] = name;
                    }
                }

                // Second pass: extract values and formulas
                for (let R = range.s.r; R <= range.e.r; ++R) {
                    const nameCell = sheet[xlsx.utils.encode_cell({ c: 0, r: R })];
                    const valCell = sheet[xlsx.utils.encode_cell({ c: 1, r: R })];

                    if (nameCell && nameCell.v) {
                        const name = nameCell.v.toString().trim();
                        const cellRef = xlsx.utils.encode_cell({ c: 1, r: R });

                        let formula = valCell ? valCell.f : null;
                        let value = valCell ? valCell.v : 0;

                        components.push({
                            id: cellRef,
                            name,
                            originalFormula: formula ? `=${formula}` : null,
                            value: typeof value === 'number' ? value : 0,
                            displayOrder: components.length + 1
                        });
                    }
                }

                // Convert formulas to custom syntax and find dependencies
                components.forEach(comp => {
                    if (comp.originalFormula) {
                        comp.customFormula = convertExcelFormulaToCustom(comp.originalFormula, cellToName, sheet);
                        comp.dependencies = getDependencies(comp.originalFormula, cellToName);
                    } else {
                        comp.customFormula = '';
                        comp.dependencies = [];
                    }
                });

                if (components.length === 0) {
                    throw new Error('Invalid Excel file format. Column A must contain Component Names and Column B must contain Values or Formulas.');
                }

                // Calculate sort orders based on dependencies
                const firstBaseComp = components.find(c => c.dependencies.length === 0);
                const sortOrders = calculateSortOrders(components);
                
                let currentDisplayOrder = 1;
                components.forEach(comp => {
                    if (firstBaseComp && comp.name === firstBaseComp.name) {
                        comp.sortOrder = null;
                        comp.displayOrder = null;
                    } else {
                        comp.sortOrder = sortOrders[comp.name] || null;
                        comp.displayOrder = currentDisplayOrder++;
                    }
                });

                resolve(components);
            } catch (error) {
                reject(error instanceof Error ? error : new Error('Failed to process Excel file'));
            }
        };

        reader.onerror = () => {
            reject(new Error('Failed to read file'));
        };

        reader.readAsArrayBuffer(file);
    });
}
