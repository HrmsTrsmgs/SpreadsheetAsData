interface Cell {
    readonly value: number;
}

interface Worksheet {
    cell(address: string): Cell;
}

interface Workbook {
    sheet(name: string): Worksheet;
}

export async function openWorkbook(_bytes: Uint8Array): Promise<Workbook> {
    throw new Error("Workbook opening is not implemented");
}
