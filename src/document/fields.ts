import { OpenXmlElement } from "./dom";

export interface WmlInstructionText extends OpenXmlElement {
    text: string;
}

export interface WmlFieldChar extends OpenXmlElement {
    charType: 'begin' | 'end' | 'separate' | string;
    lock: boolean;
}

export interface WmlFieldSimple extends OpenXmlElement {
    instruction: string;
    lock: boolean;
    dirty: boolean;
}

export interface PageField {
    name: "PAGE" | "NUMPAGES";
    //number format of the field's own \* switch, as a w:pgNumType format
    format: string;
}

//PAGE and NUMPAGES only: PAGEREF, SECTIONPAGES and the rest keep their cached result
export function parsePageField(instruction: string): PageField {
    const name = /^\s*(PAGE|NUMPAGES)(?!\w)/i.exec(instruction ?? "")?.[1].toUpperCase();

    if (!name)
        return null;

    let format: string = null;

    for (const [, value] of instruction.matchAll(/\\\*\s*([a-z]+)/ig)) {
        const upper = value[0] == value[0].toUpperCase();

        switch (value.toLowerCase()) {
            case "arabic": format = "decimal"; break;
            case "roman": format = upper ? "upperRoman" : "lowerRoman"; break;
            case "alphabetic": format = upper ? "upperLetter" : "lowerLetter"; break;
        }
    }

    return { name: name as PageField["name"], format };
}

export function formatPageNumber(value: number, format?: string): string {
    switch (format) {
        case "upperRoman": return toRoman(value) ?? `${value}`;
        case "lowerRoman": return toRoman(value)?.toLowerCase() ?? `${value}`;
        case "upperLetter": return toLetters(value) ?? `${value}`;
        case "lowerLetter": return toLetters(value)?.toLowerCase() ?? `${value}`;
        case "decimalZero": return value >= 0 && value < 10 ? `0${value}` : `${value}`;
        case "numberInDash": return `- ${value} -`;
        default: return `${value}`;
    }
}

function toRoman(value: number): string {
    if (!(value >= 1 && value <= 3999))
        return null;

    const numerals: [number, string][] = [
        [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"],
        [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]
    ];

    let result = "";

    for (const [amount, numeral] of numerals) {
        while (value >= amount) {
            result += numeral;
            value -= amount;
        }
    }

    return result;
}

//A to Z, then AA, BB to ZZ, AAA and so on, as Word numbers pages
function toLetters(value: number): string {
    if (!(value >= 1))
        return null;

    return String.fromCharCode(65 + (value - 1) % 26).repeat(Math.floor((value - 1) / 26) + 1);
}
