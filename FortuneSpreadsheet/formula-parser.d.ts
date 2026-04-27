declare module "@fortune-sheet/formula-parser" {
    export const ERROR: string;
    export const ERROR_DIV_ZERO: string;
    export const ERROR_NAME: string;
    export const ERROR_NOT_AVAILABLE: string;
    export const ERROR_NULL: string;
    export const ERROR_NUM: string;
    export const ERROR_REF: string;
    export const ERROR_VALUE: string;
    export class Parser {
        constructor();
        setFunction(name: string, fn: (params: unknown[]) => unknown): void;
        getFunction(name: string): ((params: unknown[]) => unknown) | undefined;
        setVariable(name: string, value: unknown): void;
        on(event: string, handler: (...args: unknown[]) => void): void;
        parse(expr: string): { result: unknown; error: string | null };
    }
}
