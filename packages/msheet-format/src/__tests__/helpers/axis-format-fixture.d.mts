/** Node fixture IO stays outside the package's browser TypeScript environment. */
export const regeneratingAxisFixture: boolean;
export function readAxisFixture(): Promise<string>;
export function writeAxisFixture(text: string): Promise<void>;
