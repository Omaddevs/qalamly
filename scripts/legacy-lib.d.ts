// What src/legacy/polyfills.ts adds to Internet Explorer 11, for the ES5 type check of the Office
// 2016/2019 pane (scripts/build-legacy.mjs). Keep the two in step: what is declared here must be
// polyfilled there. With lib es5 + es2015.promise + es2015.collection, anything else newer (for…of
// over a Map, matchAll, Symbol, the u flag) is a type error and fails the build.

interface ObjectConstructor {
  assign<T extends {}, U>(target: T, source: U): T & U;
  assign<T extends {}, U, V>(target: T, source1: U, source2: V): T & U & V;
  assign(target: object, ...sources: any[]): any;
  values<T>(o: { [s: string]: T } | ArrayLike<T>): T[];
  values(o: {}): any[];
  entries<T>(o: { [s: string]: T } | ArrayLike<T>): [string, T][];
  entries(o: {}): [string, any][];
  fromEntries<T = any>(entries: ReadonlyArray<readonly [PropertyKey, T]>): { [k: string]: T };
}

interface NumberConstructor {
  isFinite(number: unknown): boolean;
  isNaN(number: unknown): boolean;
  isInteger(number: unknown): boolean;
}

interface Math {
  trunc(x: number): number;
  sign(x: number): number;
}

interface ArrayConstructor {
  from<T>(arrayLike: ArrayLike<T>): T[];
  from<T, U>(arrayLike: ArrayLike<T>, mapfn: (v: T, k: number) => U): U[];
  of<T>(...items: T[]): T[];
}

interface ReadonlyArray<T> {
  find<S extends T>(predicate: (value: T, index: number, obj: readonly T[]) => value is S, thisArg?: any): S | undefined;
  find(predicate: (value: T, index: number, obj: readonly T[]) => unknown, thisArg?: any): T | undefined;
  findIndex(predicate: (value: T, index: number, obj: readonly T[]) => unknown, thisArg?: any): number;
  findLast(predicate: (value: T, index: number, obj: readonly T[]) => unknown): T | undefined;
  includes(searchElement: T, fromIndex?: number): boolean;
  flatMap<U>(callback: (value: T, index: number, array: T[]) => U | ReadonlyArray<U>, thisArg?: any): U[];
  flat<U>(this: ReadonlyArray<U | ReadonlyArray<U>>, depth?: 1): U[];
  at(index: number): T | undefined;
}

interface Array<T> {
  find<S extends T>(predicate: (value: T, index: number, obj: T[]) => value is S, thisArg?: any): S | undefined;
  find(predicate: (value: T, index: number, obj: T[]) => unknown, thisArg?: any): T | undefined;
  findIndex(predicate: (value: T, index: number, obj: T[]) => unknown, thisArg?: any): number;
  findLast(predicate: (value: T, index: number, obj: T[]) => unknown): T | undefined;
  includes(searchElement: T, fromIndex?: number): boolean;
  fill(value: T, start?: number, end?: number): this;
  flatMap<U>(callback: (value: T, index: number, array: T[]) => U | ReadonlyArray<U>, thisArg?: any): U[];
  flat<U>(this: Array<U | ReadonlyArray<U>>, depth?: 1): U[];
  at(index: number): T | undefined;
}

interface String {
  includes(searchString: string, position?: number): boolean;
  startsWith(searchString: string, position?: number): boolean;
  endsWith(searchString: string, endPosition?: number): boolean;
  repeat(count: number): string;
  padStart(maxLength: number, fillString?: string): string;
  padEnd(maxLength: number, fillString?: string): string;
  trimStart(): string;
  trimEnd(): string;
  at(index: number): string | undefined;
}

interface Promise<T> {
  finally(onfinally?: (() => void) | undefined | null): Promise<T>;
}
