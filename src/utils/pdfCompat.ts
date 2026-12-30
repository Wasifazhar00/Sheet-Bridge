/**
 * Standards-compliant runtime polyfills for newer ES2024/ES2025 built-ins
 * required by pdfjs-dist v6 in older Chromium/Edge/Electron/Safari engines
 * (fixes errors like "a.toHex is not a function" and missing Map/Math helpers).
 */

type Uint8WithEs2025 = Uint8Array & {
  toHex?: () => string;
  toBase64?: () => string;
};

type Uint8CtorWithEs2025 = Uint8ArrayConstructor & {
  fromBase64?: (b64: string) => Uint8Array;
};

type PromiseCtorWithResolvers = PromiseConstructor & {
  withResolvers?: <T>() => {
    promise: Promise<T>;
    resolve: (value: T | PromiseLike<T>) => void;
    reject: (reason?: unknown) => void;
  };
};

type MathWithSumPrecise = Math & {
  sumPrecise?: (items: Iterable<number>) => number;
};

const HEX_TABLE: string[] = Array.from({ length: 256 }, (_, i) =>
  i.toString(16).padStart(2, "0")
);

export function ensurePdfRuntimeCompat(): void {
  const uint8Proto = Uint8Array.prototype as unknown as Uint8WithEs2025;
  if (typeof uint8Proto.toHex !== "function") {
    Object.defineProperty(Uint8Array.prototype, "toHex", {
      value: function toHex(this: Uint8Array): string {
        let out = "";
        for (let i = 0; i < this.length; i++) {
          out += HEX_TABLE[this[i]];
        }
        return out;
      },
      configurable: true,
      writable: true,
    });
  }

  if (typeof uint8Proto.toBase64 !== "function") {
    Object.defineProperty(Uint8Array.prototype, "toBase64", {
      value: function toBase64(this: Uint8Array): string {
        let binary = "";
        const chunk = 0x8000;
        for (let i = 0; i < this.length; i += chunk) {
          binary += String.fromCharCode(...this.subarray(i, i + chunk));
        }
        return btoa(binary);
      },
      configurable: true,
      writable: true,
    });
  }

  const uint8Ctor = Uint8Array as Uint8CtorWithEs2025;
  if (typeof uint8Ctor.fromBase64 !== "function") {
    Object.defineProperty(Uint8Array, "fromBase64", {
      value: function fromBase64(b64: string): Uint8Array {
        const cleaned = String(b64).replace(/\s+/g, "");
        const binary = atob(cleaned);
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) {
          bytes[i] = binary.charCodeAt(i);
        }
        return bytes;
      },
      configurable: true,
      writable: true,
    });
  }

  const mapProto = Map.prototype as unknown as {
    getOrInsert?: <K, V>(this: Map<K, V>, key: K, defaultValue: V) => V;
    getOrInsertComputed?: <K, V>(
      this: Map<K, V>,
      key: K,
      callbackfn: (key: K) => V
    ) => V;
  };
  if (typeof mapProto.getOrInsert !== "function") {
    Object.defineProperty(Map.prototype, "getOrInsert", {
      value: function getOrInsert<K, V>(
        this: Map<K, V>,
        key: K,
        defaultValue: V
      ): V {
        if (this.has(key)) return this.get(key) as V;
        this.set(key, defaultValue);
        return defaultValue;
      },
      configurable: true,
      writable: true,
    });
  }
  if (typeof mapProto.getOrInsertComputed !== "function") {
    Object.defineProperty(Map.prototype, "getOrInsertComputed", {
      value: function getOrInsertComputed<K, V>(
        this: Map<K, V>,
        key: K,
        callbackfn: (key: K) => V
      ): V {
        if (this.has(key)) return this.get(key) as V;
        const val = callbackfn(key);
        this.set(key, val);
        return val;
      },
      configurable: true,
      writable: true,
    });
  }

  const weakMapProto = WeakMap.prototype as unknown as {
    getOrInsert?: <K extends object, V>(
      this: WeakMap<K, V>,
      key: K,
      defaultValue: V
    ) => V;
    getOrInsertComputed?: <K extends object, V>(
      this: WeakMap<K, V>,
      key: K,
      callbackfn: (key: K) => V
    ) => V;
  };
  if (typeof weakMapProto.getOrInsert !== "function") {
    Object.defineProperty(WeakMap.prototype, "getOrInsert", {
      value: function getOrInsert<K extends object, V>(
        this: WeakMap<K, V>,
        key: K,
        defaultValue: V
      ): V {
        if (this.has(key)) return this.get(key) as V;
        this.set(key, defaultValue);
        return defaultValue;
      },
      configurable: true,
      writable: true,
    });
  }
  if (typeof weakMapProto.getOrInsertComputed !== "function") {
    Object.defineProperty(WeakMap.prototype, "getOrInsertComputed", {
      value: function getOrInsertComputed<K extends object, V>(
        this: WeakMap<K, V>,
        key: K,
        callbackfn: (key: K) => V
      ): V {
        if (this.has(key)) return this.get(key) as V;
        const val = callbackfn(key);
        this.set(key, val);
        return val;
      },
      configurable: true,
      writable: true,
    });
  }

  const promiseCtor = Promise as PromiseCtorWithResolvers;
  if (typeof promiseCtor.withResolvers !== "function") {
    Object.defineProperty(Promise, "withResolvers", {
      value: function withResolvers<T>() {
        let resolve!: (value: T | PromiseLike<T>) => void;
        let reject!: (reason?: unknown) => void;
        const promise = new Promise<T>((res, rej) => {
          resolve = res;
          reject = rej;
        });
        return { promise, resolve, reject };
      },
      configurable: true,
      writable: true,
    });
  }

  const mathObj = Math as MathWithSumPrecise;
  if (typeof mathObj.sumPrecise !== "function") {
    Object.defineProperty(Math, "sumPrecise", {
      value: function sumPrecise(items: Iterable<number>): number {
        let sum = 0;
        let comp = 0;
        for (const value of items) {
          const n = Number(value);
          if (Number.isNaN(n)) return NaN;
          if (!Number.isFinite(n)) return sum + n;
          const t = sum + n;
          if (Math.abs(sum) >= Math.abs(n)) {
            comp += sum - t + n;
          } else {
            comp += n - t + sum;
          }
          sum = t;
        }
        return sum + comp;
      },
      configurable: true,
      writable: true,
    });
  }
}

// Execute immediately on module load
ensurePdfRuntimeCompat();
