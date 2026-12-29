declare const __APP_VERSION__: string | undefined;

export const APP_VERSION: string =
  typeof __APP_VERSION__ === "string" && __APP_VERSION__.trim()
    ? __APP_VERSION__.trim()
    : "2.1.4";

export const PORTABLE_EXE_NAME = `SheetBridge-Portable-${APP_VERSION}-x64.exe`;
