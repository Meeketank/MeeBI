// Passwords of encrypted workbooks, kept in this tab's memory only while the workbook is in use, so
// an encrypted workbook on Google Drive can save and pick up others' edits without asking for its
// password on every save. Never written to storage. Cleared when the device locks.

import { forgetSealKeys } from './seal';

const passwords = new Map<string, string>();

/** Remember the password an encrypted workbook was opened or saved with (this tab, this visit). */
export function rememberFilePassword(wbId: string, password: string) { if (password) passwords.set(wbId, password); }

/** The password this workbook was opened or saved with in this tab, if any. */
export const filePassword = (wbId: string) => passwords.get(wbId);

export function forgetFilePassword(wbId: string) { passwords.delete(wbId); }

/** Forget every file password and the keys made from them (the device locked). */
export function forgetFilePasswords() { passwords.clear(); forgetSealKeys(); }
