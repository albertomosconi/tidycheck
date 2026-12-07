/**
 * Translatable messages. The core never builds user-facing sentences: it returns a message key with
 * its values, and the task pane renders it in the user's language (src/i18n/index.ts). Issue ids are
 * computed from the English rendering, so they don't depend on the language.
 */
import type { Dict } from "./en";

export interface Msg {
  key: string;
  params?: Record<string, MsgParam>;
}

export type MsgParam = string | number | boolean | undefined | Msg | (string | Msg)[];

type Messages = Dict["msg"];
export type MsgKey = keyof Messages;

/** A message's parameters as `msg()` takes them: text parameters may also be messages (rendered first). */
type Input<P> = {
  [K in keyof P]: string extends P[K]
    ? P[K] | Msg
    : string[] extends P[K]
      ? (string | Msg)[]
      : P[K];
};
type Args<K extends MsgKey> = Messages[K] extends (p: infer P) => string ? [params: Input<P>] : [];

/** Builds a message; the key and parameters are checked against the English dictionary. */
export function msg<K extends MsgKey>(key: K, ...args: Args<K>): Msg {
  return args.length ? { key, params: args[0] as unknown as Msg["params"] } : { key };
}

export function isMsg(v: unknown): v is Msg {
  return typeof v === "object" && v !== null && typeof (v as Msg).key === "string";
}
