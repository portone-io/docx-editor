/**
 * Documents holding bookmarks, written and read back in one shorthand: "[1" and "1]" stand for the
 * two ends of a bookmark, "/" for the end of a line, and "|" for the ends of a selection.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { importDocx } from "../docx/importDocx";
import type { SessionStore } from "../docx/session";
import { editorStateForSession } from "../editor/createEditor";
import { isRangeMarker } from "../schema/preservedFragments";
import { documentXmlOf, makeDocx } from "./docx";
import { select } from "./editing";

export const START = (id: number) =>
  `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>`;
export const END = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;
export const T = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const P = (...content: string[]) => `<w:p>${content.join("")}</w:p>`;

export const CONTROL = (id: number, inner: string, props = "") =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${props}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

/** The body as the file goes out, "{" and "}" standing for the edges of a content control */
export function drawnFile(doc: PMNode, session: SessionStore): string {
  return documentXmlOf(doc, session)
    .replace(/^.*<w:body>/s, "")
    .replace(/<w:sdtPr>.*?<\/w:sdtPr>/gs, "")
    .replace(/<w:sdt>/g, "{")
    .replace(/<\/w:sdt>/g, "}")
    .replace(/<w:bookmarkStart w:id="(\d)"[^>]*>/g, "[$1")
    .replace(/<w:bookmarkEnd w:id="(\d)"[^>]*>/g, "$1]")
    .replace(/<\/w:p>(?=.*<\/w:p>)/gs, "/")
    .replace(/<[^>]*>/g, "");
}

/** Each paragraph on its own */
export function told(doc: PMNode): string[] {
  const lines: string[] = [];
  doc.descendants((node) => {
    if (!node.isTextblock) return true;
    lines.push(
      node.children
        .map((child) => {
          if (!isRangeMarker(child)) return child.text ?? "?";
          const id = /w:id="(\d+)"/.exec(String(child.attrs.xml))?.[1];
          return child.attrs.element === "bookmarkStart" ? `[${id}` : `${id}]`;
        })
        .join("")
    );
    return false;
  });
  return lines;
}

/** A document of one-letter runs in that shorthand, with the selection it marks */
export function drawnState(text: string): EditorState {
  const body = text
    .replaceAll("|", "")
    .split("/")
    .map((line) =>
      P(
        ...(line.match(/\[\d|\d\]|[a-z]/g) ?? []).map((piece) => {
          if (piece.startsWith("[")) return START(Number(piece[1]));
          if (piece.endsWith("]")) return END(Number(piece[0]));
          return T(piece);
        })
      )
    )
    .join("");
  const spots: number[] = [];
  let at = 1;
  for (const [piece] of text.matchAll(/\[\d|\d\]|[a-z/|]/g)) {
    if (piece === "|") spots.push(at);
    else at += piece === "/" ? 2 : 1;
  }
  const state = editorStateForSession(importDocx(makeDocx(body)));
  return select(state, spots[0], spots[1] ?? spots[0]);
}
