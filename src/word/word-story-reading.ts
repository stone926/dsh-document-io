import { escapeLine } from '../line-escape.js';
import { displayRoute } from '../resource-uri.js';
import { wordStoryPath } from './word-routes.js';
import type { Segment } from './word-projection-core.js';
import type { WordStory } from './word-types.js';

export const INLINE_COMMENT_LIMIT = 8;

// Comments have their own discoverable collection. The index's outside
// story count describes the additional material reached through that index.
export const externalReadingStory = (story: {
  kind: string; outsideBodyReadingCharacterCount: number; outsideBodyResponsibilityCount: number; includedInParentStory?: boolean;
}) => story.kind !== 'comment' && !story.includedInParentStory
  && (story.outsideBodyReadingCharacterCount > 0 || story.outsideBodyResponsibilityCount > 0);

export const storyAddress = (route: string) => displayRoute(wordStoryPath(route) + 'reading.txt');

// A range is valid only for immediately adjacent anchors that have
// consecutive public story numbers. Every per-anchor reference survives.
export function groupComments(segments: Segment[]) {
  let kept = 0, start = 0, last = 0;
  for (const part of segments) {
    const previous = kept && segments[kept - 1];
    if (previous && part.commentOrdinal && last && part.commentOrdinal === last + 1) {
      last = part.commentOrdinal;
      previous.text = `[comments ${start}–${last}]`;
      previous.ids.push(...part.ids);
      previous.evidenceRoutes!.push(...part.evidenceRoutes!);
      previous.evidenceUris!.push(...part.evidenceUris!);
    } else {
      start = last = part.commentOrdinal ?? 0;
      segments[kept++] = part;
    }
  }
  segments.length = kept;
}

function authorOf(story: WordStory) {
  const name = story.attributes?.author;
  return typeof name === 'string' && name.trim() ? escapeLine(name.trim()) : undefined;
}

export function noteName(story: WordStory, inline: boolean) {
  const kind = ['footnote', 'endnote', 'comment'].includes(story.kind) ? story.kind : 'note';
  const number = story.route.split('/').at(-1);
  const label = inline && number && /^\d+$/u.test(number) ? kind + ' ' + number : kind;
  if (kind !== 'comment') return label;
  const author = authorOf(story), parent = story.attributes?.parentCommentRoute;
  const status = [typeof parent === 'string' && 'reply to ' + storyAddress(parent),
    story.attributes?.resolved === true && 'resolved'].filter(Boolean);
  return label + (author ? ' by ' + author : '') + (status.length ? ' (' + status.join(', ') + ')' : '');
}

export function commentHeader(story: WordStory, address = false) {
  const meta: string[] = address ? [storyAddress(story.route)] : [];
  const author = authorOf(story);
  if (author) meta.push('by ' + author);
  if (typeof story.attributes?.date === 'string' && story.attributes.date) meta.push(escapeLine(story.attributes.date));
  if (typeof story.attributes?.parentCommentRoute === 'string') meta.push('reply to ' + storyAddress(story.attributes.parentCommentRoute));
  if (story.attributes?.resolved === true) meta.push('resolved');
  const replies = story.attributes?.replyRoutes;
  if (!address && Array.isArray(replies) && replies.length) meta.push('replies ' + replies.map(storyAddress).join(', '));
  return meta.length ? '[' + meta.join(' · ') + ']' : '';
}

// The address of the previous/next box is a usable link. The original
// chain ID is only a join key in the document.
export function textboxChainSuffix(story: WordStory): string {
  const data = story.attributes;
  if (typeof data?.chainLength !== 'number' || data.chainLength < 2 || typeof data.chainIndex !== 'number') return '';
  const labels = [`part ${data.chainIndex}/${data.chainLength}`];
  if (typeof data.prevTextboxRoute === 'string') labels.push('prev ' + storyAddress(data.prevTextboxRoute));
  if (typeof data.nextTextboxRoute === 'string') labels.push('next ' + storyAddress(data.nextTextboxRoute));
  if (data.linkedContinuation === true && typeof data.chainHeadRoute === 'string' && data.chainHeadRoute !== data.prevTextboxRoute) {
    labels.push('head ' + storyAddress(data.chainHeadRoute));
  }
  return labels.join(' · ');
}
