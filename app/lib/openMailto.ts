// Opens a draft in the person's mail app from a mailto: link, without
// silently failing when the email is long.
//
// A mailto: link carries the whole body inside the URL, and Windows hands it
// to Outlook through a path that tops out around 2,000 characters. The body
// is URL-encoded, which roughly triples it (every newline, space and ★ becomes
// %0A / %20 / %E2%98%85), so a rich pipeline email passes the limit after only
// a few HOPs and then nothing opens at all (CJ, 11/2026, Pipeline emails).
//
// Short emails behave exactly as before. Long ones open a draft with the
// To / CC / Subject filled in and the full text on the clipboard, with a line
// in the draft body saying to press Ctrl+V. Nothing leaves the browser: the
// text only goes to the person's own clipboard and their own mail app.

const MAILTO_SAFE_LENGTH = 1900

const PASTE_NOTE_COPIED =
  'THE FULL EMAIL IS ON YOUR CLIPBOARD (it was too long for a link). ' +
  'Press Ctrl+A to select everything here, then Ctrl+V to replace it with the full email.'

const PASTE_NOTE_PARTIAL =
  'THIS EMAIL WAS TOO LONG FOR A LINK AND WAS CUT OFF. Only the start is shown below.'

function buildMailto(to: string, cc: string, subject: string, body: string): string {
  return `mailto:${to}?cc=${encodeURIComponent(cc)}&subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`
}

export type MailtoResult = 'opened' | 'copied' | 'truncated'

/**
 * Call straight from a click handler (the clipboard and the pop-up both need
 * the click to still be "fresh", so don't await anything before calling it).
 * `to` is used as given, matching the existing call sites; cc is encoded here.
 */
export function openMailtoSafely(to: string, cc: string, subject: string, body: string): MailtoResult {
  const full = buildMailto(to, cc, subject, body)
  if (full.length <= MAILTO_SAFE_LENGTH) {
    window.open(full)
    return 'opened'
  }

  // Long email: start the clipboard copy first, then open a draft that holds
  // a note plus as much of the start of the email as fits. If the clipboard
  // copy is refused, that start is still there, so nothing is ever lost.
  let copied = false
  try {
    if (navigator.clipboard?.writeText) {
      navigator.clipboard.writeText(body).catch(() => {})
      copied = true
    }
  } catch {
    copied = false
  }

  const note = copied ? PASTE_NOTE_COPIED : PASTE_NOTE_PARTIAL
  let cut = body.length
  let url = buildMailto(to, cc, subject, `${note}\n\n${body}`)
  while (url.length > MAILTO_SAFE_LENGTH && cut > 0) {
    cut = Math.floor(cut * 0.85)
    url = buildMailto(to, cc, subject, `${note}\n\n${body.slice(0, cut)}`)
  }
  window.open(url)
  return copied ? 'copied' : 'truncated'
}
