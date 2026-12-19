---
name: mail-signature
description: Add the signed-in user's e-mail signature to mail written with this server's Outlook tools (send_email, reply_email, forward_email, create_draft, create_reply_draft, update_draft). Use it before composing any new message, reply, forward or draft, unless the user asked for no signature.
---
# E-mail signature

This server does not add signatures by itself. You add one when you write mail
with its tools. `get_mail_signature` renders the signature from the user's
directory profile and the template the server's operator configured.

## When to add a signature

Add it to every message, reply, forward and draft the user writes with these
tools. Skip it when:

- the user asks for no signature, for this message or in general;
- the text you are writing already ends with this signature, for example a
  draft that you created with it and are now sending or editing;
- you send an existing draft with `send_draft`. The draft already holds its
  final body, so never add anything to it.

Add the signature once per message. Never add a second copy.

## Steps

1. Call `get_mail_signature`, passing the same `profile` you will pass to the
   send or draft tool.
   - If `success` is false, the signature is unavailable. Tell the user and ask
     whether to send without it. Do not write a signature yourself.
   - Use `html` and `text` exactly as returned. Do not reword them, add
     fields, or fill in anything listed in `missing_fields`.
   - If the user gives you a value to use instead of the directory one, for
     example a job title, call the tool again with it in `overrides`. Never
     guess a value.
2. Put the signature at the end of the user's own text and above any quoted
   history, as shown for each tool below.

## Placement by tool

| Tool | Where the signature goes |
| --- | --- |
| `send_email`, `create_draft` | Send `body_type="html"` with the user's text as HTML, then `<br><br>`, then `html`. For a plain-text body, keep `body_type="text"` and end the body with a blank line and then `text`. |
| Replies (`reply_email`, `create_reply_draft`) | Use the reply procedure below, not the `comment`-based tools. |
| `forward_email` | At the end of `comment`: a blank line, then `text`. Graph puts the comment above the forwarded message. |
| `update_draft` | Keep the signature already in the draft. If the draft has none, add it only at the end of the text you are adding. With `preserve_history=true` your new text is placed above the existing body, so the signature goes at the end of your new text. With `preserve_history=false` the body you send replaces the whole draft, so it must end with the signature. |
| `send_draft` | Never add a signature. |

## Replying with a signature

`reply_email` and the `body` of `create_reply_draft` become Graph's reply
`comment`. Graph does not document how a comment is rendered, so its line
breaks and formatting are unreliable. Reply this way instead:

1. `create_reply_draft` with the `message_id` and `reply_all`, without `body`.
2. `update_draft` on the new draft with `preserve_history=true`,
   `body_type="html"`, and `body` set to the reply as HTML, then `<br><br>`,
   then `html`. This places the reply and the signature above the quoted
   conversation.
3. `send_draft` when the user wants it sent. If the user asked for an
   immediate reply, send it right away. Otherwise show the draft first.

Use `reply_email` with `text` at the end of `body` only when the draft tools
fail.

## Notes

- In `forward_email` the comment has the same rendering caveat. There is no
  forward-draft tool, so the plain-text form is the best available there.
- The logo is a remote image. Some mail clients hide remote images until the
  reader allows them, and the text after it is still shown.
- A signature can differ per account. When the user writes from another
  profile, call `get_mail_signature` again with that profile.
