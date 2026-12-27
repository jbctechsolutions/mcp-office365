# Example: replying to an email

The names and addresses here are made up. It shows where to stop and wait.

**User:** Reply to Dana about the venue and tell her Thursday works.

**Agent does:**

1. `search_people` for Dana's address
2. `search_emails_advanced` with `from` and `subject_contains: "venue"`
3. `list_conversation` to read the thread
4. `reply_as_draft` with `reply_all: false` and the text in `comment`
5. `prepare_send_draft`, which shows the draft goes to Dana only

**Agent says:**

> Dana asked if you can do the walkthrough Thursday at 2 or Friday at 10. Here's the reply:
>
> **To:** dana@example.com (only Dana)
> **Subject:** RE: Venue walkthrough
>
> Hi Dana,
>
> Thursday at 2 works. See you there.
>
> Your saved signature is on it. Send it?

**Agent stops here.** It has a token, and it doesn't use it.

**User:** Yes, but copy Lee.

**Agent does:**

1. `search_people` for Lee. There's one match, lee@example.com. With two matches, it would ask which one.
2. `update_draft` with `cc` set to Lee. The body isn't touched.
3. `prepare_send_draft` again. The preview shows Dana on To and Lee on CC, and nobody else.
4. `confirm_send_draft` with the new token.

Copying Lee is the exact change the user asked for, so it doesn't need a second yes.

**Agent says:**

> Sent to Dana, with Lee copied.
