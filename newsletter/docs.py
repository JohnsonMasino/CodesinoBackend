"""OpenAPI guide + examples for the Newsletter endpoints (rendered as markdown in Swagger)."""

NEWSLETTER_GUIDE = """

---
### Frontend notes: Newsletter (read this first)

**Endpoint:** `POST /api/subscribe/` (public, no token needed). The old list / edit / delete routes were removed because they exposed subscribers' email addresses. Admins read subscribers in the Django admin.

**What the frontend sends (JSON)**

| Field | Required | Rules |
|---|---|---|
| `email` | yes | valid email address (the confirmation goes here) |
| `website` | no | **Honeypot.** Render an `<input name="website">` hidden with CSS (`display:none`, `tabindex="-1"`, `autocomplete="off"`) and always send it empty. Bots fill it in and are silently ignored. |

**What happens after a successful subscribe**
1. The address is saved as active.
2. The subscriber gets an email (from `noreply@codesinodev.com`, with the Codesino logo) confirming the subscription, with an unsubscribe link.
3. The admin team gets an alert email.
4. Emails are sent in the background. The API answers immediately, and **a failed email never makes the request fail**.

**Good to know**
- **Subscribing twice is not an error.** An address that is already subscribed gets the same `201` and success message, and no second email. Do not try to detect "already subscribed" in the UI.
- An address that previously unsubscribed is reactivated and gets the confirmation again.
- Addresses are stored in lowercase.

**What to build**
- Show `message` from the response as the success toast, then clear the field.
- On `400 validation_error`, show `errors.email[0]` under the input.
- On `429 throttled`, show `message` and disable the button for `Retry-After` seconds (default 10 submissions per hour per IP).
- Disable the button while the request is in flight.

```js
const res = await fetch(`${API_URL}/api/subscribe/`, {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({ email, website: "" }),
});
const body = await res.json();
if (!body.success) {
  // body.code: "validation_error" | "throttled"
  // body.errors?.email -> ["Enter a valid email address."]
}
```

**Unsubscribe page (`/unsubscribe`)**

Every email links to `FRONTEND_URL/unsubscribe?token=<token>`. Build that page so it reads `token` from the query string, shows an "Unsubscribe" confirm button, and calls `POST /api/unsubscribe/` with `{ "token": "..." }`. Show `message` on success. `404 invalid_token` means the link is wrong or outdated. Timestamps are UTC ISO-8601.
"""

SUBSCRIBE_REQUEST = {"email": "jane@example.com", "website": ""}
UNSUBSCRIBE_REQUEST = {"token": "k3J9x2Qm8vT1uYw0Zp5RbN7sLd4HcEfA6gXoIaVtMqE"}

SUBSCRIBED_EXAMPLE = {
    "success": True,
    "message": "Thanks for subscribing! We've sent a confirmation to your email.",
    "data": {"id": 17, "email": "jane@example.com", "is_active": True, "submitted_at": "2026-12-20T10:15:30.123456Z"},
}

UNSUBSCRIBED_EXAMPLE = {
    "success": True,
    "message": "You've been unsubscribed. You won't receive any more newsletters.",
    "data": {"id": 17, "email": "jane@example.com", "is_active": False, "submitted_at": "2026-12-20T10:15:30.123456Z"},
}