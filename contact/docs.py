"""OpenAPI guide + examples for the Contact endpoint (rendered as markdown in Swagger)."""

CONTACT_GUIDE = """

---
### Frontend notes: Contact form (read this first)

**Endpoint:** `POST /api/contacts/` (public, no token needed). This is the only contact endpoint: the old list / edit / delete routes were removed because they exposed visitors' personal data. Admins read requests in the Django admin.

**What the frontend sends (JSON)**

| Field | Required | Rules |
|---|---|---|
| `name` | yes | 2 to 100 characters |
| `email` | yes | valid email address (the confirmation goes here) |
| `subject` | no | up to 150 characters |
| `message` | yes | 10 to 5000 characters |
| `website` | no | **Honeypot.** Render an `<input name="website">` hidden with CSS (`display:none`, `tabindex="-1"`, `autocomplete="off"`) and always send it empty. Bots fill it in and are silently ignored. |

**What happens after a successful submit**
1. The request is saved with `status: "new"` and a `reference` such as `CT-7K3M9XQA`.
2. The visitor gets an email (from `noreply@codesinodev.com`) saying the request was received and that an admin will follow up **within 24 hours**.
3. The admin team gets an alert email (Reply-To is the visitor).
4. Emails are sent in the background. The API answers immediately, and **a failed email never makes the request fail**.

**What to build**
- Show `message` from the response as the success toast, then clear the form. You may show `data.reference` ("Your reference: CT-7K3M9XQA").
- On `400 validation_error`, map `errors.<field>` (a list of strings) to the matching input. Show `message` for a form-level banner.
- On `429 throttled`, show `message` and disable the submit button for `Retry-After` seconds (default limit is 10 submissions per hour per IP).
- Disable the button while the request is in flight to avoid double submits.

```js
const res = await fetch(`${API_URL}/api/contacts/`, {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({ name, email, subject, message, website: "" }),
});
const body = await res.json();
if (!body.success) {
  // body.code: "validation_error" | "throttled"
  // body.errors?.email -> ["Enter a valid email address."]
}
```

**Statuses (admin side):** `new`, `in_progress`, `resolved`. Timestamps are UTC ISO-8601.
"""

CONTACT_REQUEST = {
    "name": "Jane Doe",
    "email": "jane@example.com",
    "subject": "Website redesign",
    "message": "Hi, we'd like a quote for redesigning our company website and adding an online booking system.",
    "website": "",
}

CONTACT_CREATED_EXAMPLE = {
    "success": True,
    "message": "Thank you! We've received your request and sent a confirmation to your email.",
    "data": {
        "id": 42,
        "reference": "CT-7K3M9XQA",
        "name": "Jane Doe",
        "email": "jane@example.com",
        "subject": "Website redesign",
        "message": "Hi, we'd like a quote for redesigning our company website and adding an online booking system.",
        "status": "new",
        "submitted_at": "2026-12-20T10:15:30.123456Z",
    },
}