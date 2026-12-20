"""OpenAPI guide + examples for the Service request endpoint (rendered as markdown in Swagger)."""
from core.openapi import error_doc

SERVICE_GUIDE = """

---
### Frontend notes: Service request form (read this first)

**Endpoint:** `POST /api/services/` (public, no token needed). This is the only service endpoint: the old list / edit / delete routes were removed because they exposed clients' personal data. Admins read requests in the Django admin.

**What the frontend sends (JSON)**

| Field | Required | Rules |
|---|---|---|
| `name` | yes | 2 to 100 characters |
| `email` | yes | valid email address (the confirmation goes here) |
| `phone` | **one of `phone` / `whatsapp`** | call line. Digits with an optional leading `+`; spaces, dashes and brackets are accepted and removed. 7 to 15 digits |
| `whatsapp` | **one of `phone` / `whatsapp`** | WhatsApp line, same rules. Include the country code (`+234...`) so we can open a chat with one tap |
| `preferred_contact` | no | `email` (default), `phone` or `whatsapp`. Choosing `phone` or `whatsapp` requires that number |
| `service` | yes | the service being requested, e.g. `"Web Development"`. Send the name of the service card the visitor clicked (up to 150 characters) |
| `budget` | no | free text, up to 50 characters, e.g. `"$500 - $1000"` |
| `message` | yes | project details, 10 to 3000 characters |
| `website` | no | **Honeypot.** Render an `<input name="website">` hidden with CSS (`display:none`, `tabindex="-1"`, `autocomplete="off"`) and always send it empty. Bots fill it in and are silently ignored. |

**The phone / WhatsApp rule.** The visitor must give at least one of the two. If both are empty the server answers `400 validation_error` with the same message under `errors.phone` and `errors.whatsapp`. Show it under both inputs (or as one banner). A "WhatsApp number is the same as my phone" checkbox that copies the value is a nice touch.

**What happens after a successful submit**
1. The request is saved with `status: "new"` and a `reference` such as `SR-7K3M9XQA`.
2. The client gets an email (from `noreply@codesinodev.com`, with the Codesino logo) saying the request was received, that we will reach out **within 12 hours**, and that they can also message us on WhatsApp at +2349036206457.
3. The admin team gets an alert email with the client's details (Reply-To is the client).
4. Emails are sent in the background. The API answers immediately, and **a failed email never makes the request fail**.

**What to build**
- Show `message` from the response as the success toast, then clear the form. You may show `data.reference` ("Your reference: SR-7K3M9XQA").
- On `400 validation_error`, map `errors.<field>` (a list of strings) to the matching input. Show `message` for a form-level banner.
- On `429 throttled`, show `message` and disable the submit button for `Retry-After` seconds (default limit is 10 submissions per hour per IP).
- Disable the button while the request is in flight to avoid double submits.

```js
const res = await fetch(`${API_URL}/api/services/`, {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({
    name, email, phone, whatsapp, preferred_contact: "whatsapp",
    service: "Web Development", budget, message, website: "",
  }),
});
const body = await res.json();
if (!body.success) {
  // body.code: "validation_error" | "throttled"
  // body.errors?.phone -> ["Provide a phone number or a WhatsApp number so we can reach you."]
}
```

**Statuses (admin side):** `new`, `contacted`, `in_progress`, `completed`, `closed`. Timestamps are UTC ISO-8601.
"""

SERVICE_REQUEST = {
    "name": "Jane Doe",
    "email": "jane@example.com",
    "phone": "+234 903 620 6457",
    "whatsapp": "",
    "preferred_contact": "phone",
    "service": "Web Development",
    "budget": "$500 - $1000",
    "message": "We need a company website with an online booking system and an admin dashboard.",
    "website": "",
}

SERVICE_CREATED_EXAMPLE = {
    "success": True,
    "message": "Thank you! We've received your service request and sent a confirmation to your email.",
    "data": {
        "id": 31,
        "reference": "SR-7K3M9XQA",
        "name": "Jane Doe",
        "email": "jane@example.com",
        "phone": "+2349036206457",
        "whatsapp": "",
        "preferred_contact": "phone",
        "service": "Web Development",
        "budget": "$500 - $1000",
        "message": "We need a company website with an online booking system and an admin dashboard.",
        "status": "new",
        "submitted_at": "2026-12-20T10:15:30.123456Z",
    },
}

_NEED_NUMBER = "Provide a phone number or a WhatsApp number so we can reach you."
VALIDATION_DOC = error_doc(
    "One or more fields are invalid.",
    {"code": "validation_error", "message": "Please correct the highlighted fields.",
     "errors": {"phone": [_NEED_NUMBER], "whatsapp": [_NEED_NUMBER]}},
    {"code": "validation_error", "message": "Please correct the highlighted fields.",
     "errors": {"email": ["Enter a valid email address."], "service": ["This field is required."]}},
)