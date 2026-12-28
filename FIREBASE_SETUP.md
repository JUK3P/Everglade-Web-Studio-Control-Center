# Firebase setup for new Control Center tools

These rules turn on the new tools that use shared Firebase data. Do this once in the Firebase console for project **everglade-client-portal**.

## 1. Find your owner UID

1. Open the [Firebase console](https://console.firebase.google.com/) and pick **everglade-client-portal**.
2. Go to **Authentication → Users**.
3. Find your own account and copy its **User UID**.

## 2. Update Firestore rules

Open **Firestore Database → Rules**. Add the rules below to your existing rules. Keep your current rules for `clients` and `promoStats` as they are, then click **Publish**.

Replace `PASTE_YOUR_FIREBASE_UID_HERE` with the UID from step 1.

```
rules_version = '2';
service cloud.firestore {
  match /databases/{database}/documents {

    function isOwner() {
      return request.auth != null
        && request.auth.uid == 'PASTE_YOUR_FIREBASE_UID_HERE';
    }

    // Website inquiry form: accepts only the 13 website form fields
    // with size limits. Extra fields and wrong types are rejected.
    function isValidInquiry() {
      return request.resource.data.keys().hasOnly([
          'name', 'email', 'business', 'websiteType', 'budget', 'message',
          'selectedPackage', 'startingPrice', 'additionalServices',
          'estimatedTotal', 'offerDiscount', 'promoCode', 'createdAt'
        ])
        && request.resource.data.keys().hasAll([
          'name', 'email', 'business', 'websiteType', 'budget', 'message',
          'selectedPackage', 'startingPrice', 'additionalServices',
          'estimatedTotal', 'offerDiscount', 'promoCode', 'createdAt'
        ])
        && request.resource.data.name is string
        && request.resource.data.name.size() > 0
        && request.resource.data.name.size() <= 120
        && request.resource.data.email is string
        && request.resource.data.email.size() >= 5
        && request.resource.data.email.size() <= 254
        && request.resource.data.email.matches('^[^@]+@[^@]+[.][^@]+$')
        && request.resource.data.business is string
        && request.resource.data.business.size() <= 160
        && request.resource.data.websiteType is string
        && request.resource.data.websiteType.size() <= 80
        && request.resource.data.budget is string
        && request.resource.data.budget.size() <= 80
        && request.resource.data.message is string
        && request.resource.data.message.size() > 0
        && request.resource.data.message.size() <= 3000
        && request.resource.data.selectedPackage is string
        && request.resource.data.selectedPackage.size() <= 80
        && request.resource.data.startingPrice is string
        && request.resource.data.startingPrice.size() <= 40
        && request.resource.data.additionalServices is string
        && request.resource.data.additionalServices.size() <= 600
        && request.resource.data.estimatedTotal is string
        && request.resource.data.estimatedTotal.size() <= 40
        && request.resource.data.offerDiscount is string
        && request.resource.data.offerDiscount.size() <= 120
        && request.resource.data.promoCode is string
        && request.resource.data.promoCode.size() <= 60
        && request.resource.data.createdAt is timestamp;
    }

    // Website inquiry form: anyone can create a lead, only you can read it.
    match /inquiries/{inquiryId} {
      allow create: if isValidInquiry();
      allow read, update, delete: if isOwner();
    }

    // Client Hub records (clients, deals, proposals, invoices, tasks,
    // leads, templates, time, notes). Owner only.
    match /clientHub/{uid}/records/{recordId} {
      allow read, write: if isOwner() && request.auth.uid == uid;
    }

    // Revenue Tracker. Owner only.
    match /revenue/{uid} {
      allow read, write: if isOwner() && request.auth.uid == uid;
    }

    // Project status shown in the client portal.
    // Each client can read only their own document. You can write all.
    match /clientProjects/{clientEmail} {
      allow read: if request.auth != null
        && request.auth.token.email != null
        && request.auth.token.email.lower() == clientEmail;
      allow write: if isOwner();
    }
  }
}
```

If your current rules already have `clientHub` or `revenue` blocks, replace them with the blocks above. Do not remove the rules for `clients` or `promoStats`.

The `inquiries` rule accepts only these 13 fields, with these limits:

| Field | Type | Limit |
| --- | --- | --- |
| `name` | string | 1–120 characters |
| `email` | string | 5–254 characters, one `@` and a dot after it |
| `business` | string | up to 160 characters |
| `websiteType` | string | up to 80 characters |
| `budget` | string | up to 80 characters |
| `message` | string | 1–3000 characters |
| `selectedPackage` | string | up to 80 characters |
| `startingPrice` | string | up to 40 characters |
| `additionalServices` | string | up to 600 characters |
| `estimatedTotal` | string | up to 40 characters |
| `offerDiscount` | string | up to 120 characters |
| `promoCode` | string | up to 60 characters |
| `createdAt` | timestamp | required |

All 13 fields must be present. Any other field is rejected. The website cuts each field to its limit before it sends the inquiry.

## 3. How the new data flows

- **Website leads:** the website saves each Formspree inquiry to `inquiries/{id}` after Formspree accepts it. Client Hub → **Leads** reads that collection and adds a local lead once, matched by `inquiryId`. The first check runs when you sign in, and you can click **Check website leads** at any time. If the rule is missing, the form still works and the lead is still emailed by Formspree, but Client Hub shows an error and asks you to add the rule.
- **Client Portal status:** in Client Hub, open a client and use **Client Portal sync** to set the project name, package, status, and deadline. It writes to `clientProjects/{client email}`. The portal reads the same document for the signed-in client. The old project entries in that document are kept.
- **Client Hub records:** tasks, leads, templates, and time entries are stored in the same `clientHub/{uid}/records` collection as before, with new `kind` values. Existing backup/restore and sync stay the same. Backup files from before this update still import.

## 4. Items that still need your accounts

- **Formspree auto-reply:** to send an automatic confirmation email to the visitor, open [Formspree](https://formspree.io/), edit form `xrpkprkz`, and turn on the auto-response email. The website does not send email itself.
- **Payment links:** add your Stripe or other payment link to an invoice in Client Hub. The link opens for the client; Client Hub does not charge cards or verify the payment. Record the payment when it arrives.
- **Client portal accounts:** a client can see a project only after they have a Firebase Authentication account and a matching `clients/{authUid}` profile with their email. Create these in the portal/Firebase as you do now.
- **PWA offline mode:** the service worker runs only on HTTPS (GitHub Pages is fine). Test install/offline on the live site. Firebase requests are never cached.
