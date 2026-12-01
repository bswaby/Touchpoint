# 🧾 Statement Audit

**Find the giving statements that won't reach people, before you print them.**

Statement Audit works out every giving statement TouchPoint will make for a year, the same way TouchPoint makes them. It then lists what would stop each one from reaching the giver: a missing address, a Do Not Mail flag, an electronic-only giver with no way to read it online, or a married couple set up so no joint statement is made at all.

Every list says how to fix it. You can narrow a list (for example, only the people who have an email address), tag them, and fix them all at once with TouchPoint's own tools.

<p align="center">
  <img src="https://github.com/bswaby/Touchpoint/raw/main/TPxi/Statement%20Audit/screenshots/dashboard.png" width="850" alt="The Statement Audit dashboard: statements, mailing address problems, online access, givers with no statement, and people who gave last year but not this year">
</p>

*The screenshots use made-up people and numbers.*

---

## Why it matters

TouchPoint quietly leaves some statements out, and nothing tells you. For example:

- Someone who gave all year has **Do Not Mail** set, so their statement never goes in the mail.
- A married couple shares one **joint statement**, made under the head of household's record. If that record is missing an address, the couple gets nothing, even though the spouse who gave has a perfect address.
- **Electronic-only** givers read their statement in their own TouchPoint account. TouchPoint doesn't email it. A giver with no account can't see it at all.
- A couple where **neither spouse is head of household** gets no joint statement.

Statement Audit finds these weeks before statements go out, while there is still time to fix them.

## What you see

**Before statements go out**: a short list of what needs attention, at the top of the page.

| Card | What it tells you |
|------|-------------------|
| **Statements** | How many statements TouchPoint will make, how many are joint, how many are mailed, and how many are made under someone who has died or been archived. |
| **Mailed statements: address** | Statements that won't be mailed or may not arrive: missing street, city, state or zip, a bad-address flag, or Do Not Mail. |
| **Electronic only: online access** | Electronic-only givers with no TouchPoint account, split into those you can invite by email and those with no email. |
| **Givers with no statement** | Statement Option set to None, joint couples set up so no statement is made, and givers under your statement minimum. |
| **Gave last year, not yet this year** | People who will get no statement this year unless they give before December 31. A good list for a year-end letter. |

Pick a **giving year** at the top. If your statement run ticks **Exclude electronic only?** on TouchPoint's Contribution Statements page, tick the same box here so the numbers match how you print.

## Fixing things in bulk

Click any row to see the people on it.

<p align="center">
  <img src="https://github.com/bswaby/Touchpoint/raw/main/TPxi/Statement%20Audit/screenshots/list-filter-tag.png" width="850" alt="The Missing street address list, filtered to people with an email, after tagging them">
</p>

1. **Read "How to fix."** Each list explains what the problem is and what to change.
2. **Narrow the list** if you want. Filter by name, or pick **Has an email**, **Has a cell**, or **Personal address**.
3. **Tag these people.** The audit tags exactly the people showing, with a name that says what they are, such as *Statement Audit 2026 Missing Street Has Email*. Running it again replaces the tag.
4. **Open the tag** and use TouchPoint's blue toolbar:
   - **Email** to write to everyone on the list (to ask for an address, or invite them to make an account).
   - **Update Fields** to change **Statement Options**, **Electronic Statement**, **Do Not Mail** or **Bad Address Flag** for everyone at once.
   - **Export** for a spreadsheet.

You can also **Download CSV** of whatever is showing.

<p align="center">
  <img src="https://github.com/bswaby/Touchpoint/raw/main/TPxi/Statement%20Audit/screenshots/list-online-invite.png" width="850" alt="Electronic-only givers with no TouchPoint account who have an email, ready to invite">
</p>

Each name opens that person's Giving tab. When a statement is joint, the list shows the record TouchPoint actually uses and notes which spouse gave, so you fix the right record.

## How it counts

Statement Audit follows the same rules TouchPoint uses when it makes statements:

- **One statement per couple.** A married person whose Statement Option is blank (or either spouse chose Joint) shares a joint statement, made under the head of household's record, with that record's address and settings.
- **The address TouchPoint prints.** That is the person's own address when they have one, otherwise their family's.
- **What stops a mailed statement.** Statement Option None, a bad-address flag, Do Not Mail, or no street address.
- **The statement minimum.** Only gifts to tax-deductible funds count toward the minimum in your Admin settings (*MinContributionAmount*, $5 unless you changed it).
- **Givers who have died.** TouchPoint still makes their statement, so the audit lists them for you to decide where each should go.

## Installation

1. In TouchPoint, go to **Admin > Advanced > Special Content > Python**.
2. Add a new Python script named **TPxi_StatementAudit** and paste in the contents of `TPxi_StatementAudit.py`.
3. Open it at **/PyScriptForm/TPxi_StatementAudit**, and add it to a menu if you like.

**Who can use it:** people with the **Finance**, **FinanceAdmin** or **Admin** role. Anyone else sees a short message instead, because the lists show givers' addresses.

- ⚙️ **Implementation level:** Easy. Paste and open; there is nothing to set up.
- 🧩 **Works with:** TouchPoint's own tags, Email, Update Fields and Export.
