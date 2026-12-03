#roles=Finance,FinanceAdmin,ManageTransactions
# -*- coding: utf-8 -*-
"""
Modern Payment Manager System
============================
A complete, responsive payment management system with:
- Program/Division/Payer drill-down navigation
- Integrated payment processing (no external redirects)
- Email history and preview functionality
- Transaction history with filtering
- AJAX-based user experience
- TouchPoint-compatible design

# Written By: Ben Swaby
# Email: bswaby@fbchtn.org
# GitHub: https://github.com/bswaby/Touchpoint  (40+ free tools)
# ----------------------------------------------------------------
# These tools are free because they should be.
# If they've saved you time or helped your team, and you want to
# support continued development, check out:
#
# DisplayCache - church digital signage that integrates with TouchPoint
# https://displaycache.com
#
# TPxi Go - your church contacts, wherever you work.
# Look up anyone in TouchPoint, log calls and emails from Outlook
# or your phone. No tab switching, no lost context.
# https://tpxigo.com
#
# TPxi Scan - attendance rolls without the re-typing.
# Teachers keep marking paper; a quick scan posts every checkmark
# straight to TouchPoint. Your office stops re-keying rolls.
# https://tpxiscan.com
# ----------------------------------------------------------------

--Upload Instructions Start--
To upload code to Touchpoint, use the following steps:
1. Click Admin ~ Advanced ~ Special Content ~ Python
2. Click New Python Script File  
3. Name the Python "ModernPaymentManager" and paste all this code
4. Test and optionally add to menu
--Upload Instructions End--

Changelog
---------
v2.8.0 - Dec 2026
  - Fixed: Receipts' Print, Email and Customize could open someone else's
          payment. They found the payment by its TransactionId, but every
          payment one staff member records through Payment Manager gets
          the same one ("Adjustment (" + their number + ")"; at FBCH 2,741
          payments share 41), so the first match won: a different person,
          often years earlier. Email then sent that person a duplicate of
          their old receipt, and Customize could build a receipt from one
          person's payment and send it to another. Each row now names its
          own payment line, so the right receipt is always the one used.
  - Several computers can now share Square Terminals safely (the same
          rules TPxi OneVisit's desks use):
          * Before sending an amount, Payment Manager asks Square whether
            that Terminal is already waiting on a payment. If it is, it
            says how much and since when, and sends nothing. Square
            queues a second payment behind the first, so without this a
            family could be asked to pay twice.
          * Record payment marks the Terminals that are busy right now.
          * A payment window only checks and cancels the payment it
            started, for that person and involvement.
          * Cancel asks Square first: a card that was already taken is
            recorded, not shown as canceled.
  - Added: refunding a Square card payment (Finance, FinanceAdmin or
          Admin). Receipts shows a Refund button on Square card
          payments. The Refund window shows what was paid, on which card,
          anything already refunded and what can still be refunded; you
          enter the amount (all or part), a reason, and what happens to
          their balance:
          * They owe it again: a refund line in their payment history puts
            the amount back on their balance.
          * Keep their balance where it is: the same refund line, plus an
            ADJ| line reducing the fee by the same amount.
          Square sends the money back to the card first; TouchPoint is only
          changed once Square accepts the refund. Every line carries the
          reason, Square's refund id, the card and who did it. Pressing
          Refund twice never refunds twice.
  - Added: Square refunds made outside Payment Manager (in the Square
          Dashboard, say) on card payments TouchPoint has now show at the
          top under "not in TouchPoint yet" (the last 30 days), and in
          that payment's Refund window at any age, with the same two
          choices, so the history always matches Square.
  - Receipts and the inline breakdown now label Square payments "Card
          (Square)" and their refunds "Square Refund" (they showed as
          Other Payment and Charge), and Square payments count as
          Payment Manager's own for re-emailing receipts.
  - Receipts ties refunds to their payments: a Square card payment shows
          "Refunded $X" (or "Refunded in full"), or "Refunded in Square,
          not in TouchPoint yet" with Record it; a refund line says which
          payment it refunds; and each "not in TouchPoint yet" item links
          to its payment.
  - Updates work like TPxi Statement Audit's: a newer version is offered
          only when it really is newer, compared number by number (before,
          any different version was offered, so a copy ahead of the
          published one was offered an older build to install over
          itself); Update now saves over the script under the name it was
          saved as; only FinanceAdmin and Admin see the button (others are
          told who to ask); and it checks that the NEW version landed and
          names it ("Updated to v2.9.0"). It used to look for the version it
          was leaving.
  - Receipts show refunds: a Square card payment's receipt (Print, Email,
          Customize) lists each refund recorded against it (date, amount,
          card, reason) and what was paid after refunds, and a refund line
          prints and emails as a refund notice (what was refunded, to which
          card, for which payment, the reason, today's balance).
  - Square ids are kept exactly as Square sends them (refund ids carry
          an underscore), so a recorded refund is always recognized and
          can never be recorded twice.
  - An answer from Square that is not what it should be no longer stops
          the page.
  - 2.7.0 was never published on its own; everything in it is part of
          2.8.0.

v2.7.0 - Nov 2026
  - New look, matching the newer TPxi tools: a top bar with Outstanding,
          Payment history and Receipts tabs, lighter tables, and a cleaner
          Record payment window. Moving between views no longer reloads
          the whole TouchPoint page, and Back still works.
  - Confirmations happen in the page instead of browser pop-ups.
  - Added: card payments on a Square Terminal. Record payment offers
          "Card on Square Terminal": the amount goes to the Terminal you
          pick, the page shows when the card is tapped, and once Square
          says it is paid the payment is recorded on the involvement
          (SQR|, with Square's payment id and the card) and the usual
          receipt is emailed. Nothing is recorded unless Square says it
          is paid, and a Square payment can never be recorded twice.
  - Added: a "paid but not recorded" list at the top of the page for
          Terminal payments from the last 7 days that Square took but
          TouchPoint does not have (the page was closed mid-payment).
  - Added: a Square Terminal tab in Settings, in sections (Connect,
          Locations, Items, Terminals, Guide) that show whether each is
          set up, with each section's how-to beside it and step-by-step
          instructions in Guide: connect to Square (access token), choose which
          Square location each program's card payments go to (plus a
          default), and pair Terminals, each at one location. Record
          payment offers only the Terminals at that program's location,
          so the money lands where your books expect it. The token is
          saved in the TouchPoint setting SquareAccessToken, shared with
          TPxi Square Finance, and is never sent to the browser.
          FinanceAdmin or Admin only.
  - Added: Square items. Each involvement can be rung up as a Square
          item (so Square's reports and TPxi Square Finance see what it
          was for), with a rule for involvements that have none: stop and
          say an item is needed, use a default item, or send it with no
          item. An admin can pick the item right in Record payment.
  - Added: "This computer uses" a chosen Terminal, so each desk starts
          on its own Terminal.
  - The Square Terminal tab shows whether the access token is saved
          (last 4 characters), checks it with Square every time the tab
          opens (business name and locations), and its box is never
          filled in by the browser's saved passwords.
  - Added: Square Terminal as a type on the Receipts tab.
  - Fixed: a receipt template that exists but is empty sent a blank
          receipt email. It now falls back to the built-in receipt.

v2.6.3 - Nov 2026
  - Security: the page now checks roles itself. The #roles line at
          the top only protects /PyScript; TouchPoint does not check it
          on /PyScriptForm, which is how this page runs. Every page view
          and every action (record payment, adjust balance, pay links,
          receipts) now needs Finance, FinanceAdmin, ManageTransactions
          or Admin. Settings, email templates and Update now need
          FinanceAdmin or Admin.

v2.6.2 - Jul 2026
  - Added: TPxi Scan to the tools list up top.
  - Note: investigated new-form (type 26) outstanding balances vs the
          TouchPoint UI. TransactionSummary (the existing source) reads
          the actual ledger and matches the UI, including comps, manual
          payments, and refunds; RegistrationTransactionSummary does not
          capture those, so no source change was made.

v2.6.1 - Jun 2026
  - Added: Payers view now visually groups by involvement. Each
           involvement gets a dark-blue header row showing the
           involvement name, subtotal, and payer count, with that
           involvement's payers listed under it in alphabetical
           order (by Name2 = "Last, First"). The query already
           ordered the rows that way -- this just adds the header
           rows so the grouping is obvious at a glance. Applies to
           both Outstanding Balances and Payment History payers.

v2.6.0 - Jun 2026
  - Added: Payment History view -- new top-level nav next to
           Outstanding Balances and Receipts. Same Programs ->
           Divisions -> Payers drill-down as Outstanding, but:
             * Date range filter at the top of each level (defaults
               to last 90 days, filters on last transaction OR
               supporter activity date).
             * Includes $0-balance rows so staff can find paid-in-
               full payers for receipt lookup / "did Mike pay yet?"
               questions that Outstanding hides by design.
             * Drill-down preserves the date range across every link
               so navigating Programs -> Divisions -> Payers doesn't
               lose the window.
             * Same per-payer expand panel as Outstanding so the
               supporter row breakdown + chronological history is one
               click away from any History row.
           Routes: ?action=history_programs / history_divisions /
           history_payers. Existing Outstanding routes unchanged so
           anyone with a bookmark / saved URL keeps the old behavior.

v2.5.0 - Jun 2026
  - Added:  Mission-trip supporter contributions now flow into PM.
            Hayley McClanahan's 2026 Philippines trip is the canonical
            test case: registration fee $2,000, college scholarship
            credit $700, dad Mike paid $1,300 as a supporter -> trip
            is fully covered.  Before v2.5, PM only read TransactionSummary
            / Transaction, missed the supporter side, and showed her
            still owing $1,300.
            * Per-payer expand panel now folds GoerSenderAmounts rows
              into the chronological transaction list as Payment-side
              entries with a blue "Supporter" pill ("Supporter: Mike
              McClanahan"), so staff see who covered the trip and when.
            * Outstanding Balances list (programs / divisions / payers)
              now nets supporter dollars against IndDue per (Goer, Org).
              Goers whose supporters fully covered them drop off the
              list entirely.  Goers partially covered show only the
              remaining shortfall.  Self-support (SupporterId=GoerId)
              is excluded because that cash is already on the Transaction
              ledger -- including it would double-count.
            * Behavioral change vs TouchPoint's own UI: TP itself does
              NOT auto-credit supporter dollars against the registration
              balance (Hayley shows $1,300 outstanding in TP even after
              Mike paid).  PM is now more aggressive: supporter money =
              trip credit.  If your trip-leader process doesn't treat
              supporter dollars as auto-credit, this is a behavior
              change worth knowing.
            * Per-row helper get_supporter_total(people_id, org_id)
              powers get_current_balance + the charge-detail reconciler
              so the starter "Prior balance" math stays correct after
              the supporter rows are folded in.

v2.4.17 - Jun 2026
  - Fixed: Outstanding-Balances "Program Name" row showed "None" and
           the View Divisions / View All Payers buttons sent
           ProgramID=None to the URL when an involvement's org had no
           Division (or the Division had no ProgId). View Divisions
           SQL'd to "pro.Id = None" -> error; View All Payers came up
           blank because the filter never matched. The row now renders
           "(No Program)", hides View Divisions (no program -> no
           divisions to traverse), and routes View All Payers through
           a new viewUnassignedPayers() helper that passes
           ?action=payers&unassigned=1. Backend get_payers_with_dues
           accepts unassigned=True which adds AND pro.Id IS NULL to
           the where clause so the orphan payers actually show up.

v2.4.16 - May 2026
  - Fixed: Multi-person family registrations weren't being flagged as
           refund-driven. Example: one parent paid the full reg total
           for two kids; the refund returned the full amount; each
           kid's individual IndDue (half the reg) didn't match the
           refund (full reg), so neither row got the flag. Detection
           now compares the refund amount against the RegId's TOTAL
           IndDue summed across all co-registrants. Both kids' rows
           flag and clear together.
  - Added: Visual connection on the Outstanding row -- when a refund
           covers multiple people, an amber "linked: <name>, <name>"
           chip appears under the refund-issued pill so staff see
           exactly who's tied together.
  - Added: Zero Out button auto-labels with the person count
           ("Zero Out (2 people)") and the confirmation dialog lists
           every co-registrant who will be cleared. Server-side
           process_zero_out_refund now finds all co-registrants on
           the shared RegId and applies an AdjustFee credit to each
           in one call -- so no one is left dangling after the click.

v2.4.15 - May 2026
  - Fixed: SQL error "Column 'TransactionSummary.OrganizationId' is
           invalid in the select list because it is not contained in
           either an aggregate function or the GROUP BY clause"
           caused by v2.4.14's IsRefundDriven subquery referencing
           ts.OrganizationId when the outer query groups by
           o.OrganizationId. Switched the subquery's filter to use
           o.OrganizationId (same value via the LEFT JOIN, but
           visible inside the GROUP BY).

v2.4.14 - May 2026
  - Added: Refund-driven Outstanding rows are now visually flagged
           AND can be cleared with one click. SQL adds an
           IsRefundDriven flag per row -- TRUE when the most recent
           transaction on that (PeopleId, OrgId) is a refund whose
           amount equals the current outstanding (within a cent).
           When TRUE the row renders a red "refund issued" pill under
           the dollar amount and a "Zero Out" button next to it.
  - Added: Zero Out action posts an AdjustFee credit equal to the
           outstanding so the person no longer appears in Outstanding
           Balances. Description is ADJ|Refund cleared: not actually
           due (auto-zeroed), so the Payment History breakdown still
           shows the original payment, the refund, and the new
           clearing adjustment for a complete audit trail. Server
           cross-checks the client-supplied amount against actual
           IndDue before posting -- if anything changed since the
           page loaded (race condition), it bails out with a refresh
           prompt instead of over-crediting.

v2.4.13 - May 2026
  - Added: "Refund" checkbox in the Receipts payment-type filter
           (sixth option, default OFF). Behavior:
             * Refund alone -> all refunds across CC/CHK/CSH/Coupon
             * Refund + Check -> Check payments AND Check refunds
             * Check alone -> only positive-amt Check rows (no refunds)
           Other type checkboxes default to "amt > 0" when Refund is
           unchecked so the receipt list stays pure-payments unless
           you opt in. Refund rows render with a red pill so they're
           hard to miss.

v2.4.12 - May 2026
  - Fixed: Refund-detection split (v2.4.8) was only applied to the
           Receipts list, not to the inline Payment History breakdown.
           Result: a CC payment that was later refunded still showed
           as "Credit Card" instead of "Refund" when you expanded the
           Outstanding row. Added the same amt-sign rule to the
           breakdown's Kind CASE: Response: / CHK / CSH with amt<0
           now classify as "Refund" / "Check Refund" / "Cash Refund".
           Refund pills render in red so staff don't accidentally
           chase a balance the church already returned.

v2.4.11 - May 2026
  - UX:    Outstanding-amount cell now has a "payment history >>"
           sub-label and a clearer tooltip so the inline expand is
           discoverable at a glance. Old "Transactions" button in the
           History column renamed to "All-Org History" with a tooltip
           explaining the scope difference -- the inline caret is the
           per-involvement payment history, the button is the full
           cross-involvement view (separate page).

v2.4.10 - May 2026
  - Added: Post-write verification. After WriteContentPython succeeds,
           we read the saved script back via model.PythonContent and
           confirm the new APP_VERSION marker is present. If not, the
           update was written to a different script name than the one
           currently running.  The error message tells the admin to
           paste the latest code directly into the correctly-named
           script in Admin > Advanced > Special Content > Python.
  - UX:    Success message now names the new version and adds a hard-
           refresh tip (Ctrl/Cmd+Shift+R) for cases where the browser
           caches the old script aggressively.

v2.4.9 - May 2026
  - Fixed: Auto-update's "Update Now" button could fail with a cryptic
           message. Pre-write validation now requires the fetched code
           to contain the unmistakable "TPxi_PaymentManager" +
           "APP_VERSION" markers before writing, so a worker glitch
           returning an HTML error page or JSON envelope can't corrupt
           the running script. Error messages include the direct fetch
           URL so the admin can paste manually if anything fails.
  - UX:    Update failures now use alert() instead of a toast so the
           full hint (with the fetch URL) is readable, not truncated.

v2.4.8 - May 2026
  - Fixed: Refunds were classified as "Credit Card" payments in the
           Receipts list (same Message prefix on the Transaction row).
           Hitting Email on a refund would have sent the payer a
           thank-you receipt for a payment they actually got back.
           Split PaymentType on amt sign: positive amt = the original
           payment kind (Check / Cash / Credit Card), negative amt =
           Refund / Check Refund / Cash Refund. Refund rows show a
           red pill and have the Email button disabled with an
           explanatory tooltip; Print + Customize remain available.
  - Fixed: _build_receipt_html used the legacy get_current_balance()
           which can return 0 spuriously (swallowed exception), so
           receipt emails could show "$0 balance" when the recipient
           actually still owed money. Inlined the bulletproof SUM
           query with defensive parsing -- matches v2.4.7's pattern.
  - Fixed: "Other" payment-type filter switched from amtdue < 0 to
           amt > 0. Manual cash / check / ACH / wire entries with
           amtdue=0 (offset against an implicit charge) now show up
           correctly; previously they were invisible.

v2.4.7 - May 2026
  - Fixed: Inline breakdown could synthesize a bogus "Starting balance"
           row even when the visible Transaction sum already matched the
           actual outstanding. Root cause: the shared get_current_balance()
           helper has an "except: return 0.0" that swallows IronPython
           attribute errors, so when its lookup glitched it returned 0
           -- which our gap calc then treated as the real number, drawing
           a fake negative-balance starter. Now we run an inline SUM
           query, parse the result defensively, and only insert the
           starter when actual_due is reliably greater than running by
           at least a cent.

v2.4.6 - May 2026
  - Fixed: Inline breakdown's running balance was mismatching for
           payers on recurring-billing involvements (e.g. monthly
           setDefaultCharge + Response: CC pairs where the Response
           row has amtdue=0 even though the payment really did pay
           down a prior charge -- summing amtdue would over-report).
           Switched balance math to -amt (cash direction) which works
           across both recurring-billing and refund patterns.
  - Added: Synthetic "Starting balance" row at the top of the breakdown
           whenever the visible Transaction sum doesn't equal the
           actual current balance. Catches implicit registration fees
           that never got written as a separate Transaction row, so
           the running totals land exactly on the outstanding amount.

v2.4.5 - May 2026
  - Fixed: Inline charge breakdown's running balance didn't match the
           Outstanding column. Two root causes:
           1) The "if Message looks like a payment, force negative
              balance impact" override mis-signed REFUNDS (which have a
              payment-shaped Message like 'Response: CC' but a positive
              amtdue because they raise the balance). Switched to trust
              amtdue verbatim as the source of truth -- it's what
              TouchPoint uses internally to compute IndDue/TotDue.
           2) The minus sign in the Payment column was confusing on
              rows with amtdue=0 (online-reg payment + implicit charge
              in the same transaction). Removed the sign and added a
              quiet "(no balance change)" annotation so the staffer can
              see why the running balance didn't move on a net-zero
              transaction.

v2.4.4 - May 2026
  - Added: Adjust Balance modal now has an "Email the payer" checkbox
           (on by default). When checked, after AdjustFee succeeds the
           server sends a self-contained notification email with the
           direction badge (Charge added / Credit applied), amount,
           reason, current balance, and a Pay Now button if a balance
           remains. Uses the program's configured sender; quietly
           skips if no email is on file.
  - UX: Removed the second "Are you sure?" confirm dialog after
           clicking Apply Adjustment. The button already represents the
           commit; the modal preview shows what will happen.

v2.4.3 - May 2026
  - Fixed: Adjust Balance had the sign convention inverted -- Add Charge
           was decreasing the balance and Apply Credit was increasing it.
           Flipped to match TouchPoint's amt-column convention (positive
           amount = payment-shaped / reduces balance; negative = charge-
           shaped / increases balance). UI labels unchanged; only the
           internal sign passed to model.AdjustFee flipped.

v2.4.2 - May 2026
  - Added: Adjust Balance per-row action. New "Adjust" button opens a
           modal with a direction radio (Add Charge / Apply Credit),
           amount, and required reason. Live preview shows the math as
           you type ("Add charge of $50.00 -- Current: $200 -> $250").
           Server calls model.AdjustFee and writes the description as
           ADJ|<reason>, so the inline charge breakdown labels it as an
           Adjustment and the reason text becomes the staff note. Page
           refreshes 700ms after success.

v2.4.1 - May 2026
  - Added: SMS support on Send Pay Link. The single "Send Pay Link"
           button is now two: "Email Link" and "Text Link". Server
           accepts a 'channel' param (email / text / both). Text path
           uses model.SendSms with the first SmsGroups row (matches the
           FMC Member Manager pattern); SMS body includes the
           authenticated paylink + a one-way disclaimer. Success toast
           reports which channel(s) fired.

v2.4.0 - May 2026
  - Fixed: "Error processing payment link: sender_phone" when sending
           a pay link. build_payment_email used bracket access on a
           sender dict that could be missing keys; switched to .get()
           with fallbacks. Same scrub on build_payment_confirmation_
           email's dead-fallback path.
  - Fixed: _pm_normalize_settings now backfills every expected key
           (sender_id, sender_email, sender_alias, email_title,
           sender_phone) on the default sender AND on every per-program
           override -- so a partial Settings save can't leave downstream
           code KeyError-ing on a missing field.

v2.3.9 - May 2026
  - Fixed: Payment Type multi-select dropdown was still being clipped
           even with z-index:10000 because some parent container had
           overflow:hidden. Switched the panel to position:fixed and
           compute its viewport coords from the button's bounding rect
           on open; scroll re-anchors. Now all five options render
           fully regardless of parent CSS.

v2.3.8 - May 2026
  - Fixed: Payment Type dropdown couldn't be closed by clicking
           outside it (native <details> doesn't support that), and the
           panel was clipped by the filter card's rounded corners.
           Rewrote as button + popup div with a document-level click
           listener (closes on outside-click + Esc) and bumped z-index.

v2.3.7 - May 2026
  - UI: Payment type multi-select polish (deployed by user mid-thread
           between fixes; spans 2.3.7-only changes).

v2.3.6 - May 2026
  - Added: Last-4 search field on Receipts. Matches Transaction.LastFourCC
           OR LastFourACH exactly. Card / ACH last-4 chip also surfaces
           inline on every row that has one stored.
  - Added: "Other" payment-type checkbox catches anything that reduced a
           balance without a CHK|/CSH|/Response/Coupon prefix -- manual
           cash/check entries, ACH, wire transfers, scholarship credits,
           refunds. Labelled "Other Payment" in the row pill.
  - Added: Inline charge breakdown on every Outstanding-Balance row.
           Caret expands an inline ledger of charges + payments that
           produced the balance, including running balance, kind chips
           (Adjustment / Credit / Late Fee / Variable Charge / Recurring
           Setup / Transfer / etc.), and the staff note for each row.
           Newest entries top, oldest bottom; running balance computed
           chronologically.
  - Added: Customize Receipt -- per-row modal with a plain-text Personal
           Note field, live preview, alt-email override, and "Print
           Edited" / "Send Customized Receipt" actions. Works on every
           payment type (no PM-origin gating since it generates a fresh
           receipt, not a duplicate of an original send).
  - Added: Inline payer notes on Receipts rows. The sub-line under each
           payer name now shows the staff-typed note (e.g. "Added banquet
           via phone call", "Scholarship approved by Nate McGehee")
           instead of the random TransactionId hex. Coupons still show
           the bare coupon code. Tooltip carries the raw TxnId + full
           note for forensics.
  - Added: Receipt body now includes Involvement + Registrant names + the
           staff note below the chargeNotes line, automatically, with no
           template change required. New {orgName}, {registrants}, and
           {note} merge fields available for templates that want them on
           their own lines.
  - Added: Payer + Involvement substring filters on Receipts.
  - Renamed: top-level nav "Programs" -> "Outstanding Balances" (matches
           accounting language). Internal function names unchanged.
  - Fixed: Payer column now shows the actual cardholder (t.Name) instead
           of the registrant (p.Name). Parents paying for kids now appear
           correctly on the receipt salutation.
  - Fixed: SQL JOIN multiplication on family registrations / multi-use
           coupons. Switched LEFT JOIN to OUTER APPLY (TOP 1) so each
           transaction shows once. Multi-person registrations now list all
           registrants on a single "Registered: ..." line.
  - Fixed: receipts amount was $0 on Credit Card / Coupon rows. Root cause
           was t.amtdue being NULL or 0 for many CC/Coupon transactions.
           Switched to t.amt (consistent with MinistryDepositReport) and
           added t.voided IS NULL guard.
  - Fixed: create_json_response was nesting the data dict under
           response['data'] but every JS handler read fields from the
           root. Silently broke receipts, settings, templates, etc. Merged
           data into root so existing handlers work.
  - Fixed: empty-state diagnostic now distinguishes between "no
           transactions in range", "stale DB snapshot" (surfaces latest
           transaction date), and "wrong message convention".
  - Fixed: caret rotation + toggle on the inline charge breakdown when
           closing/reopening the same row.
  - UI: Programs nav button styled primary (it's the home view); top-bar
           "Go Back" removed from the landing page; "Include payments
           not recorded via Payment Manager" now checked by default.

v2.1.1 - May 2026
  - Added: Email template editor inside Settings. The two HTML templates
           (PM_PaymentMade_Email / PM_Notification_Email) can be edited,
           saved, previewed, and reset to the built-in default without
           leaving the tool. Falls back to defaults so the editor never
           opens empty even before any custom HtmlContent exists.
  - Added: Source column on Receipts results. Distinguishes payments
           recorded via Payment Manager (CHK|/CSH| signature) from those
           recorded elsewhere (TouchPoint batch entry, syncs, etc.).
  - Added: "Include payments not recorded via Payment Manager" toggle
           on Receipts. Default is OFF so a duplicate-receipt email
           isn't fired for a payment that had no original receipt.
  - Defense: Server now refuses to email a duplicate receipt for a
           non-PM payment even if a hand-crafted POST hits the action,
           with a clear explanation in the response.
v2.1.0 - May 2026
  - Added: Receipts tab. Find past check/cash payments by date range
           (single date or range), then Print (popup-window receipt
           for church files) or Email (re-send the original-template
           receipt with a "Duplicate Receipt" banner).
  - Added: Settings UI. All hardcoded module constants (default email
           sender, template names, subject prefix, payment-type prefixes)
           now configurable from a Settings modal. Per-program sender
           overrides replace the legacy PM_EmailSenders dict (auto-
           imported on first save). Stored as JSON in
           TextContent('PaymentManager_Settings').
  - Added: AutoUpdate banner -- one-click pull of newer published
           versions; saved Settings preserved across updates.
  - Added: ? Help modal documenting drill-down flow, Receipts, Settings,
           and AutoUpdate.
  - Internal: get_email_details() now routes through pm_load_settings()
           rather than parsing PM_EmailSenders directly.
v2.0 - May 2025
  - Initial modern rewrite (drill-down navigation, AJAX, modal payment
    record, email history + preview, transaction history).
"""

from datetime import datetime
import sys
import ast
import re
import json
from collections import defaultdict

# =====================================================================
# VERSION / AUTO-UPDATE  (matches the TPxi house pattern)
# =====================================================================
APP_VERSION = '2.8.0'
DC_SCRIPT_ID = 'TPxi_PaymentManager'
DC_API_BASE = 'https://scripts.displaycache.com/api/touchpoint'
DC_API_WORKER = 'https://touchpoint-scripts.bswaby.workers.dev/api/touchpoint'

def pm_get_script_name():
    """Detect the installed script name (admin may have renamed it)."""
    try:
        if hasattr(model.Data, 'script_name') and model.Data.script_name:
            sn = str(model.Data.script_name).strip()
            if sn:
                return sn
    except:
        pass
    try:
        url = str(getattr(model, 'URL', '') or '')
        m = re.search(r'/PyScript(?:Form)?/([^/?#&]+)', url)
        if m:
            return m.group(1)
    except:
        pass
    return DC_SCRIPT_ID

# =====================================================================
# SETTINGS STORAGE
# Single source of truth for what used to be hardcoded module constants.
# Stored as JSON in TextContent('PaymentManager_Settings'); first load
# bootstraps from the legacy PM_EmailSenders dict so existing installs
# don't lose their per-program sender mappings.
# =====================================================================
PM_SETTINGS_KEY = 'PaymentManager_Settings'

# General Settings (defaults -- override via Settings UI)
DEFAULT_PROGRAM_ID = 0
PAGE_TITLE = "Payment Manager"

# =====================================================================
# WHO CAN USE IT
# The #roles line at the top of this file only protects /PyScript.
# TouchPoint does not check it on /PyScriptForm, which is how this page
# runs, so the page checks roles itself on every request.
# =====================================================================
PM_USE_ROLES = ('Finance', 'FinanceAdmin', 'ManageTransactions', 'Admin')
PM_ADMIN_ROLES = ('FinanceAdmin', 'Admin')
# Changing settings, the email templates, or installing an update
PM_ADMIN_ACTIONS = ('save_settings', 'save_template', 'reset_template', 'apply_update',
                    'sq_items', 'sq_orgs', 'sq_item_map', 'sq_item_rule',
                    'sq_save_token', 'sq_locations', 'sq_save_mapping', 'sq_pair_start',
                    'sq_pair_check', 'sq_pair_cancel', 'sq_remove_device')


def pm_tx_where(tx_id):
    """Which payment line a receipt action means. The receipt list sends '#<row number>', which
    is unique. TransactionId is not: every payment one staff member records through Payment
    Manager gets the same 'Adjustment (<their PeopleId>)', so matching on it found whichever
    of their payments came first (someone else's receipt). The text match is kept only for
    an older page that still sends it."""
    m = re.match(r'^#(\d{1,12})$', tx_id or '')
    if m:
        return 't.Id = %d' % int(m.group(1))
    return "t.TransactionId = '" + (tx_id or '').replace("'", "''") + "'"


def pm_has_role(roles):
    """True when the signed-in user has any of these roles. Any error means no."""
    for r in roles:
        try:
            if model.UserIsInRole(r):
                return True
        except:
            pass
    return False


def pm_denied_page(msg):
    return ('<div style="max-width:560px;margin:60px auto;padding:20px 24px;border:1px solid #e0c5c5;'
            'border-radius:8px;background:#fdf3f3;color:#5c1f1f;font-family:Segoe UI,Helvetica,Arial,sans-serif;">'
            '<h3 style="margin:0 0 8px;">Payment Manager</h3><p style="margin:0;">' + msg + '</p></div>')

# =====================================================================
# JSON THAT SURVIVES NAMES WITH ACCENTS
# IronPython's json.dumps breaks on non-ASCII text, so everything new in
# 2.7.0 (Square Terminal) builds its JSON with this instead.
# =====================================================================
def _pm_json_str(s):
    if not isinstance(s, (str, unicode)):
        s = unicode(s)
    out = ['"']
    for ch in s:
        try:
            c = ord(ch)
        except Exception:
            out.append('\\ufffd')
            continue
        if c == 0x22:
            out.append('\\"')
        elif c == 0x5C:
            out.append('\\\\')
        elif c == 0x0A:
            out.append('\\n')
        elif c == 0x0D:
            out.append('\\r')
        elif c == 0x09:
            out.append('\\t')
        elif c < 0x20 or c >= 0x7F:
            out.append('\\u%04x' % c)
        else:
            out.append(chr(c))
    out.append('"')
    return ''.join(out)


def _pm_json(o):
    if o is None:
        return 'null'
    if o is True:
        return 'true'
    if o is False:
        return 'false'
    if isinstance(o, (int, long)):
        return str(o)
    if isinstance(o, float):
        return 'null' if o != o else repr(o)
    if isinstance(o, (str, unicode)):
        return _pm_json_str(o)
    if isinstance(o, dict):
        return '{' + ','.join(_pm_json_str(unicode(k)) + ':' + _pm_json(v) for k, v in o.items()) + '}'
    if isinstance(o, (list, tuple)):
        return '[' + ','.join(_pm_json(x) for x in o) + ']'
    return _pm_json_str(unicode(o))


def pm_safe_json(o):
    try:
        return _pm_json(o)
    except Exception as e:
        return '{"success":false,"message":' + _pm_json_str('Could not build the answer: ' + repr(e)) + '}'


# =====================================================================
# SQUARE TERMINAL (2.7.0)
# Card payments taken on a Square Terminal at the desk, recorded on the
# person's involvement like a check or cash payment.
#   * The Square access token lives in the TouchPoint setting
#     SquareAccessToken (shared with TPxi Square Finance). It is never
#     sent to the browser.
#   * The location and the paired Terminals live in Text Content
#     PaymentManager_SquareTerminal (nothing secret in it).
#   * A payment is recorded as "SQR|<note> (Square <payment id>, Visa 1234)".
#     The payment id in the note is how the page knows a Square payment is
#     already recorded, so it can never be recorded twice.
# =====================================================================
SQ_TOKEN_SETTING = 'SquareAccessToken'
SQ_HOST = 'connect.squareup.com'
SQ_VERSION = '2024-01-18'
PM_SQUARE_KEY = 'PaymentManager_SquareTerminal'
SQUARE_PAYMENT_TYPE = 'SQR|'
SQ_ID_RE = re.compile(r'^[A-Za-z0-9_:\-]{2,120}$')
SQ_REF_RE = re.compile(r'^PM:(\d{1,10}):(\d{1,10})$')
SQ_MAX_CENTS = 2500000
SQ_BRANDS = {'VISA': 'Visa', 'MASTERCARD': 'Mastercard', 'AMERICAN_EXPRESS': 'Amex',
             'DISCOVER': 'Discover', 'DISCOVER_DINERS': 'Diners', 'JCB': 'JCB',
             'CHINA_UNIONPAY': 'UnionPay', 'INTERAC': 'Interac', 'EFTPOS': 'eftpos'}

class PMSquareError(Exception):
    pass


def pm_sq_token():
    try:
        return unicode(model.Setting(SQ_TOKEN_SETTING, '') or '').strip()
    except Exception:
        return ''


def pm_sq(method, path, body=None, token=None):
    """One call to Square. Returns Square's JSON, or raises PMSquareError with Square's own words."""
    import httplib
    t = token or pm_sq_token()
    if not t:
        raise PMSquareError('No Square access token is saved yet. An admin can add one in Settings.')
    headers = {'Authorization': 'Bearer ' + t, 'Accept': 'application/json',
               'Content-Type': 'application/json', 'Square-Version': SQ_VERSION}
    conn = httplib.HTTPSConnection(SQ_HOST)
    try:
        if body is not None:
            conn.request(method, path, pm_safe_json(body), headers)
        else:
            conn.request(method, path, headers=headers)
        resp = conn.getresponse()
        raw = resp.read()
        status = resp.status
    finally:
        try:
            conn.close()
        except Exception:
            pass
    try:
        data = json.loads(raw) if raw else {}
    except Exception:
        data = {}
    if not isinstance(data, dict):
        data = {}   # an answer that is not an object never reaches the callers' .get()
    if status < 200 or status >= 300:
        errs = data.get('errors') or [] if isinstance(data, dict) else []
        detail = ''
        if errs:
            detail = errs[0].get('detail') or errs[0].get('code') or ''
        if status in (401, 403):
            raise PMSquareError('Square refused the access token (%s). %s' % (status, detail or 'It may have been revoked or lack a permission.'))
        raise PMSquareError('Square answered %s. %s' % (status, detail))
    return data


def pm_sq_config():
    """Square Terminal setup: locations (from Square), the default location, which location each
    program uses, the paired Terminals (each at one location), and a pairing in progress."""
    d = {}
    try:
        raw = model.TextContent(PM_SQUARE_KEY)
        if raw:
            d = json.loads(raw)
    except Exception:
        d = {}
    if not isinstance(d, dict):
        d = {}
    if not isinstance(d.get('locations'), dict):
        d['locations'] = {}
    if not isinstance(d.get('programs'), dict):
        d['programs'] = {}
    d['default_location'] = d.get('default_location') or ''
    if not isinstance(d.get('devices'), list):
        d['devices'] = []
    if not isinstance(d.get('pending'), dict):
        d['pending'] = None
    if not isinstance(d.get('items'), dict):
        d['items'] = {}
    if d.get('item_rule') not in ('require', 'default', 'none'):
        d['item_rule'] = 'none'
    if not isinstance(d.get('default_item'), dict):
        d['default_item'] = None
    if not isinstance(d.get('check'), dict):
        d['check'] = {}
    if not isinstance(d.get('token_saved'), dict):
        d['token_saved'] = {}
    # an early 2.7.0 build kept a single location
    old = d.pop('location_id', '') or ''
    old_name, old_cur = d.pop('location_name', ''), d.pop('currency', '') or 'USD'
    if old:
        d['locations'].setdefault(old, {'name': old_name or old, 'currency': old_cur})
        if not d['default_location']:
            d['default_location'] = old
        for x in d['devices']:
            if isinstance(x, dict) and not x.get('location_id'):
                x['location_id'] = old
    return d


def pm_sq_config_save(d):
    model.WriteContentText(PM_SQUARE_KEY, pm_safe_json(d), '')


def pm_sq_ready(cfg=None):
    """Card payments can be offered: a token and at least one paired Terminal."""
    cfg = cfg or pm_sq_config()
    return bool(cfg.get('devices') and pm_sq_token())


def pm_sq_org_program(oid):
    """(program id, program name) of an involvement, by its main division, as the views group it."""
    try:
        r = q.QuerySqlTop1("SELECT TOP 1 d.ProgId, p.Name FROM Organizations o WITH (NOLOCK) "
                           "LEFT JOIN Division d WITH (NOLOCK) ON d.Id = o.DivisionId "
                           "LEFT JOIN Program p WITH (NOLOCK) ON p.Id = d.ProgId WHERE o.OrganizationId = %d" % int(oid))
        if r and getattr(r, 'ProgId', None):
            return (int(r.ProgId), unicode(getattr(r, 'Name', '') or ''))
    except Exception:
        pass
    return (0, '')


def pm_sq_item_for(cfg, oid):
    """(item, why) for an involvement's card payments. why: 'involvement' (its own item), 'default'
    (the default item), 'none' (rung up with no item) or 'require' (an item is needed first)."""
    it = (cfg.get('items') or {}).get(str(oid))
    if isinstance(it, dict) and it.get('id'):
        return (it, 'involvement')
    rule = cfg.get('item_rule') or 'none'
    if rule == 'default':
        d = cfg.get('default_item')
        return (d, 'default') if isinstance(d, dict) and d.get('id') else (None, 'require')
    if rule == 'require':
        return (None, 'require')
    return (None, 'none')


def pm_sq_clean_item(raw):
    """An item as the page sends it ({id, label, pricing, price}), checked. None when it is not one."""
    try:
        d = json.loads(raw) if isinstance(raw, basestring) else raw
    except Exception:
        return None
    if not isinstance(d, dict) or not SQ_ID_RE.match(unicode(d.get('id') or '')):
        return None
    price = d.get('price')
    return {'id': unicode(d['id']), 'label': unicode(d.get('label') or 'Square item')[:120],
            'pricing': 'variable' if d.get('pricing') == 'variable' else 'fixed',
            'price': int(price) if isinstance(price, (int, long, float)) else None}


def pm_money(cents):
    return '$' + '{:,.2f}'.format((cents or 0) / 100.0)


def pm_sq_location_for(cfg, prog_id):
    """(location id, why) for a program's card payments. The id is '' when card payments are off
    for it (why 'off') or it has no location and there is no default (why 'unset')."""
    v = (cfg.get('programs') or {}).get(str(prog_id), '') if prog_id else ''
    if v == 'none':
        return ('', 'off')
    if v and v in cfg['locations']:
        return (v, 'program')
    dflt = cfg.get('default_location') or ''
    if dflt and dflt in cfg['locations']:
        return (dflt, 'default')
    return ('', 'unset')


def pm_new_key():
    try:
        import System
        return str(System.Guid.NewGuid())
    except Exception:
        import random
        return '%032x' % random.getrandbits(128)


SQ_OPAQUE_ID = re.compile(r'^[A-Za-z0-9_\-]{6,120}$')


def pm_like_id(sid):
    """A Square id inside a SQL LIKE: '_' is a wildcard there, so it is bracketed. (Ids are
    checked against SQ_OPAQUE_ID first, so nothing else needs escaping.)"""
    return unicode(sid).replace('_', '[_]')


def pm_sq_recorded(payment_id):
    """The TouchPoint transaction that already holds this Square payment, or None."""
    if not payment_id or not SQ_OPAQUE_ID.match(payment_id):
        return None
    try:
        r = q.QuerySqlTop1("SELECT TOP 1 Id FROM dbo.[Transaction] WITH (NOLOCK) "
                           "WHERE [Message] LIKE 'SQR|%%(Square %s%%' AND [Message] NOT LIKE 'SQR|Refund of Square payment%%'"
                           % pm_like_id(payment_id))
        if r and getattr(r, 'Id', None):
            return int(r.Id)
    except Exception:
        pass
    return None


SQ_ACTIVE = ('PENDING', 'IN_PROGRESS', 'CANCEL_REQUESTED')


def pm_sq_busy(device_id=None):
    """Terminals waiting on a card payment right now: {device id: that checkout}, newest first.
    Several computers can send to one Terminal, and Square queues a second checkout behind the
    first, so a family could be asked to pay twice. One search over the last 15 minutes (Square
    stops waiting after 5). Raises PMSquareError when Square cannot be asked."""
    from datetime import timedelta
    since = (datetime.utcnow() - timedelta(minutes=15)).strftime('%Y-%m-%dT%H:%M:%SZ')
    flt = {'created_at': {'start_at': since}}
    if device_id:
        flt['device_id'] = device_id
    data = pm_sq('POST', '/v2/terminals/checkouts/search',
                 {'query': {'filter': flt, 'sort': {'sort_order': 'DESC'}}, 'limit': 100})
    out = {}
    for co in data.get('checkouts') or []:
        if not isinstance(co, dict) or (co.get('status') or '') not in SQ_ACTIVE:
            continue
        dev = (co.get('device_options') or {}).get('device_id') or ''
        if dev and dev not in out:
            out[dev] = co
    return out


def pm_sq_busy_text(co):
    """'waiting on a $25.00 card payment started 2 minutes ago'"""
    amt = pm_money(int((co.get('amount_money') or {}).get('amount') or 0))
    ago = ''
    try:
        started = datetime.strptime(unicode(co.get('created_at') or '')[:19], '%Y-%m-%dT%H:%M:%S')
        mins = int((datetime.utcnow() - started).total_seconds() / 60)
        ago = ' just now' if mins < 1 else (' 1 minute ago' if mins == 1 else ' %d minutes ago' % mins)
    except Exception:
        pass
    return 'waiting on a ' + amt + ' card payment started' + (ago or ' a moment ago')


# ---- refunds (2.8.0)
# Refunding a Square card payment sends the money back to the card through Square and always
# leaves a paper trail in TouchPoint: a refund line (SQR|Refund of Square payment <payment id>:
# <reason> (Square refund <refund id>, card, by <name>)) that puts the amount back on their
# balance, and, when the fee should stay at zero, an ADJ| line reducing the fee by the same amount.
PM_REFUND_ROLES = ('Finance', 'FinanceAdmin', 'Admin')
PM_REFUND_ACTIONS = ('sq_refund_info', 'sq_refund', 'sq_refund_record')
SQ_PAY_IN_MSG = re.compile(r'\(Square (?!refund )([A-Za-z0-9_\-]{6,120})')
SQ_REFUND_LINE = re.compile(r'^SQR\|Refund of Square payment ([A-Za-z0-9_\-]{6,120}):')
SQ_KEY_RE = re.compile(r'^[A-Za-z0-9\-]{16,64}$')


def pm_sq_pay_id_from_msg(msg):
    """The Square payment id in a recorded card payment ('SQR|... (Square <id>, Visa 1234)'),
    from Payment Manager or TPxi OneVisit. '' for anything else, refund lines included."""
    msg = unicode(msg or '')
    if not msg.startswith('SQR|') or msg.startswith('SQR|Refund of Square payment'):
        return ''
    m = SQ_PAY_IN_MSG.search(msg)
    return m.group(1) if m else ''


def pm_sq_refund_recorded(refund_id):
    """The TouchPoint line that already holds this Square refund, or None."""
    if not refund_id or not SQ_OPAQUE_ID.match(refund_id):
        return None
    try:
        r = q.QuerySqlTop1("SELECT TOP 1 Id FROM dbo.[Transaction] WITH (NOLOCK) "
                           "WHERE [Message] LIKE 'SQR|%%(Square refund %s%%'" % pm_like_id(refund_id))
        if r and getattr(r, 'Id', None):
            return int(r.Id)
    except Exception:
        pass
    return None


def pm_receipt_links(rows):
    """Receipts: a Square card payment says how much TouchPoint has refunded of it (refundedTP),
    and a refund line says which payment it refunds (refundOf: {tx, date})."""
    pays, refs = {}, []
    for r in rows:
        msg = unicode(r.get('message') or '')
        m = SQ_REFUND_LINE.match(msg)
        if m:
            refs.append((r, m.group(1)))
            continue
        pid = pm_sq_pay_id_from_msg(msg)
        if pid and float(r.get('amount') or 0) > 0:
            pays.setdefault(pid, []).append(r)
    ids = list(pays.keys())[:200]
    done = {}
    for i in range(0, len(ids), 40):
        cond = ' OR '.join("[Message] LIKE 'SQR|Refund of Square payment %s:%%'" % pm_like_id(x) for x in ids[i:i + 40])
        for t in q.QuerySql("SELECT [Message], amt FROM dbo.[Transaction] WITH (NOLOCK) WHERE voided IS NULL AND (" + cond + ")"):
            m = SQ_REFUND_LINE.match(unicode(t.Message or ''))
            if m:
                done[m.group(1)] = done.get(m.group(1), 0.0) + abs(float(t.amt or 0))
    for pid, rs in pays.items():
        if done.get(pid):
            for r in rs:
                r['refundedTP'] = round(done[pid], 2)
    for r, pid in refs[:100]:
        hit = q.QuerySqlTop1("SELECT TOP 1 Id, FORMAT(TransactionDate, 'yyyy-MM-dd') D FROM dbo.[Transaction] WITH (NOLOCK) "
                             "WHERE [Message] LIKE 'SQR|%%(Square %s%%' AND [Message] NOT LIKE 'SQR|Refund of Square payment%%'"
                             % pm_like_id(pid))
        if hit and getattr(hit, 'Id', None):
            r['refundOf'] = {'tx': int(hit.Id), 'date': unicode(getattr(hit, 'D', '') or '')}
    return rows


SQ_REFUND_PARTS = re.compile(r'^SQR\|Refund of Square payment ([A-Za-z0-9_\-]{6,120}): (.*) \(Square refund '
                             r'([A-Za-z0-9_\-]{6,120})(?:, (.+?))?, by ([^)]*)\)\s*$')


def pm_h(s):
    return (unicode(s or '').replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            .replace('"', '&quot;'))


def pm_sq_refund_parts(msg):
    """A refund line taken apart: {payid, reason, rid, card, who}, or None. The reason drops the
    staff-only '[refunded in Square, recorded later]' marker."""
    m = SQ_REFUND_PARTS.match(unicode(msg or ''))
    if not m:
        return None
    why = m.group(2).replace(' [refunded in Square, recorded later]', '').strip()
    return {'payid': m.group(1), 'reason': '' if why == 'No reason given' else why, 'rid': m.group(3),
            'card': m.group(4) or '', 'who': m.group(5) or ''}


def pm_sq_refunds_of(payid):
    """Refund lines TouchPoint has for one Square payment, oldest first: [{date, amount, card, reason}]."""
    out = []
    if not payid or not SQ_OPAQUE_ID.match(payid):
        return out
    for t in q.QuerySql("SELECT FORMAT(TransactionDate, 'yyyy-MM-dd') D, amt, [Message] FROM dbo.[Transaction] WITH (NOLOCK) "
                        "WHERE [Message] LIKE 'SQR|Refund of Square payment %s:%%' AND voided IS NULL ORDER BY TransactionDate"
                        % pm_like_id(payid)):
        parts = pm_sq_refund_parts(getattr(t, 'Message', '')) or {}
        out.append({'date': unicode(getattr(t, 'D', '') or ''), 'amount': abs(float(getattr(t, 'amt', 0) or 0)),
                    'card': parts.get('card', ''), 'reason': parts.get('reason', '')})
    return out


def pm_user_name():
    try:
        upid = model.UserPeopleId
        if upid:
            r = q.QuerySqlTop1("SELECT TOP 1 Name FROM People WITH (NOLOCK) WHERE PeopleId = %d" % int(upid))
            return unicode(getattr(r, 'Name', '') or '')
    except Exception:
        pass
    return ''


def pm_clean_reason(s):
    """A refund reason as it goes into a TouchPoint line: one line, no '|' (the type marker) and
    no parentheses (so it can never look like a '(Square <id>' marker), at most 120 characters."""
    s = re.sub(r'\s+', ' ', unicode(s or '')).strip()
    s = s.replace('|', '/').replace('(', '[').replace(')', ']')
    return s[:120]


def pm_sq_card_label(payment):
    try:
        card = (payment.get('card_details') or {}).get('card') or {}
        brand = card.get('card_brand') or ''
        brand = SQ_BRANDS.get(brand, brand.replace('_', ' ').title())
        last4 = card.get('last_4') or ''
        return (brand + ' ' + last4).strip()
    except Exception:
        return ''


def pm_cents(amount_text):
    """'25', '25.5', '25.50' to 2550. None when it is not a plain amount."""
    s = unicode(amount_text or '').strip().replace(',', '').replace('$', '')
    if not re.match(r'^\d{1,7}(\.\d{1,2})?$', s):
        return None
    whole, _, frac = s.partition('.')
    return int(whole) * 100 + int((frac + '00')[:2])


# The page's stylesheet and script (2.7.0). Plain strings, not .format() templates.
PM_CSS = r'''<style>
#pm{--ink:#1f2937;--ink2:#374151;--muted:#6b7280;--line:#e5e7eb;--line2:#d1d5db;--soft:#f9fafb;--soft2:#f3f4f6;
--brand:#1e3a5f;--brand2:#2c5282;--brandsoft:#eef2f7;--good:#166534;--goodsoft:#dcfce7;--bad:#991b1b;--badsoft:#fee2e2;
--warn:#92400e;--warnsoft:#fef3c7;--info:#1e40af;--infosoft:#dbeafe;
font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;color:var(--ink);font-size:14px;line-height:1.45}
#pm *{box-sizing:border-box}
#pm [hidden]{display:none!important}
#pm a{color:var(--brand2)}
#pm h3,#pm h4{color:var(--ink);font-weight:650;letter-spacing:-.01em}

/* top bar */
#pm .pm-top{max-width:1200px;margin:6px auto 14px;padding:0 20px;display:flex;align-items:center;gap:14px;flex-wrap:wrap}
#pm .pm-brand{display:flex;align-items:baseline;gap:8px;margin-right:6px}
#pm .pm-title{font-size:20px;font-weight:700;color:var(--brand);letter-spacing:-.02em}
#pm .pm-ver{font-size:11px;color:var(--muted)}
#pm .pm-tabs{display:flex;background:var(--soft2);border:1px solid var(--line);border-radius:10px;padding:3px;gap:2px;flex-wrap:wrap}
#pm .pm-tabs button{border:0;background:transparent;color:var(--ink2);padding:6px 14px;border-radius:7px;font-size:13px;font-weight:550;cursor:pointer;line-height:1.3}
#pm .pm-tabs button:hover{background:#fff}
#pm .pm-tabs button.on{background:#fff;color:var(--brand);box-shadow:0 1px 2px rgba(16,24,40,.12)}
#pm .pm-topr{margin-left:auto;display:flex;align-items:center;gap:6px;flex-wrap:wrap}
#pm .pm-chip{display:inline-flex;align-items:center;gap:6px;font-size:12px;color:var(--good);background:var(--goodsoft);border-radius:999px;padding:3px 10px;font-weight:600}
#pm .pm-chip.off{color:var(--muted);background:var(--soft2)}
#pm .pm-dot{width:7px;height:7px;border-radius:50%;background:currentColor;display:inline-block}

/* page frame */
#pm .pm-container{max-width:1200px;margin:0 auto 24px;padding:0 20px}
#pm .pm-header{background:transparent;border:0;padding:0 0 12px;margin-bottom:4px;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;border-radius:0}
#pm .pm-header h3{margin:0;font-size:18px;color:var(--ink)}
#pm .pm-header h3 .fa{color:var(--muted);font-size:15px}
#pm .pm-actions{display:flex;gap:8px;flex-wrap:wrap}
#pm .pm-search{margin-bottom:12px}
#pm .form-control,#pm .pm-search .form-control{width:100%;max-width:420px;height:auto;padding:8px 12px;border:1px solid var(--line2);border-radius:8px;font-size:14px;color:var(--ink);background:#fff;box-shadow:none}
#pm .form-control:focus,#pm input:focus,#pm select:focus,#pm textarea:focus{outline:2px solid #93c5fd;outline-offset:0;border-color:#93c5fd}
#pm .pm-content{background:#fff;border:1px solid var(--line);border-radius:12px;overflow-x:auto;box-shadow:0 1px 2px rgba(16,24,40,.04)}

/* tables */
#pm .pm-table{width:100%;border-collapse:collapse;margin:0;font-size:14px}
#pm .pm-table thead th{background:var(--soft);color:var(--muted);font-size:11.5px;font-weight:650;text-transform:uppercase;letter-spacing:.05em;padding:10px 14px;border:0;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
#pm .pm-table td{padding:12px 14px;border:0;border-bottom:1px solid var(--soft2);vertical-align:top}
#pm .pm-table tbody tr:hover>td{background:#fbfcfe}
#pm .pm-table tbody tr:last-child>td{border-bottom:0}
#pm .pm-table tfoot th,#pm .pm-table tfoot td{background:var(--soft);color:var(--ink);font-weight:650;padding:12px 14px;border-top:1px solid var(--line);text-align:left}
#pm .pm-table tfoot th.pm-currency{text-align:right}
#pm .pm-table tfoot th.pm-center{text-align:center}
#pm tr.pm-org-group-header{background:var(--brandsoft)!important;color:var(--brand)!important}
#pm tr.pm-org-group-header th{color:var(--brand)!important;font-weight:650;border-top:1px solid var(--line);border-bottom:1px solid var(--line)}
#pm tr.pm-org-group-header th .fa{opacity:.6}
#pm tr.pm-charge-row>td{background:var(--soft)!important}
#pm .pm-currency{text-align:right;font-weight:650;color:var(--ink);font-variant-numeric:tabular-nums;white-space:nowrap}
#pm .pm-positive{color:var(--good)}
#pm .pm-negative{color:var(--bad)}
#pm .pm-center{text-align:center}
#pm .pm-contact{color:var(--muted);font-size:12.5px;margin-top:3px}
#pm .pm-muted{color:var(--muted)}
#pm .pm-btn-group{display:flex;flex-direction:column;gap:5px;min-width:128px}

/* buttons */
#pm .btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;padding:7px 13px;border:1px solid var(--line2);border-radius:8px;background:#fff;color:var(--ink2);font-size:13px;font-weight:550;line-height:1.25;cursor:pointer;text-decoration:none;text-align:center;white-space:nowrap;transition:background .12s,border-color .12s,box-shadow .12s;box-shadow:0 1px 1px rgba(16,24,40,.04);transform:none;opacity:1}
#pm .btn:hover{background:var(--soft);border-color:#9ca3af;transform:none;opacity:1}
#pm .btn:disabled{opacity:.55;cursor:default}
#pm .btn .fa{margin:0}
#pm .btn-sm{padding:5px 10px;font-size:12px;border-radius:7px}
#pm .btn-primary{background:var(--brand);border-color:var(--brand);color:#fff}
#pm .btn-primary:hover{background:var(--brand2);border-color:var(--brand2);color:#fff}
#pm .btn-success{background:var(--good);border-color:var(--good);color:#fff}
#pm .btn-success:hover{background:#15803d;color:#fff}
#pm .btn-secondary{background:#fff;border-color:var(--line2);color:var(--ink2)}
#pm .btn-ghost{background:transparent;border-color:transparent;box-shadow:none;color:var(--ink2)}
#pm .btn-ghost:hover{background:var(--soft2);border-color:transparent}
#pm .btn-outline-primary{color:var(--brand2);border-color:#bfd0e6}
#pm .btn-outline-primary:hover{background:var(--brandsoft);border-color:var(--brand2)}
#pm .btn-outline-success{color:var(--good);border-color:#bbe5c8}
#pm .btn-outline-success:hover{background:#f0fdf4;border-color:var(--good)}
#pm .btn-outline-info{color:var(--info);border-color:#c7d7fb}
#pm .btn-outline-info:hover{background:#eff6ff;border-color:var(--info)}
#pm .btn-outline-secondary{color:var(--ink2);border-color:var(--line2)}
#pm .btn-danger{background:var(--bad);border-color:var(--bad);color:#fff}
#pm .btn-danger:hover{background:#7f1d1d;color:#fff}
#pm .fa{margin-right:2px}

/* alerts and toasts */
#pm .alert{padding:11px 14px;margin-bottom:12px;border:1px solid transparent;border-radius:10px;font-size:13.5px}
#pm .alert-warning{color:var(--warn);background:var(--warnsoft);border-color:#fde68a}
#pm .alert-danger{color:var(--bad);background:var(--badsoft);border-color:#fecaca}
#pm .alert-success{color:var(--good);background:var(--goodsoft);border-color:#bbf7d0}
#pm .alert-info{color:var(--info);background:var(--infosoft);border-color:#bfdbfe}
#pm #alertContainer{position:fixed;top:16px;right:16px;z-index:10050!important;display:flex;flex-direction:column;gap:8px;max-width:min(420px,calc(100vw - 32px))}
#pm #alertContainer .alert{margin:0;box-shadow:0 8px 24px rgba(16,24,40,.16)}

/* loading */
#pm .pm-loading{position:fixed;inset:0;background:rgba(255,255,255,.55);display:none;align-items:center;justify-content:center;z-index:9999;backdrop-filter:blur(1px)}
#pm .pm-loading-spinner{text-align:center;padding:18px 22px;background:#fff;border-radius:12px;box-shadow:0 8px 24px rgba(16,24,40,.16);color:var(--muted);font-size:13px}
#pm .pm-spin{width:34px;height:34px;border:3px solid var(--line);border-top-color:var(--brand);border-radius:50%;animation:pmspin .8s linear infinite;margin:0 auto}
@keyframes pmspin{to{transform:rotate(360deg)}}
@keyframes spin{to{transform:rotate(360deg)}}
#pm .pm-hidden{display:none!important}

/* email views */
#pm .email-meta{margin-bottom:20px;padding:16px 18px;background:var(--soft);border:1px solid var(--line);border-radius:10px}
#pm .email-meta h4,#pm .email-body h4{margin-top:0;color:var(--ink)}
#pm .email-body{padding:18px}
#pm .email-content{border:1px solid var(--line);border-radius:10px;padding:18px;background:#fff;min-height:300px}

/* dialogs */
#pm .pm-modal{position:fixed;inset:0;background:rgba(17,24,39,.45);z-index:10000;display:none;align-items:center;justify-content:center;padding:16px}
#pm .pm-dialog{background:#fff;border-radius:14px;width:100%;max-width:480px;max-height:92vh;overflow:auto;box-shadow:0 20px 50px rgba(16,24,40,.3)}
#pm .pm-dhead{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:16px 20px 0}
#pm .pm-dhead h3{margin:0;font-size:17px}
#pm .pm-x{background:none;border:0;font-size:24px;line-height:1;color:var(--muted);cursor:pointer;padding:2px 6px;border-radius:6px}
#pm .pm-x:hover{background:var(--soft2)}
#pm .pm-dbody{padding:14px 20px 20px}
#pm .pm-dfoot{display:flex;justify-content:flex-end;gap:8px;margin-top:18px;flex-wrap:wrap}
#pm .pm-field{margin-top:14px}
#pm .pm-lbl{display:block;font-size:12.5px;font-weight:600;color:var(--ink2);margin-bottom:6px}
#pm .pm-field input[type=text],#pm .pm-field input[type=number],#pm .pm-field input[type=password],#pm .pm-field select{width:100%;padding:9px 11px;border:1px solid var(--line2);border-radius:8px;font-size:14px;color:var(--ink);background:#fff;height:auto}
#pm .pm-money{position:relative}
#pm .pm-money span{position:absolute;left:11px;top:50%;transform:translateY(-50%);color:var(--muted);font-size:15px}
#pm .pm-money input{padding-left:24px!important;font-size:18px!important;font-weight:650;font-variant-numeric:tabular-nums}
#pm .pm-payer{background:var(--soft);border:1px solid var(--line);border-radius:10px;padding:10px 12px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}
#pm .pm-payer-name{font-weight:650}
#pm .pm-payer-due{font-size:13px;color:var(--muted)}
#pm .pm-payer-due span{color:var(--ink);font-weight:650;font-variant-numeric:tabular-nums}
#pm .pm-seg{display:flex;gap:6px;flex-wrap:wrap}
#pm .pm-seg label{margin:0;flex:1 1 auto;cursor:pointer;font-weight:normal}
#pm .pm-seg input{position:absolute;opacity:0;width:1px;height:1px}
#pm .pm-seg span{display:block;text-align:center;padding:9px 12px;border:1px solid var(--line2);border-radius:9px;font-size:13.5px;font-weight:600;color:var(--ink2);background:#fff;white-space:nowrap}
#pm .pm-seg input:checked+span{border-color:var(--brand);background:var(--brandsoft);color:var(--brand);box-shadow:inset 0 0 0 1px var(--brand)}
#pm .pm-seg input:focus-visible+span{outline:2px solid #93c5fd}
#pm .pm-help{font-size:12px;color:var(--muted);margin-top:5px}
#pm .pm-refopt{display:flex;gap:9px;align-items:flex-start;padding:9px 11px;border:1px solid var(--line2);border-radius:9px;margin:6px 0 0;font-weight:normal;cursor:pointer;font-size:13.5px;line-height:1.4}
#pm .pm-refopt input{margin-top:3px;flex:0 0 auto}
#pm .pm-unrec{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-top:8px;color:var(--ink);font-size:13px}
#pm .pm-refopt:has(input:checked){border-color:var(--brand);background:var(--brandsoft)}

/* terminal wait */
#pm .pm-term{text-align:center;padding:8px 0 4px}
#pm .pm-term-amt{font-size:34px;font-weight:700;letter-spacing:-.02em;font-variant-numeric:tabular-nums;color:var(--ink)}
#pm .pm-term-who{color:var(--muted);font-size:13px;margin-top:2px}
#pm .pm-term-state{margin:18px auto 0;display:inline-flex;align-items:center;gap:10px;padding:8px 14px;border-radius:999px;background:var(--soft2);color:var(--ink2);font-weight:600;font-size:13.5px}
#pm .pm-term-state.ok{background:var(--goodsoft);color:var(--good)}
#pm .pm-term-state.bad{background:var(--badsoft);color:var(--bad)}
#pm .pm-term-state.warn{background:var(--warnsoft);color:var(--warn)}
#pm .pm-pulse{width:9px;height:9px;border-radius:50%;background:currentColor;animation:pmpulse 1.2s ease-in-out infinite}
@keyframes pmpulse{0%,100%{opacity:.25}50%{opacity:1}}
#pm .pm-term-hint{font-size:13px;color:var(--muted);margin-top:12px;line-height:1.5}

/* banners and settings */
#pm .pm-banner{max-width:1200px;margin:0 auto 12px;padding:0 20px}
#pm .pm-banner .in{background:var(--warnsoft);border:1px solid #fde68a;color:var(--warn);border-radius:12px;padding:12px 14px}
#pm .pm-banner .row{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:8px 0;border-top:1px solid #fde68a;color:var(--ink)}
#pm .pm-banner .row:first-of-type{border-top:0}
#pm .pm-banner .row .amt{font-weight:700;font-variant-numeric:tabular-nums}
#pm .pm-banner .row .sub{color:var(--muted);font-size:12.5px}
#pm .pm-banner .row .btn{margin-left:auto}
#pm .pm-sqtab .stat{display:flex;gap:8px;flex-wrap:wrap;margin:8px 0}
#pm .pm-sqtab .rowin label{white-space:nowrap}
#pm .pm-sqtab .rowin button{flex:0 0 auto}
#pm .pm-sqtab .dev{display:flex;align-items:center;gap:8px;background:#fff;border:1px solid var(--line);border-radius:9px;padding:7px 10px;margin-top:6px}
#pm .pm-sqtab .dev b{flex:1;font-weight:600}
#pm .pm-sqtab .rowin{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-top:8px}
#pm .pm-sqtab .rowin input,#pm .pm-sqtab .rowin select{flex:1 1 200px;min-width:0;padding:8px 10px;border:1px solid var(--line2);border-radius:8px;font-size:13.5px;background:#fff}
#pm .pm-code{font-family:ui-monospace,Menlo,Consolas,monospace;font-size:30px;font-weight:700;letter-spacing:.18em;color:var(--brand);background:#fff;border:1px dashed var(--brand2);border-radius:10px;padding:10px 16px;display:inline-block;margin:8px 0}
#pm .pm-ask-msg{white-space:pre-line;color:var(--ink2);font-size:14px}
#pm .pm-sqh{font-size:14px;font-weight:650;color:var(--brand);margin:20px 0 6px}
#pm .pm-sqprogs{max-height:300px;overflow:auto;border:1px solid var(--line);border-radius:10px;background:#fff;margin-top:8px}
#pm .pm-sqprogs .pm-table td{padding:6px 12px;vertical-align:middle}
#pm .pm-sqprogs select{width:100%;padding:5px 8px;border:1px solid var(--line2);border-radius:7px;font-size:13px;background:#fff}
#pm .pm-sqprogs tr.chg td{background:#fffbeb}
#pm .pm-sqloc{font-size:12px;font-weight:650;color:var(--muted);text-transform:uppercase;letter-spacing:.05em;margin:10px 0 2px}
#pm .pm-guide{margin-top:22px;border-top:1px solid var(--line);padding-top:4px}
#pm .pm-guide details{border:1px solid var(--line);border-radius:10px;margin-top:8px;background:#fff}
#pm .pm-guide summary{cursor:pointer;padding:10px 14px;font-weight:600;color:var(--ink)}
#pm .pm-guide details[open] summary{border-bottom:1px solid var(--soft2)}
#pm .pm-guide ol,#pm .pm-guide ul{margin:10px 0 6px;padding-left:34px;line-height:1.55;font-size:13.5px}
#pm .pm-guide li{margin:3px 0}
#pm .pm-guide p{margin:6px 14px 12px;font-size:13px;color:var(--muted);line-height:1.5}
#pm .pm-secret{-webkit-text-security:disc;font-family:ui-monospace,Menlo,Consolas,monospace}
#pm .pm-tok{border:1px solid var(--line);border-radius:12px;padding:12px 14px;background:#fff}
#pm .pm-tok.ok{border-color:#bbf7d0;background:#f6fef9}
#pm .pm-tok.bad{border-color:#fecaca;background:#fef6f6}
#pm .pm-tok.none{border-color:#fde68a;background:#fffdf3}
#pm .pm-tok .t{font-weight:650;display:flex;align-items:center;gap:8px}
#pm .pm-tok .t .ic{width:22px;height:22px;border-radius:50%;display:inline-flex;align-items:center;justify-content:center;font-size:13px;color:#fff;background:var(--muted)}
#pm .pm-tok.ok .t .ic{background:var(--good)}
#pm .pm-tok.bad .t .ic{background:var(--bad)}
#pm .pm-tok.none .t .ic{background:#d97706}
#pm .pm-tok .l{font-size:13px;color:var(--ink2);margin-top:5px}
#pm .pm-tok code{background:var(--soft2);border-radius:5px;padding:1px 6px;font-size:12.5px}
#pm .pm-pick{border:1px solid var(--line);border-radius:10px;background:#fff;margin-top:6px;max-height:240px;overflow:auto}
#pm .pm-pick button{display:block;width:100%;text-align:left;border:0;border-bottom:1px solid var(--soft2);background:#fff;padding:8px 12px;cursor:pointer;font-size:13px;color:var(--ink)}
#pm .pm-pick button:hover{background:var(--brandsoft)}
#pm .pm-pick button small{color:var(--muted);margin-left:6px}
#pm .pm-chosen{display:inline-flex;align-items:center;gap:6px;background:var(--brandsoft);color:var(--brand);border-radius:8px;padding:5px 10px;font-size:13px;font-weight:600}
#pm .pm-radios label{display:flex;gap:8px;align-items:flex-start;font-weight:normal;margin:6px 0;cursor:pointer;font-size:13.5px}
#pm .pm-radios input{margin-top:3px}
#pm .pm-subnav{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0 4px;padding-bottom:10px;border-bottom:1px solid var(--line)}
#pm .pm-subnav button{display:inline-flex;align-items:center;gap:7px;border:1px solid var(--line2);background:#fff;color:var(--ink2);border-radius:999px;padding:6px 13px;font-size:13px;font-weight:600;cursor:pointer}
#pm .pm-subnav button:hover{background:var(--soft)}
#pm .pm-subnav button.on{background:var(--brand);border-color:var(--brand);color:#fff}
#pm .pm-sdot{width:8px;height:8px;border-radius:50%;background:#cbd5e1;display:inline-block}
#pm .pm-sdot.ok{background:#16a34a}
#pm .pm-sdot.warn{background:#d97706}
#pm .pm-subnav button.on .pm-sdot{box-shadow:0 0 0 2px #fff}
#pm .pm-cnt{background:var(--soft2);color:var(--ink2);border-radius:999px;padding:0 7px;font-size:11.5px;line-height:18px}
#pm .pm-subnav button.on .pm-cnt{background:rgba(255,255,255,.2);color:#fff}
#pm .pm-pane .pm-sqh:first-child{margin-top:12px}
#pm .pm-maplist{max-height:380px}
#pm .pm-maplist tr.grp td{background:var(--soft);color:var(--muted);font-size:11.5px;font-weight:650;text-transform:uppercase;letter-spacing:.05em;padding:6px 12px}
#pm .pm-warnline{color:var(--warn);background:var(--warnsoft);border-radius:8px;padding:7px 10px;margin-top:8px;font-size:12.5px}

@media (max-width:768px){
#pm .pm-top,#pm .pm-container,#pm .pm-banner{padding:0 12px}
#pm .pm-topr{margin-left:0;width:100%}
#pm .pm-tabs{width:100%}
#pm .pm-tabs button{flex:1}
#pm .pm-table{font-size:13px}
#pm .pm-table th,#pm .pm-table td{padding:9px 10px}
#pm .pm-btn-group{flex-direction:row;flex-wrap:wrap;min-width:0}
#pm .pm-dialog{max-width:none}
}
</style>
'''

PM_JS = r'''<script>
(function(){
var PM = window.PM_BOOT || {};
window.PM = PM;

function esc(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function money(n){ n = Number(n) || 0; return '$' + n.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}); }
window.pmEscHtml = esc;
window.pmToast = function(msg, type){ showAlert(esc(msg), type || 'success'); };

// One POST to this script. Resolves with the JSON answer; a non-JSON answer rejects.
window.pmPost = function(fields){
  var fd = new FormData();
  for (var k in fields) if (fields.hasOwnProperty(k) && fields[k] != null) fd.append(k, fields[k]);
  return fetch(getPyScriptAddress(), {method:'POST', body:fd, credentials:'same-origin'})
    .then(function(r){ return r.text(); })
    .then(function(t){ try { return JSON.parse(t); } catch(e) { throw new Error('The server sent something unexpected. Try again, or reload the page.'); } });
};

// ---------------------------------------------------------------- in-page dialogs (instead of the browser's pop-ups)
function dialog(o){
  var m = document.getElementById('pmAsk');
  m.querySelector('h3').textContent = o.title || 'Please confirm';
  m.querySelector('.pm-ask-msg').textContent = o.msg || '';
  var inp = m.querySelector('input');
  inp.hidden = !o.input; inp.value = o.value || ''; inp.placeholder = o.placeholder || '';
  var ok = m.querySelector('[data-ok]'), no = m.querySelector('[data-no]');
  ok.textContent = o.ok || 'OK';
  ok.className = 'btn ' + (o.danger ? 'btn-danger' : 'btn-primary');
  no.hidden = !!o.noCancel;
  function close(){ m.style.display = 'none'; ok.onclick = no.onclick = null; document.removeEventListener('keydown', key); }
  function key(e){ if (e.key === 'Escape') { close(); } if (e.key === 'Enter' && m.style.display === 'flex') { e.preventDefault(); ok.click(); } }
  ok.onclick = function(){ var v = inp.value; close(); if (o.onOk) o.onOk(v); };
  no.onclick = function(){ close(); if (o.onNo) o.onNo(); };
  m.style.display = 'flex';
  document.addEventListener('keydown', key);
  setTimeout(function(){ (o.input ? inp : ok).focus(); }, 30);
}
window.pmDialog = dialog;

// pmAsk stands in for the browser confirm box without restructuring the function:
// the first call shows the question and returns false; OK calls the function again,
// and that second call gets true.
var askPass = false;
window.pmAsk = function(msg, fn, args, okLabel, danger){
  if (askPass) { askPass = false; return true; }
  dialog({msg: msg, ok: okLabel || 'OK', danger: danger, onOk: function(){
    askPass = true;
    try { fn.apply(null, Array.prototype.slice.call(args || [])); } finally { askPass = false; }
  }});
  return false;
};
window.pmNotice = function(msg, title){ dialog({title: title || 'Payment Manager', msg: msg, ok: 'OK', noCancel: true}); };

// ---------------------------------------------------------------- moving between views without reloading the page
function actionOf(url){ try { return new URL(url, location.href).searchParams.get('action') || ''; } catch(e) { return ''; } }
function markTab(){
  var a = actionOf(location.href), tab = '';
  if (!a || a === 'programs' || a === 'divisions' || a === 'payers') tab = 'outstanding';
  else if (a.indexOf('history_') === 0) tab = 'history';
  else if (a === 'receipts') tab = 'receipts';
  var bs = document.querySelectorAll('#pm .pm-tabs button');
  for (var i = 0; i < bs.length; i++) bs[i].classList.toggle('on', bs[i].getAttribute('data-tab') === tab);
}
window.pmCurrentProgram = function(){
  try { return new URL(location.href).searchParams.get('ProgramID') || PM.program || ''; } catch(e) { return PM.program || ''; }
};
var navSeq = 0;
window.pmGo = function(url, push){
  var seq = ++navSeq;
  showLoading();
  fetch(url, {credentials:'same-origin'})
    .then(function(r){ if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); })
    .then(function(html){
      if (seq !== navSeq) return;
      var doc = new DOMParser().parseFromString(html, 'text/html');
      var v = doc.getElementById('pmView');
      if (!v) { location.href = url; return; }
      document.getElementById('pmView').innerHTML = v.innerHTML;
      if (push !== false) history.pushState({pm: 1}, '', url);
      markTab();
      hideLoading();
      window.scrollTo(0, 0);
    })
    .catch(function(){ location.href = url; });
};
window.addEventListener('popstate', function(e){ if (e.state && e.state.pm) pmGo(location.href, false); });
try { history.replaceState({pm: 1}, '', location.href); } catch(e) {}

// date-range forms in Payment History stay in place too
document.addEventListener('submit', function(e){
  var f = e.target;
  if (!f || !f.closest || !f.closest('#pmView')) return;
  if ((f.getAttribute('method') || 'get').toLowerCase() !== 'get') return;
  e.preventDefault();
  var qs = new URLSearchParams(new FormData(f)).toString();
  pmGo(location.pathname + '?' + qs);
});

// search boxes keep working after a view is swapped in
document.addEventListener('input', function(e){
  var id = e.target && e.target.id, table = null;
  if (id === 'searchInput') table = document.getElementById('payersTable');
  else if (id === 'transactionSearch') table = document.getElementById('transactionsTable');
  if (!table) return;
  var f = e.target.value.toLowerCase(), rows = table.querySelectorAll('tbody tr');
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (r.classList.contains('pm-charge-row') || r.classList.contains('pm-org-group-header')) continue;
    r.style.display = r.textContent.toLowerCase().indexOf(f) > -1 ? '' : 'none';
  }
});

// ---------------------------------------------------------------- Record payment: check, cash, or card on the Square Terminal
var term = {active: false, id: null, timer: null, started: 0, amount: 0, who: '', fails: 0};

function payType(){ var el = document.querySelector('input[name="PaymentType"]:checked'); return el ? el.value : 'CHK|'; }
var termFor = {org: null, data: null};
function loadTerminals(){
  var org = document.getElementById('modal-org').value, sel = document.getElementById('pmTermDevice'),
      where = document.getElementById('pmTermWhere'), btn = document.getElementById('pmPaySubmit');
  if (termFor.org === org && termFor.data) { fillTerminals(termFor.data); return; }
  sel.innerHTML = '<option value="">Loading</option>'; sel.disabled = true; btn.disabled = true; where.textContent = '';
  pmPost({action: 'sq_terminals_for', PaymentOrg: org}).then(function(d){
    if (document.getElementById('modal-org').value !== org) return;
    if (!d.success) { where.className = 'pm-warnline'; where.textContent = d.message || 'Could not load the Terminals.'; sel.innerHTML = ''; return; }
    termFor = {org: org, data: d};
    fillTerminals(d);
  }).catch(function(e){ where.className = 'pm-warnline'; where.textContent = e.message; sel.innerHTML = ''; });
}
function myTerminal(){ try { return localStorage.getItem('pmMyTerminal') || ''; } catch(e) { return ''; } }
function fillTerminals(d){
  var sel = document.getElementById('pmTermDevice'), where = document.getElementById('pmTermWhere'),
      btn = document.getElementById('pmPaySubmit'), last = '', mine = myTerminal();
  try { last = localStorage.getItem('pmTermDevice') || ''; } catch(e) {}
  if (mine && (d.devices || []).some(function(x){ return x.id === mine; })) last = mine;
  sel.innerHTML = '';
  (d.devices || []).forEach(function(x){
    var o = document.createElement('option'); o.value = x.id; o.textContent = x.name + (x.busy ? ' (busy)' : ''); if (x.id === last) o.selected = true; sel.appendChild(o);
  });
  var ok = (d.devices || []).length > 0;
  sel.disabled = !ok;
  function note(){
    if (!ok) { where.className = 'pm-warnline'; where.textContent = d.message || 'No Terminal can take this payment.'; return; }
    var cur = (d.devices || []).filter(function(x){ return x.id === sel.value; })[0];
    if (cur && cur.busy) {
      // another computer is using it; starting a payment checks again and refuses while it is busy
      where.className = 'pm-warnline';
      where.textContent = cur.name + ' is ' + cur.busy + '. Finish or cancel that one on the Terminal, or pick another Terminal.';
      return;
    }
    where.className = 'pm-help'; where.textContent = 'Paid into ' + d.location_name + ' in Square (the location for ' + d.program_name + ').';
    if (mine && sel.value !== mine && !(d.devices || []).some(function(x){ return x.id === mine; })) where.textContent += ' This computer\'s Terminal is at another location, so pick one here.';
  }
  sel.onchange = note;
  note();
  var il = document.getElementById('pmItemLine'), pick = document.getElementById('pmItemPick');
  pick.hidden = true; pick.innerHTML = '';
  var needItem = d.item_why === 'require';
  if (d.item) { il.className = 'pm-help'; il.innerHTML = 'Rung up in Square as <b>' + esc(d.item.label) + '</b>' + (d.item_why === 'default' ? ' (the default item)' : '') + '.'; }
  else if (needItem) { il.className = 'pm-warnline'; il.textContent = d.item_message; }
  else { il.className = 'pm-help'; il.textContent = 'No Square item; Square shows it as a custom amount.'; }
  if (d.admin && (needItem || d.item_why !== 'involvement')) {
    var a = document.createElement('a'); a.href = 'javascript:void(0)'; a.textContent = needItem ? ' Choose an item' : ' Give this involvement its own item';
    a.onclick = function(){ openItemPick(); }; il.appendChild(a);
  }
  if (payType() === 'SQR|') btn.disabled = !ok || needItem;
}
function openItemPick(){
  var pick = document.getElementById('pmItemPick'), org = document.getElementById('modal-org').value;
  pick.hidden = false;
  itemPicker(pick, 'Find the Square item', function(it){
    pmPost({action: 'sq_item_map', PaymentOrg: org, item_json: JSON.stringify(it)}).then(function(d){
      if (!d.success) { pmNotice(d.message); return; }
      pmToast('Item saved for this involvement.');
      termFor = {org: null, data: null}; loadTerminals();
    }).catch(function(e){ pmNotice(e.message); });
  }, true);
}
// a small search-and-pick box: Square items or TouchPoint involvements
function picker(box, action, placeholder, row, onPick, focus){
  box.innerHTML = '<div class="rowin" style="margin-top:6px"><input type="text" placeholder="' + esc(placeholder) + '"><button type="button" class="btn btn-sm">Find</button></div><div class="pm-pick" hidden></div>';
  var inp = box.querySelector('input'), btn = box.querySelector('button'), list = box.querySelector('.pm-pick');
  function find(){
    btn.disabled = true;
    pmPost({action: action, q: inp.value.trim()}).then(function(d){
      btn.disabled = false;
      if (!d.success) { pmNotice(d.message); return; }
      var rows = d.items || d.orgs || [];
      list.hidden = false;
      list.innerHTML = rows.length ? '' : '<div class="pm-help" style="padding:8px 12px;margin:0">Nothing found.</div>';
      rows.forEach(function(r){
        var b = document.createElement('button'); b.type = 'button'; b.innerHTML = row(r);
        b.onclick = function(){ list.hidden = true; onPick(r); }; list.appendChild(b);
      });
    }).catch(function(e){ btn.disabled = false; pmNotice(e.message); });
  }
  btn.onclick = find;
  inp.onkeydown = function(e){ if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); find(); } };
  if (focus) setTimeout(function(){ inp.focus(); }, 30);
}
function itemRow(r){ return esc(r.label) + '<small>' + (r.pricing === 'variable' ? 'variable price' : 'set price ' + money((r.price || 0) / 100)) + (r.sku ? ' &middot; ' + esc(r.sku) : '') + '</small>'; }
function itemPicker(box, placeholder, onPick, focus){ picker(box, 'sq_items', placeholder, itemRow, onPick, focus); }
window.pmItemPicker = itemPicker;
window.pmPayTypeChanged = function(){
  var t = payType(), card = t === 'SQR|';
  document.getElementById('pmTermRow').hidden = !card;
  document.getElementById('pmPaySubmit').disabled = false;
  if (card) loadTerminals();
  document.getElementById('pmDescLbl').textContent = t === 'CHK|' ? 'Check number or note' : (card ? 'Note (optional)' : 'Note');
  document.getElementById('PaymentDescription').placeholder = t === 'CHK|' ? 'Check #1234' : (card ? 'What the payment is for' : 'Cash at the desk');
  document.getElementById('pmPaySubmit').textContent = card ? 'Send to the Terminal' : 'Record payment';
  document.getElementById('pmCardHelp').hidden = !card;
};
document.addEventListener('change', function(e){ if (e.target && e.target.name === 'PaymentType') pmPayTypeChanged(); });

window.pmPayReset = function(){
  var ready = !!(PM.sq && PM.sq.ready);
  document.getElementById('pmPayCardOpt').hidden = !ready;
  document.getElementById('pmPayForm').hidden = false;
  document.getElementById('pmTermWait').hidden = true;
  document.getElementById('PaymentDescription').value = '';
  var chk = document.querySelector('input[name="PaymentType"][value="CHK|"]'); if (chk) chk.checked = true;
  pmPayTypeChanged();
  setTimeout(function(){ var a = document.getElementById('PaidAmount'); if (a) { a.focus(); a.select(); } }, 50);
};

function termShow(state, cls, hint, buttons){
  var s = document.getElementById('pmTermState');
  s.className = 'pm-term-state' + (cls ? ' ' + cls : '');
  s.innerHTML = (cls ? '' : '<span class="pm-pulse"></span>') + esc(state);
  document.getElementById('pmTermHint').textContent = hint || '';
  document.getElementById('pmTermCancel').hidden = buttons !== 'wait';
  document.getElementById('pmTermDone').hidden = buttons !== 'done';
  document.getElementById('pmTermAgain').hidden = buttons !== 'again';
}

window.pmTermStart = function(pid, oid, name, desc, amount){
  if (term.active || term.starting) return;   // Enter or a double click must never send a second charge
  var amt = Number(amount);
  if (!(amt > 0)) { pmToast('Enter the amount to charge.', 'warning'); return; }
  var dev = document.getElementById('pmTermDevice');
  if (!dev.value) { pmToast('Pick a Terminal.', 'warning'); return; }
  try { localStorage.setItem('pmTermDevice', dev.value); } catch(e) {}
  var btn = document.getElementById('pmPaySubmit'); btn.disabled = true; term.starting = true;
  pmPost({action: 'sq_checkout_start', pid: pid, PaymentOrg: oid, PaidAmount: amt.toFixed(2),
          PaymentDescription: desc, device_id: dev.value})
    .then(function(d){
      btn.disabled = false; term.starting = false;
      if (!d.success) {
        pmNotice(d.message || 'The Terminal could not start the payment.');
        if (d.busy) { termFor = {org: null, data: null}; loadTerminals(); }   // show which Terminals are busy now
        return;
      }
      term = {active: true, id: d.checkout_id, timer: null, started: Date.now(), amount: d.amount, who: name, fails: 0,
              device: d.device_name, retry: {pid: pid, oid: oid, name: name, desc: desc, amount: amount}};
      document.getElementById('pmPayForm').hidden = true;
      document.getElementById('pmTermWait').hidden = false;
      document.getElementById('pmTermAmt').textContent = money(d.amount);
      document.getElementById('pmTermWho').textContent = name;
      termShow('Sending to ' + d.device_name, '', 'The amount will show on the Terminal in a moment.', 'wait');
      termPoll(1500);
    })
    .catch(function(e){ btn.disabled = false; term.starting = false; pmNotice(e.message); });
};

function termPoll(wait){
  clearTimeout(term.timer);
  term.timer = setTimeout(function(){
    if (!term.active) return;
    pmPost({action: 'sq_checkout_status', checkout_id: term.id, pid: term.retry.pid, PaymentOrg: term.retry.oid}).then(termHandle).catch(function(){
      term.fails++;
      termShow('Checking with Square', 'warn', 'The connection hiccuped. Still checking; the payment is safe either way.', 'wait');
      termPoll(Math.min(10000, 2000 * term.fails));
    });
  }, wait || 2000);
}

function termHandle(d){
  if (!term.active) return;
  term.fails = 0;
  if (!d.success) { termShow('Checking with Square', 'warn', d.message || '', 'wait'); termPoll(4000); return; }
  var st = d.status;
  if (st === 'COMPLETED') {
    if (d.recorded) {
      term.active = false;
      termShow('Paid and recorded', 'ok', (d.card ? d.card + '. ' : '') + 'The receipt email is on its way.', 'done');
      return;
    }
    if (!d.final) { termShow('Paid, recording it', '', d.message || '', 'wait'); termPoll(2500); return; }
    term.active = false;
    termShow('Paid on Square, not recorded', 'bad', (d.message || '') + ' It will show at the top of Payment Manager under "paid but not recorded".', 'done');
    return;
  }
  if (st === 'CANCELED') { term.active = false; termShow('Not paid', 'bad', d.message || 'The payment was canceled.', 'again'); return; }
  if (st === 'CANCEL_REQUESTED') { termShow('Canceling', 'warn', 'If the card was already tapped, the payment is still recorded.', 'wait'); termPoll(2000); return; }
  if (st === 'IN_PROGRESS') termShow('Waiting for the card', '', 'Tap, insert or swipe on ' + (term.device || 'the Terminal') + '.', 'wait');
  else termShow('Sending to ' + (term.device || 'the Terminal'), '', 'The amount will show on the Terminal in a moment.', 'wait');
  if (Date.now() - term.started > 8 * 60 * 1000) {
    term.active = false;
    termShow('Stopped checking', 'warn', 'If it was paid, it will show at the top of Payment Manager under "paid but not recorded".', 'done');
    return;
  }
  termPoll(2000);
}

window.pmTermCancel = function(){
  if (!term.active) return;
  termShow('Canceling', 'warn', '', 'wait');
  pmPost({action: 'sq_checkout_cancel', checkout_id: term.id, pid: term.retry.pid, PaymentOrg: term.retry.oid})
    .then(function(d){ if (!d.success) pmToast(d.message, 'warning'); termPoll(1200); })
    .catch(function(){ termPoll(2000); });
};
window.pmTermDone = function(){
  document.getElementById('paymentModal').style.display = 'none';
  refreshData();
};
window.pmTermAgain = function(){
  document.getElementById('pmTermWait').hidden = true;
  document.getElementById('pmPayForm').hidden = false;
};
window.pmTermBusy = function(){ return term.active; };

// ---------------------------------------------------------------- Square payments Square took but TouchPoint does not have
function renderUnrecorded(items, refunds){
  var box = document.getElementById('pmSqBanner');
  items = items || []; refunds = refunds || [];
  if (!items.length && !refunds.length) { box.innerHTML = ''; return; }
  function when(w){ return w ? new Date(w).toLocaleString([], {month:'short', day:'numeric', hour:'numeric', minute:'2-digit'}) : ''; }
  var h = '';
  if (items.length) {
    h += '<div class="pm-banner" data-kind="pay"><div class="in"><strong>' + (items.length === 1 ? '1 Square Terminal payment was' : items.length + ' Square Terminal payments were') +
         ' paid but not recorded in TouchPoint.</strong> Recording adds it to their balance and emails the receipt.';
    items.forEach(function(it){
      h += '<div class="row"><span class="amt">' + money(it.amount) + '</span><span>' + esc(it.name) + '</span><span class="sub">' + esc(it.org) +
           (when(it.when) ? ' &middot; ' + esc(when(it.when)) : '') + (it.note ? ' &middot; ' + esc(it.note) : '') +
           '</span><button class="btn btn-sm btn-primary" data-co="' + esc(it.checkout_id) + '">Record now</button></div>';
    });
    h += '</div></div>';
  }
  if (refunds.length) {
    h += '<div class="pm-banner" data-kind="ref"><div class="in"><strong>' + (refunds.length === 1 ? '1 Square refund is' : refunds.length + ' Square refunds are') +
         ' not in TouchPoint yet.</strong> The card was refunded in Square (perhaps in the Square Dashboard) for a payment TouchPoint has. ' +
         (PM.canRefund ? 'Record it so their balance and history match: choose whether they owe it again or their balance stays where it is.' : 'Ask someone with the Finance role to record it.');
    refunds.forEach(function(it){
      h += '<div class="row"><span class="amt">' + money(it.amount) + '</span><span>' + esc(it.name) + '</span><span class="sub">' + esc(it.org) +
           (when(it.when) ? ' &middot; refunded ' + esc(when(it.when)) : '') + (it.reason ? ' &middot; ' + esc(it.reason) : '') +
           (it.tx ? ' &middot; <a href="javascript:void(0)" onclick="pmSqRefund(' + Number(it.tx) + ')">the ' + esc(it.paid_date || '') + ' card payment</a>' : '') + '</span>' +
           (PM.canRefund ? '<button class="btn btn-sm btn-secondary" data-ref="' + esc(it.refund_id) + '" data-mode="owe">They owe it again</button>' +
                           '<button class="btn btn-sm btn-primary" data-ref="' + esc(it.refund_id) + '" data-mode="zero" style="margin-left:6px">Keep their balance</button>' : '') +
           '</div>';
    });
    h += '</div></div>';
  }
  box.innerHTML = h;
  function gone(b){ var row = b.closest('.row'), ban = b.closest('.pm-banner'); row.parentNode.removeChild(row); if (!ban.querySelector('.row')) ban.parentNode.removeChild(ban); }
  var bs = box.querySelectorAll('button[data-co]');
  for (var i = 0; i < bs.length; i++) bs[i].onclick = function(){
    var b = this; b.disabled = true; b.textContent = 'Recording';
    pmPost({action: 'sq_checkout_status', checkout_id: b.getAttribute('data-co')}).then(function(d){
      if (d.success && d.recorded) { pmToast('Recorded.'); gone(b); }
      else { b.disabled = false; b.textContent = 'Record now'; pmNotice(d.message || 'Not recorded.'); }
    }).catch(function(e){ b.disabled = false; b.textContent = 'Record now'; pmNotice(e.message); });
  };
  var rs = box.querySelectorAll('button[data-ref]');
  for (var j = 0; j < rs.length; j++) rs[j].onclick = function(){
    var b = this, mode = b.getAttribute('data-mode');
    dialog({title: 'Record this refund?', msg: mode === 'owe'
              ? 'A refund line goes in their payment history and the amount goes back on their balance.'
              : 'A refund line goes in their payment history, and a second line reduces the fee by the same amount, so their balance stays where it is.',
            ok: 'Record it', onOk: function(){
      var row = b.closest('.row'), btns = row.querySelectorAll('button'); for (var k = 0; k < btns.length; k++) btns[k].disabled = true;
      pmPost({action: 'sq_refund_record', refund_id: b.getAttribute('data-ref'), mode: mode}).then(function(d){
        if (!d.success) { for (var k = 0; k < btns.length; k++) btns[k].disabled = false; pmNotice(d.message || 'Not recorded.'); return; }
        if (d.warning) pmNotice(d.warning); else pmToast(d.already ? 'It was already recorded.' : 'Recorded. Their balance is now ' + money(d.balance || 0) + '.');
        PM.sqUnrec = (PM.sqUnrec || []).filter(function(x){ return x.refund_id !== b.getAttribute('data-ref'); });
        gone(b);
      }).catch(function(e){ for (var k = 0; k < btns.length; k++) btns[k].disabled = false; pmNotice(e.message); });
    }});
  };
}
function checkUnrecorded(){
  if (!(PM.sq && PM.sq.ready)) return;
  pmPost({action: 'sq_unrecorded'}).then(function(d){ if (d.success) { PM.sqUnrec = d.refunds || []; renderUnrecorded(d.items, d.refunds); } }).catch(function(){});
}

// A line under the payer in Receipts that ties a Square payment to its refunds, and a refund to its payment.
window.pmSqRowNote = function(r){
  var css = 'margin-top:4px;font-size:11px;border-radius:6px;padding:2px 7px;display:inline-block;';
  if (r.paymentType === 'Card (Square)') {
    var out = '', tx = Number(r.txNum) || 0;
    var waiting = (PM.sqUnrec || []).filter(function(x){ return Number(x.tx) === tx; });
    if (waiting.length) {
      var w = waiting.reduce(function(a, x){ return a + (Number(x.amount) || 0); }, 0);
      out += '<div style="' + css + 'background:#fef3c7;color:#92400e;">Refunded ' + money(w) + ' in Square, not in TouchPoint yet' +
             (PM.canRefund ? ' &middot; <a href="javascript:void(0)" onclick="pmSqRefund(' + tx + ')">Record it</a>' : '') + '</div>';
    }
    if (r.refundedTP > 0) {
      out += '<div style="' + css + 'background:#fde8e8;color:#a8071a;">' +
             (r.refundedTP >= Number(r.amount) - 0.001 ? 'Refunded in full' : 'Refunded ' + money(r.refundedTP)) + '</div>';
    }
    return out ? '<div>' + out + '</div>' : '';
  }
  if (r.paymentType === 'Square Refund' && r.refundOf) {
    return '<div><div style="' + css + 'background:#eef2ff;color:#3730a3;">Refund of the ' + esc(r.refundOf.date) + ' card payment</div></div>';
  }
  return '';
};

// ---------------------------------------------------------------- Refunding a Square card payment (Finance, FinanceAdmin, Admin)
// From Receipts: some or all of a card payment goes back to the card through Square, then
// TouchPoint gets a refund line (with the reason and who did it) and, if their balance should
// stay where it is, a second line reducing the fee by the same amount.
window.pmSqRefundBtn = function(r){
  if (!PM.canRefund || r.paymentType !== 'Card (Square)' || !r.txNum || !(Number(r.amount) > 0)) return '';
  return ' <button type="button" class="btn btn-sm btn-danger" onclick="pmSqRefund(' + Number(r.txNum) + ')" style="padding:3px 8px;font-size:11px;" title="Send some or all of this card payment back to the card through Square">Refund</button>';
};
function refundKey(){
  try { if (window.crypto && crypto.randomUUID) return crypto.randomUUID(); } catch(e) {}
  var s = ''; for (var i = 0; i < 32; i++) s += Math.floor(Math.random() * 16).toString(16); return s;
}
function refundBox(){
  var m = document.getElementById('pmRefund');
  if (m) return m;
  m = document.createElement('div'); m.id = 'pmRefund'; m.className = 'pm-modal';
  m.innerHTML = '<div class="pm-dialog" role="dialog" aria-modal="true" aria-labelledby="pmRefTitle"><div class="pm-dhead"><h3 id="pmRefTitle">Refund a card payment</h3>' +
                '<button type="button" class="pm-x" aria-label="Close">&times;</button></div><div class="pm-dbody" id="pmRefBody"></div></div>';
  (document.getElementById('pm') || document.body).appendChild(m);
  m.querySelector('.pm-x').onclick = function(){ if (!m.busy) m.style.display = 'none'; };
  return m;
}
window.pmSqRefund = function(txNum){
  var m = refundBox(), body = document.getElementById('pmRefBody');
  m.busy = false; m.style.display = 'flex';
  body.innerHTML = '<div class="pm-help">Checking the payment with Square...</div>';
  pmPost({action: 'sq_refund_info', tx: txNum}).then(function(d){
    if (!d.success) { body.innerHTML = '<div class="pm-warnline">' + esc(d.message || 'Could not load the payment.') + '</div>'; return; }
    drawRefund(m, body, d);
  }).catch(function(e){ body.innerHTML = '<div class="pm-warnline">' + esc(e.message) + '</div>'; });
};
function drawRefund(m, body, d){
  var key = refundKey(), sent = null, bal = Number(d.balance) || 0;
  function close(){ m.style.display = 'none'; }
  var h = '<div class="pm-payer"><div><div class="pm-payer-name">' + esc(d.name) + '</div><div class="pm-help" style="margin:0">' + esc(d.org) + '</div></div>' +
          '<div class="pm-payer-due">Owes <span>' + money(bal) + '</span></div></div>' +
          '<div class="pm-help">Paid ' + money(d.paid) + ' by ' + esc(d.card || 'card') + ' on ' + esc(d.date) + '.' +
          (d.refunded > 0 ? ' Square has already refunded ' + money(d.refunded) + ' of it.' : '') + '</div>';
  if ((d.earlier || []).length) h += '<div class="pm-help">Earlier refunds: ' + d.earlier.map(function(x){ return esc(x.date) + ' ' + money(x.amount); }).join(', ') + '</div>';
  // refunds Square made on this payment (the Square Dashboard, say) that TouchPoint has no line for
  if ((d.unrecorded || []).length) {
    h += '<div class="pm-warnline"><b>Refunded in Square, not in TouchPoint yet.</b> ' +
         (d.member ? 'Record it so their balance and history match Square.' : 'Add them back to the involvement first, then record it here.');
    d.unrecorded.forEach(function(u){
      h += '<div class="pm-unrec"><span><b>' + money(u.amount) + '</b>' + (u.when ? ' on ' + esc(new Date(u.when).toLocaleDateString()) : '') +
           (u.reason ? ' &middot; ' + esc(u.reason) : '') + '</span>' +
           (d.member ? '<span><button type="button" class="btn btn-sm btn-secondary" data-rec="' + esc(u.refund_id) + '" data-mode="owe">They owe it again</button> ' +
                       '<button type="button" class="btn btn-sm btn-primary" data-rec="' + esc(u.refund_id) + '" data-mode="zero">Keep their balance</button></span>' : '') +
           '</div>';
    });
    h += '</div>';
  }
  function wireUnrec(){
    var bs = body.querySelectorAll('button[data-rec]');
    for (var i = 0; i < bs.length; i++) bs[i].onclick = function(){
      var b = this, mode = b.getAttribute('data-mode');
      dialog({title: 'Record this refund?', ok: 'Record it', msg: mode === 'owe'
                ? 'A refund line goes in their payment history and the amount goes back on their balance.'
                : 'A refund line goes in their payment history, and a second line reduces the fee by the same amount, so their balance stays where it is.',
              onOk: function(){
        var all = body.querySelectorAll('button[data-rec]'); for (var k = 0; k < all.length; k++) all[k].disabled = true;
        pmPost({action: 'sq_refund_record', refund_id: b.getAttribute('data-rec'), mode: mode}).then(function(r){
          if (!r.success) { for (var k = 0; k < all.length; k++) all[k].disabled = false; pmNotice(r.message || 'Not recorded.'); return; }
          if (r.warning) pmNotice(r.warning); else pmToast(r.already ? 'It was already recorded.' : 'Recorded. Their balance is now ' + money(r.balance || 0) + '.');
          checkUnrecorded();
          pmSqRefund(d.tx);   // show the payment as it is now
        }).catch(function(e){ for (var k = 0; k < all.length; k++) all[k].disabled = false; pmNotice(e.message); });
      }});
    };
  }
  if (!d.can) {
    body.innerHTML = h + '<div class="pm-warnline">' + esc(d.why) + '</div><div class="pm-dfoot"><button type="button" class="btn btn-secondary" data-close>Close</button></div>';
    body.querySelector('[data-close]').onclick = close;
    wireUnrec();
    return;
  }
  h += '<div class="pm-field"><label class="pm-lbl" for="pmRefAmt">Amount to refund (up to ' + money(d.remaining) + ')</label>' +
       '<div class="pm-money"><span>$</span><input type="text" id="pmRefAmt" inputmode="decimal" value="' + Number(d.remaining).toFixed(2) + '"></div></div>' +
       '<div class="pm-field"><label class="pm-lbl" for="pmRefWhy">Reason (goes in their payment history and on the refund receipt)</label>' +
       '<input type="text" id="pmRefWhy" maxlength="120" placeholder="Trip canceled, paid twice, ..."></div>' +
       '<div class="pm-field"><span class="pm-lbl">Their balance after the refund</span>' +
       '<label class="pm-refopt"><input type="radio" name="pmRefMode" value="owe"><span><b>They owe it again.</b> <span id="pmRefOwe"></span></span></label>' +
       '<label class="pm-refopt"><input type="radio" name="pmRefMode" value="zero"><span><b>Keep their balance at ' + money(bal) + '.</b> ' +
       'The fee is reduced by the same amount, on its own line in their history.</span></label></div>' +
       '<div class="pm-help">Square sends the money back to the card, and that cannot be undone. TouchPoint keeps a line for the refund with the reason and your name.</div>' +
       '<div class="pm-dfoot"><button type="button" class="btn btn-secondary" data-close>Cancel</button><button type="button" class="btn btn-danger" id="pmRefGo">Refund</button></div>';
  body.innerHTML = h;
  wireUnrec();
  var amt = document.getElementById('pmRefAmt'), go = document.getElementById('pmRefGo'), owe = document.getElementById('pmRefOwe'), why = document.getElementById('pmRefWhy');
  function val(){ return Math.round((Number(String(amt.value).replace(/[$,\s]/g, '')) || 0) * 100) / 100; }
  function upd(){
    var a = val();
    owe.textContent = 'Their balance goes from ' + money(bal) + ' to ' + money(bal + a) + '.';
    go.textContent = a > 0 ? 'Refund ' + money(a) : 'Refund';
  }
  amt.oninput = upd; upd();
  body.querySelector('[data-close]').onclick = close;
  go.onclick = function(){
    var a = val(), reason = why.value.trim(), pick = body.querySelector('input[name="pmRefMode"]:checked'), mode = pick ? pick.value : '';
    if (!(a > 0)) { pmToast('Enter the amount to refund.', 'warning'); amt.focus(); return; }
    if (a > Number(d.remaining) + 0.001) { pmToast('You can refund up to ' + money(d.remaining) + '.', 'warning'); amt.focus(); return; }
    if (!reason) { pmToast('Say why it is being refunded.', 'warning'); why.focus(); return; }
    if (!mode) { pmToast('Choose what happens to their balance.', 'warning'); return; }
    dialog({title: 'Refund ' + money(a) + '?', danger: true, ok: 'Refund ' + money(a),
            msg: 'Square sends ' + money(a) + ' back to ' + (d.card || 'the card') + ' for ' + d.name + '. This cannot be undone.\n\n' +
                 (mode === 'owe' ? 'They will owe ' + money(bal + a) + '.' : 'Their balance stays at ' + money(bal) + '.'),
            onOk: function(){
      // The same refund is never sent twice: a retry of the same amount and reason reuses the
      // key, so Square answers with the refund it already made. A changed one gets a new key.
      if (sent && (sent.a !== a || sent.r !== reason)) key = refundKey();
      sent = {a: a, r: reason};
      m.busy = true; go.disabled = true; go.textContent = 'Refunding...';
      pmPost({action: 'sq_refund', tx: d.tx, amount: a.toFixed(2), reason: reason, mode: mode, key: key}).then(function(r){
        m.busy = false;
        if (!r.success) { go.disabled = false; upd(); pmNotice(r.message || 'The refund did not go through.'); if (r.refunded) checkUnrecorded(); return; }
        body.innerHTML = '<div class="pm-term"><div class="pm-term-amt">' + money(r.amount) + '</div><div class="pm-term-who">' + esc(r.name) + '</div>' +
          '<div class="pm-term-state ok">Refunded' + (r.status === 'PENDING' ? ', Square is finishing it' : '') + '</div>' +
          '<div class="pm-term-hint">' + (r.card ? 'Back to ' + esc(r.card) + '. ' : '') + 'Their balance is now ' + money(r.balance || 0) + '.' +
          (r.warning ? '<br><b>' + esc(r.warning) + '</b>' : '') + '</div></div>' +
          '<div class="pm-dfoot"><button type="button" class="btn btn-primary" data-close>Done</button></div>';
        body.querySelector('[data-close]').onclick = close;
      }).catch(function(e){
        m.busy = false; go.disabled = false; upd();
        pmNotice(e.message + ' If you are not sure it went through, press Refund again: the same refund is never sent twice from this window.');
      });
    }});
  };
}

// ---------------------------------------------------------------- Square Terminal setup (inside Settings)
var pairTimer = null;
function sqChip(){
  var c = document.getElementById('pmTermChip'); if (!c) return;
  var s = PM.sq || {};
  if (s.ready) {
    var mine = myTerminal(), md = (s.devices || []).filter(function(d){ return d.id === mine; })[0];
    c.hidden = false; c.className = 'pm-chip'; c.style.cursor = 'pointer';
    c.innerHTML = '<span class="pm-dot"></span>' + (md ? 'Terminal: ' + esc(md.name) : 'Square Terminal');
    c.title = 'Square Terminal setup and this computer\'s Terminal';
    c.onclick = function(){ openSettings('square'); };
  }
  else c.hidden = true;
}
function sqApply(d){
  PM.sq = {token: d.token, locations: d.locations || [], default_location: d.default_location || '', programs: d.programs || {},
           program_list: d.program_list || (PM.sq && PM.sq.program_list) || [], devices: d.devices || [],
           pending: d.pending, ready: d.ready, admin: d.admin, token_last4: d.token_last4, token_saved: d.token_saved || {},
           check: d.check || {}, item_rule: d.item_rule, default_item: d.default_item, item_map: d.item_map || []};
  termFor = {org: null, data: null};
  sqChip();
  pmSqRenderSettings();
}
window.pmSetTab = function(tab){
  var sq = tab === 'square';
  document.getElementById('pmSetEmail').hidden = sq;
  document.getElementById('pmSetSquare').hidden = !sq;
  document.getElementById('pmSetFootEmail').style.display = sq ? 'none' : 'flex';
  document.getElementById('pmSetFootSq').style.display = sq ? 'flex' : 'none';
  var bs = document.querySelectorAll('#pmSettingsModal [data-set]');
  for (var i = 0; i < bs.length; i++) bs[i].classList.toggle('on', bs[i].getAttribute('data-set') === tab);
  if (sq) {
    sqPane = null;
    sqChecking = true;
    pmSqRenderSettings();
    pmPost({action: 'sq_check'}).then(function(d){ sqChecking = false; if (d.success) sqApply(d); else pmSqRenderSettings(); })
      .catch(function(){ sqChecking = false; pmSqRenderSettings(); });
  }
};
var sqChecking = false, sqReplacing = false, newItem = {org: null, item: null}, sqPane = null, itemFilter = '', itemShowAll = false;
// Show the chosen section, and below it only that section's how-to (all of them in Guide).
var GUIDE_FOR = {connect: ['token'], locations: ['locations'], items: ['items'], terminals: ['terminal', 'payment']};
function showPane(){
  var ps = document.querySelectorAll('#pmSqSettings .pm-pane');
  for (var i = 0; i < ps.length; i++) ps[i].hidden = ps[i].getAttribute('data-pane') !== sqPane;
  var all = sqPane === 'guide', keys = GUIDE_FOR[sqPane] || [];
  var ds = document.querySelectorAll('#pmSetSquare .pm-guide details');
  for (var j = 0; j < ds.length; j++) {
    var k = ds[j].getAttribute('data-guide');
    ds[j].hidden = !(all || keys.indexOf(k) > -1);
    if (all) ds[j].open = false;
  }
  var gh = document.getElementById('pmGuideHead');
  if (gh) gh.textContent = all ? 'Step by step' : 'How to';
}
window.pmSqRenderSettings = function(){
  var box = document.getElementById('pmSqSettings'); if (!box) return;
  var s = PM.sq || {}, admin = !!s.admin, h = '', locs = s.locations || [], devs = s.devices || [];
  var dis = admin ? '' : ' disabled';
  function chip(on, txt){ return '<span class="pm-chip' + (on ? '' : ' off') + '"><span class="pm-dot"></span>' + esc(txt) + '</span>'; }
  function locName(id){ for (var i = 0; i < locs.length; i++) if (locs[i].id === id) return locs[i].name; return ''; }
  function opt(v, t, sel){ return '<option value="' + esc(v) + '"' + (v === sel ? ' selected' : '') + '>' + esc(t) + '</option>'; }
  var ck0 = s.check || {}, im0 = s.item_map || [];
  var connOk = !!(s.token && ck0.ok);
  var locOk = !!(s.default_location || Object.keys(s.programs || {}).some(function(k){ return s.programs[k] !== 'none'; }));
  var panes = [
    {k: 'connect', t: 'Connect', st: connOk ? 'ok' : 'warn',
     tip: !s.token ? 'No access token yet' : (ck0.ok ? 'Connected to Square' : (ck0.ok === false ? 'Square refused the token' : 'Not checked yet'))},
    {k: 'locations', t: 'Locations', n: locs.length, st: !connOk ? '' : (locOk ? 'ok' : 'warn'),
     tip: locOk ? 'Programs are matched to Square locations' : 'No program has a Square location yet'},
    {k: 'items', t: 'Items', n: im0.length, st: (im0.length || (s.item_rule === 'default' && s.default_item)) ? 'ok' : '',
     tip: 'Optional: Square items by involvement'},
    {k: 'terminals', t: 'Terminals', n: devs.length, st: devs.length ? 'ok' : (connOk ? 'warn' : ''),
     tip: devs.length ? devs.length + ' paired' : 'No Terminal paired yet'},
    {k: 'guide', t: 'Guide', st: null, tip: 'Step-by-step instructions'}];
  if (!sqPane) {
    var firstWarn = panes.filter(function(p){ return p.st === 'warn'; })[0], saved = '';
    try { saved = localStorage.getItem('pmSqPane') || ''; } catch(e) {}
    sqPane = firstWarn ? firstWarn.k : (panes.some(function(p){ return p.k === saved; }) ? saved : 'connect');
  }
  h += '<div class="pm-subnav" role="tablist">' + panes.map(function(p){
    return '<button type="button" role="tab" data-pane="' + p.k + '" title="' + esc(p.tip) + '"' + (p.k === sqPane ? ' class="on"' : '') + '>' +
           (p.st === null ? '' : '<span class="pm-sdot ' + p.st + '"></span>') + esc(p.t) +
           (p.n !== undefined ? '<span class="pm-cnt">' + p.n + '</span>' : '') + '</button>';
  }).join('') + '</div>';
  if (!admin) h += '<div class="pm-warnline">You can see the setup. Only FinanceAdmin or Admin can change it.</div>';

  // 1. connect
  h += '<div class="pm-pane" data-pane="connect">';
  h += '<h5 class="pm-sqh">1. Connect to Square</h5>';
  var ck = s.check || {}, sv = s.token_saved || {};
  var tokBox = '<div class="rowin"><input type="text" class="pm-secret" id="pmSqToken" autocomplete="off" autocapitalize="off" spellcheck="false" data-lpignore="true" data-1p-ignore="true" data-form-type="other" placeholder="Paste the Production access token">' +
               '<button class="btn btn-sm btn-primary" id="pmSqTokenSave">Save token</button>' + (s.token ? '<button class="btn btn-sm" id="pmSqTokenCancel">Cancel</button>' : '') + '</div>';
  if (s.token) {
    var cls = sqChecking ? '' : (ck.ok ? 'ok' : (ck.ok === false ? 'bad' : ''));
    h += '<div class="pm-tok ' + cls + '"><div class="t"><span class="ic">' + (cls === 'bad' ? '!' : '&#10003;') + '</span>Access token saved in TouchPoint' +
         (s.token_last4 ? ' <code>ends in ' + esc(s.token_last4) + '</code>' : '') + '</div>';
    h += '<div class="l">' + (sv.at ? 'Saved ' + esc(sv.at) + (sv.by ? ' by ' + esc(sv.by) : '') + '. ' : '') + 'Kept in TouchPoint&rsquo;s settings as SquareAccessToken (TPxi Square Finance uses the same one). It is never shown here.</div>';
    if (sqChecking) h += '<div class="l"><span class="pm-pulse" style="display:inline-block;margin-right:6px"></span>Checking it with Square&hellip;</div>';
    else if (ck.ok) h += '<div class="l"><b>Square accepted it</b>' + (ck.business ? ': ' + esc(ck.business) : '') + ', ' + (ck.locations || 0) + ' active location' + (ck.locations === 1 ? '' : 's') + '. Checked ' + esc(ck.at || 'just now') + '.</div>';
    else if (ck.ok === false) h += '<div class="l" style="color:var(--bad)"><b>Square did not accept it.</b> ' + esc(ck.error || '') + ' Get the current token and save it again.</div>';
    h += '<div class="rowin"><button class="btn btn-sm" id="pmSqCheck">Check again</button>' + (admin && !sqReplacing ? '<button class="btn btn-sm" id="pmSqReplace">Replace token</button>' : '') + '</div>';
    if (admin && sqReplacing) h += tokBox;
    h += '</div>';
  } else {
    h += '<div class="pm-tok none"><div class="t"><span class="ic">!</span>No access token saved yet</div>' +
         '<div class="l">Payment Manager cannot reach Square until one is saved. See <b>Get the Square access token</b> below.</div>' +
         (admin ? tokBox : '<div class="l">A FinanceAdmin or Admin can add it.</div>') + '</div>';
  }

  // 2. programs to locations
  h += '</div><div class="pm-pane" data-pane="locations">';
  h += '<h5 class="pm-sqh">2. Which Square location each program uses</h5>';
  if (!s.token) h += '<div class="pm-help" style="margin-top:0">Connect to Square first.</div>';
  else if (!locs.length) h += '<div class="pm-help" style="margin-top:0">Square shows no active locations on this account.</div>' +
                              (admin ? '<div class="rowin"><button class="btn btn-sm" id="pmSqLocRefresh">Refresh the list from Square</button></div>' : '');
  else {
    var dflt = s.default_location || '';
    h += '<div class="pm-help" style="margin-top:0">A card payment lands in the Square location of the Terminal that takes it, so a program&rsquo;s payments are offered only the Terminals at its location.</div>';
    h += '<div class="rowin"><label class="pm-lbl" for="pmSqDefault" style="margin:0;flex:0 0 auto">Default location</label><select id="pmSqDefault"' + dis + '>' +
         opt('', 'No card payments', dflt) + locs.map(function(l){ return opt(l.id, l.name, dflt); }).join('') + '</select></div>';
    h += '<div class="rowin"><input type="text" id="pmSqProgFind" placeholder="Find a program"></div>';
    h += '<div class="pm-sqprogs"><table class="pm-table"><tbody>';
    var dname = dflt ? locName(dflt) : 'no card payments';
    (s.program_list || []).forEach(function(p){
      var v = (s.programs || {})[p.id] || '';
      h += '<tr data-name="' + esc(p.name.toLowerCase()) + '"><td>' + esc(p.name) + '</td><td style="width:52%"><select data-prog="' + esc(p.id) + '"' + dis + '>' +
           opt('', 'Use the default (' + dname + ')', v) + locs.map(function(l){ return opt(l.id, l.name, v); }).join('') +
           opt('none', 'No card payments', v) + '</select></td></tr>';
    });
    h += '</tbody></table></div>';
    if (admin) h += '<div class="rowin"><button class="btn btn-sm btn-primary" id="pmSqMapSave">Save locations</button>' +
                    '<button class="btn btn-sm" id="pmSqLocRefresh">Refresh the list from Square</button></div>';
  }

  // 3. items
  h += '</div><div class="pm-pane" data-pane="items">';
  h += '<h5 class="pm-sqh">3. Square items</h5>';
  h += '<div class="pm-help" style="margin-top:0">Optional. A payment rung up as a Square item shows what it was for in Square&rsquo;s reports and in TPxi Square Finance. Items need a variable price in Square.</div>';
  var rule = s.item_rule || 'none';
  h += '<div class="pm-lbl" style="margin-top:10px">When an involvement has no item</div><div class="pm-radios">' +
       '<label><input type="radio" name="pmItemRule" value="require"' + (rule === 'require' ? ' checked' : '') + dis + '><span><b>Stop and say an item is needed</b> before the card can be charged</span></label>' +
       '<label><input type="radio" name="pmItemRule" value="default"' + (rule === 'default' ? ' checked' : '') + dis + '><span><b>Use a default item</b>' + (s.default_item ? ': <span class="pm-chosen">' + esc(s.default_item.label) + '</span>' : '') + '</span></label>' +
       '<label><input type="radio" name="pmItemRule" value="none"' + (rule === 'none' ? ' checked' : '') + dis + '><span><b>Send it with no item</b> (Square shows a custom amount; Square Finance uses the location&rsquo;s account)</span></label></div>';
  if (admin) h += '<div id="pmItemDefaultBox"' + (rule === 'default' ? '' : ' hidden') + '><div class="pm-help" style="margin-top:0">' + (s.default_item ? 'Change the default item:' : 'Pick the default item:') + '</div><div id="pmItemDefaultPick"></div></div>';
  if (admin && s.token) {
    h += '<div class="pm-lbl" style="margin-top:14px">Give an involvement its item</div>' +
         '<div id="pmMapOrg">' + (newItem.org ? '<span class="pm-chosen">' + esc(newItem.org.name) + '</span> <a href="javascript:void(0)" data-reset="org">change</a>' : '') + '</div>' +
         '<div id="pmMapItem">' + (newItem.item ? '<span class="pm-chosen">' + esc(newItem.item.label) + '</span> <a href="javascript:void(0)" data-reset="item">change</a>' : '') + '</div>' +
         '<div class="rowin"><button class="btn btn-sm btn-primary" id="pmMapSave"' + (newItem.org && newItem.item ? '' : ' disabled') + '>Save item</button></div>';
  }
  var im = im0.slice().sort(function(a, b){
    var x = ((a.program || '~') + '|' + a.org).toLowerCase(), y = ((b.program || '~') + '|' + b.org).toLowerCase();
    return x < y ? -1 : (x > y ? 1 : 0);
  });
  h += '<div class="pm-lbl" style="margin-top:16px">Involvements with their own item (' + im.length + ')</div>';
  if (!im.length) h += '<div class="pm-help" style="margin-top:0">None yet.</div>';
  else {
    if (im.length > 8) h += '<div class="rowin" style="margin-top:0;margin-bottom:6px"><input type="text" id="pmItemFind" placeholder="Filter by involvement, program or item" value="' + esc(itemFilter) + '"></div>';
    var f = itemFilter.toLowerCase(), shown = 0, total = 0, lastProg = null, rows = '';
    im.forEach(function(m){
      var hay = (m.org + ' ' + (m.program || '') + ' ' + m.item.label).toLowerCase();
      if (f && hay.indexOf(f) < 0) return;
      total++;
      if (!itemShowAll && shown >= 25) return;
      shown++;
      if (m.program !== lastProg) { lastProg = m.program; rows += '<tr class="grp"><td colspan="3">' + esc(m.program || 'No program') + '</td></tr>'; }
      rows += '<tr><td>' + esc(m.org) + '</td><td>' + esc(m.item.label) + '</td>' +
              (admin ? '<td style="width:1%"><button class="btn btn-sm" data-unmap="' + esc(m.org_id) + '">Remove</button></td>' : '') + '</tr>';
    });
    if (total) h += '<div class="pm-sqprogs pm-maplist" style="margin-top:0"><table class="pm-table"><tbody>' + rows + '</tbody></table></div>';
    else h += '<div class="pm-help">Nothing matches &ldquo;' + esc(itemFilter) + '&rdquo;.</div>';
    if (total > shown) h += '<div class="rowin"><button class="btn btn-sm" id="pmItemMore">Show all ' + total + '</button><span class="pm-help" style="margin:0">Showing ' + shown + '.</span></div>';
  }

  // 4. terminals
  h += '</div><div class="pm-pane" data-pane="terminals">';
  h += '<h5 class="pm-sqh">4. Terminals</h5>';
  if (!devs.length) h += '<div class="pm-help" style="margin-top:0">No Terminals paired yet.</div>';
  var byLoc = {}, order = [];
  devs.forEach(function(d){ var k = d.location_id || ''; if (!byLoc[k]) { byLoc[k] = []; order.push(k); } byLoc[k].push(d); });
  order.forEach(function(k){
    h += '<div class="pm-sqloc">' + esc(locName(k) || 'Location no longer in Square') + '</div>';
    byLoc[k].forEach(function(d){
      h += '<div class="dev"><b>' + esc(d.name) + '</b>' + (admin ? '<button class="btn btn-sm" data-rm="' + esc(d.id) + '">Remove</button>' : '') + '</div>';
    });
  });
  if (devs.length) {
    var mine = myTerminal();
    h += '<div class="rowin"><label class="pm-lbl" for="pmMyTerm" style="margin:0;flex:0 0 auto">This computer uses</label><select id="pmMyTerm">' +
         opt('', 'Ask each time (start on the last one used)', mine) +
         devs.map(function(d){ return opt(d.id, d.name + (d.location_name ? ' (' + d.location_name + ')' : ''), mine); }).join('') + '</select></div>' +
         '<div class="pm-help">Kept in this browser only, so set it once at each desk.</div>';
  }
  if (admin && s.token && locs.length) {
    if (s.pending) {
      h += '<div style="margin-top:12px">On the Terminal&rsquo;s sign-in screen, tap <b>Device Code</b> and enter:</div>' +
           '<div class="pm-code">' + esc(s.pending.code) + '</div>' +
           '<div class="pm-help">Pairing &ldquo;' + esc(s.pending.name) + '&rdquo; at ' + esc(s.pending.location_name || '') + '. Waiting for the Terminal to sign in; the code works for 5 minutes. (Not on the sign-in screen? Open its menu, then Settings, then Account. If the login is grayed out, reset its code in the Square Dashboard under Settings, Device management, Device codes. If there is a Sign out, tap it. The Pair a Terminal guide below has the details.)</div>' +
           '<div class="rowin"><button class="btn btn-sm" id="pmSqPairCancel">Cancel pairing</button></div>';
    } else {
      h += '<div class="pm-lbl" style="margin-top:12px">Pair a Terminal</div><div class="rowin">' +
           (locs.length > 1 ? '<select id="pmSqPairLoc">' + opt('', 'Which location is it at?', '') + locs.map(function(l){ return opt(l.id, l.name, ''); }).join('') + '</select>' : '') +
           '<input type="text" id="pmSqDevName" maxlength="40" placeholder="Name it, like Front desk">' +
           '<button class="btn btn-sm btn-primary" id="pmSqPair">Get a pairing code</button></div>';
    }
  }
  h += '</div><div class="pm-pane" data-pane="guide"><div class="pm-help" style="margin-top:12px">Every step in one place, in order, plus taking a payment and what to do when something goes wrong.</div></div>';
  box.innerHTML = h;
  showPane();
  var navs = box.querySelectorAll('.pm-subnav button');
  for (var n1 = 0; n1 < navs.length; n1++) navs[n1].onclick = function(){
    sqPane = this.getAttribute('data-pane');
    try { localStorage.setItem('pmSqPane', sqPane); } catch(e) {}
    for (var n2 = 0; n2 < navs.length; n2++) navs[n2].classList.toggle('on', navs[n2] === this);
    showPane();
  };

  function busy(b, on){ if (b) b.disabled = on; }
  function run(btn, fields, after){
    busy(btn, true);
    return pmPost(fields).then(function(d){
      busy(btn, false);
      if (!d.success) { pmNotice(d.message || 'That did not work.'); return; }
      if (d.message) pmToast(d.message);
      sqApply(d);
      if (after) after(d);
    }).catch(function(e){ busy(btn, false); pmNotice(e.message); });
  }
  var b;
  if ((b = document.getElementById('pmSqTokenSave'))) b.onclick = function(){
    var t = document.getElementById('pmSqToken').value.trim();
    if (!t) { pmToast('Paste the token first.', 'warning'); return; }
    run(this, {action: 'sq_save_token', sq_token: t}, function(){ sqReplacing = false; pmSqRenderSettings(); });
  };
  if ((b = document.getElementById('pmSqLocRefresh'))) b.onclick = function(){ run(this, {action: 'sq_locations'}); };
  if ((b = document.getElementById('pmSqCheck'))) b.onclick = function(){
    sqChecking = true; pmSqRenderSettings();
    pmPost({action: 'sq_check'}).then(function(d){ sqChecking = false; if (d.success) sqApply(d); else { pmNotice(d.message); pmSqRenderSettings(); } })
      .catch(function(e){ sqChecking = false; pmNotice(e.message); pmSqRenderSettings(); });
  };
  if ((b = document.getElementById('pmSqReplace'))) b.onclick = function(){ sqReplacing = true; pmSqRenderSettings(); var t = document.getElementById('pmSqToken'); if (t) t.focus(); };
  if ((b = document.getElementById('pmSqTokenCancel'))) b.onclick = function(){ sqReplacing = false; pmSqRenderSettings(); };
  if ((b = document.getElementById('pmMyTerm'))) b.onchange = function(){
    try { if (this.value) localStorage.setItem('pmMyTerminal', this.value); else localStorage.removeItem('pmMyTerminal'); } catch(e) {}
    termFor = {org: null, data: null}; sqChip(); pmToast(this.value ? 'This computer will start on that Terminal.' : 'This computer will ask each time.');
  };
  var rr = box.querySelectorAll('input[name="pmItemRule"]');
  for (var k = 0; k < rr.length; k++) rr[k].onchange = function(){
    var v = this.value, dbox = document.getElementById('pmItemDefaultBox');
    if (v === 'default' && !(PM.sq && PM.sq.default_item)) { if (dbox) dbox.hidden = false; pmToast('Pick the default item below.', 'warning'); return; }
    run(null, {action: 'sq_item_rule', rule: v});
  };
  if ((b = document.getElementById('pmItemDefaultPick'))) itemPicker(b, 'Find the default item', function(it){ run(null, {action: 'sq_item_rule', rule: 'default', item_json: JSON.stringify(it)}); });
  if ((b = document.getElementById('pmMapOrg')) && !newItem.org) picker(b, 'sq_orgs', 'Find the involvement (name or number)',
      function(r){ return esc(r.name) + '<small>' + esc(r.program || '') + '</small>'; }, function(r){ newItem.org = r; pmSqRenderSettings(); });
  if ((b = document.getElementById('pmMapItem')) && !newItem.item) itemPicker(b, 'Find the Square item', function(it){ newItem.item = it; pmSqRenderSettings(); });
  var resets = box.querySelectorAll('a[data-reset]');
  for (var k2 = 0; k2 < resets.length; k2++) resets[k2].onclick = function(){ newItem[this.getAttribute('data-reset')] = null; pmSqRenderSettings(); };
  if ((b = document.getElementById('pmMapSave'))) b.onclick = function(){
    run(this, {action: 'sq_item_map', PaymentOrg: newItem.org.id, item_json: JSON.stringify(newItem.item)}, function(){ newItem = {org: null, item: null}; pmSqRenderSettings(); });
  };
  if ((b = document.getElementById('pmItemFind'))) b.oninput = function(){
    itemFilter = this.value; itemShowAll = false; pmSqRenderSettings();
    var i2 = document.getElementById('pmItemFind'); if (i2) { i2.focus(); i2.setSelectionRange(i2.value.length, i2.value.length); }
  };
  if ((b = document.getElementById('pmItemMore'))) b.onclick = function(){ itemShowAll = true; pmSqRenderSettings(); };
  var um = box.querySelectorAll('button[data-unmap]');
  for (var k3 = 0; k3 < um.length; k3++) um[k3].onclick = function(){ run(this, {action: 'sq_item_map', PaymentOrg: this.getAttribute('data-unmap'), clear: '1'}); };
  if ((b = document.getElementById('pmSqMapSave'))) b.onclick = function(){
    var m = {}, sels = box.querySelectorAll('select[data-prog]');
    for (var i = 0; i < sels.length; i++) if (sels[i].value) m[sels[i].getAttribute('data-prog')] = sels[i].value;
    run(this, {action: 'sq_save_mapping', default_location: document.getElementById('pmSqDefault').value, programs_json: JSON.stringify(m)});
  };
  var sels = box.querySelectorAll('select[data-prog]');
  for (var i = 0; i < sels.length; i++) sels[i].onchange = function(){ this.closest('tr').classList.add('chg'); };
  if ((b = document.getElementById('pmSqProgFind'))) b.oninput = function(){
    var f = this.value.toLowerCase(), rows = box.querySelectorAll('.pm-sqprogs tr');
    for (var i = 0; i < rows.length; i++) rows[i].style.display = rows[i].getAttribute('data-name').indexOf(f) > -1 ? '' : 'none';
  };
  if ((b = document.getElementById('pmSqPair'))) b.onclick = function(){
    var loc = document.getElementById('pmSqPairLoc');
    if (loc && !loc.value) { pmToast('Pick the location the Terminal is at.', 'warning'); return; }
    run(this, {action: 'sq_pair_start', device_name: document.getElementById('pmSqDevName').value.trim(), location_id: loc ? loc.value : ''},
        function(){ pairWatch(); });
  };
  if ((b = document.getElementById('pmSqPairCancel'))) b.onclick = function(){ clearTimeout(pairTimer); run(this, {action: 'sq_pair_cancel'}); };
  var rms = box.querySelectorAll('button[data-rm]');
  for (var j = 0; j < rms.length; j++) rms[j].onclick = function(){
    var id = this.getAttribute('data-rm'), btn = this;
    dialog({msg: 'Remove this Terminal from Payment Manager? You can pair it again later.', ok: 'Remove', danger: true,
            onOk: function(){ run(btn, {action: 'sq_remove_device', device_id: id}); }});
  };
  if (s.pending) pairWatch();
};
function pairWatch(){
  clearTimeout(pairTimer);
  pairTimer = setTimeout(function(){
    var m = document.getElementById('pmSettingsModal');
    if (!m || m.style.display === 'none' || document.getElementById('pmSetSquare').hidden || !(PM.sq && PM.sq.pending)) return;
    pmPost({action: 'sq_pair_check'}).then(function(d){
      if (!d.success) { pairWatch(); return; }
      if (d.message) pmToast(d.message, d.paired ? 'success' : 'warning');
      sqApply(d);
    }).catch(function(){ pairWatch(); });
  }, 4000);
}

// ---------------------------------------------------------------- start
function start(){
  markTab();
  sqChip();
  checkUnrecorded();
}
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
</script>
'''


# Payment Settings
PAYMENT_LINK_DESCRIPTION = "CreditCardLinkSent"
CREDIT_CHARGE_PAYMENT_TYPE = "CreditCharge"
CHECK_PAYMENT_TYPE = "CHK|"
CASH_PAYMENT_TYPE = "CSH|" 

# Email Settings
EMAIL_SUBJECT_PREFIX = "Payment Notification - "
DEFAULT_EMAIL_SENDER = {
    'sender_id': '3134',
    'sender_email': 'noreply@church.com',
    'sender_alias': 'Payment System',
    'email_title': 'Payment Notification',
    'sender_phone': '(555) 123-4567'
}

# Template Settings >>> See "EMAIL TEMPLATE SETUP INSTRUCTIONS" below for template usage <<<
PAYMENT_CONFIRMATION_TEMPLATE_NAME = "PM_PaymentMade_Email"
PAYMENT_NOTIFICATION_TEMPLATE_NAME = "PM_Notification_Email"

# Email Templates -- friendlier defaults that look acceptable out of the
# box. These render when no custom HtmlContent exists for the configured
# template name, OR when Settings -> Email Template Bodies -> Reset is
# clicked. They use inline styles only (no <style> blocks) so they
# survive whatever sanitization email clients throw at them.
DEFAULT_PAYMENT_EMAIL_TEMPLATE = """
<div style="font-family:Segoe UI,Helvetica,Arial,sans-serif;color:#333;max-width:600px;">
  <p>Hi {name},</p>
  <p>You have a balance due. Use the secure link below to pay online whenever you're ready -- the link is unique to your account and is good until your balance is paid.</p>
  <div style="background:#f7fafc;border:1px solid #e2e8f0;border-radius:6px;padding:14px 18px;margin:14px 0;">
    <div style="margin-bottom:4px;">Previous Balance: <strong>{previousDue}</strong></div>
    <div style="margin-bottom:4px;">New Charges: <strong>{chargeNotes}</strong></div>
    <div style="font-size:1.1em;color:#1f4e79;margin-top:6px;">Total Due: <strong>{totalDue}</strong></div>
  </div>
  <p style="text-align:center;margin:20px 0;">
    <a href="{paylink}" style="display:inline-block;background:#1f4e79;color:#fff;text-decoration:none;padding:10px 22px;border-radius:6px;font-weight:600;">Pay Now &raquo;</a>
  </p>
  <p>If the button doesn't work, copy and paste this link into your browser:<br>
    <span style="word-break:break-all;color:#0078d4;font-size:12px;">{paylink}</span></p>
  <p style="margin-top:24px;">Thank you,<br>
    <strong>{sender_alias}</strong><br>
    {sender_phone}<br>
    <a href="mailto:{sender_email}" style="color:#1f4e79;">{sender_email}</a></p>
</div>
"""

DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE = """
<div style="font-family:Segoe UI,Helvetica,Arial,sans-serif;color:#333;max-width:600px;">
  <p>Hi {name},</p>
  <p>We've received your payment -- thank you! Here's a summary for your records:</p>
  <div style="background:#f0f9ff;border:1px solid #cfe3ff;border-radius:6px;padding:14px 18px;margin:14px 0;">
    <div style="margin-bottom:4px;">Payment: <strong>{chargeNotes}</strong></div>
    <div style="margin-bottom:4px;">Previous Balance: <strong>{previousDue}</strong></div>
    <div style="font-size:1.1em;color:#107c10;margin-top:6px;">New Balance: <strong>{newTotalDue}</strong></div>
  </div>
  <p>If you have questions about this payment, reply to this email or call the number below.</p>
  <p style="margin-top:24px;">Thank you,<br>
    <strong>{sender_alias}</strong><br>
    {sender_phone}<br>
    <a href="mailto:{sender_email}" style="color:#1f4e79;">{sender_email}</a></p>
</div>
"""

"""
-----------------------------------
EMAIL TEMPLATE SETUP INSTRUCTIONS
-----------------------------------

This payment manager uses two customizable email templates:

1. PAYMENT_CONFIRMATION_TEMPLATE_NAME (default: "PM_PaymentMade_Email")
   - Used when recording a payment
   - Contains variables:
     - {name} - Payer's name
     - {chargeNotes} - Payment details (type, amount, description)
     - {previousDue} - Previous balance amount with formatting
     - {newTotalDue} - New balance after payment with formatting
     - {sender_alias} - Name of the email sender
     - {sender_phone} - Phone number for contact
     - {sender_email} - Email address for contact

2. PAYMENT_NOTIFICATION_TEMPLATE_NAME (default: "PM_Notification_Email")
   - Used when sending payment links
   - Contains variables:
     - {name} - Payer's name
     - {chargeNotes} - Charge details with formatting
     - {previousDue} - Previous balance amount with formatting
     - {totalDue} - Total amount due with formatting
     - {paylink} - Generated payment link URL
     - {sender_alias} - Name of the email sender
     - {sender_phone} - Phone number for contact
     - {sender_email} - Email address for contact

To set up these templates:
1. Go to Special Content > HTML in TouchPoint
2. Create a new HTML file with the name specified in the configuration
3. Design your email using the variables listed above
4. Save the template

Default templates will be used if the custom templates are not found.
"""

# =====================================================================
# SETTINGS LOAD / SAVE
# =====================================================================
def _pm_normalize_settings(s):
    # Treat empty strings as "missing" so a prior partial save that
    # wrote '' for template names doesn't leave HtmlContent lookups
    # hitting nothing.
    def _or_default(key, default):
        v = s.get(key)
        if v is None or (isinstance(v, basestring) and not v.strip()):
            s[key] = default
    _or_default('pageTitle', PAGE_TITLE)
    _or_default('paymentLinkDescription', PAYMENT_LINK_DESCRIPTION)
    _or_default('creditChargePaymentType', CREDIT_CHARGE_PAYMENT_TYPE)
    _or_default('checkPaymentType', CHECK_PAYMENT_TYPE)
    _or_default('cashPaymentType', CASH_PAYMENT_TYPE)
    _or_default('emailSubjectPrefix', EMAIL_SUBJECT_PREFIX)
    _or_default('paymentConfirmationTemplate', PAYMENT_CONFIRMATION_TEMPLATE_NAME)
    _or_default('paymentNotificationTemplate', PAYMENT_NOTIFICATION_TEMPLATE_NAME)
    s.setdefault('defaultProgramId', DEFAULT_PROGRAM_ID)
    if not isinstance(s.get('defaultSender'), dict):
        s['defaultSender'] = dict(DEFAULT_EMAIL_SENDER)
    if not isinstance(s.get('senders'), dict):
        s['senders'] = {}
    # Guarantee every sender dict (default + per-program overrides)
    # carries the full set of expected keys, even if the admin left
    # some fields blank when saving. Bare-bracket access like
    # email_details['sender_phone'] in email-building functions used
    # to KeyError otherwise.
    SENDER_KEYS = ('sender_id', 'sender_email', 'sender_alias', 'email_title', 'sender_phone')
    def _fill_sender(d):
        if not isinstance(d, dict):
            return dict(DEFAULT_EMAIL_SENDER)
        for k in SENDER_KEYS:
            if k not in d or d[k] is None:
                d[k] = DEFAULT_EMAIL_SENDER.get(k, '')
        return d
    s['defaultSender'] = _fill_sender(s['defaultSender'])
    for pid, sender in list(s['senders'].items()):
        s['senders'][pid] = _fill_sender(sender)
    return s

def pm_load_settings():
    """Load PM settings JSON. Falls back to module constants and -- on
    first run -- imports the legacy PM_EmailSenders dict so installs
    upgrading from <2.1 don't lose sender mappings."""
    try:
        raw = model.TextContent(PM_SETTINGS_KEY)
        if raw:
            data = json.loads(raw)
            if isinstance(data, dict):
                return _pm_normalize_settings(data)
    except:
        pass
    boot = {}
    try:
        legacy = model.TextContent('PM_EmailSenders')
        if legacy:
            parsed = ast.literal_eval(legacy)
            if isinstance(parsed, dict):
                boot['senders'] = {str(k): v for k, v in parsed.items()}
    except:
        pass
    return _pm_normalize_settings(boot)

def pm_save_settings(s):
    try:
        model.WriteContentText(PM_SETTINGS_KEY, json.dumps(s), '')
        return True
    except:
        return False

def pm_setup_issues():
    """Return a list of human-readable problems with the current
    configuration. Empty list means everything is set up. Used by the
    main-page banner to show admins exactly what to fix and which
    features won't work until they do."""
    issues = []
    try:
        s = pm_load_settings()
    except:
        return [("Settings could not be loaded -- click Settings to initialize.",
                 "All email features unavailable")]
    ds = s.get('defaultSender') or {}
    # Default sender must have at least a from-address and sender-id.
    if not (ds.get('sender_email') or '').strip():
        issues.append(("Default sender email is blank.",
                       "Payment-link and confirmation emails will fail."))
    if not str(ds.get('sender_id') or '').strip():
        issues.append(("Default sender PeopleId is blank.",
                       "TouchPoint requires a queued-by PeopleId; sends will be rejected."))
    if (ds.get('sender_email') or '').strip().lower() in ('noreply@church.com', ''):
        # The bundled placeholder -- almost certainly not the church's
        # real address.
        if (ds.get('sender_email') or '').strip().lower() == 'noreply@church.com':
            issues.append(("Default sender email is the bundled placeholder (noreply@church.com).",
                           "Bounces / spam risk; change to a real church address."))
    # Template existence -- check that HtmlContent rows actually exist,
    # so admins know they're rendering the built-in defaults vs their
    # own customized copy.
    for label, key, default_name in [
        ('Payment Confirmation', 'paymentConfirmationTemplate', PAYMENT_CONFIRMATION_TEMPLATE_NAME),
        ('Payment Notification', 'paymentNotificationTemplate', PAYMENT_NOTIFICATION_TEMPLATE_NAME),
    ]:
        nm = (s.get(key) or default_name)
        try:
            body = model.HtmlContent(nm)
        except:
            body = None
        if not body:
            issues.append((
                "Template '" + label + "' (" + nm + ") not found in HTML Content -- using built-in default.",
                "Emails will send, but with the generic default body. Open Settings to customize."
            ))
    return issues

try:
    class ModernPaymentManager:
        """Complete Payment Manager with integrated functionality"""
        
        def __init__(self):
            self.program_id = self.get_program_id()
            self.current_action = self.get_current_action()
            self.division_filter = getattr(model.Data, 'divFilter', '')
            # By default only show involvements whose OrganizationStatusId = 30
            # (Active). Setting ?show_inactive=1 in the URL widens the filter to
            # include inactive orgs (status 40), which is useful for finance
            # cleanup on closed events that still have dangling IndDue.
            self.show_inactive = str(getattr(model.Data, 'show_inactive', '') or '').lower() in ('1', 'true', 'yes')
            self.search_filters = self.get_search_filters()
            
        def get_program_id(self):
            """Get the program ID from form data"""
            try:
                return str(getattr(model.Data, 'ProgramID', DEFAULT_PROGRAM_ID))
            except:
                return str(DEFAULT_PROGRAM_ID)
                
        def get_current_action(self):
            """Determine current action from URL parameters"""
            try:
                return str(getattr(model.Data, 'action', 'programs'))
            except:
                return 'programs'
                
        def get_search_filters(self):
            """Extract search filters from form data"""
            return {
                'first_name': str(getattr(model.Data, 'FirstNameSearch', '')),
                'last_name': str(getattr(model.Data, 'LastNameSearch', '')),
                'show_all': str(getattr(model.Data, 'ShowAll', ''))
            }
            
        def format_phone(self, phone_number):
            """Format phone number for display"""
            if not phone_number:
                return ""
            phone_str = str(phone_number).strip()
            if len(phone_str) == 10:
                return '(' + phone_str[:3] + ') ' + phone_str[3:6] + '-' + phone_str[6:]
            elif len(phone_str) == 7:
                return '(615) ' + phone_str[:3] + '-' + phone_str[3:]
            return phone_str
            
        def format_currency(self, amount):
            """Format amount as currency"""
            try:
                return '${:,.2f}'.format(float(amount) + 0.00)
            except:
                return '$0.00'
                
        def safe_get_attr(self, obj, attr, default=''):
            """Safely get attribute from object"""
            try:
                return getattr(obj, attr, default)
            except:
                return default
        
        # Data retrieval methods
        def _activity_window_clause(self, date_from, date_to):
            """v2.6: build a SQL EXISTS clause that limits the rolled-up
            row to payers with ANY transaction or supporter contribution
            inside the [date_from, date_to] window. Empty string when
            either bound is missing (no filter). Dates expected as
            'YYYY-MM-DD'. We add a single day to date_to so the upper
            bound is exclusive-of-next-day, capturing the full final
            day (e.g., '2026-06-09 23:59:59')."""
            if not date_from or not date_to:
                return ""
            safe_from = str(date_from).replace("'", "''")
            safe_to   = str(date_to).replace("'", "''")
            return """ AND (
                EXISTS (
                    SELECT 1 FROM [Transaction] tx
                    WHERE tx.OriginalId = ts.RegId
                      AND tx.TransactionDate >= '{0}'
                      AND tx.TransactionDate <  DATEADD(day, 1, '{1}')
                      AND tx.voided IS NULL
                      AND tx.amt <> 0
                )
                OR EXISTS (
                    SELECT 1 FROM dbo.GoerSenderAmounts g
                    WHERE g.GoerId = ts.PeopleId
                      AND g.OrgId  = ts.OrganizationId
                      AND g.Created >= '{0}'
                      AND g.Created <  DATEADD(day, 1, '{1}')
                      AND ISNULL(g.InActive, 0) = 0
                )
            )""".format(safe_from, safe_to)

        def get_programs_with_dues(self, date_from=None, date_to=None, include_zero=False):
            """Get all programs that have outstanding dues.
            v1.8: nets out mission-trip supporter contributions per
            (Goer, Org) before summing. Goers whose supporters have
            fully covered their trip no longer appear here -- they
            don't owe anything. Self-support (SupporterId=GoerId) is
            excluded because that cash is already on the Transaction
            ledger and would double-count.

            v2.6: optional date_from/date_to + include_zero powers the
            Payment History view. When include_zero=True, zero-balance
            rows pass through (so staff can find paid-in-full payers
            for receipt lookup). When date_from/date_to are set, only
            payers with activity in the window appear."""
            sql_window = self._activity_window_clause(date_from, date_to)
            having_clause = "" if include_zero else """
            HAVING SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0
                            THEN ts.IndDue - ISNULL(sup.SupSum, 0)
                            ELSE 0 END) > 0.01"""
            where_floor = "" if include_zero else "ts.IndDue - ISNULL(sup.SupSum, 0) > 0.01 AND "
            sql = """
            SELECT
                pro.Name AS ProgramName,
                pro.Id AS ProgramId,
                SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0
                         THEN ts.IndDue - ISNULL(sup.SupSum, 0)
                         ELSE 0 END) AS Outstanding,
                COUNT(DISTINCT CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0.01
                                    THEN ts.PeopleId END) AS PayerCount
            FROM [TransactionSummary] ts
            INNER JOIN [People] p ON ts.PeopleId = p.PeopleId
            LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
            LEFT JOIN Division d ON d.Id = o.DivisionId
            LEFT JOIN Program pro ON pro.Id = d.ProgId
            LEFT JOIN (
                SELECT GoerId, OrgId, SUM(Amount) AS SupSum
                FROM dbo.GoerSenderAmounts
                WHERE ISNULL(InActive, 0) = 0 AND SupporterId <> GoerId
                GROUP BY GoerId, OrgId
            ) sup ON sup.GoerId = ts.PeopleId AND sup.OrgId = ts.OrganizationId
            WHERE
                {2}ts.IsLatestTransaction = 1
                --AND pro.Id <> 1152
                {3}
            GROUP BY
                pro.Name, pro.Id{4}
            ORDER BY pro.Name
            """.format('', '', where_floor, sql_window, having_clause)
            return q.QuerySql(sql)
            
        def get_divisions_with_dues(self, program_id, date_from=None, date_to=None, include_zero=False):
            """Get divisions within a program that have outstanding dues.
            v1.8: nets out mission-trip supporter contributions per
            (Goer, Org); see get_programs_with_dues for rationale.
            v2.6: optional date range + include_zero for History view."""
            sql_window = self._activity_window_clause(date_from, date_to)
            having_clause = "" if include_zero else """
            HAVING SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0
                            THEN ts.IndDue - ISNULL(sup.SupSum, 0)
                            ELSE 0 END) > 0.01"""
            where_floor = "" if include_zero else "ts.IndDue - ISNULL(sup.SupSum, 0) > 0.01 AND "
            sql = """
            SELECT
                d.Name AS DivisionName,
                d.Id AS DivisionId,
                o.OrganizationName,
                o.OrganizationId,
                SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0
                         THEN ts.IndDue - ISNULL(sup.SupSum, 0)
                         ELSE 0 END) AS Outstanding,
                COUNT(DISTINCT CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0.01
                                    THEN ts.PeopleId END) AS PayerCount
            FROM [TransactionSummary] ts
            INNER JOIN [People] p ON ts.PeopleId = p.PeopleId
            LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
            LEFT JOIN Division d ON d.Id = o.DivisionId
            LEFT JOIN Program pro ON pro.Id = d.ProgId
            LEFT JOIN (
                SELECT GoerId, OrgId, SUM(Amount) AS SupSum
                FROM dbo.GoerSenderAmounts
                WHERE ISNULL(InActive, 0) = 0 AND SupporterId <> GoerId
                GROUP BY GoerId, OrgId
            ) sup ON sup.GoerId = ts.PeopleId AND sup.OrgId = ts.OrganizationId
            WHERE
                {2}ts.IsLatestTransaction = 1
                AND pro.Id = {0}
                {1}
                {3}
            GROUP BY
                d.Name, d.Id, o.OrganizationName, o.OrganizationId{4}
            ORDER BY d.Name, o.OrganizationName
            """.format(program_id, self.get_division_filter_sql(),
                       where_floor, sql_window, having_clause)
            return q.QuerySql(sql)
            
        def get_payers_with_dues(self, org_id=None, program_id=None, unassigned=False,
                                  date_from=None, date_to=None, include_zero=False):
            """Get individual payers with outstanding dues.
            unassigned=True returns payers whose org has no Program (pro.Id IS NULL)
            -- used by the "(No Program)" row on the programs view.

            v1.8: filters on EFFECTIVE due (IndDue minus mission-trip
            supporter contributions). Goers whose supporters covered
            the full trip drop out of this list entirely.
            v2.6: optional date range + include_zero for History view."""
            if include_zero:
                where_clause = "ts.IsLatestTransaction = 1"
            else:
                where_clause = "ts.IndDue - ISNULL(sup.SupSum, 0) > 0.01 AND ts.IsLatestTransaction = 1"
            sql_window = self._activity_window_clause(date_from, date_to)
            if sql_window:
                where_clause += sql_window

            if org_id:
                where_clause += " AND o.OrganizationId = {0}".format(org_id)
            elif unassigned:
                where_clause += " AND pro.Id IS NULL"
            elif program_id:
                where_clause += " AND pro.Id = {0}".format(program_id)
                
            # Add name search filters
            if self.search_filters['first_name']:
                where_clause += " AND p.FirstName LIKE '{0}%'".format(self.search_filters['first_name'])
            if self.search_filters['last_name']:
                where_clause += " AND p.LastName LIKE '{0}%'".format(self.search_filters['last_name'])
                
            sql = """
            SELECT
                pro.Name AS Program,
                pro.Id AS ProgramId,
                d.Name AS Division,
                d.Id AS DivisionId,
                o.OrganizationName,
                o.OrganizationId,
                ts.PeopleId,
                p.Name2,
                p.Age,
                p.FirstName,
                p.LastName,
                p.EmailAddress,
                p.CellPhone,
                p.HomePhone,
                p.FamilyId,
                SUM(ts.TotPaid) AS Paid,
                SUM(ts.TotCoupon) AS Coupons,
                -- v1.8: Outstanding nets out supporter contributions;
                -- SupporterTotal is surfaced separately so the UI can
                -- show "$X supporter credit" next to the payer.
                SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0
                         THEN ts.IndDue - ISNULL(sup.SupSum, 0)
                         ELSE 0 END) AS Outstanding,
                ISNULL(MAX(sup.SupSum), 0) AS SupporterTotal,
                ts.TranDate,
                -- Refund-driven flag: TRUE when the most recent
                -- Transaction tied to this (PeopleId, OrgId) is a
                -- refund (Response:/CHK/CSH with amt<0) AND the
                -- refunded amount equals the current outstanding to
                -- within a cent. This is the "they paid then we
                -- refunded; now they appear to owe but they don't"
                -- pattern -- staff shouldn't be chasing these.
                -- Refund-driven detection. Compares the refund amount
                -- against the TOTAL IndDue across the whole RegId, not
                -- just this person's slice. Catches both:
                --   * single-person refund (their slice == reg total)
                --   * multi-person family registration where one
                --     payer covered everyone (e.g. one parent paid for
                --     two kids, refund returned the whole amount, now
                --     each kid's row shows $75 outstanding individually
                --     but the RegId total matches the refund).
                (
                    SELECT TOP 1
                        CASE WHEN tlast.amt < 0
                               AND (tlast.[Message] LIKE 'CHK%'
                                    OR tlast.[Message] LIKE 'CSH%'
                                    OR tlast.[Message] LIKE 'Response%')
                               AND ABS(ABS(tlast.amt) - (
                                    SELECT SUM(ISNULL(IndDue, 0))
                                    FROM TransactionSummary
                                    WHERE RegId = tlast.OriginalId AND IsLatestTransaction = 1
                               )) < 0.01
                             THEN 1 ELSE 0 END
                    FROM TransactionSummary tslast
                    INNER JOIN [Transaction] tlast ON tslast.RegId = tlast.OriginalId
                    WHERE tslast.PeopleId = ts.PeopleId
                      AND tslast.OrganizationId = o.OrganizationId
                      AND tslast.IsLatestTransaction = 1
                      AND tlast.amt <> 0
                      AND tlast.voided IS NULL
                    ORDER BY tlast.TransactionDate DESC
                ) AS IsRefundDriven,
                -- Comma-separated list of OTHER people on the same
                -- RegId who also have IndDue > 0. Empty string for
                -- solo registrations. Lets the UI show staff the
                -- visual connection: "this refund affects Tanner +
                -- Sarah Krantz, both will be zeroed together".
                ISNULL((
                    SELECT STUFF((
                        SELECT ', ' + p2.Name
                        FROM TransactionSummary ts2
                        INNER JOIN People p2 ON p2.PeopleId = ts2.PeopleId
                        WHERE ts2.RegId IN (
                            SELECT RegId FROM TransactionSummary
                            WHERE PeopleId = ts.PeopleId
                              AND OrganizationId = o.OrganizationId
                              AND IsLatestTransaction = 1
                        )
                          AND ts2.IsLatestTransaction = 1
                          AND ts2.IndDue > 0
                          AND ts2.PeopleId <> ts.PeopleId
                        FOR XML PATH('')
                    ), 1, 2, '')
                ), '') AS CoRegistrantNames
            FROM [TransactionSummary] ts
            INNER JOIN [People] p ON ts.PeopleId = p.PeopleId
            LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
            LEFT JOIN Division d ON d.Id = o.DivisionId
            LEFT JOIN Program pro ON pro.Id = d.ProgId
            -- v1.8: mission-trip supporter contributions per (Goer, Org).
            LEFT JOIN (
                SELECT GoerId, OrgId, SUM(Amount) AS SupSum
                FROM dbo.GoerSenderAmounts
                WHERE ISNULL(InActive, 0) = 0 AND SupporterId <> GoerId
                GROUP BY GoerId, OrgId
            ) sup ON sup.GoerId = ts.PeopleId AND sup.OrgId = ts.OrganizationId
            WHERE {0}
            GROUP BY
                d.Name, o.OrganizationName, o.OrganizationId, pro.Name, pro.Id,
                d.Name, d.Id, ts.PeopleId, p.Name2, p.Age, p.FirstName, p.LastName,
                p.EmailAddress, p.CellPhone, p.HomePhone, p.FamilyId, ts.TranDate
            {1}
            ORDER BY o.OrganizationName, p.Name2
            """.format(where_clause,
                       "" if include_zero else
                       "HAVING SUM(CASE WHEN ts.IndDue - ISNULL(sup.SupSum, 0) > 0 THEN ts.IndDue - ISNULL(sup.SupSum, 0) ELSE 0 END) > 0.01")
            return q.QuerySql(sql)
            
        def get_division_filter_sql(self):
            """Generate SQL filter for division"""
            if self.division_filter and self.division_filter != 'All':
                try:
                    div_id = int(self.division_filter)
                    return " AND d.Id = {0}".format(div_id)
                except:
                    return " AND d.Name = '{0}'".format(self.division_filter)
            return ""
            
        def get_parent_emails(self, family_id):
            """Get parent email addresses for CC purposes"""
            try:
                sql = """
                SELECT DISTINCT p.PeopleId, p.EmailAddress, p.FirstName, p.LastName, 
                       p.CellPhone, p.HomePhone 
                FROM dbo.People AS p 
                INNER JOIN dbo.Families AS t1 ON t1.FamilyId = p.FamilyId 
                WHERE (p.FamilyId = {0}) 
                    AND (p.PositionInFamilyId = 10) 
                    AND (NOT (p.IsDeceased = 1)) 
                    AND (NOT (p.ArchivedFlag = 1)) 
                    AND p.EmailAddress <> '' 
                    AND (t1.HeadOfHouseholdId = p.PeopleId OR t1.HeadOfHouseholdSpouseId = p.PeopleId)
                """.format(family_id)
                
                parents = q.QuerySql(sql)
                emails = []
                parent_info = {}
                
                for parent in parents:
                    email = self.safe_get_attr(parent, 'EmailAddress')
                    if email:
                        emails.append(email)
                        parent_info = {
                            'id': self.safe_get_attr(parent, 'PeopleId'),
                            'email': email,
                            'first_name': self.safe_get_attr(parent, 'FirstName'),
                            'last_name': self.safe_get_attr(parent, 'LastName'),
                            'phone': self.format_phone(self.safe_get_attr(parent, 'CellPhone')) or 
                                   self.format_phone(self.safe_get_attr(parent, 'HomePhone'))
                        }
                        
                    # Ensure user account exists for payment links
                    people_id = self.safe_get_attr(parent, 'PeopleId')
                    if people_id:
                        user_count = q.QuerySqlInt("SELECT COUNT(UserId) FROM Users WHERE PeopleId = {0}".format(people_id))
                        if user_count == 0:
                            model.AddRole(people_id, "Access")
                            model.RemoveRole(people_id, "Access")
                
                return ','.join(emails), parent_info
            except Exception as e:
                return '', {}

        def get_email_history(self, people_id):
            """Get email history for a person"""
            sql = '''
            SELECT Top 50
                p.Name, eq.Subject, eq.Body, p.PeopleId, eq.Sent, eq.FromName, 
                eq.Id AS messageId, 
                Count(er.Id) AS Opened
            FROM dbo.EmailQueueTo eqt
            INNER JOIN dbo.EmailQueue eq ON (eqt.Id = eq.Id) 
            INNER JOIN dbo.People p ON (eqt.PeopleId = p.PeopleId)
            LEFT JOIN EmailResponses er ON er.PeopleId = p.PeopleId AND eq.Id = er.EmailQueueId
            WHERE eqt.PeopleId = {0}
            GROUP BY p.Name, eq.Subject, eq.Body, p.PeopleId, eq.Sent, eq.FromName, eq.Id
            ORDER BY eq.Sent DESC
            '''.format(people_id)
            return q.QuerySql(sql)

        def get_supporter_contributions(self, people_id, org_id):
            """Return mission-trip supporter contributions where this
            person is the GOER for this org. Excludes self-support
            (SupporterId == GoerId) because those land as cash in the
            Transaction table already -- counting both would double-up.

            Source: GoerSenderAmounts is the canonical trip-supporter
            mapping. Each row = one supporter contribution for this
            goer's trip. Inactive rows are filtered.

            Each returned row plugs into the same shape as a Transaction
            row in get_charge_details: positive amt (money in -> reduces
            balance) with Kind='Supporter' so the renderer can flag it
            distinctly."""
            try:
                pid = int(people_id)
                oid = int(org_id)
            except:
                return []
            sql = """
                SELECT
                    FORMAT(g.Created, 'yyyy-MM-dd HH:mm') AS TranDate,
                    g.SupporterId,
                    ISNULL(p.Name, '(Unknown)') AS SupporterName,
                    g.Amount AS RawAmt
                FROM dbo.GoerSenderAmounts g
                LEFT JOIN People p ON p.PeopleId = g.SupporterId
                WHERE g.GoerId = {0}
                  AND g.OrgId = {1}
                  AND ISNULL(g.InActive, 0) = 0
                  AND g.SupporterId <> g.GoerId
                ORDER BY g.Created ASC
            """.format(pid, oid)
            try:
                return q.QuerySql(sql)
            except:
                return []

        def get_supporter_total(self, people_id, org_id):
            """Sum of supporter contributions for a (goer, org) pair.
            Used by balance helpers and the outstanding aggregations
            to auto-credit supporter money against the goer's IndDue.
            Same exclusion rule as get_supporter_contributions."""
            try:
                pid = int(people_id)
                oid = int(org_id)
            except:
                return 0.0
            sql = """
                SELECT ISNULL(SUM(g.Amount), 0) AS SupSum
                FROM dbo.GoerSenderAmounts g
                WHERE g.GoerId = {0}
                  AND g.OrgId = {1}
                  AND ISNULL(g.InActive, 0) = 0
                  AND g.SupporterId <> g.GoerId
            """.format(pid, oid)
            try:
                result = q.QuerySql(sql)
                if result:
                    raw = self.safe_get_attr(result[0], 'SupSum', 0)
                    return float(raw) if raw is not None else 0.0
            except:
                pass
            return 0.0

        def get_charge_details(self, people_id, org_id):
            """Return the underlying transactions for a single
            (PeopleId, OrgId) pair, oldest first so a running balance
            can be calculated client-side.

            Returns rows with: TranDate, Description, Message, Type,
            Amount (signed: + = charge, - = payment), TransactionId.
            """
            try:
                pid = int(people_id)
                oid = int(org_id)
            except:
                return []
            sql = """
                SELECT
                    FORMAT(t.TransactionDate, 'yyyy-MM-dd HH:mm') AS TranDate,
                    t.TransactionId,
                    ISNULL(t.[Message], '')     AS Message,
                    ISNULL(t.[Description], '') AS Description,
                    t.amt                       AS RawAmt,
                    t.amtdue                    AS AmtDue,
                    -- Refund rows (negative amt with a payment-shaped
                    -- Message) must be classified BEFORE the generic
                    -- payment patterns, otherwise a 'Response: CC' row
                    -- with amt=-75 (the bank reversed a payment) ends
                    -- up labeled "Credit Card" instead of "Refund".
                    CASE WHEN t.[Message] LIKE 'CHK%' AND t.amt < 0      THEN 'Check Refund'
                         WHEN t.[Message] LIKE 'CSH%' AND t.amt < 0      THEN 'Cash Refund'
                         WHEN t.[Message] LIKE 'Response%' AND t.amt < 0 THEN 'Refund'
                         WHEN t.[Message] LIKE 'SQR|%' AND t.amt < 0      THEN 'Square Refund'
                         WHEN t.[Message] LIKE 'SQR|%'                    THEN 'Card (Square)'
                         WHEN t.[Message] LIKE 'CHK%'                     THEN 'Check'
                         WHEN t.[Message] LIKE 'CSH%'                     THEN 'Cash'
                         WHEN t.[Message] LIKE 'Response%'                THEN 'Credit Card'
                         WHEN t.TransactionId LIKE 'Coupon%'              THEN 'Coupon'
                         WHEN t.[Message] LIKE 'FEE%'                     THEN 'Fee'
                         WHEN t.[Message] LIKE 'ADJ|%' OR t.[Message] LIKE 'Adj%' THEN 'Adjustment'
                         WHEN t.[Message] LIKE 'variableCredit%' OR t.[Message] LIKE 'variableRefund%' OR t.[Message] LIKE '%Credit for%' THEN 'Credit'
                         WHEN t.[Message] LIKE 'variableLate%'            THEN 'Late Fee'
                         WHEN t.[Message] LIKE 'variable%'                THEN 'Variable Charge'
                         WHEN t.[Message] LIKE 'setDefaultCharge%'        THEN 'Recurring Setup'
                         WHEN t.[Message] LIKE 'move-to-payer%'           THEN 'Transfer'
                         WHEN t.[Message] LIKE 'Initial%'                 THEN 'Initial Charge'
                         WHEN t.[Message] LIKE '%Household%'              THEN 'Household Charge'
                         WHEN t.[Message] IS NULL OR t.[Message] = ''     THEN 'Manual'
                         ELSE 'Charge' END AS Kind
                FROM TransactionSummary ts
                INNER JOIN [Transaction] t ON ts.RegId = t.OriginalId
                WHERE ts.PeopleId = {0}
                  AND ts.OrganizationId = {1}
                  AND ts.IsLatestTransaction = 1
                  AND t.amt <> 0
                  AND t.voided IS NULL
                ORDER BY t.TransactionDate ASC, t.TransactionId
            """.format(pid, oid)
            return q.QuerySql(sql)

        def process_charge_details(self):
            """AJAX endpoint backing the inline expand on payer rows.
            Returns a normalized list of charges + payments with a
            running balance computed server-side so all clients see the
            same math.
            """
            try:
                people_id = str(getattr(model.Data, 'people_id', '') or '').strip()
                org_id    = str(getattr(model.Data, 'org_id', '') or '').strip()
                if not people_id or not org_id:
                    return self.create_json_response(False, "people_id and org_id are required")
                # Build the unified row list: regular transactions +
                # mission-trip supporter contributions. Supporter rows
                # are merged in by TranDate so the running balance and
                # display order are chronological.
                raw_tx_rows = []
                for r in self.get_charge_details(people_id, org_id):
                    raw_tx_rows.append({
                        'TranDate':      self.safe_get_attr(r, 'TranDate', ''),
                        'TransactionId': self.safe_get_attr(r, 'TransactionId', ''),
                        'Message':       self.safe_get_attr(r, 'Message', ''),
                        'Description':   self.safe_get_attr(r, 'Description', ''),
                        'RawAmt':        self.safe_get_attr(r, 'RawAmt', 0),
                        'AmtDue':        self.safe_get_attr(r, 'AmtDue', None),
                        'Kind':          self.safe_get_attr(r, 'Kind', ''),
                        '_isSupporter':  False,
                        '_supporterName': '',
                    })
                for r in self.get_supporter_contributions(people_id, org_id):
                    supporter_name = str(self.safe_get_attr(r, 'SupporterName', '') or '(Unknown)')
                    raw_tx_rows.append({
                        'TranDate':      self.safe_get_attr(r, 'TranDate', ''),
                        'TransactionId': '',
                        'Message':       '',
                        'Description':   'Supporter: ' + supporter_name,
                        'RawAmt':        self.safe_get_attr(r, 'RawAmt', 0),
                        'AmtDue':        None,
                        'Kind':          'Supporter',
                        '_isSupporter':  True,
                        '_supporterName': supporter_name,
                    })
                # Stable chronological sort. TranDate is 'YYYY-MM-DD HH:mm'
                # so string sort matches chronological order.
                raw_tx_rows.sort(key=lambda x: (str(x.get('TranDate') or ''),
                                                str(x.get('TransactionId') or '')))
                rows = []
                running = 0.0
                for r in raw_tx_rows:
                    msg = str(r.get('Message', '') or '')
                    txid = str(r.get('TransactionId', '') or '')
                    amtdue_raw = r.get('AmtDue', None)
                    amt    = float(r.get('RawAmt', 0) or 0)
                    # Balance math: trust -amt as the balance impact.
                    # Verified against two real patterns in local data:
                    #   * payment+refund pair (Response: with negative
                    #     amt) where the visible rows leave a gap that
                    #     a prior registration fee fills in
                    #   * recurring setDefaultCharge + Response: CC
                    #     pairs where the payment side has amtdue=0 --
                    #     summing amtdue would over-report. Summing
                    #     -amt matches actual outstanding.
                    # Positive amt = money in -> reduces balance.
                    # Negative amt = charge committed or refund -> raises
                    # balance.
                    balance_delta = -amt
                    # Column placement: based on amt sign (the *cash*
                    # direction). Positive amt = Payment column.
                    # Negative amt = Charge column. amt=0 is filtered
                    # out at the SQL level.
                    is_payment_row = (amt > 0)
                    display_abs = abs(amt)
                    running += balance_delta
                    # Strip the type prefix (CHK|, CSH|, FEE|, ADJ|)
                    # from the Message to expose just the staff note.
                    note = ''
                    if '|' in msg:
                        note = msg.split('|', 1)[1].strip()
                    elif msg.startswith('Response'):
                        note = ''
                    else:
                        note = msg
                    desc_from_tx = str(r.get('Description', '') or '').strip()
                    rows.append({
                        'tranDate':    r.get('TranDate', ''),
                        'transactionId': txid,
                        'kind':        r.get('Kind', ''),
                        'description': desc_from_tx,
                        'note':        note,
                        'message':     msg,
                        'amount':      display_abs,
                        'balanceDelta': balance_delta,
                        'isPayment':   is_payment_row,
                        'runningBalance': running,
                        # v1.8: flag supporter rows so the renderer can
                        # show them in a different visual style.
                        'isSupporter':   bool(r.get('_isSupporter', False)),
                        'supporterName': r.get('_supporterName', ''),
                    })
                # Reconcile against actual current balance. Inline +
                # bulletproofed because the legacy get_current_balance
                # swallows IronPython attribute errors and returns 0.0,
                # which would synthesize a bogus starter row.
                # v1.8: actual_due now nets out supporter contributions
                # so the starter row math lines up with the supporter
                # rows we just folded in. Without this, IndDue would
                # appear higher than running and we'd synthesize a fake
                # "Starting balance" gap equal to the supporter total.
                actual_due = None
                try:
                    bsql = ("SELECT SUM(ISNULL(IndDue, 0)) AS B "
                            "FROM dbo.TransactionSummary "
                            "WHERE PeopleId = {0} AND OrganizationId = {1}"
                            .format(int(people_id), int(org_id)))
                    bres = list(q.QuerySql(bsql))
                    if bres:
                        raw_b = getattr(bres[0], 'B', None)
                        if raw_b is not None:
                            actual_due = float(raw_b)
                            # Net out supporter credit to match running
                            # (which already includes supporter rows).
                            actual_due -= self.get_supporter_total(people_id, org_id)
                except:
                    actual_due = None
                # Only synthesize the starter row when:
                #   * lookup succeeded (not None) AND
                #   * there's a real gap (> 1 cent), AND
                #   * the gap goes the right direction -- a positive
                #     gap (actual > running) means the visible rows
                #     UNDER-count what they owe (typical: implicit reg
                #     fee). A negative gap would mean the visible rows
                #     OVER-count, which usually means our lookup is the
                #     unreliable one (returned 0 spuriously), so we
                #     skip rather than mislead.
                if actual_due is not None and (actual_due - running) > 0.01:
                    gap = actual_due - running
                    starter = {
                        'tranDate':       'Starting balance',
                        'transactionId':  '',
                        'kind':           'Prior',
                        'description':    'Registration fee or prior balance not in transaction history',
                        'note':           'Prior balance',
                        'message':        '',
                        'amount':         abs(gap),
                        'balanceDelta':   gap,
                        'isPayment':      gap < 0,
                        'runningBalance': gap,
                    }
                    for row in rows:
                        row['runningBalance'] += gap
                    rows.insert(0, starter)
                    running = actual_due
                return self.create_json_response(True, "ok", {
                    'charges': rows,
                    'endingBalance': running,
                })
            except Exception as e:
                return self.create_json_response(False, "charge_details error: " + str(e))

        def get_transaction_history(self, people_id):
            """Get transaction history for a person"""
            sql = '''
            SELECT 
                p.Name Person, pro.Name as Program, d.Name as Division, o.OrganizationName OrgName,
                FORMAT(ts.TranDate, 'yyyy-MM-dd') as TranDate, ts.TotDue as TSAmount,
                FORMAT(t.TransactionDate, 'yyyy-MM-dd') as TransactionDate, t.amtdue as Amount,
                CASE WHEN ts.TotDue > 0 THEN 'Church Received'
                     WHEN ts.TotDue < 0 THEN 'Person Received'
                     ELSE 'Zero Amount' END TransactionDirection,
                t.TransactionId, t.Message, t.Description,
                CASE WHEN [message] like 'CHK%' THEN 'Check'
                     WHEN [message] like 'CSH%' THEN 'Cash'
                     WHEN [message] like 'Response%' THEN 'Credit Card'
                     WHEN [message] like 'FEE%' THEN 'Church Adjustment'
                     WHEN [transactionid] like 'Coupon%' THEN 'Coupon'
                     ELSE 'Unknown' END TransactionType
            FROM TransactionSummary ts
            LEFT JOIN [Transaction] t on ts.RegId = t.OriginalId
            INNER JOIN [People] p on ts.PeopleId = p.PeopleId
            LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
            LEFT JOIN Division d ON d.Id = o.DivisionId
            LEFT JOIN Program pro ON pro.Id = d.ProgId
            WHERE ts.PeopleId = {0} AND t.amtdue <> 0
            ORDER BY t.TransactionDate DESC
            '''.format(people_id)
            return q.QuerySql(sql)

        # Payment processing methods
        def process_payment_link(self):
            """Process payment link request.

            channel = 'email' (default), 'text', or 'both'. Email uses
            the configured sender + template; text uses model.SendSms
            with the first SmsGroup row (matching the FMC Member
            Manager pattern). Returns a single success/fail with a
            channel-aware message.
            """
            try:
                payer_id = str(getattr(model.Data, 'pid', ''))
                org_id = str(getattr(model.Data, 'PaymentOrg', ''))
                amount = str(getattr(model.Data, 'PayFee', ''))
                payer_name = str(getattr(model.Data, 'payerName', ''))
                cc_emails = str(getattr(model.Data, 'cc_emails', ''))
                channel = str(getattr(model.Data, 'channel', 'email') or 'email').strip().lower()
                if channel not in ('email', 'text', 'both'):
                    channel = 'email'

                if not payer_id or not org_id or not amount:
                    return self.create_json_response(False, "Missing required payment information")

                # Get email sender details
                program_id = str(getattr(model.Data, 'ProgramID', self.program_id))
                email_details = self.get_email_details(program_id)

                if not email_details:
                    return self.create_json_response(False, "Email configuration not found for program")

                # Get current balance
                previous_due = self.get_current_balance(payer_id, org_id)

                # Generate payment link
                paylink = model.GetPayLink(int(payer_id), int(org_id))
                paylinkauth = model.GetAuthenticatedUrl(int(payer_id), paylink, True)  # the payer's own sign-in (first argument is a PeopleId, never an involvement id)

                if str(paylinkauth).split('/')[-1].lower() == 'none':
                    return self.create_json_response(False, "Unable to generate payment link")

                # Calculate total due
                total_due = float(previous_due) + float(amount)

                sent = []
                errors = []

                # ----- TEXT -----
                if channel in ('text', 'both'):
                    try:
                        sms_group = q.QuerySqlInt("SELECT TOP 1 ID FROM SmsGroups")
                        if not sms_group:
                            errors.append("No SmsGroup configured")
                        else:
                            sms_title = (email_details.get('email_title') or 'Payment Link')
                            sms_body = ("Hi " + str(payer_name) + ", please pay your "
                                        "$" + '{:,.2f}'.format(float(total_due)) + " balance here: "
                                        + str(paylinkauth) + "  (This is a one-way message; we will not receive replies.)")
                            model.SendSms('PeopleId = ' + str(int(payer_id)), int(sms_group), sms_title, sms_body)
                            sent.append('text')
                    except Exception as se:
                        errors.append("Text failed: " + str(se))

                # ----- EMAIL -----
                if channel in ('email', 'both'):
                    try:
                        message = self.build_payment_email(
                            payer_name, amount, previous_due, total_due,
                            paylinkauth, email_details
                        )
                        model.Email(
                            int(payer_id),
                            int(email_details.get('sender_id') or 0),
                            email_details.get('sender_email', ''),
                            email_details.get('sender_alias', 'Payment System'),
                            email_details.get('email_title', 'Payment Notification'),
                            message,
                            cc_emails
                        )
                        sent.append('email')
                    except Exception as ee:
                        errors.append("Email failed: " + str(ee))

                if sent and not errors:
                    return self.create_json_response(True, "Payment link sent via " + ' + '.join(sent))
                if sent and errors:
                    return self.create_json_response(True, "Sent via " + ' + '.join(sent) + " (but: " + '; '.join(errors) + ")")
                if errors:
                    return self.create_json_response(False, '; '.join(errors))
                return self.create_json_response(False, "Nothing sent")
            except Exception as e:
                return self.create_json_response(False, "Error processing payment link: " + str(e))

        def process_zero_out_refund(self):
            """One-click clear of a refund-driven outstanding balance.

            For SINGLE-person registrations: applies an AdjustFee
            credit equal to the person's IndDue.

            For MULTI-person registrations (e.g. one payer covered the
            whole family, then everyone was refunded together): clears
            EVERY co-registrant on the same RegId. Without this, a
            family of four would need four separate Zero Out clicks
            and the IsRefundDriven flag would stop firing after the
            first one (the RegId total IndDue would no longer match
            the refund). Single transaction, single audit-line per
            person ('ADJ|Refund cleared: not actually due').

            Original payment + refund rows are preserved in the
            Transaction table -- only clean ADJ| audit rows are added.
            """
            try:
                payer_id = str(getattr(model.Data, 'pid', '') or '').strip()
                org_id   = str(getattr(model.Data, 'PaymentOrg', '') or '').strip()
                amount   = str(getattr(model.Data, 'amount', '') or '').strip()
                if not payer_id or not org_id:
                    return self.create_json_response(False, "Missing payer or involvement")
                try:
                    amt = float(amount)
                except:
                    return self.create_json_response(False, "Invalid amount")
                if amt <= 0:
                    return self.create_json_response(False, "Amount must be greater than zero")
                # Cross-check the clicked person's IndDue first.
                try:
                    bres = list(q.QuerySql(
                        "SELECT SUM(ISNULL(IndDue, 0)) AS B FROM dbo.TransactionSummary "
                        "WHERE PeopleId = {0} AND OrganizationId = {1}"
                        .format(int(payer_id), int(org_id))
                    ))
                    actual_due = float(getattr(bres[0], 'B', 0) or 0) if bres else 0.0
                except:
                    actual_due = None
                if actual_due is None or abs(actual_due - amt) > 0.01:
                    return self.create_json_response(False,
                        "Outstanding has changed since this page loaded "
                        "(now $" + ('{:,.2f}'.format(actual_due) if actual_due is not None else '?') +
                        " vs $" + '{:,.2f}'.format(amt) + " on screen). Refresh and try again.")
                # Find ALL co-registrants on the same RegId(s) with
                # IndDue > 0. A multi-person family registration will
                # produce >1 row here; a solo registration just 1.
                try:
                    coreg_sql = """
                        SELECT ts.PeopleId, ts.IndDue, ISNULL(p.Name, '') AS PersonName
                        FROM TransactionSummary ts
                        INNER JOIN People p ON p.PeopleId = ts.PeopleId
                        WHERE ts.RegId IN (
                            SELECT RegId FROM TransactionSummary
                            WHERE PeopleId = {0} AND OrganizationId = {1}
                              AND IsLatestTransaction = 1
                        )
                          AND ts.IsLatestTransaction = 1
                          AND ts.IndDue > 0
                    """.format(int(payer_id), int(org_id))
                    coregs = list(q.QuerySql(coreg_sql))
                except Exception as ce:
                    return self.create_json_response(False, "Failed to look up co-registrants: " + str(ce))
                if not coregs:
                    return self.create_json_response(False, "No outstanding rows found for this registration.")
                cleared = []
                errors = []
                for r in coregs:
                    try:
                        cpid = int(getattr(r, 'PeopleId', 0) or 0)
                        camt = float(getattr(r, 'IndDue', 0) or 0)
                        cname = str(getattr(r, 'PersonName', '') or '')
                        if cpid and camt > 0:
                            model.AdjustFee(cpid, int(org_id), camt,
                                            'ADJ|Refund cleared: not actually due (auto-zeroed)')
                            cleared.append(cname + ' $' + '{:,.2f}'.format(camt))
                    except Exception as ae:
                        errors.append(str(getattr(r, 'PersonName', '?')) + ': ' + str(ae))
                if not cleared:
                    return self.create_json_response(False,
                        "Nothing cleared. " + ('; '.join(errors) if errors else ''))
                msg = "Cleared " + str(len(cleared)) + " row(s)"
                if len(cleared) > 1:
                    msg += " on this registration: " + ', '.join(cleared)
                else:
                    msg += " (" + cleared[0] + ")"
                if errors:
                    msg += ". WARNING: " + '; '.join(errors)
                msg += ". Refund audit preserved in Payment History."
                return self.create_json_response(True, msg)
            except Exception as e:
                return self.create_json_response(False, "Error zeroing balance: " + str(e))

        def process_adjust_balance(self):
            """Adjust a payer's balance for a given involvement.

            direction = 'charge' (increase balance / add fee)
                        | 'credit' (decrease balance / apply credit)
            amount    = positive decimal entered by the staffer.
            note      = free-text reason; saved as 'ADJ|<note>' so the
                        inline breakdown shows it as an Adjustment.
            """
            try:
                payer_id  = str(getattr(model.Data, 'pid', '') or '').strip()
                org_id    = str(getattr(model.Data, 'PaymentOrg', '') or '').strip()
                direction = str(getattr(model.Data, 'direction', 'charge') or 'charge').strip().lower()
                amount    = str(getattr(model.Data, 'amount', '') or '').strip()
                note      = str(getattr(model.Data, 'note', '') or '').strip()
                if not payer_id or not org_id:
                    return self.create_json_response(False, "Missing payer or involvement")
                if direction not in ('charge', 'credit'):
                    return self.create_json_response(False, "Direction must be 'charge' or 'credit'")
                try:
                    amt = float(amount)
                    if amt <= 0:
                        return self.create_json_response(False, "Amount must be greater than zero")
                except:
                    return self.create_json_response(False, "Invalid amount")
                if not note:
                    return self.create_json_response(False, "Please describe the reason for this adjustment")
                # TouchPoint convention for AdjustFee (matches the 'amt'
                # column on Transaction):
                #   + amount = payment-shaped, reduces balance (credit)
                #   - amount = charge-shaped, increases balance
                # We verified empirically that the inverse of my first
                # guess was correct.
                signed = -amt if direction == 'charge' else amt
                # Prefix the description with ADJ| so the inline charge
                # breakdown labels it as an Adjustment.
                description = 'ADJ|' + note
                try:
                    model.AdjustFee(int(payer_id), int(org_id), signed, description)
                except Exception as ae:
                    return self.create_json_response(False, "AdjustFee failed: " + str(ae))
                # New balance for the response toast.
                try:
                    new_balance = float(self.get_current_balance(payer_id, org_id) or 0)
                except:
                    new_balance = None
                verb = 'Charged' if direction == 'charge' else 'Credited'
                msg  = verb + ' ${:,.2f}'.format(amt)
                if new_balance is not None:
                    msg += '. New balance: ${:,.2f}'.format(new_balance)

                # ----- Optional email notification -----
                send_email = str(getattr(model.Data, 'send_email', 'false') or 'false').lower() in ('true', '1', 'yes', 'on')
                email_status = ''
                if send_email:
                    try:
                        person = model.GetPerson(int(payer_id))
                        person_email = str(getattr(person, 'EmailAddress', '') or '') if person else ''
                        person_name = ''
                        if person:
                            try:    person_name = str(person.Name or '')
                            except: person_name = ''
                        if not person_email:
                            email_status = " (no email on file -- not sent)"
                        else:
                            settings = pm_load_settings()
                            program_id = str(getattr(model.Data, 'ProgramID', self.program_id) or '')
                            email_details = self.get_email_details(program_id) or DEFAULT_EMAIL_SENDER
                            # Build a self-contained notification body
                            # (not template-driven -- this is a new flow
                            # distinct from receipts / pay-link emails).
                            paylink_html = ''
                            if new_balance and new_balance > 0:
                                try:
                                    pl = model.GetPayLink(int(payer_id), int(org_id))
                                    pla = model.GetAuthenticatedUrl(int(payer_id), pl, True)  # the payer's own sign-in (first argument is a PeopleId, never an involvement id)
                                    if str(pla).split('/')[-1].lower() != 'none':
                                        paylink_html = ('<p style="text-align:center;margin:20px 0;">'
                                                        '<a href="' + str(pla) + '" style="display:inline-block;'
                                                        'background:#1f4e79;color:#fff;text-decoration:none;'
                                                        'padding:10px 22px;border-radius:6px;font-weight:600;">Pay Now &raquo;</a></p>')
                                except:
                                    pass
                            badge_bg = '#fff4ce' if direction == 'charge' else '#d4edda'
                            badge_fg = '#7a5c00' if direction == 'charge' else '#155724'
                            badge_lbl = ('Charge added' if direction == 'charge' else 'Credit applied')
                            bal_color = '#7a5c00' if (new_balance is None or new_balance > 0) else '#155724'
                            bal_str = '${:,.2f}'.format(float(new_balance) if new_balance is not None else 0)
                            body_html = (
                                '<div style="font-family:Segoe UI,Tahoma,sans-serif;color:#333;max-width:600px;">'
                                '<h2 style="color:#1f4e79;margin:0 0 16px;">Account Adjustment</h2>'
                                '<p>Hi ' + (person_name or 'there') + ',</p>'
                                '<p>An adjustment was made to your account. Details:</p>'
                                '<table style="border-collapse:collapse;margin:12px 0;">'
                                '<tr><td style="padding:6px 14px 6px 0;color:#666;">Type:</td>'
                                '<td><span style="background:' + badge_bg + ';color:' + badge_fg + ';padding:2px 10px;border-radius:10px;font-size:12px;font-weight:700;">' + badge_lbl + '</span></td></tr>'
                                '<tr><td style="padding:6px 14px 6px 0;color:#666;">Amount:</td><td><strong>${:,.2f}</strong></td></tr>'.format(amt) +
                                '<tr><td style="padding:6px 14px 6px 0;color:#666;">Reason:</td><td>' + note + '</td></tr>'
                                '<tr><td style="padding:6px 14px 6px 0;color:#666;">Current balance:</td><td style="color:' + bal_color + ';font-weight:700;">' + bal_str + '</td></tr>'
                                '</table>'
                                + paylink_html +
                                '<p style="font-size:12px;color:#666;margin-top:24px;">' +
                                str(email_details.get('sender_alias', 'Payment System')) + '<br>' +
                                str(email_details.get('sender_email', '')) + '<br>' +
                                str(email_details.get('sender_phone', '')) +
                                '</p></div>'
                            )
                            subject = (str(email_details.get('email_title') or 'Account Adjustment')
                                       + ' -- ' + badge_lbl)
                            try:
                                model.Email(
                                    int(payer_id),
                                    int(email_details.get('sender_id') or 0),
                                    email_details.get('sender_email', ''),
                                    email_details.get('sender_alias', 'Payment System'),
                                    subject,
                                    body_html,
                                    ''  # no cc
                                )
                                email_status = ' (emailed ' + person_email + ')'
                            except Exception as ee:
                                email_status = ' (adjust applied but email failed: ' + str(ee) + ')'
                    except Exception as eo:
                        email_status = ' (adjust applied but email failed: ' + str(eo) + ')'

                return self.create_json_response(True, msg + email_status, {'newBalance': new_balance})
            except Exception as e:
                return self.create_json_response(False, "Error adjusting balance: " + str(e))

        def process_payment_record(self):
            """
            Process payment recording
            
            Uses template: PAYMENT_CONFIRMATION_TEMPLATE_NAME
            Variables: name, chargeNotes, previousDue, newTotalDue, sender_alias, sender_phone, sender_email
            """
            try:
                # Extract form data with safe fallbacks
                payer_id = str(getattr(model.Data, 'pid', ''))
                org_id = str(getattr(model.Data, 'PaymentOrg', ''))
                payment_amount = str(getattr(model.Data, 'PaidAmount', ''))
                payment_type = str(getattr(model.Data, 'PaymentType', CHECK_PAYMENT_TYPE))
                payment_desc = str(getattr(model.Data, 'PaymentDescription', ''))
                payer_name = str(getattr(model.Data, 'payerName', ''))
                cc_emails = str(getattr(model.Data, 'cc_emails', ''))
                
                # Validate required fields
                if not all([payer_id, org_id, payment_amount, payment_type, payment_desc]):
                    return self.create_json_response(False, "Missing required payment information")
                
                # Validate amount format
                if payment_amount != "" and str(payment_amount).replace(".", "").isdigit():
                    # Payment comes in as a positive number but needs to be negative in the database
                    amt = -float(payment_amount)
                    PayType = 'Payment'
                    payment_amount_display = '${0:.2f}'.format(abs(float(amt))).replace("$-", "-$")
                    chargeNotes = payment_type + ' ' + payment_amount_display + ': ' + payment_desc
                else:
                    return self.create_json_response(False, "Invalid payment amount")
                
                program_id = str(getattr(model.Data, 'ProgramID', self.program_id))
                ok, msg = self._post_payment(payer_id, org_id, amt, payment_type, payment_desc,
                                             payer_name, cc_emails, program_id)
                return self.create_json_response(ok, msg)

            except Exception as e:
                return self.create_json_response(False, "Error recording payment: " + str(e))

        def _post_payment(self, payer_id, org_id, amt, payment_type, payment_desc, payer_name,
                          cc_emails, program_id, charge_label=None):
            """Record a payment on the involvement and email the receipt. Shared by Record payment
            (check, cash) and the Square Terminal. amt is NEGATIVE, as entered payments are kept
            here. Returns (ok, message)."""
            try:
                PayType = 'Payment'
                payment_amount_display = '${0:.2f}'.format(abs(float(amt))).replace("$-", "-$")
                chargeNotes = (charge_label or payment_type) + ' ' + payment_amount_display + ': ' + payment_desc
                email_details = self.get_email_details(program_id)
                
                # Prepare transaction description
                messageDescription = payment_type + payment_desc
                
                # Get previous balance
                previousDue = "<br />" + '$0.00' + "........Previous Credit Amount"
                IndDue = 0
                
                # Query current balance
                try:
                    inddue_list = q.QuerySql(
                        "SELECT Sum(IndDue) as IndDue, Sum(TotDue) as TotDue " +
                        "FROM dbo.TransactionSummary " +
                        "WHERE PeopleId = {0} AND OrganizationId = {1}".format(payer_id, org_id)
                    )
                    
                    if inddue_list:
                        for pc in inddue_list:
                            # Handle different balance scenarios
                            if pc.IndDue is None or pc.IndDue == 0:
                                IndDue = float(0)
                            elif pc.IndDue > 0 or pc.IndDue < 0:
                                IndDue = float(pc.IndDue)
                            
                            # Create initial transaction if needed
                            if pc.TotDue is None:
                                model.AddTransaction(int(payer_id), int(org_id), 0, "Initial charge of $0")
                            
                            # Format previous balance for display
                            previousDue = "<br />" + '${:,.2f}'.format(IndDue + 0.00).replace("$-","-$") + "........Previous Balance"
                except Exception as query_error:
                    print("<!-- Error querying balance: " + str(query_error) + " -->")
                    # Continue with default values
                
                # Check for overpayment
                if IndDue + float(amt) < 0:
                    PayType = 'Payment'
                
                # Process payment
                if PayType == 'Payment':
                    # Calculate new total due
                    newTotalDue = float(IndDue) + amt
                    newTotalDue_display = '${:,.2f}'.format(float(newTotalDue)*1.0 + 0.00).replace("$-","-$")
                    
                    # Add transaction to database
                    try:
                        # In DB: positive = charge, negative = payment
                        transamount = -amt  # Negate the already negative amount to make it positive
                        transaction_id = model.AddTransaction(int(payer_id), int(org_id), transamount, messageDescription)
                        
                        if not transaction_id:
                            return (False, "Transaction not recorded - please check credentials")
                    except Exception as e:
                        return (False, "Failed to record transaction: " + str(e))
                    
                    # Send confirmation email
                    try:
                        # Try to load configured template
                        try:
                            message = model.HtmlContent(PAYMENT_CONFIRMATION_TEMPLATE_NAME)
                        except Exception as template_error:
                            # Fall back to default template if configured one not found
                            print("<!-- Template not found: " + str(template_error) + " -->")
                            message = DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE
                        # 2.7.0: an empty template sent a blank receipt; use the built-in one instead
                        if not message or not unicode(message).strip():
                            message = DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE
                        
                        # Format template with payment details
                        formatted_message = message.format(
                            name=payer_name, 
                            chargeNotes=chargeNotes, 
                            previousDue=previousDue,
                            newTotalDue=newTotalDue_display, 
                            sender_alias=email_details.get('sender_alias', ''), 
                            sender_phone=email_details.get('sender_phone', ''), 
                            sender_email=email_details.get('sender_email', '')
                        )
                        
                        # Send the email
                        try:
                            model.Email(
                                int(payer_id), 
                                int(email_details.get('sender_id', 3134)), 
                                email_details.get('sender_email', 'noreply@church.com'),
                                email_details.get('sender_alias', 'Payment System'), 
                                EMAIL_SUBJECT_PREFIX + "Payment Received", 
                                formatted_message, 
                                cc_emails
                            )
                        except Exception as email_error:
                            # Log but don't fail the transaction if email fails
                            print("<!-- Email error: " + str(email_error) + " -->")
                    except Exception as template_error:
                        # Log but don't fail if template processing fails
                        print("<!-- Template error: " + str(template_error) + " -->")
                
                return (True, "Payment recorded successfully")
            except Exception as e:
                return (False, "Error recording payment: " + str(e))

        # =============================================================
        # SQUARE TERMINAL (2.7.0). Answers are built with pm_safe_json.
        # =============================================================
        def _p(self, k):
            try:
                return unicode(getattr(model.Data, k, '') or '').strip()
            except Exception:
                return ''

        def _sq_out(self, d):
            d.setdefault('success', True)
            return pm_safe_json(d)

        def _sq_fail(self, msg, **extra):
            d = {'success': False, 'message': msg}
            d.update(extra)
            return pm_safe_json(d)

        def _sq_loc_name(self, cfg, lid):
            return ((cfg['locations'].get(lid) or {}).get('name') or '') if lid else ''

        def _sq_public(self, cfg, with_programs=False):
            locs = [{'id': k, 'name': v.get('name') or k, 'currency': v.get('currency') or 'USD'}
                    for k, v in cfg['locations'].items() if isinstance(v, dict)]
            locs.sort(key=lambda x: x['name'].lower())
            devs = [{'id': x.get('id'), 'name': x.get('name') or 'Terminal', 'location_id': x.get('location_id') or '',
                     'location_name': self._sq_loc_name(cfg, x.get('location_id') or '')}
                    for x in cfg['devices'] if isinstance(x, dict) and x.get('id')]
            pend = cfg.get('pending')
            out = {'token': bool(pm_sq_token()),
                   'locations': locs,
                   'default_location': cfg.get('default_location') or '',
                   'programs': cfg.get('programs') or {},
                   'devices': devs,
                   'pending': ({'code': pend.get('code'), 'name': pend.get('name'), 'pair_by': pend.get('pair_by'),
                                'location_id': pend.get('location_id') or '',
                                'location_name': self._sq_loc_name(cfg, pend.get('location_id') or '')} if pend else None),
                   'ready': pm_sq_ready(cfg),
                   'admin': pm_has_role(PM_ADMIN_ROLES),
                   'item_rule': cfg.get('item_rule') or 'none',
                   'default_item': cfg.get('default_item')}
            tok = pm_sq_token()
            out['token_last4'] = tok[-4:] if len(tok) >= 12 else ''
            out['token_saved'] = cfg.get('token_saved') or {}
            out['check'] = cfg.get('check') or {}
            if with_programs:
                ids = [k for k in (cfg.get('items') or {}).keys() if k.isdigit()]
                names = {}
                if ids:
                    for r in q.QuerySql("SELECT o.OrganizationId, o.OrganizationName, p.Name AS Prog FROM Organizations o WITH (NOLOCK) "
                                        "LEFT JOIN Division d WITH (NOLOCK) ON d.Id = o.DivisionId LEFT JOIN Program p WITH (NOLOCK) ON p.Id = d.ProgId "
                                        "WHERE o.OrganizationId IN (%s)" % ','.join(ids[:500])):
                        names[str(r.OrganizationId)] = (unicode(r.OrganizationName or ''), unicode(r.Prog or ''))
                out['item_map'] = sorted([{'org_id': k, 'org': names.get(k, ('Involvement ' + k, ''))[0],
                                           'program': names.get(k, ('', ''))[1], 'item': v}
                                          for k, v in cfg['items'].items() if k.isdigit() and isinstance(v, dict)],
                                         key=lambda x: x['org'].lower())
                out['program_list'] = [{'id': str(r.Id), 'name': unicode(r.Name or ('Program ' + str(r.Id)))}
                                       for r in q.QuerySql("SELECT Id, Name FROM Program WITH (NOLOCK) ORDER BY Name")]
            return out

        def process_sq_config(self):
            return self._sq_out(self._sq_public(pm_sq_config(), with_programs=True))

        def _sq_locations(self, token=None):
            data = pm_sq('GET', '/v2/locations', token=token)
            out = []
            for loc in data.get('locations') or []:
                if (loc.get('status') or 'ACTIVE') != 'ACTIVE':
                    continue
                out.append({'id': loc.get('id'), 'name': loc.get('name') or loc.get('id'),
                            'currency': loc.get('currency') or 'USD'})
            return out

        def _sq_take_locations(self, cfg, locs):
            """Keep Square's active locations. A choice that points at a location Square no longer has is
            dropped, so those programs fall back to the default."""
            cfg['locations'] = dict((l['id'], {'name': l['name'], 'currency': l['currency']}) for l in locs)
            cfg['programs'] = dict((k, v) for k, v in (cfg.get('programs') or {}).items()
                                   if v == 'none' or v in cfg['locations'])
            if cfg.get('default_location') not in cfg['locations']:
                cfg['default_location'] = ''
            if not cfg['default_location'] and len(locs) == 1:
                cfg['default_location'] = locs[0]['id']

        def process_sq_save_token(self):
            t = self._p('sq_token')
            if not re.match(r'^[A-Za-z0-9_\-]{20,200}$', t):
                return self._sq_fail('That does not look like a Square access token. Copy the whole Production access token from the Square Developer Console.')
            try:
                locs = self._sq_locations(token=t)
            except PMSquareError as e:
                return self._sq_fail('Not saved. ' + unicode(e))
            model.SetSetting(SQ_TOKEN_SETTING, t)
            cfg = pm_sq_config()
            self._sq_take_locations(cfg, locs)
            who = ''
            try:
                upid = model.UserPeopleId
                if upid:
                    r = q.QuerySqlTop1("SELECT TOP 1 Name FROM People WITH (NOLOCK) WHERE PeopleId = %d" % int(upid))
                    who = unicode(getattr(r, 'Name', '') or '')
            except Exception:
                pass
            cfg['token_saved'] = {'at': datetime.now().strftime('%Y-%m-%d %H:%M'), 'by': who}
            cfg['check'] = {'ok': True, 'business': self._sq_business(), 'locations': len(locs),
                            'at': datetime.now().strftime('%Y-%m-%d %H:%M')}
            pm_sq_config_save(cfg)
            out = self._sq_public(cfg, with_programs=True)
            out['message'] = 'Token saved. Square has %d active location%s.' % (len(locs), '' if len(locs) == 1 else 's')
            return self._sq_out(out)

        def _sq_business(self):
            try:
                return unicode((pm_sq('GET', '/v2/merchants/me').get('merchant') or {}).get('business_name') or '')
            except Exception:
                return ''

        def process_sq_check(self):
            """Check the saved token with Square and refresh the locations. Runs when the tab opens."""
            cfg = pm_sq_config()
            if not pm_sq_token():
                cfg['check'] = {}
                return self._sq_out(self._sq_public(cfg, with_programs=True))
            now = datetime.now().strftime('%Y-%m-%d %H:%M')
            try:
                locs = self._sq_locations()
                self._sq_take_locations(cfg, locs)
                cfg['check'] = {'ok': True, 'business': self._sq_business(), 'locations': len(locs), 'at': now}
            except PMSquareError as e:
                cfg['check'] = {'ok': False, 'error': unicode(e), 'at': now}
            pm_sq_config_save(cfg)
            return self._sq_out(self._sq_public(cfg, with_programs=True))

        def process_sq_items(self):
            """Square items (each variation), filtered by the words typed."""
            words = [w for w in re.split(r'\s+', self._p('q').lower()) if w]
            out, cursor = [], ''
            try:
                for _ in range(10):
                    path = '/v2/catalog/list?types=ITEM' + (('&cursor=' + re.sub(r'[^A-Za-z0-9_.\-]', lambda m: '%%%02X' % ord(m.group(0)), cursor)) if cursor else '')
                    data = pm_sq('GET', path)
                    for obj in data.get('objects') or []:
                        idata = obj.get('item_data') or {}
                        if obj.get('is_deleted') or idata.get('is_archived'):
                            continue
                        name = idata.get('name') or 'Item'
                        vars_ = idata.get('variations') or []
                        for v in vars_:
                            vd = v.get('item_variation_data') or {}
                            vname = vd.get('name') or ''
                            label = name + ((' (' + vname + ')') if vname and (len(vars_) > 1 or vname.lower() != 'regular') else '')
                            sku = vd.get('sku') or ''
                            hay = (label + ' ' + sku).lower()
                            if words and not all(w in hay for w in words):
                                continue
                            out.append({'id': v.get('id'), 'label': label, 'sku': sku,
                                        'pricing': 'variable' if vd.get('pricing_type') == 'VARIABLE_PRICING' else 'fixed',
                                        'price': (vd.get('price_money') or {}).get('amount')})
                    cursor = data.get('cursor') or ''
                    if not cursor:
                        break
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            out.sort(key=lambda x: (x['pricing'] != 'variable', x['label'].lower()))
            return self._sq_out({'items': out[:60], 'more': len(out) > 60})

        def process_sq_orgs(self):
            """Involvements by name (or number), for the item list."""
            text = self._p('q')
            if text.isdigit():
                where = 'o.OrganizationId = %d' % int(text)
            else:
                words = [re.sub(r"[^\w &.,()-]", '', w).replace('[', '').replace('_', '[_]')
                         for w in re.split(r'\s+', text) if w][:5]
                words = [w for w in words if w]
                if not words:
                    return self._sq_out({'orgs': []})
                where = ' AND '.join("o.OrganizationName LIKE '%%%s%%'" % w for w in words) + ' AND o.OrganizationStatusId = 30'
            rows = q.QuerySql("SELECT TOP 25 o.OrganizationId, o.OrganizationName, p.Name AS Prog FROM Organizations o WITH (NOLOCK) "
                              "LEFT JOIN Division d WITH (NOLOCK) ON d.Id = o.DivisionId LEFT JOIN Program p WITH (NOLOCK) ON p.Id = d.ProgId "
                              "WHERE " + where + " ORDER BY o.OrganizationName")
            return self._sq_out({'orgs': [{'id': str(r.OrganizationId), 'name': unicode(r.OrganizationName or ''),
                                           'program': unicode(r.Prog or '')} for r in rows]})

        def process_sq_item_map(self):
            """Set or clear the Square item for one involvement."""
            try:
                oid = int(self._p('PaymentOrg'))
            except Exception:
                return self._sq_fail('Missing the involvement.')
            if not q.QuerySqlTop1("SELECT TOP 1 OrganizationId FROM Organizations WITH (NOLOCK) WHERE OrganizationId = %d" % oid):
                return self._sq_fail('That involvement was not found.')
            cfg = pm_sq_config()
            if self._p('clear') == '1':
                cfg['items'].pop(str(oid), None)
                msg = 'Item removed.'
            else:
                it = pm_sq_clean_item(self._p('item_json'))
                if not it:
                    return self._sq_fail('Pick a Square item.')
                cfg['items'][str(oid)] = it
                msg = 'Item saved.'
            pm_sq_config_save(cfg)
            out = self._sq_public(cfg, with_programs=True)
            out['message'] = msg
            return self._sq_out(out)

        def process_sq_item_rule(self):
            """What happens when an involvement has no item."""
            rule = self._p('rule')
            if rule not in ('require', 'default', 'none'):
                return self._sq_fail('Pick what should happen.')
            cfg = pm_sq_config()
            if rule == 'default':
                it = pm_sq_clean_item(self._p('item_json')) or cfg.get('default_item')
                if not it:
                    return self._sq_fail('Pick the default item first.')
                cfg['default_item'] = it
            cfg['item_rule'] = rule
            pm_sq_config_save(cfg)
            out = self._sq_public(cfg, with_programs=True)
            out['message'] = 'Saved.'
            return self._sq_out(out)

        def _sq_cancel_order(self, order_id):
            """Best effort: an order made for a checkout that was not paid is canceled in Square."""
            try:
                if not order_id or not SQ_ID_RE.match(order_id):
                    return
                od = pm_sq('GET', '/v2/orders/' + order_id).get('order') or {}
                if od.get('state') == 'OPEN':
                    pm_sq('PUT', '/v2/orders/' + order_id, {'idempotency_key': pm_new_key(),
                                                            'order': {'location_id': od.get('location_id'),
                                                                      'version': od.get('version'), 'state': 'CANCELED'}})
            except Exception:
                pass

        def process_sq_locations(self):
            try:
                locs = self._sq_locations()
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            cfg = pm_sq_config()
            self._sq_take_locations(cfg, locs)
            pm_sq_config_save(cfg)
            out = self._sq_public(cfg, with_programs=True)
            out['message'] = 'Locations refreshed from Square.'
            return self._sq_out(out)

        def process_sq_save_mapping(self):
            cfg = pm_sq_config()
            dflt = self._p('default_location')
            if dflt and dflt not in cfg['locations']:
                return self._sq_fail('The default location is not one of this Square account\'s locations. Refresh the list and try again.')
            try:
                raw = json.loads(self._p('programs_json') or '{}')
            except Exception:
                return self._sq_fail('The program choices did not come through. Try again.')
            progs = {}
            for k, v in (raw.items() if isinstance(raw, dict) else []):
                k, v = unicode(k), unicode(v or '')
                if not k.isdigit() or not v:
                    continue
                if v != 'none' and v not in cfg['locations']:
                    return self._sq_fail('A program points at a location Square does not have. Refresh the list and try again.')
                progs[k] = v
            cfg['default_location'], cfg['programs'] = dflt, progs
            pm_sq_config_save(cfg)
            out = self._sq_public(cfg, with_programs=True)
            out['message'] = 'Locations saved.'
            return self._sq_out(out)

        def process_sq_pair_start(self):
            name = self._p('device_name')[:40]
            if not name:
                return self._sq_fail('Give the Terminal a name first, like "Front desk".')
            cfg = pm_sq_config()
            lid = self._p('location_id') or (list(cfg['locations'].keys())[0] if len(cfg['locations']) == 1 else '')
            if lid not in cfg['locations']:
                return self._sq_fail('Pick the Square location this Terminal is at.')
            try:
                data = pm_sq('POST', '/v2/devices/codes', {
                    'idempotency_key': pm_new_key(),
                    'device_code': {'name': name, 'product_type': 'TERMINAL_API', 'location_id': lid}})
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            dc = data.get('device_code') or {}
            if not dc.get('id') or not dc.get('code'):
                return self._sq_fail('Square did not send a pairing code. Try again.')
            cfg['pending'] = {'code_id': dc['id'], 'code': dc['code'], 'name': name, 'pair_by': dc.get('pair_by') or '',
                              'location_id': lid}
            pm_sq_config_save(cfg)
            return self._sq_out(self._sq_public(cfg, with_programs=True))

        def process_sq_pair_check(self):
            cfg = pm_sq_config()
            pend = cfg.get('pending')
            if not pend:
                return self._sq_out(dict(self._sq_public(cfg, with_programs=True), paired=False, waiting=False))
            if not SQ_ID_RE.match(pend.get('code_id') or ''):
                cfg['pending'] = None
                pm_sq_config_save(cfg)
                return self._sq_fail('That pairing code was not valid. Get a new one.')
            try:
                dc = pm_sq('GET', '/v2/devices/codes/' + pend['code_id']).get('device_code') or {}
            except PMSquareError as e:
                return self._sq_fail(unicode(e), waiting=True)
            st = dc.get('status') or ''
            if st == 'PAIRED' and dc.get('device_id'):
                cfg['devices'] = [x for x in cfg['devices'] if x.get('id') != dc['device_id']]
                cfg['devices'].append({'id': dc['device_id'], 'name': pend.get('name') or 'Terminal',
                                       'location_id': pend.get('location_id') or dc.get('location_id') or ''})
                cfg['pending'] = None
                pm_sq_config_save(cfg)
                return self._sq_out(dict(self._sq_public(cfg, with_programs=True), paired=True, waiting=False,
                                         message=(pend.get('name') or 'The Terminal') + ' is paired.'))
            if st == 'EXPIRED':
                cfg['pending'] = None
                pm_sq_config_save(cfg)
                return self._sq_out(dict(self._sq_public(cfg, with_programs=True), paired=False, waiting=False,
                                         message='That code expired before it was used. Get a new one.'))
            return self._sq_out(dict(self._sq_public(cfg, with_programs=True), paired=False, waiting=True))

        def process_sq_pair_cancel(self):
            cfg = pm_sq_config()
            cfg['pending'] = None
            pm_sq_config_save(cfg)
            return self._sq_out(self._sq_public(cfg, with_programs=True))

        def process_sq_remove_device(self):
            did = self._p('device_id')
            cfg = pm_sq_config()
            cfg['devices'] = [x for x in cfg['devices'] if x.get('id') != did]
            pm_sq_config_save(cfg)
            return self._sq_out(self._sq_public(cfg, with_programs=True))

        def _sq_where(self, cfg, oid):
            """Where this involvement's card payments go: (location id, location name, program name,
            message when there is nowhere to send them)."""
            prog, pname = pm_sq_org_program(oid)
            lid, why = pm_sq_location_for(cfg, prog)
            pname = pname or 'This involvement\'s program'
            if why == 'off':
                return ('', '', pname, 'Card payments are turned off for ' + pname + ' in Settings.')
            if not lid:
                return ('', '', pname, pname + ' is not matched to a Square location yet. An admin can set it in Settings, Square Terminal.')
            return (lid, self._sq_loc_name(cfg, lid), pname, '')

        def process_sq_terminals_for(self):
            """The Terminals a payment on this involvement can use: the ones at its program's location."""
            cfg = pm_sq_config()
            try:
                oid = int(self._p('PaymentOrg'))
            except Exception:
                return self._sq_fail('Missing the involvement.')
            lid, lname, pname, msg = self._sq_where(cfg, oid)
            devs = [{'id': x.get('id'), 'name': x.get('name') or 'Terminal'} for x in cfg['devices']
                    if lid and (x.get('location_id') or '') == lid]
            if lid and not devs:
                msg = 'No Terminal is paired at ' + lname + ', the Square location for ' + pname + '.'
            if devs:
                # Mark the Terminals another computer is using right now. Only a hint: starting a
                # payment checks again, and a failed check here just leaves the marks off.
                try:
                    busy = pm_sq_busy()
                except PMSquareError:
                    busy = {}
                for x in devs:
                    if x['id'] in busy:
                        x['busy'] = pm_sq_busy_text(busy[x['id']])
            item, why = pm_sq_item_for(cfg, oid)
            admin = pm_has_role(PM_ADMIN_ROLES)
            item_msg = ''
            if why == 'require':
                item_msg = ('This involvement needs a Square item before it can take a card payment. ' +
                            ('Choose one below.' if admin else 'Ask a FinanceAdmin or Admin to choose one in Settings, Square Terminal.'))
            return self._sq_out({'location_id': lid, 'location_name': lname, 'program_name': pname,
                                 'devices': devs, 'message': msg, 'item': item, 'item_why': why,
                                 'item_message': item_msg, 'admin': admin})

        def process_sq_checkout_start(self):
            """Send an amount to a Terminal. Nothing is recorded until Square says it is paid."""
            cfg = pm_sq_config()
            if not pm_sq_ready(cfg):
                return self._sq_fail('The Square Terminal is not set up yet. An admin can set it up in Settings.')
            try:
                pid = int(self._p('pid'))
                oid = int(self._p('PaymentOrg'))
            except Exception:
                return self._sq_fail('Missing who is paying.')
            cents = pm_cents(self._p('PaidAmount'))
            if not cents or cents <= 0 or cents > SQ_MAX_CENTS:
                return self._sq_fail('Enter an amount between $0.01 and $25,000.')
            device = self._p('device_id')
            dev = [x for x in cfg['devices'] if x.get('id') == device]
            if not dev:
                return self._sq_fail('Pick a Terminal.')
            lid, lname, pname, msg = self._sq_where(cfg, oid)
            if not lid:
                return self._sq_fail(msg + ' Nothing was sent to the Terminal.')
            if (dev[0].get('location_id') or '') != lid:
                return self._sq_fail((dev[0].get('name') or 'That Terminal') + ' is at ' +
                                     (self._sq_loc_name(cfg, dev[0].get('location_id') or '') or 'another location') +
                                     ', but ' + pname + ' payments go to ' + lname + '. Pick a Terminal at ' + lname + '.')
            # The payment can only be recorded on an involvement the person is in. Check before the card is charged.
            om = q.QuerySqlTop1("SELECT TOP 1 om.PeopleId, o.OrganizationName FROM OrganizationMembers om WITH (NOLOCK) "
                                "JOIN Organizations o WITH (NOLOCK) ON o.OrganizationId = om.OrganizationId "
                                "WHERE om.PeopleId = %d AND om.OrganizationId = %d" % (pid, oid))
            if not om:
                return self._sq_fail('This person is not in that involvement any more, so the payment could not be recorded. Nothing was sent to the Terminal.')
            note = self._p('PaymentDescription')[:200] or ('Payment for ' + unicode(om.OrganizationName or 'involvement'))[:200]
            currency = (cfg['locations'].get(lid) or {}).get('currency') or 'USD'
            item, why = pm_sq_item_for(cfg, oid)
            if why == 'require':
                return self._sq_fail('This involvement needs a Square item before it can take a card payment. Nothing was sent to the Terminal.')
            # One payment at a time per Terminal. Square queues a second checkout behind the first,
            # so with several computers sharing a Terminal a family could be asked to pay twice.
            dname = dev[0].get('name') or 'That Terminal'
            try:
                busy = pm_sq_busy(device).get(device)
            except PMSquareError as e:
                return self._sq_fail('Could not check with Square whether ' + dname + ' is free. ' + unicode(e) +
                                     ' Nothing was sent to the Terminal.')
            if busy:
                return self._sq_fail(dname + ' is already ' + pm_sq_busy_text(busy) + ', probably from another computer. '
                                     'Finish or cancel that one on the Terminal (Square stops waiting after 5 minutes), '
                                     'or pick another Terminal. Nothing was sent.', busy=True)
            order_id = ''
            if item:
                # Rung up as the Square item, so Square's reports (and TPxi Square Finance) see what it was for.
                try:
                    od = pm_sq('POST', '/v2/orders', {
                        'idempotency_key': pm_new_key(),
                        'order': {'location_id': lid, 'reference_id': 'PM:%d:%d' % (pid, oid),
                                  'line_items': [{'catalog_object_id': item['id'], 'quantity': '1', 'note': note[:100],
                                                  'base_price_money': {'amount': cents, 'currency': currency}}]}}).get('order') or {}
                except PMSquareError as e:
                    return self._sq_fail('Square would not ring this up as ' + item.get('label', 'the item') + '. ' + unicode(e) +
                                         ' Nothing was sent to the Terminal. An item with a variable price works best.')
                total = int((od.get('total_money') or {}).get('amount') or 0)
                if not od.get('id') or total != cents:
                    self._sq_cancel_order(od.get('id'))
                    return self._sq_fail('Square rang up ' + item.get('label', 'the item') + ' as ' + pm_money(total) + ', not ' + pm_money(cents) +
                                         ' (the item has a set price or a tax). Nothing was sent to the Terminal. Use an item with a variable price, or change the item in Settings.')
                order_id = od['id']
            checkout = {'amount_money': {'amount': cents, 'currency': currency},
                        'reference_id': 'PM:%d:%d' % (pid, oid),
                        'note': note,
                        'deadline_duration': 'PT5M',
                        'device_options': {'device_id': device, 'skip_receipt_screen': False,
                                           'tip_settings': {'allow_tipping': False}}}
            if order_id:
                checkout['order_id'] = order_id
                checkout['device_options']['show_itemized_cart'] = True
            try:
                data = pm_sq('POST', '/v2/terminals/checkouts', {'idempotency_key': pm_new_key(), 'checkout': checkout})
            except PMSquareError as e:
                self._sq_cancel_order(order_id)
                return self._sq_fail(unicode(e))
            co = data.get('checkout') or {}
            if not co.get('id'):
                self._sq_cancel_order(order_id)
                return self._sq_fail('Square did not start the payment. Try again.')
            return self._sq_out({'checkout_id': co['id'], 'status': co.get('status') or 'PENDING',
                                 'device_name': dev[0].get('name') or 'the Terminal', 'amount': cents / 100.0})

        def _sq_record(self, co):
            """Record a COMPLETED Terminal checkout on the involvement. Safe to call again: a payment
            already in TouchPoint is never recorded twice."""
            m = SQ_REF_RE.match(co.get('reference_id') or '')
            if not m:
                return {'recorded': False, 'message': 'This Square payment was not started from Payment Manager.'}
            pid, oid = int(m.group(1)), int(m.group(2))
            pay_ids = co.get('payment_ids') or []
            if not pay_ids:
                return {'recorded': False, 'retry': True, 'message': 'Square has not attached the payment yet.'}
            pay_id = pay_ids[0]
            tx = pm_sq_recorded(pay_id)
            if tx:
                return {'recorded': True, 'already': True, 'tx_id': tx}
            try:
                pay = pm_sq('GET', '/v2/payments/' + pay_id).get('payment') or {}
            except PMSquareError as e:
                return {'recorded': False, 'retry': True, 'message': unicode(e)}
            if pay.get('status') != 'COMPLETED':
                return {'recorded': False, 'retry': pay.get('status') in ('APPROVED', 'PENDING'),
                        'message': 'Square shows this payment as ' + unicode(pay.get('status') or 'unknown').lower() + '.'}
            money = pay.get('amount_money') or co.get('amount_money') or {}
            cents = int(money.get('amount') or 0)
            if cents <= 0:
                return {'recorded': False, 'message': 'Square shows no amount on this payment.'}
            card = pm_sq_card_label(pay)
            note = (co.get('note') or 'Card payment').replace('|', '/')
            desc = note + ' (Square ' + pay_id + (', ' + card if card else '') + ')'
            who = q.QuerySqlTop1("SELECT TOP 1 Name2 FROM People WITH (NOLOCK) WHERE PeopleId = %d" % pid)
            prog = q.QuerySqlTop1("SELECT TOP 1 d.ProgId FROM Organizations o WITH (NOLOCK) "
                                  "JOIN Division d WITH (NOLOCK) ON d.Id = o.DivisionId WHERE o.OrganizationId = %d" % oid)
            ok, msg = self._post_payment(str(pid), str(oid), -(cents / 100.0), SQUARE_PAYMENT_TYPE, desc,
                                         unicode(getattr(who, 'Name2', '') or ''), '',
                                         str(getattr(prog, 'ProgId', '') or self.program_id),
                                         charge_label='Card' + (' (' + card + ')' if card else ''))
            if not ok:
                if not q.QuerySqlTop1("SELECT TOP 1 PeopleId FROM OrganizationMembers WITH (NOLOCK) "
                                      "WHERE PeopleId = %d AND OrganizationId = %d" % (pid, oid)):
                    return {'recorded': False, 'message': 'Square took the payment, but ' + (unicode(getattr(who, 'Name2', '') or '') or 'this person') +
                            ' is no longer in that involvement, so TouchPoint could not record it. Add them back, then press Record now.'}
                return {'recorded': False, 'message': 'Square took the payment, but TouchPoint did not record it: ' + msg}
            return {'recorded': True, 'tx_id': pm_sq_recorded(pay_id), 'card': card, 'amount': cents / 100.0}

        def _sq_not_theirs(self, co):
            """A payment window checks and cancels only the payment it started: when it says who and
            which involvement (pid, PaymentOrg), the checkout must be for them. The "paid but not
            recorded" list sends neither, since it lists any Payment Manager payment."""
            pid, oid = self._p('pid'), self._p('PaymentOrg')
            if not (pid.isdigit() and oid.isdigit()):
                return ''
            if (co.get('reference_id') or '') != 'PM:%s:%s' % (pid, oid):
                return 'That card payment is for someone else, so this window will not touch it.'
            return ''

        def process_sq_checkout_status(self):
            cid = self._p('checkout_id')
            if not SQ_ID_RE.match(cid):
                return self._sq_fail('Missing the payment to check.', final=True)
            try:
                co = pm_sq('GET', '/v2/terminals/checkouts/' + cid).get('checkout') or {}
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            bad = self._sq_not_theirs(co)
            if bad:
                return self._sq_fail(bad, final=True)
            st = co.get('status') or ''
            out = {'status': st, 'amount': (co.get('amount_money') or {}).get('amount', 0) / 100.0}
            if st == 'COMPLETED':
                out.update(self._sq_record(co))
                out['final'] = bool(out.get('recorded')) or not out.get('retry')
            elif st == 'CANCELED':
                why = co.get('cancel_reason') or ''
                out['final'] = True
                self._sq_cancel_order(co.get('order_id'))
                out['message'] = {'TIMED_OUT': 'Nobody paid within 5 minutes, so the Terminal stopped waiting.',
                                  'BUYER_CANCELED': 'The payment was canceled on the Terminal.',
                                  'SELLER_CANCELED': 'The payment was canceled.'}.get(why, 'The payment was canceled.')
            return self._sq_out(out)

        def process_sq_checkout_cancel(self):
            cid = self._p('checkout_id')
            if not SQ_ID_RE.match(cid):
                return self._sq_fail('Missing the payment to cancel.')
            # Look first: a card that was already taken must be recorded, not shown as canceled.
            try:
                co = pm_sq('GET', '/v2/terminals/checkouts/' + cid).get('checkout') or {}
            except PMSquareError as e:
                return self._sq_fail(unicode(e) + ' If the card was already taken, the payment will still be recorded.')
            bad = self._sq_not_theirs(co)
            if bad:
                return self._sq_fail(bad)
            st = co.get('status') or ''
            if st not in ('PENDING', 'IN_PROGRESS'):
                return self._sq_out({'status': st})   # already paid, canceled or canceling: the next check handles it
            try:
                co = pm_sq('POST', '/v2/terminals/checkouts/' + cid + '/cancel', {}).get('checkout') or {}
            except PMSquareError as e:
                return self._sq_fail(unicode(e) + ' If the card was already taken, the payment will still be recorded.')
            return self._sq_out({'status': co.get('status') or 'CANCEL_REQUESTED'})

        def process_sq_unrecorded(self):
            """Terminal payments from the last 7 days that Square took but TouchPoint does not have
            (the page was closed mid-payment, or recording failed)."""
            from datetime import timedelta
            if not pm_sq_ready():
                return self._sq_out({'items': [], 'refunds': []})
            since = (datetime.utcnow() - timedelta(days=7)).strftime('%Y-%m-%dT%H:%M:%SZ')
            try:
                data = pm_sq('POST', '/v2/terminals/checkouts/search', {
                    'query': {'filter': {'status': 'COMPLETED', 'created_at': {'start_at': since}},
                              'sort': {'sort_order': 'DESC'}},
                    'limit': 100})
            except PMSquareError:
                # the payments list can wait for the next check; refunds are still worth showing
                return self._sq_out({'items': [], 'refunds': self._sq_unrecorded_refunds()})
            cand = []
            for co in data.get('checkouts') or []:
                m = SQ_REF_RE.match(co.get('reference_id') or '')
                pids = co.get('payment_ids') or []
                if m and pids:
                    cand.append((co, int(m.group(1)), int(m.group(2)), pids[0]))
            if not cand:
                return self._sq_out({'items': [], 'refunds': self._sq_unrecorded_refunds()})
            have = set()
            for r in q.QuerySql("SELECT [Message] FROM dbo.[Transaction] WITH (NOLOCK) WHERE [Message] LIKE 'SQR|%' "
                                "AND TransactionDate >= DATEADD(day, -10, GETDATE())"):
                mm = re.search(r'\(Square ([A-Za-z0-9_\-]+)', unicode(r.Message or ''))
                if mm:
                    have.add(mm.group(1))
            missing = [c for c in cand if c[3] not in have and not pm_sq_recorded(c[3])]
            if not missing:
                return self._sq_out({'items': [], 'refunds': self._sq_unrecorded_refunds()})
            names, orgs = {}, {}
            for r in q.QuerySql("SELECT PeopleId, Name2 FROM People WITH (NOLOCK) WHERE PeopleId IN (%s)"
                                % ','.join(str(c[1]) for c in missing)):
                names[r.PeopleId] = r.Name2
            for r in q.QuerySql("SELECT OrganizationId, OrganizationName FROM Organizations WITH (NOLOCK) WHERE OrganizationId IN (%s)"
                                % ','.join(str(c[2]) for c in missing)):
                orgs[r.OrganizationId] = r.OrganizationName
            items = []
            for co, pid, oid, pay in missing:
                items.append({'checkout_id': co.get('id'), 'amount': (co.get('amount_money') or {}).get('amount', 0) / 100.0,
                              'when': co.get('created_at') or '',
                              'name': names.get(pid) or ('Person ' + str(pid)), 'org': orgs.get(oid) or ('Involvement ' + str(oid)),
                              'note': co.get('note') or ''})
            return self._sq_out({'items': items, 'refunds': self._sq_unrecorded_refunds()})

        # ------------------------------------------------------------ refunds (2.8.0)
        def _sq_tx(self, tx_num):
            """A TouchPoint payment line and whose it is: {id, amt, msg, pid, oid, name, org, date}, or None.
            The person is the one on that registration whose name the line was written under."""
            try:
                n = int(tx_num)
            except Exception:
                return None
            t = q.QuerySqlTop1("SELECT TOP 1 t.Id, t.amt, ISNULL(t.[Message], '') Msg, ISNULL(t.OrgId, 0) OrgId, "
                               "ISNULL(t.OriginalId, t.Id) RegId, ISNULL(t.Name, '') TName, "
                               "FORMAT(t.TransactionDate, 'yyyy-MM-dd') D, ISNULL(o.OrganizationName, '') OrgName "
                               "FROM dbo.[Transaction] t WITH (NOLOCK) "
                               "LEFT JOIN Organizations o WITH (NOLOCK) ON o.OrganizationId = t.OrgId "
                               "WHERE t.Id = %d AND t.voided IS NULL" % n)
            if not t or not getattr(t, 'OrgId', 0):
                return None
            oid = int(t.OrgId)
            p = q.QuerySqlTop1("SELECT TOP 1 ts.PeopleId, ISNULL(p.Name2, p.Name) Name2 FROM TransactionSummary ts WITH (NOLOCK) "
                               "JOIN People p WITH (NOLOCK) ON p.PeopleId = ts.PeopleId "
                               "WHERE ts.RegId = %d AND ts.IsLatestTransaction = 1 AND ts.OrganizationId = %d "
                               "ORDER BY CASE WHEN p.Name = '%s' THEN 0 ELSE 1 END, ts.PeopleId"
                               % (int(t.RegId), oid, unicode(t.TName or '').replace("'", "''")))
            if not p or not getattr(p, 'PeopleId', 0):
                return None
            return {'id': n, 'amt': float(t.amt or 0), 'msg': unicode(t.Msg or ''), 'pid': int(p.PeopleId), 'oid': oid,
                    'name': unicode(p.Name2 or ''), 'org': unicode(t.OrgName or ''), 'date': unicode(t.D or '')}

        def _sq_is_member(self, pid, oid):
            return bool(q.QuerySqlTop1("SELECT TOP 1 PeopleId FROM OrganizationMembers WITH (NOLOCK) "
                                       "WHERE PeopleId = %d AND OrganizationId = %d" % (int(pid), int(oid))))

        def _sq_due(self, pid, oid):
            try:
                r = q.QuerySqlTop1("SELECT SUM(ISNULL(IndDue, 0)) AS B FROM dbo.TransactionSummary WITH (NOLOCK) "
                                   "WHERE PeopleId = %d AND OrganizationId = %d" % (int(pid), int(oid)))
                return float(getattr(r, 'B', 0) or 0) if r else 0.0
            except Exception:
                return None

        def _sq_square_payment(self, tx):
            """(payment id, Square's payment, cents paid, cents already refunded, currency) for a
            recorded card payment line. Raises PMSquareError with what is wrong."""
            payid = pm_sq_pay_id_from_msg(tx['msg'])
            if not payid or tx['amt'] <= 0:
                raise PMSquareError('Only Square card payments can be refunded here.')
            pay = pm_sq('GET', '/v2/payments/' + payid).get('payment') or {}
            money = pay.get('amount_money') or {}
            return (payid, pay, int(money.get('amount') or 0),
                    int((pay.get('refunded_money') or {}).get('amount') or 0), money.get('currency') or 'USD')

        def _sq_refund_post(self, pid, oid, payid, rid, cents, reason, mode, card, later=False):
            """Record a Square refund in TouchPoint. 'owe': one line, the amount goes back on their
            balance. 'zero': that line plus an ADJ| line reducing the fee by the same amount, so the
            balance stays where it was. Returns (ok, warning or error, {refund_tx, adj_tx})."""
            if pm_sq_refund_recorded(rid):
                return (True, '', {'already': True})
            who = pm_user_name() or 'Payment Manager'
            why = pm_clean_reason(reason) or 'No reason given'
            if later:
                why += ' [refunded in Square, recorded later]'
            amt = cents / 100.0
            line = 'SQR|Refund of Square payment %s: %s (Square refund %s%s, by %s)' % (
                payid, why, rid, (', ' + card) if card else '', who)
            try:
                tid = model.AddTransaction(int(pid), int(oid), -amt, line)
            except Exception as e:
                return (False, 'TouchPoint would not add the refund line: ' + unicode(e), {})
            if not tid:
                return (False, 'TouchPoint would not add the refund line (are they still in the involvement?).', {})
            out = {'refund_tx': tid}
            if mode == 'zero':
                warn = ('The refund line was added, but the fee could not be reduced, so they now owe ' + pm_money(cents) +
                        ' more. Use Adjust balance to credit it.')
                try:
                    adj = model.AdjustFee(int(pid), int(oid), amt, 'ADJ|Fee reduced by %s after Square refund %s: %s (by %s)'
                                          % (pm_money(cents), rid, why, who))
                except Exception:
                    adj = None
                if not adj:
                    return (True, warn, out)
                out['adj_tx'] = adj
            return (True, '', out)

        def process_sq_refund_info(self):
            """What the Refund window needs: the payment, what Square has already refunded, what
            can still be refunded, their balance, and earlier refund lines for this payment."""
            tx = self._sq_tx(self._p('tx'))
            if not tx:
                return self._sq_fail('Could not find that payment in TouchPoint.')
            try:
                payid, pay, paid, refunded, cur = self._sq_square_payment(tx)
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            remaining = max(0, paid - refunded)
            earlier = []
            for r in q.QuerySql("SELECT FORMAT(TransactionDate, 'yyyy-MM-dd') D, amt, [Message] FROM dbo.[Transaction] WITH (NOLOCK) "
                                "WHERE [Message] LIKE 'SQR|Refund of Square payment %s:%%' AND voided IS NULL ORDER BY TransactionDate" % pm_like_id(payid)):
                earlier.append({'date': unicode(r.D or ''), 'amount': abs(float(r.amt or 0)),
                                'note': unicode(r.Message or '')[len('SQR|'):]})
            member = self._sq_is_member(tx['pid'], tx['oid'])
            # Refunds Square made on this payment (in the Square Dashboard, say) that TouchPoint has
            # no line for, however old: they can be recorded right here.
            unrec = []
            for rid in (pay.get('refund_ids') or [])[:20]:
                rid = unicode(rid or '')
                if not SQ_ID_RE.match(rid) or pm_sq_refund_recorded(rid):
                    continue
                try:
                    rf = pm_sq('GET', '/v2/refunds/' + rid).get('refund') or {}
                except PMSquareError:
                    continue
                if (rf.get('status') or '') in ('PENDING', 'COMPLETED'):
                    unrec.append({'refund_id': rid, 'amount': int((rf.get('amount_money') or {}).get('amount') or 0) / 100.0,
                                  'when': rf.get('created_at') or '', 'reason': rf.get('reason') or ''})
            why = ''
            if pay.get('status') != 'COMPLETED':
                why = 'Square shows this payment as ' + unicode(pay.get('status') or 'unknown').lower() + ', so it cannot be refunded.'
            elif remaining <= 0:
                why = 'This payment has already been refunded in full.'
            elif not member:
                why = (tx['name'] or 'This person') + ' is no longer in ' + (tx['org'] or 'that involvement') + \
                      ', so TouchPoint could not record a refund. Add them back first.'
            return self._sq_out({'tx': tx['id'], 'name': tx['name'], 'org': tx['org'], 'date': tx['date'],
                                 'paid': paid / 100.0, 'refunded': refunded / 100.0, 'remaining': remaining / 100.0,
                                 'card': pm_sq_card_label(pay), 'balance': self._sq_due(tx['pid'], tx['oid']),
                                 'earlier': earlier, 'unrecorded': unrec, 'member': member, 'can': not why, 'why': why})

        def process_sq_refund(self):
            """Refund some or all of a Square card payment to the card, then record it in TouchPoint."""
            tx = self._sq_tx(self._p('tx'))
            if not tx:
                return self._sq_fail('Could not find that payment in TouchPoint.')
            cents = pm_cents(self._p('amount'))
            reason = pm_clean_reason(self._p('reason'))
            mode = self._p('mode')
            if mode not in ('owe', 'zero'):
                return self._sq_fail('Choose what happens to their balance.')
            if not reason:
                return self._sq_fail('Say why it is being refunded. The reason goes in their payment history.')
            if not cents or cents <= 0:
                return self._sq_fail('Enter the amount to refund.')
            if not self._sq_is_member(tx['pid'], tx['oid']):
                return self._sq_fail((tx['name'] or 'This person') + ' is no longer in ' + (tx['org'] or 'that involvement') +
                                     ', so TouchPoint could not record the refund. Add them back first. Nothing was refunded.')
            try:
                payid, pay, paid, refunded, cur = self._sq_square_payment(tx)
            except PMSquareError as e:
                return self._sq_fail(unicode(e) + ' Nothing was refunded.')
            if pay.get('status') != 'COMPLETED':
                return self._sq_fail('Square shows this payment as ' + unicode(pay.get('status') or 'unknown').lower() +
                                     ', so it cannot be refunded. Nothing was refunded.')
            remaining = max(0, paid - refunded)
            if cents > remaining:
                return self._sq_fail(('This payment has already been refunded in full.' if remaining <= 0 else
                                      'You can refund up to ' + pm_money(remaining) + ' of this payment.') + ' Nothing was refunded.')
            key = self._p('key')
            if not SQ_KEY_RE.match(key):
                key = pm_new_key()
            try:
                rf = pm_sq('POST', '/v2/refunds', {'idempotency_key': key, 'payment_id': payid,
                                                   'amount_money': {'amount': cents, 'currency': cur},
                                                   'reason': reason[:190]}).get('refund') or {}
            except PMSquareError as e:
                return self._sq_fail('Square did not refund it. ' + unicode(e) + ' Nothing was changed.')
            rid, st = rf.get('id') or '', rf.get('status') or ''
            if not rid or st in ('REJECTED', 'FAILED'):
                return self._sq_fail('Square did not refund it' + (' (' + st.lower() + ')' if st else '') +
                                     '. Nothing was recorded in TouchPoint.')
            got = int((rf.get('amount_money') or {}).get('amount') or cents)
            card = pm_sq_card_label(pay)
            ok, note, ids = self._sq_refund_post(tx['pid'], tx['oid'], payid, rid, got, reason, mode, card)
            if not ok:
                return self._sq_fail('Square refunded ' + pm_money(got) + (' to ' + card if card else '') + ' (refund ' + rid +
                                     '), but TouchPoint did not record it: ' + note +
                                     ' It is listed at the top of Payment Manager, where it can be recorded.', refunded=True)
            return self._sq_out({'refund_id': rid, 'status': st, 'amount': got / 100.0, 'card': card, 'warning': note,
                                 'balance': self._sq_due(tx['pid'], tx['oid']), 'mode': mode, 'name': tx['name']})

        def _sq_unrecorded_refunds(self):
            """Square refunds from the last 30 days, of card payments TouchPoint has (from Payment
            Manager or OneVisit), that TouchPoint has no refund line for: refunded in the Square
            Dashboard, or a refund here whose TouchPoint line failed. (Older ones show in that
            payment's Refund window.)"""
            from datetime import timedelta
            since = (datetime.utcnow() - timedelta(days=30)).strftime('%Y-%m-%dT%H:%M:%SZ')
            try:
                data = pm_sq('GET', '/v2/refunds?begin_time=' + since + '&sort_order=DESC&limit=100')
            except PMSquareError:
                return []
            out = []
            for r in data.get('refunds') or []:
                if not isinstance(r, dict) or (r.get('status') or '') not in ('PENDING', 'COMPLETED'):
                    continue
                rid, payid = unicode(r.get('id') or ''), unicode(r.get('payment_id') or '')
                if not SQ_ID_RE.match(rid) or not payid or pm_sq_refund_recorded(rid):
                    continue
                txn = pm_sq_recorded(payid)
                tx = self._sq_tx(txn) if txn else None
                if not tx:
                    continue   # not a card payment Payment Manager or OneVisit recorded
                out.append({'refund_id': rid, 'amount': int((r.get('amount_money') or {}).get('amount') or 0) / 100.0,
                            'when': r.get('created_at') or '', 'name': tx['name'] or ('Person ' + str(tx['pid'])),
                            'org': tx['org'], 'reason': r.get('reason') or '', 'tx': tx['id'], 'paid_date': tx['date']})
            return out

        def process_sq_refund_record(self):
            """Record in TouchPoint a Square refund made outside this window (the 'not in TouchPoint' list)."""
            rid = self._p('refund_id')
            mode = self._p('mode')
            if not SQ_ID_RE.match(rid):
                return self._sq_fail('Missing the refund to record.')
            if mode not in ('owe', 'zero'):
                return self._sq_fail('Choose what happens to their balance.')
            try:
                rf = pm_sq('GET', '/v2/refunds/' + rid).get('refund') or {}
            except PMSquareError as e:
                return self._sq_fail(unicode(e))
            if (rf.get('status') or '') not in ('PENDING', 'COMPLETED'):
                return self._sq_fail('Square shows this refund as ' + unicode(rf.get('status') or 'unknown').lower() + ', so there is nothing to record.')
            payid = unicode(rf.get('payment_id') or '')
            txn = pm_sq_recorded(payid)
            tx = self._sq_tx(txn) if txn else None
            if not tx:
                return self._sq_fail('This refund is for a payment TouchPoint does not have.')
            if not self._sq_is_member(tx['pid'], tx['oid']):
                return self._sq_fail((tx['name'] or 'This person') + ' is no longer in ' + (tx['org'] or 'that involvement') +
                                     ', so TouchPoint could not record it. Add them back first.')
            card = ''
            try:
                card = pm_sq_card_label(pm_sq('GET', '/v2/payments/' + payid).get('payment') or {})
            except PMSquareError:
                pass
            cents = int((rf.get('amount_money') or {}).get('amount') or 0)
            if cents <= 0:
                return self._sq_fail('Square shows no amount on this refund.')
            ok, note, ids = self._sq_refund_post(tx['pid'], tx['oid'], payid, rid, cents,
                                                 rf.get('reason') or 'Refunded in Square', mode, card, later=True)
            if not ok:
                return self._sq_fail(note)
            return self._sq_out({'warning': note, 'balance': self._sq_due(tx['pid'], tx['oid']), 'already': bool(ids.get('already'))})

        def process_resend_email(self):
            """Process email resend request"""
            try:
                message_id = str(getattr(model.Data, 'messageId', ''))
                people_id = str(getattr(model.Data, 'PeopleId', ''))
                
                if not message_id or not people_id:
                    return self.create_json_response(False, "Missing message ID or people ID")
                
                # Use the same SQL as your original PM_EmailPreview
                sql = '''
                Select eq.Subject
                    ,eq.Body
                    ,eq.Sent
                    ,eq.FromName
                    ,eq.Id AS [messageId]
                    ,eqt.PeopleId
                    ,eq.QueuedBy
                    ,eq.FromAddr
                from EmailQueue eq
                left join dbo.EmailQueueTo eqt on (eqt.id = eq.id and eqt.PeopleId = {1})
                where eq.Id = {0}
                '''.format(message_id, people_id)
                
                email_data = q.QuerySql(sql)
                if not email_data or len(email_data) == 0:
                    return self.create_json_response(False, "Original email not found")
                
                # Use a for loop like your original code
                for a in email_data:
                    email_title = 'Email Copy - ' + str(self.safe_get_attr(a, 'Subject', 'No Subject'))
                    email_body = '<H2>Email Copy - Originally Sent on <i>' + str(self.safe_get_attr(a, 'Sent', '')) + '</i></H2><br />' + str(self.safe_get_attr(a, 'Body', 'No content'))
                    
                    try:
                        model.Email(
                            int(people_id), 
                            self.safe_get_attr(a, 'QueuedBy', 3134), 
                            str(self.safe_get_attr(a, 'FromAddr', 'noreply@church.com')),
                            str(self.safe_get_attr(a, 'FromName', 'Payment System')), 
                            email_title, 
                            email_body
                        )
                        return self.create_json_response(True, "Email copy sent successfully")
                    except Exception as e:
                        return self.create_json_response(False, "Failed to send email: " + str(e))
                        
            except Exception as e:
                return self.create_json_response(False, "Error processing email resend: " + str(e))

        def get_email_details(self, program_id):
            """Get email configuration for program. Routes through the new
            Settings store; falls back to module DEFAULT_EMAIL_SENDER if
            the Settings UI hasn't been touched yet."""
            try:
                settings = pm_load_settings()
                senders = settings.get('senders', {}) or {}
                pid_key = str(program_id) if program_id is not None else ''
                if pid_key in senders and isinstance(senders[pid_key], dict):
                    return senders[pid_key]
                return settings.get('defaultSender') or DEFAULT_EMAIL_SENDER
            except:
                return DEFAULT_EMAIL_SENDER

        # ==============================================================
        # RECEIPTS REPRINT -- find past check/cash payments, re-fire email
        # ==============================================================
        def process_find_receipts(self):
            """Date-range search for check/cash payments. Returns JSON
            list of {transactionId, person, peopleId, email, orgName,
            amount, transactionDate, paymentType, source, description}.

            Source detection:
              * 'pm'       -- Message looks like 'CHK|...' or 'CSH|...'.
                              Payment Manager writes the pipe; only these
                              are safe to reprint a receipt for, since
                              they're the only payments that had an
                              original receipt fire from this tool.
              * 'external' -- anything else (TouchPoint batch entry,
                              other apps). Receipts are NOT shown for
                              these unless include_external=true.
            """
            try:
                settings = pm_load_settings()
                pm_chk = (settings.get('checkPaymentType') or CHECK_PAYMENT_TYPE).replace("'", "''")
                pm_csh = (settings.get('cashPaymentType')  or CASH_PAYMENT_TYPE).replace("'", "''")
                date_from = str(getattr(model.Data, 'date_from', '')).strip()
                date_to   = str(getattr(model.Data, 'date_to', '')).strip()
                # rcpt_types is a comma-separated multi-select. Legacy
                # rcpt_type ('check'|'cash'|'both') is honored for any
                # callers that haven't upgraded.
                raw_types = str(getattr(model.Data, 'rcpt_types', '')).strip().lower()
                if not raw_types:
                    legacy = str(getattr(model.Data, 'rcpt_type', 'both')).strip().lower()
                    if legacy == 'both':
                        raw_types = 'check,cash'
                    else:
                        raw_types = legacy
                selected_types = set([t.strip() for t in raw_types.split(',') if t.strip()])
                include_external = str(getattr(model.Data, 'include_external', '')).lower() in ('true', '1', 'yes', 'on')
                # Optional substring filters. Either can be empty.
                payer_filter = str(getattr(model.Data, 'payer', '') or '').strip()
                org_filter   = str(getattr(model.Data, 'involvement', '') or '').strip()
                # Last-4 search: matches Transaction.LastFourCC or
                # LastFourACH exactly (after stripping non-digits).
                last4_filter = ''.join(c for c in (str(getattr(model.Data, 'last4', '') or '')) if c.isdigit())
                # Limit to last 4 digits if more typed
                if len(last4_filter) > 4:
                    last4_filter = last4_filter[-4:]
                if not date_from or not date_to:
                    return self.create_json_response(False, "Both From and To dates are required")
                # Build the type filter.
                #
                # "Refund" is a sixth checkbox that toggles whether
                # negative-amt rows (money-out reversals) are included.
                # When unchecked, every other payment-type clause adds
                # 'AND amt > 0' so reversals are kept out -- pure
                # payment receipts only. When checked alongside another
                # type, both payments AND reversals of that type show.
                # When checked alone, refunds of any type show.
                want_refund = 'refund' in selected_types
                # Sign filter applied to the non-refund clauses. When
                # refund is unchecked we restrict to positive amt; when
                # refund is checked we leave the sign open so each
                # type's checkbox effectively means "any direction".
                amt_sign = '' if want_refund else ' AND t.amt > 0'
                type_clauses = []
                if 'check' in selected_types:
                    if include_external:
                        type_clauses.append("(t.[Message] LIKE 'CHK%'" + amt_sign + ")")
                    else:
                        type_clauses.append("(t.[Message] LIKE '" + pm_chk + "%'" + amt_sign + ")")
                if 'cash' in selected_types:
                    if include_external:
                        type_clauses.append("(t.[Message] LIKE 'CSH%'" + amt_sign + ")")
                    else:
                        type_clauses.append("(t.[Message] LIKE '" + pm_csh + "%'" + amt_sign + ")")
                if 'credit' in selected_types or 'creditcard' in selected_types or 'cc' in selected_types:
                    type_clauses.append("(t.[Message] LIKE 'Response%'" + amt_sign + ")")
                if 'square' in selected_types:
                    type_clauses.append("(t.[Message] LIKE 'SQR|%'" + amt_sign + ")")
                if 'coupon' in selected_types:
                    # Coupons identified by TransactionId; sign filter
                    # applies the same way.
                    type_clauses.append("(t.TransactionId LIKE 'Coupon%'" + amt_sign + ")")
                if 'other' in selected_types:
                    # Money-in entries that don't carry one of the
                    # standard prefixes. Always amt > 0 here regardless
                    # of refund checkbox -- refunds of unprefixed
                    # entries are caught by the refund clause below
                    # via the payment-shape catch-all.
                    type_clauses.append(
                        "(t.amt > 0 "
                        "  AND t.[Message] NOT LIKE 'CHK%' "
                        "  AND t.[Message] NOT LIKE 'CSH%' "
                        "  AND t.[Message] NOT LIKE 'SQR|%' "
                        "  AND t.[Message] NOT LIKE 'Response%' "
                        "  AND t.TransactionId NOT LIKE 'Coupon%' "
                        "  AND ISNULL(t.[Message], '') NOT LIKE 'ADJ|%' "
                        "  AND ISNULL(t.[Message], '') NOT LIKE 'FEE|%' "
                        "  AND ISNULL(t.[Message], '') NOT LIKE 'variable%')"
                    )
                if want_refund:
                    # Refund = negative amt on a payment-shaped row.
                    # When the user picks ONLY refund, this is the only
                    # clause that fires; when they pick refund alongside
                    # CC (etc.), the CC clause already has no amt sign
                    # filter so refunds for that method are included --
                    # but this clause also adds refunds for any payment
                    # methods the user didn't explicitly check. Avoid
                    # double-counting by skipping methods already
                    # selected.
                    refund_methods = []
                    if 'check' not in selected_types:
                        refund_methods.append("t.[Message] LIKE 'CHK%'")
                    if 'cash' not in selected_types:
                        refund_methods.append("t.[Message] LIKE 'CSH%'")
                    if not any(k in selected_types for k in ('credit', 'creditcard', 'cc')):
                        refund_methods.append("t.[Message] LIKE 'Response%'")
                    if 'coupon' not in selected_types:
                        refund_methods.append("t.TransactionId LIKE 'Coupon%'")
                    if 'square' not in selected_types:
                        refund_methods.append("t.[Message] LIKE 'SQR|%'")
                    if refund_methods:
                        type_clauses.append(
                            "(t.amt < 0 AND (" + " OR ".join(refund_methods) + "))"
                        )
                if not type_clauses:
                    return self.create_json_response(False, "Pick at least one payment type")
                type_sql = '(' + ' OR '.join(type_clauses) + ')'
                # Sanitize dates -- only ISO yyyy-mm-dd accepted.
                def _iso(s):
                    return bool(re.match(r'^\d{4}-\d{2}-\d{2}$', s or ''))
                if not (_iso(date_from) and _iso(date_to)):
                    return self.create_json_response(False, "Dates must be in YYYY-MM-DD format")
                # Use t.amt (the actual payment amount) instead of
                # t.amtdue -- amtdue is NULL or 0 for many rows
                # (especially CC and Coupon), which would silently drop
                # them. MinistryDepositReport uses the same convention.
                sql = """
                    SELECT
                        t.TransactionId,
                        t.Id                      AS TxNum,
                        ISNULL(NULLIF(t.Name, ''), ISNULL(p.Name, '')) AS PersonName,
                        ISNULL(p.PeopleId, 0)     AS PeopleId,
                        ISNULL(p.EmailAddress, '') AS Email,
                        ISNULL(o.OrganizationName, '') AS OrgName,
                        ISNULL(o.OrganizationId, 0) AS OrgId,
                        t.amt                     AS Amount,
                        FORMAT(t.TransactionDate, 'yyyy-MM-dd HH:mm') AS TranDate,
                        FORMAT(t.TransactionDate, 'yyyy-MM-dd') AS TranDateOnly,
                        CASE WHEN t.[Message] LIKE 'CHK%' AND t.amt < 0 THEN 'Check Refund'
                             WHEN t.[Message] LIKE 'CSH%' AND t.amt < 0 THEN 'Cash Refund'
                             WHEN t.[Message] LIKE 'Response%' AND t.amt < 0 THEN 'Refund'
                             WHEN t.[Message] LIKE 'SQR|%' AND t.amt < 0 THEN 'Square Refund'
                             WHEN t.[Message] LIKE 'SQR|%' THEN 'Card (Square)'
                             WHEN t.[Message] LIKE 'CHK%' THEN 'Check'
                             WHEN t.[Message] LIKE 'CSH%' THEN 'Cash'
                             WHEN t.[Message] LIKE 'Response%' THEN 'Credit Card'
                             WHEN t.TransactionId LIKE 'Coupon%' THEN 'Coupon'
                             WHEN t.amt > 0 THEN 'Other Payment'
                             ELSE 'Other' END AS PaymentType,
                        ISNULL(t.[Message], '')   AS Message,
                        ISNULL(t.[Description], '') AS Description,
                        ISNULL(t.LastFourCC, '')  AS LastFourCC,
                        ISNULL(t.LastFourACH, '') AS LastFourACH,
                        -- All people linked to this registration. Lets
                        -- the UI explain why several rows share a date /
                        -- amount / payer -- a family registered multiple
                        -- kids on one transaction.
                        ISNULL(STUFF((
                            SELECT ', ' + p2.Name
                            FROM TransactionSummary ts2
                            JOIN People p2 ON p2.PeopleId = ts2.PeopleId
                            WHERE ts2.RegId = t.OriginalId
                              AND ts2.IsLatestTransaction = 1
                            FOR XML PATH('')
                        ), 1, 2, ''), '') AS RegistrantNames
                    FROM [Transaction] t
                    -- OUTER APPLY (TOP 1) prevents row-multiplication when
                    -- a transaction is linked to several TransactionSummary
                    -- rows -- e.g. multi-person registrations, multi-use
                    -- coupons, recurring adjustments. Locally
                    -- 'Adjustment (12431)' multiplied to 12 rows under a
                    -- plain LEFT JOIN.
                    OUTER APPLY (
                        SELECT TOP 1 ts.PeopleId, ts.OrganizationId
                        FROM TransactionSummary ts
                        WHERE ts.RegId = t.OriginalId
                          AND ts.IsLatestTransaction = 1
                        ORDER BY ts.PeopleId
                    ) ts
                    LEFT JOIN People p ON p.PeopleId = ts.PeopleId
                    LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
                    WHERE {0}
                      AND t.TransactionDate >= '{1}'
                      AND t.TransactionDate <  DATEADD(day, 1, '{2}')
                      AND t.amt <> 0
                      AND t.TransactionId IS NOT NULL
                      AND t.voided IS NULL
                      {3}
                      {4}
                    ORDER BY t.TransactionDate DESC
                """.format(type_sql, date_from, date_to,
                           ("AND (p.Name LIKE '%" + payer_filter.replace("'", "''") + "%' OR t.Name LIKE '%" + payer_filter.replace("'", "''") + "%')") if payer_filter else "",
                           ("AND o.OrganizationName LIKE '%" + org_filter.replace("'", "''") + "%'") if org_filter else "")
                # Last-4 narrows on Transaction.LastFourCC or LastFourACH
                # AFTER the OUTER APPLY structure -- inject before the
                # ORDER BY. Doing it as a string splice keeps the
                # OUTER APPLY block readable.
                if last4_filter:
                    sql = sql.replace(
                        "ORDER BY t.TransactionDate DESC",
                        "AND (t.LastFourCC = '" + last4_filter + "' OR t.LastFourACH = '" + last4_filter + "')\n                    ORDER BY t.TransactionDate DESC"
                    )
                rows = []
                for r in q.QuerySql(sql):
                    msg = str(self.safe_get_attr(r, 'Message', '') or '')
                    txid = str(self.safe_get_attr(r, 'TransactionId', '') or '')
                    # Source = 'pm' when message begins with PM's exact
                    # signature (CHK|... / CSH|...). Anything else came
                    # from elsewhere -- batch entry, sync, etc.
                    src = 'pm' if (msg.startswith(pm_chk) or msg.startswith(pm_csh) or msg.startswith('SQR|')) else 'external'
                    # Extract the staff note from the Message so the row
                    # list can show "Added banquet via phone call" instead
                    # of a hex TransactionId. Skips CC gateway noise.
                    note = ''
                    if '|' in msg:
                        note = msg.split('|', 1)[1].strip()
                    elif msg and not msg.startswith('Response'):
                        note = msg.strip()
                    rows.append({
                        'transactionId': txid,
                        'txNum':         self.safe_get_attr(r, 'TxNum', 0),
                        'person':        self.safe_get_attr(r, 'PersonName', ''),
                        'peopleId':      self.safe_get_attr(r, 'PeopleId', 0),
                        'email':         self.safe_get_attr(r, 'Email', ''),
                        'orgName':       self.safe_get_attr(r, 'OrgName', ''),
                        'orgId':         self.safe_get_attr(r, 'OrgId', 0),
                        'amount':        float(self.safe_get_attr(r, 'Amount', 0) or 0),
                        'tranDate':      self.safe_get_attr(r, 'TranDate', ''),
                        'tranDateOnly':  self.safe_get_attr(r, 'TranDateOnly', ''),
                        'paymentType':   self.safe_get_attr(r, 'PaymentType', ''),
                        'registrants':   self.safe_get_attr(r, 'RegistrantNames', ''),
                        'message':       msg,
                        'note':          note,
                        'source':        src,
                        'description':   self.safe_get_attr(r, 'Description', ''),
                        'last4cc':       self.safe_get_attr(r, 'LastFourCC', ''),
                        'last4ach':      self.safe_get_attr(r, 'LastFourACH', ''),
                    })
                # Diagnostic counts so the empty-state can explain why
                # nothing showed up. We count UNFILTERED (no amtdue gate
                # or type gate) so the staffer can tell the difference
                # between "no transactions in this range" and "lots of
                # transactions but none with a payment amount." We also
                # surface the most recent transaction date so it's
                # obvious when a test/QA database is just stale.
                # Capture raw model.Data values verbatim so the diagnostic
                # can show exactly what arrived from the browser (helps
                # catch cases where a value silently becomes empty).
                try:
                    raw_df = repr(getattr(model.Data, 'date_from', None))
                except: raw_df = '<read-error>'
                try:
                    raw_dt = repr(getattr(model.Data, 'date_to', None))
                except: raw_dt = '<read-error>'
                try:
                    rows = pm_receipt_links(rows)
                except Exception:
                    pass   # the list still shows; only the refund notes are missing
                diag = {'totalTxns': 0, 'chkCount': 0, 'cshCount': 0, 'ccCount': 0,
                        'couponCount': 0, 'otherCount': 0, 'pmCount': 0, 'extCount': 0,
                        'nonZeroAmt': 0, 'latestTxnDate': '',
                        'tableTotal': 0, 'tableProbeErr': '',
                        'dateFromEcho': date_from, 'dateToEcho': date_to,
                        'rawDateFrom': raw_df, 'rawDateTo': raw_dt}
                if not rows:
                    # ALWAYS run the table probes first -- if these fail,
                    # we want to KNOW (regardless of whether the filtered
                    # diagnostic succeeds). Each in its own try.
                    try:
                        tc = list(q.QuerySql("SELECT COUNT(*) AS TableTotal FROM [Transaction]"))
                        if tc:
                            diag['tableTotal'] = int(self.safe_get_attr(tc[0], 'TableTotal', 0) or 0)
                    except Exception as tce:
                        diag['tableProbeErr'] = 'count: ' + str(tce)
                    try:
                        mx = list(q.QuerySql("SELECT FORMAT(MAX(TransactionDate), 'yyyy-MM-dd') AS LatestDate FROM [Transaction]"))
                        if mx:
                            diag['latestTxnDate'] = str(self.safe_get_attr(mx[0], 'LatestDate', '') or '')
                    except Exception as mxe:
                        if not diag.get('tableProbeErr'):
                            diag['tableProbeErr'] = 'max: ' + str(mxe)
                    # Filtered counts. Any exception here goes into
                    # diag['error'] so the UI can render it (no more
                    # silently-swallowed failures).
                    try:
                        diag_sql = """
                            SELECT
                                COUNT(*) AS TotalTxns,
                                SUM(CASE WHEN t.amt <> 0 THEN 1 ELSE 0 END) AS NonZeroAmt,
                                SUM(CASE WHEN t.[Message] LIKE 'CHK%' THEN 1 ELSE 0 END) AS ChkCount,
                                SUM(CASE WHEN t.[Message] LIKE 'CSH%' THEN 1 ELSE 0 END) AS CshCount,
                                SUM(CASE WHEN t.[Message] LIKE 'Response%' THEN 1 ELSE 0 END) AS CCCount,
                                SUM(CASE WHEN t.TransactionId LIKE 'Coupon%' THEN 1 ELSE 0 END) AS CouponCount,
                                SUM(CASE WHEN t.amt > 0
                                          AND t.[Message] NOT LIKE 'CHK%'
                                          AND t.[Message] NOT LIKE 'CSH%'
                                          AND t.[Message] NOT LIKE 'Response%'
                                          AND t.TransactionId NOT LIKE 'Coupon%'
                                          AND ISNULL(t.[Message], '') NOT LIKE 'ADJ|%'
                                          AND ISNULL(t.[Message], '') NOT LIKE 'FEE|%'
                                          AND ISNULL(t.[Message], '') NOT LIKE 'variable%'
                                         THEN 1 ELSE 0 END) AS OtherCount,
                                SUM(CASE WHEN t.[Message] LIKE '{0}%' OR t.[Message] LIKE '{1}%' THEN 1 ELSE 0 END) AS PMCount
                            FROM [Transaction] t
                            WHERE t.TransactionDate >= '{2}'
                              AND t.TransactionDate <  DATEADD(day, 1, '{3}')
                        """.format(pm_chk, pm_csh, date_from, date_to)
                        d = list(q.QuerySql(diag_sql))
                        if d:
                            diag['totalTxns']   = int(self.safe_get_attr(d[0], 'TotalTxns', 0) or 0)
                            diag['nonZeroAmt']  = int(self.safe_get_attr(d[0], 'NonZeroAmt', 0) or 0)
                            diag['chkCount']    = int(self.safe_get_attr(d[0], 'ChkCount', 0) or 0)
                            diag['cshCount']    = int(self.safe_get_attr(d[0], 'CshCount', 0) or 0)
                            diag['ccCount']     = int(self.safe_get_attr(d[0], 'CCCount', 0) or 0)
                            diag['couponCount'] = int(self.safe_get_attr(d[0], 'CouponCount', 0) or 0)
                            diag['otherCount']  = int(self.safe_get_attr(d[0], 'OtherCount', 0) or 0)
                            diag['pmCount']     = int(self.safe_get_attr(d[0], 'PMCount', 0) or 0)
                            diag['extCount']    = (diag['chkCount'] + diag['cshCount']) - diag['pmCount']
                    except Exception as diag_err:
                        diag['error'] = 'diag_sql: ' + str(diag_err)
                return self.create_json_response(True, str(len(rows)) + " receipt(s) found",
                                                {'receipts': rows, 'diag': diag, 'includeExternal': include_external})
            except Exception as e:
                return self.create_json_response(False, "Error finding receipts: " + str(e))

        def _build_receipt_html(self, row, settings):
            """Build the receipt body. Re-uses the PM_PaymentMade_Email
            template (or the bundled default) so a reprint looks identical
            to the original send. The 'previous' balance can't be
            historically reconstructed without a balance snapshot table,
            so we frame this as a 'Payment Receipt -- duplicate' and show
            current balance instead, clearly labelled."""
            try:
                tpl = model.HtmlContent(settings.get('paymentConfirmationTemplate') or PAYMENT_CONFIRMATION_TEMPLATE_NAME)
            except:
                tpl = None
            if not tpl:
                tpl = DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE
            sender = settings.get('defaultSender') or DEFAULT_EMAIL_SENDER
            charge_notes = '${:,.2f} -- {} payment on {}'.format(
                abs(float(row.get('amount') or 0)),
                row.get('paymentType', ''),
                row.get('tranDateOnly', ''))
            # Enrich charge_notes with the involvement + registrants and
            # the staff note (if any). All three appear below the amount
            # line as subtle dimmer text, so every template -- default or
            # user-custom -- benefits via the existing {chargeNotes}
            # placeholder. Templates that opt into {orgName},
            # {registrants}, or {note} directly are also handled below.
            org_name    = str(row.get('orgName', '') or '').strip()
            registrants = str(row.get('registrants', '') or '').strip()
            raw_msg     = str(row.get('message', '') or '').strip()
            # Extract the staff note from a typed Message ("CHK|note",
            # "CSH|note", "FEE|note", "ADJ|note"). Skip CC gateway noise
            # ("Response:...") and pre-piped patterns.
            staff_note = ''
            if '|' in raw_msg:
                staff_note = raw_msg.split('|', 1)[1].strip()
            elif raw_msg and not raw_msg.startswith('Response'):
                staff_note = raw_msg
            details_html = ''
            if org_name:
                details_html += ('<br><span style="color:#666;font-size:13px;">'
                                 'For: <strong>' + org_name + '</strong></span>')
            if registrants and registrants.lower() != str(row.get('person', '') or '').strip().lower():
                details_html += ('<br><span style="color:#666;font-size:13px;">'
                                 'Registered: <strong>' + registrants + '</strong></span>')
            if staff_note:
                details_html += ('<br><span style="color:#666;font-size:13px;font-style:italic;">'
                                 'Note: ' + staff_note + '</span>')
            # 2.8.0: a Square card payment lists the refunds recorded against it
            sq_pay = pm_sq_pay_id_from_msg(raw_msg)
            if sq_pay:
                refs = pm_sq_refunds_of(sq_pay)
                for rf in refs:
                    details_html += ('<br><span style="color:#a8071a;font-size:13px;">Refunded ' + pm_money(int(round(rf['amount'] * 100))) +
                                     ' on ' + pm_h(rf['date']) + (' to ' + pm_h(rf['card']) if rf['card'] else '') +
                                     (': ' + pm_h(rf['reason']) if rf['reason'] else '') + '</span>')
                if refs:
                    left = max(0.0, abs(float(row.get('amount') or 0)) - sum(rf['amount'] for rf in refs))
                    details_html += ('<br><span style="font-size:13px;"><strong>Paid after refunds: ' +
                                     pm_money(int(round(left * 100))) + '</strong></span>')
            charge_notes_full = charge_notes + details_html
            # Bulletproof balance lookup (legacy get_current_balance has
            # an except:return 0.0 that swallows IronPython attribute
            # errors -- a glitched call would print "$0 balance" on a
            # receipt that actually has money owed). Inline SUM with
            # defensive parsing instead.
            cur_balance = 0.0
            pid_v = row.get('peopleId') or 0
            oid_v = row.get('orgId') or 0
            if pid_v and oid_v:
                try:
                    bsql = ("SELECT SUM(ISNULL(IndDue, 0)) AS B "
                            "FROM dbo.TransactionSummary "
                            "WHERE PeopleId = {0} AND OrganizationId = {1}"
                            .format(int(pid_v), int(oid_v)))
                    bres = list(q.QuerySql(bsql))
                    if bres:
                        raw_b = getattr(bres[0], 'B', None)
                        if raw_b is not None:
                            cur_balance = float(raw_b)
                except:
                    cur_balance = 0.0
            refund = pm_sq_refund_parts(raw_msg)
            if refund:
                return self._build_refund_notice_html(row, refund, cur_balance, sender)
            body = tpl
            body = body.replace('{name}',         str(row.get('person', '')))
            body = body.replace('{chargeNotes}',  charge_notes_full)
            body = body.replace('{orgName}',      org_name)
            body = body.replace('{registrants}',  registrants)
            body = body.replace('{note}',         staff_note)
            body = body.replace('{previousDue}',  '${:,.2f}'.format(abs(float(row.get('amount') or 0)) + float(cur_balance)))
            body = body.replace('{newTotalDue}',  '${:,.2f}'.format(float(cur_balance)))
            body = body.replace('{sender_alias}', str(sender.get('sender_alias', '')))
            body = body.replace('{sender_phone}', str(sender.get('sender_phone', '')))
            body = body.replace('{sender_email}', str(sender.get('sender_email', '')))
            # Duplicate-receipt banner above the rendered template body.
            banner = ("<div style=\"background:#fff4ce;border:1px solid #f4d35e;"
                      "padding:8px 12px;border-radius:4px;font-size:12px;"
                      "color:#7a5c00;margin-bottom:12px;\">"
                      "<strong>Duplicate Receipt.</strong> Original payment "
                      "recorded " + str(row.get('tranDate', '')) + ". "
                      "Balance shown reflects today's account state, not the "
                      "balance at the time of the original transaction."
                      "</div>")
            return banner + body

        def _build_refund_notice_html(self, row, refund, cur_balance, sender):
            """A Square refund line as a refund notice (Print, Email, Customize): what was refunded,
            to which card, for what, the reason, and their balance today."""
            org = pm_h(row.get('orgName', '') or 'your registration')
            amt = pm_money(int(round(abs(float(row.get('amount') or 0)) * 100)))
            paid = ''
            try:
                txn = pm_sq_recorded(refund['payid'])
                if txn:
                    pr = q.QuerySqlTop1("SELECT TOP 1 amt, FORMAT(TransactionDate, 'yyyy-MM-dd') D FROM dbo.[Transaction] WITH (NOLOCK) WHERE Id = %d" % int(txn))
                    if pr:
                        paid = ', from your ' + pm_h(getattr(pr, 'D', '') or '') + ' payment of ' + pm_money(int(round(abs(float(getattr(pr, 'amt', 0) or 0)) * 100)))
            except Exception:
                paid = ''
            banner = ('<div style="background:#fff4ce;border:1px solid #f4d35e;padding:8px 12px;border-radius:4px;'
                      'font-size:12px;color:#7a5c00;margin-bottom:12px;"><strong>Copy of a refund notice.</strong> '
                      'Refund recorded ' + pm_h(row.get('tranDate', '')) + '. The balance shown is today\'s.</div>')
            return (banner +
                    '<div style="font-family:Segoe UI,Tahoma,Arial,sans-serif;color:#333;max-width:600px;">'
                    '<h2 style="color:#1f4e79;margin:0 0 14px;">Refund</h2>'
                    '<p>Hi ' + pm_h(row.get('person', '') or 'there') + ',</p>'
                    '<p>We refunded <strong>' + amt + '</strong>' + (' to your card (' + pm_h(refund['card']) + ')' if refund['card'] else ' to your card') +
                    ' for <strong>' + org + '</strong>' + paid + '.</p>' +
                    ('<p>Reason: ' + pm_h(refund['reason']) + '</p>' if refund['reason'] else '') +
                    '<p>It may take several business days to show on your card statement.</p>'
                    '<p>Balance for ' + org + ': <strong>' + pm_money(int(round(float(cur_balance or 0) * 100))) + '</strong></p>'
                    '<p style="font-size:13px;color:#666;margin-top:24px;">' + pm_h(sender.get('sender_alias', '')) + '<br>' +
                    pm_h(sender.get('sender_email', '')) + '<br>' + pm_h(sender.get('sender_phone', '')) + '</p></div>')

        def process_reprint_receipt(self):
            """Reprint mode: 'email' fires the receipt to the payer's
            email on file; 'html' returns the rendered HTML so the JS
            can pop a print window."""
            try:
                tx_id = str(getattr(model.Data, 'transaction_id', ''))
                mode = str(getattr(model.Data, 'mode', 'html')).strip().lower()
                if not tx_id:
                    return self.create_json_response(False, "Missing transaction_id")
                # Pull the single transaction back. Same column logic
                # as find_receipts (t.amt for actual amount, full
                # PaymentType CASE including CC + Coupon, registrant list).
                sql = """
                    SELECT TOP 1 t.TransactionId,
                        ISNULL(NULLIF(t.Name, ''), ISNULL(p.Name, '')) AS PersonName,
                        ISNULL(p.PeopleId, 0)     AS PeopleId,
                        ISNULL(p.EmailAddress, '') AS Email,
                        ISNULL(o.OrganizationName, '') AS OrgName,
                        ISNULL(o.OrganizationId, 0) AS OrgId,
                        t.amt                     AS Amount,
                        FORMAT(t.TransactionDate, 'yyyy-MM-dd HH:mm') AS TranDate,
                        FORMAT(t.TransactionDate, 'yyyy-MM-dd') AS TranDateOnly,
                        CASE WHEN t.[Message] LIKE 'SQR|%' AND t.amt < 0 THEN 'Square Refund'
                             WHEN t.[Message] LIKE 'SQR|%' THEN 'Card (Square)'
                             WHEN t.[Message] LIKE 'CHK%' THEN 'Check'
                             WHEN t.[Message] LIKE 'CSH%' THEN 'Cash'
                             WHEN t.[Message] LIKE 'Response%' THEN 'Credit Card'
                             WHEN t.TransactionId LIKE 'Coupon%' THEN 'Coupon'
                             ELSE 'Other' END AS PaymentType,
                        ISNULL(t.[Message], '')   AS Message,
                        ISNULL(STUFF((
                            SELECT ', ' + p2.Name
                            FROM TransactionSummary ts2
                            JOIN People p2 ON p2.PeopleId = ts2.PeopleId
                            WHERE ts2.RegId = t.OriginalId
                              AND ts2.IsLatestTransaction = 1
                            FOR XML PATH('')
                        ), 1, 2, ''), '') AS RegistrantNames
                    FROM [Transaction] t
                    OUTER APPLY (
                        SELECT TOP 1 ts.PeopleId, ts.OrganizationId
                        FROM TransactionSummary ts
                        WHERE ts.RegId = t.OriginalId
                          AND ts.IsLatestTransaction = 1
                        ORDER BY ts.PeopleId
                    ) ts
                    LEFT JOIN People p ON p.PeopleId = ts.PeopleId
                    LEFT JOIN Organizations o ON o.OrganizationId = ts.OrganizationId
                    WHERE """ + pm_tx_where(tx_id) + """
                """
                rows = list(q.QuerySql(sql))
                if not rows:
                    return self.create_json_response(False, "Transaction not found")
                r = rows[0]
                row = {
                    'transactionId': self.safe_get_attr(r, 'TransactionId', ''),
                    'person':        self.safe_get_attr(r, 'PersonName', ''),
                    'peopleId':      self.safe_get_attr(r, 'PeopleId', 0),
                    'email':         self.safe_get_attr(r, 'Email', ''),
                    'orgName':       self.safe_get_attr(r, 'OrgName', ''),
                    'orgId':         self.safe_get_attr(r, 'OrgId', 0),
                    'amount':        float(self.safe_get_attr(r, 'Amount', 0) or 0),
                    'tranDate':      self.safe_get_attr(r, 'TranDate', ''),
                    'tranDateOnly':  self.safe_get_attr(r, 'TranDateOnly', ''),
                    'paymentType':   self.safe_get_attr(r, 'PaymentType', ''),
                    'registrants':   self.safe_get_attr(r, 'RegistrantNames', ''),
                    'message':       self.safe_get_attr(r, 'Message', ''),
                }
                settings = pm_load_settings()
                body = self._build_receipt_html(row, settings)
                if mode == 'email':
                    # Defense-in-depth: refuse to email a "duplicate
                    # receipt" for a payment that didn't go through PM
                    # to begin with (no original receipt was ever sent).
                    settings = pm_load_settings()
                    pm_chk = settings.get('checkPaymentType') or CHECK_PAYMENT_TYPE
                    pm_csh = settings.get('cashPaymentType')  or CASH_PAYMENT_TYPE
                    msg = str(self.safe_get_attr(r, 'Message', '') or '')
                    if not (msg.startswith(pm_chk) or msg.startswith(pm_csh) or msg.startswith('SQR|')):
                        return self.create_json_response(False,
                            "This payment was not recorded through Payment Manager. "
                            "No original receipt was sent, so a duplicate cannot be emailed. "
                            "You can still Print a receipt for the church files.")
                    if not row.get('email'):
                        return self.create_json_response(False, "No email on file for " + str(row.get('person', '')))
                    sender = settings.get('defaultSender') or DEFAULT_EMAIL_SENDER
                    subject = "Receipt (duplicate) -- " + str(row.get('paymentType', '')) + " payment on " + str(row.get('tranDateOnly', ''))
                    if pm_sq_refund_parts(msg):
                        subject = 'Refund for ' + str(row.get('orgName', '') or 'your registration')
                    try:
                        model.Email(
                            int(row.get('peopleId') or 0),
                            int(sender.get('sender_id') or 0),
                            str(sender.get('sender_email', '')),
                            str(sender.get('sender_alias', '')),
                            subject,
                            body
                        )
                        return self.create_json_response(True, ("Refund notice" if pm_sq_refund_parts(msg) else "Receipt") +
                                                         " emailed to " + str(row.get('email')))
                    except Exception as e:
                        return self.create_json_response(False, "Email failed: " + str(e))
                # mode == 'html' -- return for popup print.
                # mode == 'customize' -- same body but also returns the
                # subject + recipient email so the JS can pre-fill the
                # Customize modal.
                subject = 'Receipt (duplicate) -- ' + str(row.get('paymentType', '')) + ' payment on ' + str(row.get('tranDateOnly', ''))
                if pm_sq_refund_parts(row.get('message', '')):
                    subject = 'Refund for ' + str(row.get('orgName', '') or 'your registration')
                return self.create_json_response(True, "ok", {
                    'html': body,
                    'subject': subject,
                    'person': row.get('person', ''),
                    'email': row.get('email', ''),
                    'peopleId': row.get('peopleId', 0),
                    'paymentType': row.get('paymentType', ''),
                    'tranDateOnly': row.get('tranDateOnly', ''),
                })
            except Exception as e:
                return self.create_json_response(False, "Reprint error: " + str(e))

        def process_send_custom_receipt(self):
            """Send a hand-edited receipt body. Lets a staffer add custom
            language ("thanks for your generous gift", "see you Sunday",
            etc.) on top of the rendered receipt before firing it. The
            same external-payment guard as reprint applies: we will not
            send for payments that didn't go through PM.

            Inputs (URL-encoded body to dodge ASP.NET validation):
              transaction_id, subject, body, encoded='urlc'
            """
            try:
                tx_id    = str(getattr(model.Data, 'transaction_id', '') or '').strip()
                subject  = str(getattr(model.Data, 'subject', '') or '')
                body     = str(getattr(model.Data, 'body', '') or '')
                to_email = str(getattr(model.Data, 'to_email', '') or '').strip()
                if str(getattr(model.Data, 'encoded', '') or '') == 'urlc':
                    try:
                        import urllib
                        subject = urllib.unquote(subject)
                        body    = urllib.unquote(body)
                        try: subject = subject.decode('utf-8')
                        except: pass
                        try: body = body.decode('utf-8')
                        except: pass
                    except:
                        pass
                if not tx_id:    return self.create_json_response(False, "Missing transaction_id")
                if not subject:  return self.create_json_response(False, "Subject is required")
                if not body:     return self.create_json_response(False, "Receipt body is empty")
                if not to_email: return self.create_json_response(False, "Recipient email is required")
                # Server-side email sanity check (JS validates too).
                import re as _re
                if not _re.match(r'^[^\s@]+@[^\s@]+\.[^\s@]+$', to_email):
                    return self.create_json_response(False, "Invalid recipient email address")
                # Pull the txn back so we know who to send to + can
                # enforce the PM-only guard.
                sql = """
                    SELECT TOP 1 t.TransactionId,
                        ISNULL(NULLIF(t.Name, ''), ISNULL(p.Name, '')) AS PersonName,
                        ISNULL(p.PeopleId, 0)     AS PeopleId,
                        ISNULL(p.EmailAddress, '') AS Email,
                        ISNULL(t.[Message], '')   AS Message
                    FROM [Transaction] t
                    LEFT JOIN TransactionSummary ts ON ts.RegId = t.OriginalId AND ts.IsLatestTransaction = 1
                    LEFT JOIN People p ON p.PeopleId = ts.PeopleId
                    WHERE """ + pm_tx_where(tx_id) + """
                """
                rows = list(q.QuerySql(sql))
                if not rows:
                    return self.create_json_response(False, "Transaction not found")
                r = rows[0]
                people_id = int(self.safe_get_attr(r, 'PeopleId', 0) or 0)
                email     = str(self.safe_get_attr(r, 'Email', '') or '')
                msg       = str(self.safe_get_attr(r, 'Message', '') or '')
                person    = str(self.safe_get_attr(r, 'PersonName', '') or '')
                settings = pm_load_settings()
                # No PM-origin guard here -- Customize generates a fresh
                # receipt the staffer authored, not a duplicate of a
                # prior PM send. It's appropriate for any payment type
                # (CC, Coupon, external CHK/CSH, etc.).
                sender = settings.get('defaultSender') or DEFAULT_EMAIL_SENDER
                is_override = (to_email.lower() != (email or '').lower())
                # The model.Email path needs a real people_id. When we
                # don't have one (external rows where ts join returned
                # NULL, even if the staffer kept the on-file email),
                # fall through to SendEmail too.
                use_send_email = is_override or not people_id
                try:
                    if use_send_email:
                        # SendEmail with an explicit recipient. We try to
                        # find an existing person by email first to avoid
                        # accidentally creating a stub record; if there's
                        # no match, fall back to passing the email string
                        # directly (TouchPoint will route it).
                        alt_person = None
                        try:
                            existing_pid = model.FindPersonId(to_email)
                            if existing_pid:
                                alt_person = model.GetPerson(int(existing_pid))
                        except:
                            alt_person = None
                        try:
                            if alt_person:
                                model.SendEmail(
                                    alt_person,
                                    str(sender.get('sender_email', '')),
                                    str(sender.get('sender_alias', '')),
                                    subject,
                                    body
                                )
                            else:
                                model.SendEmail(
                                    to_email,
                                    str(sender.get('sender_email', '')),
                                    str(sender.get('sender_alias', '')),
                                    subject,
                                    body
                                )
                        except Exception as se:
                            return self.create_json_response(False, "SendEmail failed: " + str(se))
                        if is_override and email:
                            return self.create_json_response(True, "Custom receipt emailed to " + to_email + " (override -- email on file was " + email + ")")
                        return self.create_json_response(True, "Custom receipt emailed to " + to_email)
                    else:
                        # Standard path: PM payment with a known person.
                        model.Email(
                            people_id,
                            int(sender.get('sender_id') or 0),
                            str(sender.get('sender_email', '')),
                            str(sender.get('sender_alias', '')),
                            subject,
                            body
                        )
                        return self.create_json_response(True, "Custom receipt emailed to " + email)
                except Exception as e:
                    return self.create_json_response(False, "Email failed: " + str(e))
            except Exception as e:
                return self.create_json_response(False, "Send custom error: " + str(e))

        # ==============================================================
        # SETTINGS -- save/load via UI
        # ==============================================================
        def process_save_settings(self):
            try:
                raw = str(getattr(model.Data, 'settings_json', '') or '')
                if not raw:
                    return self.create_json_response(False, "Missing settings payload")
                # ASP.NET request validation may have rejected HTML in
                # the senders dict; the client URL-encodes when there's
                # any HTML risk.
                if str(getattr(model.Data, 'encoded', '') or '') == 'urlc':
                    try:
                        import urllib
                        raw = urllib.unquote(raw)
                        try:
                            raw = raw.decode('utf-8')
                        except:
                            pass
                    except:
                        pass
                data = json.loads(raw)
                if not isinstance(data, dict):
                    return self.create_json_response(False, "Settings payload not a JSON object")
                data = _pm_normalize_settings(data)
                if not pm_save_settings(data):
                    return self.create_json_response(False, "Could not write settings to TextContent")
                return self.create_json_response(True, "Settings saved", {'settings': data})
            except Exception as e:
                return self.create_json_response(False, "Save settings failed: " + str(e))

        def process_load_settings(self):
            try:
                s = pm_load_settings()
                # Also pull the two HTML templates so the editor in the
                # Settings modal can show what's actually rendering. Falls
                # back to the built-in defaults so the editor never opens
                # empty just because no custom HtmlContent exists yet.
                payload = {'settings': s, 'templates': {}}
                for key, name, fallback in [
                    ('confirmation', s.get('paymentConfirmationTemplate') or PAYMENT_CONFIRMATION_TEMPLATE_NAME, DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE),
                    ('notification', s.get('paymentNotificationTemplate') or PAYMENT_NOTIFICATION_TEMPLATE_NAME, DEFAULT_PAYMENT_EMAIL_TEMPLATE),
                ]:
                    body = None
                    is_default = True
                    try:
                        body = model.HtmlContent(name)
                    except:
                        body = None
                    # Treat None / empty / whitespace-only as "not there".
                    # An admin who created the HtmlContent record but never
                    # filled it in shouldn't get a blank editor.
                    if not body or not str(body).strip():
                        body = fallback
                    else:
                        is_default = False
                    payload['templates'][key] = {
                        'name': name,
                        'body': body,
                        'isDefault': is_default,
                    }
                return self.create_json_response(True, "ok", payload)
            except Exception as e:
                return self.create_json_response(False, "Load settings failed: " + str(e))

        def process_save_template(self):
            """Save one of the two named templates to HtmlContent."""
            try:
                which = str(getattr(model.Data, 'which', '')).strip().lower()
                body  = str(getattr(model.Data, 'body', '') or '')
                if str(getattr(model.Data, 'encoded', '') or '') == 'urlc':
                    try:
                        import urllib
                        body = urllib.unquote(body)
                        try:
                            body = body.decode('utf-8')
                        except:
                            pass
                    except:
                        pass
                if which not in ('confirmation', 'notification'):
                    return self.create_json_response(False, "Unknown template key: " + which)
                s = pm_load_settings()
                if which == 'confirmation':
                    name = s.get('paymentConfirmationTemplate') or PAYMENT_CONFIRMATION_TEMPLATE_NAME
                else:
                    name = s.get('paymentNotificationTemplate') or PAYMENT_NOTIFICATION_TEMPLATE_NAME
                try:
                    model.WriteContentHtml(name, body, '')
                    return self.create_json_response(True, 'Saved template "' + name + '"', {'name': name})
                except Exception as we:
                    return self.create_json_response(False, "Write failed: " + str(we))
            except Exception as e:
                return self.create_json_response(False, "Save template failed: " + str(e))

        def process_reset_template(self):
            """Reset one template to its built-in default body."""
            try:
                which = str(getattr(model.Data, 'which', '')).strip().lower()
                if which not in ('confirmation', 'notification'):
                    return self.create_json_response(False, "Unknown template key: " + which)
                default_body = (DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE
                                if which == 'confirmation'
                                else DEFAULT_PAYMENT_EMAIL_TEMPLATE)
                return self.create_json_response(True, 'ok', {'body': default_body})
            except Exception as e:
                return self.create_json_response(False, "Reset failed: " + str(e))

        # ==============================================================
        # AUTO-UPDATE
        # ==============================================================
        def process_apply_update(self):
            try:
                target_name = pm_get_script_name() or DC_SCRIPT_ID
                fetch_url = DC_API_WORKER + '/scripts/' + DC_SCRIPT_ID
                # 1. Pull the new code. RestGet can return None, an
                #    HTML error page, or a JSON error envelope when the
                #    worker fails. Sanity-check before touching anything.
                try:
                    new_code = model.RestGet(fetch_url, ({'X-CmsHost': str(model.CmsHost or ''), 'X-TPxi-Script': DC_SCRIPT_ID, 'X-TPxi-Version': APP_VERSION} if str(model.Setting('TPxiSendHost', '1')).strip() not in ('0', 'false', 'False') else {}))
                except Exception as fe:
                    return self.create_json_response(False,
                        "Couldn't reach the update server. " + str(fe) +
                        " | Manual install: " + fetch_url)
                if new_code is None:
                    return self.create_json_response(False,
                        "Update server returned nothing. Try again in a minute or use the manual link: " + fetch_url)
                new_code = str(new_code)
                if len(new_code) < 500:
                    return self.create_json_response(False,
                        "Update payload was too small to be a real script (" + str(len(new_code)) +
                        " bytes). Try again or use the manual link: " + fetch_url)
                # Look for the unmistakable header so an HTML error page
                # or a JSON envelope can't slip through.
                if 'TPxi_PaymentManager' not in new_code or 'APP_VERSION' not in new_code:
                    return self.create_json_response(False,
                        "Update payload didn't look like Payment Manager code. The update server may be returning an error page. "
                        "Manual install: " + fetch_url)
                # 2. Write to Special Content. Verified against the
                #    bvcms source: WriteContentPython has no role check,
                #    so a write failure here is either a TouchPoint-side
                #    SQL / encoding error or the script name we resolved
                #    doesn't match the actual installed script.
                try:
                    model.WriteContentPython(target_name, new_code)
                except Exception as we:
                    return self.create_json_response(False,
                        "Write failed: " + str(we) +
                        " | If this persists, paste the latest code from " + fetch_url +
                        " into Admin > Advanced > Special Content > Python > " + target_name + ".")
                # 3. Verify the write actually landed at the right name
                #    by reading it back and checking for the new version
                #    marker. If the script is installed under a name we
                #    couldn't auto-detect, the write went to the wrong
                #    place and the running script is unchanged.
                # 2.8.0: look for the NEW version. This used to check for the running version
                # (APP_VERSION), which only passed when the new code happened to mention the old
                # number somewhere, and the success message named the old version.
                mv = re.search(r"^APP_VERSION\s*=\s*'([0-9.]+)'", new_code, re.M)
                new_ver = mv.group(1) if mv else ''
                try:
                    written = str(model.PythonContent(target_name) or '')
                    if new_ver and ("APP_VERSION = '" + new_ver + "'") not in written:
                        return self.create_json_response(False,
                            "Update wrote to '" + target_name + "' but that script does not show v" + new_ver +
                            ". This usually means the script is installed under a different "
                            "name. Find your installed script under Admin > Advanced > Special Content > "
                            "Python and paste the latest code from " + fetch_url + " into it directly.")
                except:
                    # Verification is best-effort -- if PythonContent fails
                    # we trust the write succeeded.
                    pass
                return self.create_json_response(True,
                    "Updated " + target_name + (" to v" + new_ver if new_ver else '') +
                    ". Reload the page (hard refresh with Ctrl+Shift+R or Cmd+Shift+R if the version doesn't change).")
            except Exception as e:
                return self.create_json_response(False, "Update failed: " + str(e))

        def get_current_balance(self, payer_id, org_id):
            """Get current balance for payer/org.
            v1.8: nets out mission-trip supporter contributions
            (GoerSenderAmounts) so the balance matches what's actually
            owed after supporter help. Self-support is excluded to
            avoid double-counting cash already on the Transaction
            ledger."""
            try:
                sql = "SELECT Sum(IndDue) as IndDue FROM dbo.TransactionSummary WHERE PeopleId = {0} AND OrganizationId = {1}".format(payer_id, org_id)
                result = q.QuerySql(sql)
                if result and len(result) > 0:
                    balance = self.safe_get_attr(result[0], 'IndDue', 0)
                    raw_balance = float(balance) if balance is not None else 0.0
                    return raw_balance - self.get_supporter_total(payer_id, org_id)
                return 0.0
            except:
                return 0.0

        def build_payment_email(self, name, charge_amount, previous_due, total_due, paylink, email_details):
            """Build payment notification email"""
            try:
                message = model.HtmlContent(PAYMENT_NOTIFICATION_TEMPLATE_NAME)
            except:
                message = DEFAULT_PAYMENT_EMAIL_TEMPLATE
            
            charge_notes = '${:,.2f}........New Charge'.format(float(charge_amount))
            previous_due_text = '${:,.2f}........Previous Balance'.format(float(previous_due))
            total_due_text = '${:,.2f}'.format(float(total_due))
            
            return message.format(
                name=name,
                chargeNotes=charge_notes,
                previousDue=previous_due_text,
                totalDue=total_due_text,
                paylink=paylink,
                sender_alias=email_details.get('sender_alias', 'Payment System'),
                sender_phone=email_details.get('sender_phone', ''),
                sender_email=email_details.get('sender_email', '')
            ) + '{track}{tracklinks}<br />'

        def build_payment_confirmation_email(self, name, payment_amount, previous_due, new_total, payment_type, payment_desc, email_details):
            """Build payment confirmation email"""
            try:
                # Try to load the template from TouchPoint's special content
                message = model.HtmlContent(PAYMENT_CONFIRMATION_TEMPLATE_NAME)
            except Exception as e:
                # If template not found, log error and use default template
                print("<!-- Warning: Email template not found. Using default. Error: {} -->".format(str(e)))
                message = DEFAULT_PAYMENT_CONFIRMATION_TEMPLATE
            
            # Format payment details
            payment_amount_abs = abs(float(payment_amount))
            charge_notes = '{0} ${1:.2f}: {2}'.format(
                payment_type.replace('|', ''), 
                payment_amount_abs, 
                payment_desc
            )
            
            # Format monetary values
            previous_due_text = '${:,.2f}'.format(float(previous_due))
            new_total_text = '${:,.2f}'.format(float(new_total))
            
            # Apply template replacements
            try:
                return message.format(
                    name=name,
                    chargeNotes=charge_notes,
                    previousDue=previous_due_text,
                    newTotalDue=new_total_text,
                    sender_alias=email_details.get('sender_alias', 'Payment System'),
                    sender_phone=email_details.get('sender_phone', ''),
                    sender_email=email_details.get('sender_email', '')
                )
            except Exception as e:
                # If template format fails, return simplified message
                print("<!-- Warning: Error formatting email template: {} -->".format(str(e)))
                return """
                <p>Dear {0},</p>
                <p>We have received your payment of {1}. Thank you!</p>
                <p>New Balance: {2}</p>
                <p>Thank you,<br>{3}</p>
                """.format(name, charge_notes, new_total_text, email_details.get('sender_alias', 'Payment System'))
            
            return message.format(
                name=name,
                chargeNotes=charge_notes,
                previousDue=previous_due_text,
                newTotalDue=new_total_text,
                sender_alias=email_details.get('sender_alias', 'Payment System'),
                sender_phone=email_details.get('sender_phone', ''),
                sender_email=email_details.get('sender_email', '')
            )

        def create_json_response(self, success, message, data=None):
            """Create JSON response for AJAX calls.

            The 'data' dict (if provided) is *merged into the root* of
            the response so that JS handlers can read fields directly
            (e.g. d.settings, d.receipts, d.diag). Earlier versions
            nested data under response['data'], which silently broke
            every JS callsite that expected a flat object -- diagnostic
            zeros were just JS undefined-fallbacks, not real DB counts.
            """
            response = {
                'success': success,
                'message': message
            }
            if data:
                for k, v in data.items():
                    # Don't let payload keys clobber 'success' / 'message'.
                    if k not in response:
                        response[k] = v
            return json.dumps(response)

        # View rendering methods
        def _default_history_dates(self, date_from, date_to):
            """v2.6: fill in last-90-days default when either bound is
            blank. Returns (date_from, date_to) as 'YYYY-MM-DD' strings."""
            import datetime as _dt
            today = _dt.date.today()
            if not date_to:
                date_to = today.strftime('%Y-%m-%d')
            if not date_from:
                date_from = (today - _dt.timedelta(days=90)).strftime('%Y-%m-%d')
            return date_from, date_to

        def _history_date_form(self, action, date_from, date_to, extra_hidden=None):
            """v2.6: shared date range form rendered at the top of every
            History view (programs / divisions / payers). Posts back to
            the same action with the user-selected range."""
            hidden_html = ''
            if extra_hidden:
                for k, v in extra_hidden.items():
                    if v in (None, ''):
                        continue
                    hidden_html += '<input type="hidden" name="{0}" value="{1}">'.format(k, v)
            return """
            <div style="background:#eef3fa;border:1px solid #c5d4e8;border-radius:6px;
                        padding:10px 14px;margin-bottom:14px;display:flex;align-items:center;
                        gap:10px;flex-wrap:wrap;">
                <strong style="color:#1f4e79;">Payment History</strong>
                <form method="get" action="" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:0;">
                    <input type="hidden" name="action" value="{0}">
                    {4}
                    <label style="font-size:12px;color:#555;margin:0;">From
                        <input type="date" name="from" value="{1}"
                               style="border:1px solid #c5d4e8;border-radius:4px;padding:3px 6px;font-size:12px;">
                    </label>
                    <label style="font-size:12px;color:#555;margin:0;">To
                        <input type="date" name="to" value="{2}"
                               style="border:1px solid #c5d4e8;border-radius:4px;padding:3px 6px;font-size:12px;">
                    </label>
                    <button type="submit" class="btn btn-sm btn-primary" style="font-size:12px;">Apply</button>
                </form>
                <span style="margin-left:auto;font-size:12px;color:#555;">
                    {3} &mdash; payers with any activity in the window. Includes paid-in-full.
                </span>
            </div>
            """.format(action, date_from, date_to,
                       '{0} to {1}'.format(date_from, date_to), hidden_html)

        def render_programs_view(self, date_from=None, date_to=None, is_history=False):
            """Render the main programs overview.
            v2.6: is_history=True turns this into Payment History mode
            with a date range form and $0-balance rows included."""
            date_form_html = ''
            title_label = 'Outstanding Balances'
            amount_label = 'Outstanding Amount'
            drill_action = 'divisions'
            payers_action = 'payers'
            if is_history:
                date_from, date_to = self._default_history_dates(date_from, date_to)
                date_form_html = self._history_date_form('history_programs', date_from, date_to)
                title_label = 'Payment History'
                amount_label = 'Balance'
                drill_action = 'history_divisions'
                payers_action = 'history_payers'
            programs = self.get_programs_with_dues(date_from=date_from,
                                                    date_to=date_to,
                                                    include_zero=is_history)
            
            html = ("""
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-credit-card"></i> Payment Manager &mdash; """ + title_label + """</h3>
                    <div class="pm-actions">
                        <button class="btn btn-primary" onclick="refreshData()">
                            <i class="fa fa-sync"></i> Refresh
                        </button>
                    </div>
                </div>

                <div class="pm-content">
                    """ + date_form_html + """
                    <table class="pm-table">
                        <thead>
                            <tr>
                                <th>Program Name</th>
                                <th>""" + amount_label + """</th>
                                <th>Payers Count</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody>
            """)
            
            total_outstanding = 0
            total_payers = 0
            
            try:
                for program in programs:
                    outstanding = float(self.safe_get_attr(program, 'Outstanding', 0) or 0)
                    payer_count = int(self.safe_get_attr(program, 'PayerCount', 0) or 0)
                    total_outstanding += outstanding
                    total_payers += payer_count
                    
                    program_name = self.safe_get_attr(program, 'ProgramName', 'Unknown')
                    program_id = self.safe_get_attr(program, 'ProgramId', 0)

                    # Orphan-involvement case: TransactionSummary rows whose org
                    # has no Division (or whose Division has no ProgId) collapse
                    # into a NULL pro.Id row. We can't link to a divisions/program
                    # page that requires a ProgramID, so swap to the unassigned
                    # sentinel for View All Payers and hide View Divisions.
                    drill_fn = 'viewHistoryDivisions' if is_history else 'viewDivisions'
                    payers_fn = 'viewHistoryPayers' if is_history else 'viewPayers'
                    range_args = ", '{0}', '{1}'".format(date_from or '', date_to or '') if is_history else ''
                    if program_id is None or program_name is None:
                        if is_history:
                            actions_html = (
                                '<button class="btn btn-sm btn-outline-success" '
                                'onclick="viewHistoryPayers(null, null, \'{0}\', \'{1}\', true)">'
                                '<i class="fa fa-users"></i> View All Payers'
                                '</button>'
                            ).format(date_from or '', date_to or '')
                        else:
                            actions_html = (
                                '<button class="btn btn-sm btn-outline-success" '
                                'onclick="viewUnassignedPayers()">'
                                '<i class="fa fa-users"></i> View All Payers'
                                '</button>'
                            )
                        display_name = '(No Program)'
                    else:
                        actions_html = (
                            '<button class="btn btn-sm btn-outline-primary" '
                            'onclick="{1}({0}{2})">'
                            '<i class="fa fa-list"></i> View Divisions'
                            '</button> '
                            '<button class="btn btn-sm btn-outline-success" '
                            'onclick="{3}(null, {0}{2})">'
                            '<i class="fa fa-users"></i> View All Payers'
                            '</button>'
                        ).format(program_id, drill_fn, range_args, payers_fn)
                        display_name = program_name

                    html += """
                                <tr>
                                    <td><strong>{0}</strong></td>
                                    <td class="pm-currency">{1}</td>
                                    <td class="pm-center">{2}</td>
                                    <td class="pm-center">{3}</td>
                                </tr>
                    """.format(
                        display_name,
                        self.format_currency(outstanding),
                        payer_count,
                        actions_html
                    )
            except Exception as e:
                html += "<tr><td colspan='4'>Error loading programs: {0}</td></tr>".format(str(e))
            
            html += """
                        </tbody>
                        <tfoot>
                            <tr class="pm-total">
                                <th style="text-align: left;">Total</th>
                                <th class="pm-currency" style="text-align: right;">{0}</th>
                                <th class="pm-center" style="text-align: center;">{1}</th>
                                <th style="text-align: center;"></th>
                            </tr>
                        </tfoot>
                    </table>
                </div>
            </div>
            """.format(
                self.format_currency(total_outstanding),
                total_payers
            )
            
            return html
            
        def render_divisions_view(self, program_id, date_from=None, date_to=None, is_history=False):
            """Render divisions/involvements within a program.
            v2.6: is_history=True turns this into Payment History mode."""
            if is_history:
                date_from, date_to = self._default_history_dates(date_from, date_to)
            divisions = self.get_divisions_with_dues(program_id,
                                                      date_from=date_from,
                                                      date_to=date_to,
                                                      include_zero=is_history)
            program_name = "Unknown Program"
            
            # Get program name
            try:
                program_data = q.QuerySql("SELECT Name FROM Program WHERE Id = {0}".format(program_id))
                if program_data and len(program_data) > 0:
                    program_name = self.safe_get_attr(program_data[0], 'Name', 'Unknown Program')
            except:
                pass
            
            date_form_html = ''
            back_fn = 'viewPrograms'
            back_label = 'Back to Outstanding Balances'
            amount_label = 'Outstanding'
            if is_history:
                date_form_html = self._history_date_form('history_divisions',
                                                          date_from, date_to,
                                                          extra_hidden={'ProgramID': program_id})
                back_fn = 'viewHistoryPrograms'
                back_label = 'Back to Payment History'
                amount_label = 'Balance'
            html = """
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-sitemap"></i> {0} - Divisions & Involvements</h3>
                    <div class="pm-actions">
                        <button class="btn btn-secondary" onclick="{1}()">
                            <i class="fa fa-arrow-left"></i> {2}
                        </button>
                        <button class="btn btn-primary" onclick="refreshData()">
                            <i class="fa fa-sync"></i> Refresh
                        </button>
                    </div>
                </div>

                <div class="pm-content">
                    {3}
                    <table class="pm-table">
                        <thead>
                            <tr>
                                <th>Division</th>
                                <th>Involvement</th>
                                <th>{4}</th>
                                <th>Payers</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody>
            """.format(program_name, back_fn, back_label, date_form_html, amount_label)
            
            current_division = ""
            total_outstanding = 0
            total_payers = 0
            
            try:
                for div in divisions:
                    outstanding = float(self.safe_get_attr(div, 'Outstanding', 0) or 0)
                    payer_count = int(self.safe_get_attr(div, 'PayerCount', 0) or 0)
                    total_outstanding += outstanding
                    total_payers += payer_count
                    
                    division_name = self.safe_get_attr(div, 'DivisionName', '')
                    org_name = self.safe_get_attr(div, 'OrganizationName', 'Unknown')
                    org_id = self.safe_get_attr(div, 'OrganizationId', 0)
                    
                    division_cell = ""
                    if division_name != current_division:
                        division_cell = division_name
                        current_division = division_name
                    
                    html += """
                                <tr>
                                    <td>{0}</td>
                                    <td>{1}</td>
                                    <td class="pm-currency">{2}</td>
                                    <td class="pm-center">{3}</td>
                                    <td class="pm-center">
                                        <button class="btn btn-sm btn-outline-success"
                                                onclick="{6}({4}, {5}{7})">
                                            <i class="fa fa-users"></i> View Payers
                                        </button>
                                    </td>
                                </tr>
                    """.format(
                        division_cell,
                        org_name,
                        self.format_currency(outstanding),
                        payer_count,
                        org_id,
                        program_id,
                        'viewHistoryPayers' if is_history else 'viewPayers',
                        ", '{0}', '{1}'".format(date_from or '', date_to or '') if is_history else ''
                    )
            except Exception as e:
                html += "<tr><td colspan='5'>Error loading divisions: {0}</td></tr>".format(str(e))
            
            html += """
                        </tbody>
                        <tfoot>
                            <tr class="pm-total">
                                <th colspan="2">Total</th>
                                <th class="pm-currency">{0}</th>
                                <th class="pm-center">{1}</th>
                                <th></th>
                            </tr>
                        </tfoot>
                    </table>
                </div>
            </div>
            """.format(
                self.format_currency(total_outstanding),
                total_payers
            )
            
            return html
            
        def render_payers_view(self, org_id=None, program_id=None, unassigned=False,
                                date_from=None, date_to=None, is_history=False):
            """Render individual payers with payment options.
            v2.6: is_history=True turns this into Payment History mode."""
            if is_history:
                date_from, date_to = self._default_history_dates(date_from, date_to)
            payers = self.get_payers_with_dues(org_id, program_id, unassigned=unassigned,
                                                 date_from=date_from, date_to=date_to,
                                                 include_zero=is_history)

            # Get context title
            if unassigned:
                context_title = "(No Program Assigned)"
            else:
                context_title = "All Programs"
            try:
                if program_id and not unassigned:
                    program_data = q.QuerySql("SELECT Name FROM Program WHERE Id = {0}".format(program_id))
                    if program_data and len(program_data) > 0:
                        context_title = self.safe_get_attr(program_data[0], 'Name', 'Unknown Program')
                if org_id:
                    org_data = q.QuerySql("SELECT OrganizationName FROM Organizations WHERE OrganizationId = {0}".format(org_id))
                    if org_data and len(org_data) > 0:
                        context_title = self.safe_get_attr(org_data[0], 'OrganizationName', 'Unknown Organization')
            except:
                pass
            
            date_form_html = ''
            amount_label = 'Outstanding'
            section_label = 'Individual Payers'
            if is_history:
                date_form_html = self._history_date_form(
                    'history_payers', date_from, date_to,
                    extra_hidden={'OrganizationId': org_id or '',
                                  'ProgramID': program_id or '',
                                  'unassigned': '1' if unassigned else ''})
                amount_label = 'Balance'
                section_label = 'Payment History'
            html = """
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-users"></i> {0} - {5}</h3>
                    <div class="pm-actions">
                        <button class="btn btn-secondary" onclick="history.go(-1)">
                            <i class="fa fa-arrow-left"></i> Go Back
                        </button>
                        <button class="btn btn-primary" onclick="refreshData()">
                            <i class="fa fa-sync"></i> Refresh
                        </button>
                    </div>
                </div>

                <div class="pm-search">
                    <input type="text" id="searchInput" placeholder="Search by name, email, or phone..."
                           class="form-control">
                </div>

                <div class="pm-content">
                    {1}
                    <table class="pm-table" id="payersTable">
                        <thead>
                            <tr>
                                <th>Name & Contact</th>
                                <th>Involvement</th>
                                <th>{4}</th>
                                <th>Payment Options</th>
                                <th>History</th>
                            </tr>
                        </thead>
                        <tbody>
            """.format(context_title, date_form_html, '', '', amount_label, section_label)
            
            total_outstanding = 0

            # v2.6.1: pre-pass to compute per-involvement totals so each
            # group header can show the involvement's subtotal + payer
            # count. The query already orders by OrganizationName,
            # Name2 (so payers are alpha within each org), so we can
            # just walk the rows once we know the totals.
            payer_rows = list(payers)
            org_totals = {}
            org_counts = {}
            org_order = []
            for prow in payer_rows:
                _oid = self.safe_get_attr(prow, 'OrganizationId', 0)
                _amt = float(self.safe_get_attr(prow, 'Outstanding', 0) or 0)
                if _oid not in org_totals:
                    org_totals[_oid] = 0.0
                    org_counts[_oid] = 0
                    org_order.append(_oid)
                org_totals[_oid] += _amt
                org_counts[_oid] += 1
            current_group_org_id = None

            try:
                for payer in payer_rows:
                    outstanding = float(self.safe_get_attr(payer, 'Outstanding', 0) or 0)
                    total_outstanding += outstanding
                    is_refund_driven = int(self.safe_get_attr(payer, 'IsRefundDriven', 0) or 0) == 1
                    coregistrant_names = str(self.safe_get_attr(payer, 'CoRegistrantNames', '') or '').strip()

                    # Get payer details safely
                    payer_name = self.safe_get_attr(payer, 'Name2', 'Unknown')
                    payer_id = self.safe_get_attr(payer, 'PeopleId', 0)
                    payer_email = self.safe_get_attr(payer, 'EmailAddress', '')
                    org_name = self.safe_get_attr(payer, 'OrganizationName', 'Unknown')
                    org_id = self.safe_get_attr(payer, 'OrganizationId', 0)
                    division_name = self.safe_get_attr(payer, 'Division', '')
                    family_id = self.safe_get_attr(payer, 'FamilyId', 0)

                    # v2.6.1: emit an involvement group header whenever
                    # org changes. Header spans every column and shows
                    # the involvement name + payer count + subtotal.
                    if org_id != current_group_org_id:
                        current_group_org_id = org_id
                        _grp_total = org_totals.get(org_id, 0.0)
                        _grp_count = org_counts.get(org_id, 0)
                        html += """
                                <tr class="pm-org-group-header" style="background:#1f4e79;color:#fff;">
                                    <th colspan="2" style="padding:8px 12px;text-align:left;font-size:13px;">
                                        <i class="fa fa-folder-open" style="opacity:0.7;margin-right:6px;"></i>{0}
                                    </th>
                                    <th style="padding:8px 12px;text-align:right;font-size:12px;color:#e7eef7;">
                                        {1}
                                    </th>
                                    <th colspan="2" style="padding:8px 12px;text-align:right;font-size:12px;color:#e7eef7;">
                                        {2} payer(s)
                                    </th>
                                </tr>
                        """.format(org_name or 'Unknown',
                                   self.format_currency(_grp_total),
                                   _grp_count)
                    
                    # Get parent contact info
                    cc_emails, parent_info = self.get_parent_emails(family_id)
                    
                    # Format contact information
                    phone_info = ""
                    cell_phone = self.safe_get_attr(payer, 'CellPhone', '')
                    home_phone = self.safe_get_attr(payer, 'HomePhone', '')
                    if cell_phone:
                        phone_info += " <small>C: {0}</small>".format(self.format_phone(cell_phone))
                    if home_phone:
                        phone_info += " <small>H: {0}</small>".format(self.format_phone(home_phone))
                    
                    email_display = payer_email if payer_email else "<em>No email</em>"
                    if parent_info and parent_info.get('email'):
                        email_display += "<br><small>Parent: {0}</small>".format(parent_info['email'])
                    
                    # Payment buttons -- separate Email vs Text + Record
                    # + Adjust. Adjust is offered on every row (even when
                    # outstanding == 0) so credits can be applied
                    # proactively without a balance trigger.
                    payment_buttons = ""
                    if outstanding > 0:
                        payment_buttons = """
                            <div class="pm-btn-group" style="position:relative;">
                                <button class="btn btn-sm btn-outline-primary"
                                        onclick="sendPaymentLink({0}, {1}, '{2}', {3}, '{4}', 'email')"
                                        title="Email the payment link to the person">
                                    <i class="fa fa-envelope"></i> Email Link
                                </button>
                                <button class="btn btn-sm btn-outline-primary"
                                        onclick="sendPaymentLink({0}, {1}, '{2}', {3}, '{4}', 'text')"
                                        title="Text the payment link to the person's cell">
                                    <i class="fa fa-mobile"></i> Text Link
                                </button>
                                <button class="btn btn-sm btn-outline-success"
                                        onclick="recordPayment({0}, {1}, '{2}', {3})">
                                    <i class="fa fa-money"></i> Record Payment
                                </button>
                                <button class="btn btn-sm btn-outline-secondary"
                                        onclick="openAdjustBalance({0}, {1}, '{2}', {3})"
                                        title="Add a charge or apply a credit to this balance">
                                    <i class="fa fa-pencil"></i> Adjust
                                </button>
                            </div>
                        """.format(
                            payer_id,
                            org_id,
                            payer_name.replace("'", "\\'"),
                            outstanding,
                            cc_emails
                        )

                    # Refund-driven row: badge + one-click Zero Out.
                    # When co-registrants share the same RegId (e.g. a
                    # family signed up together and got refunded), show
                    # their names so staff can SEE the connection, and
                    # update the Zero Out button to indicate "N people"
                    # so they know it will clear everyone in one shot.
                    refund_badge_html = ''
                    if is_refund_driven and outstanding > 0:
                        esc_name = payer_name.replace("'", "\\'")
                        coreg_list = [n.strip() for n in coregistrant_names.split(',') if n.strip()]
                        coreg_count = len(coreg_list)
                        # Visual link to co-registrants -- amber chip
                        # under the refund pill listing the names.
                        coreg_chip = ''
                        if coreg_count > 0:
                            others_str = ', '.join(coreg_list)
                            coreg_chip = (
                                '<div style="margin-top:3px;display:inline-flex;align-items:center;gap:4px;'
                                'background:#fff4ce;color:#7a5c00;padding:2px 8px;border-radius:10px;'
                                'font-size:10px;font-weight:600;cursor:help;border:1px solid #f4d35e;" '
                                'title="This refund was for a multi-person registration. Zero Out will clear '
                                'all of them together so no one is left dangling.">'
                                '<i class="fa fa-link"></i> linked: ' + others_str +
                                '</div>'
                            )
                        # Zero Out button label reflects multi-person
                        # so staff aren't surprised when their click
                        # clears co-registrants too.
                        if coreg_count > 0:
                            btn_label = 'Zero Out (' + str(coreg_count + 1) + ' people)'
                            btn_title = ('Apply a credit to ALL ' + str(coreg_count + 1) +
                                         ' people on this registration (' + payer_name + ' + ' +
                                         ', '.join(coreg_list) + ') so the whole group disappears from '
                                         'Outstanding Balances together. Audit trail preserved per person.')
                        else:
                            btn_label = 'Zero Out'
                            btn_title = ('Apply a credit equal to the outstanding amount so this person '
                                         'no longer appears in Outstanding Balances. Posts an '
                                         'ADJ|Refund-cleared adjustment for audit.')
                        # Build the onclick string cleanly. JS signature:
                        # pmZeroOutRefund(payerId, orgId, payerName,
                        # outstanding, coregCount, coregNamesStr).
                        if coreg_count > 0:
                            safe_others = others_str.replace("\\", "\\\\").replace("'", "\\'")
                        else:
                            safe_others = ''
                        onclick_call = (
                            "pmZeroOutRefund(" +
                            str(payer_id) + ", " +
                            str(org_id or 0) + ", " +
                            "'" + esc_name + "', " +
                            str(outstanding) + ", " +
                            str(coreg_count) + ", " +
                            "'" + safe_others + "'" +
                            ")"
                        )
                        refund_badge_html = (
                            '<div style="margin-top:3px;display:inline-flex;align-items:center;gap:4px;'
                            'background:#f8d7da;color:#a8071a;padding:2px 8px;border-radius:10px;'
                            'font-size:10px;font-weight:700;cursor:help;" '
                            'title="The most recent activity on this registration was a refund matching the registration total. '
                            'The person(s) were refunded -- they do not actually owe. Use Zero Out to clear the balance.">'
                            '<i class="fa fa-undo"></i> refund issued'
                            '</div>'
                            + coreg_chip +
                            '<div style="margin-top:4px;">'
                            '<button class="btn btn-sm" '
                            'onclick="' + onclick_call + '" '
                            'style="padding:2px 8px;font-size:11px;background:#a8071a;color:#fff;'
                            'border:none;border-radius:4px;cursor:pointer;font-weight:600;" '
                            'title="' + btn_title + '">'
                            '<i class="fa fa-eraser"></i> ' + btn_label +
                            '</button></div>'
                        )

                    html += """
                                <tr>
                                    <td>
                                        <div>
                                            <strong>{0}</strong>
                                            <a href="{1}/Person2/{2}" target="_blank">
                                                <i class="fa fa-external-link"></i>
                                            </a>
                                        </div>
                                        <div class="pm-contact">
                                            {3}<br>
                                            {4}
                                        </div>
                                    </td>
                                    <td>
                                        <div>{5}</div>
                                        <small class="pm-muted">{6}</small>
                                    </td>
                                    <td class="pm-currency">
                                        <a href="javascript:void(0)"
                                           onclick="pmToggleChargeDetails(this, {2}, {9})"
                                           style="color:inherit;text-decoration:none;display:inline-flex;align-items:center;gap:6px;cursor:pointer;"
                                           title="Toggle payment history for this involvement -- charges, payments, adjustments, and running balance">
                                            <i class="fa fa-caret-right pm-charge-toggle" style="color:#666;transition:transform 0.15s;"></i>
                                            <span>{7}</span>
                                        </a>
                                        {10}
                                        <div style="font-size:10px;color:#999;margin-top:2px;line-height:1;">payment history &raquo;</div>
                                    </td>
                                    <td class="pm-center">
                                        {8}
                                    </td>
                                    <td class="pm-center">
                                        <div class="pm-btn-group">
                                            <button class="btn btn-sm btn-outline-info"
                                                    onclick="viewTransactions({2})"
                                                    title="Full transaction history across ALL involvements (separate page). For just this involvement, click the caret next to Outstanding for the inline payment history.">
                                                <i class="fa fa-history"></i> All-Org History
                                            </button>
                                            <button class="btn btn-sm btn-outline-secondary"
                                                    onclick="viewEmails({2})">
                                                <i class="fa fa-envelope"></i> Email History
                                            </button>
                                        </div>
                                    </td>
                                </tr>
                                <tr class="pm-charge-row" data-payer="{2}" data-org="{9}" style="display:none;background:#f8f9fa;">
                                    <td colspan="5" style="padding:10px 18px;">
                                        <div class="pm-charge-body" style="font-size:12px;color:#555;">Loading charge history...</div>
                                    </td>
                                </tr>
                    """.format(
                        payer_name,
                        model.CmsHost,
                        payer_id,
                        email_display,
                        phone_info,
                        org_name,
                        division_name,
                        self.format_currency(outstanding),
                        payment_buttons,
                        org_id or 0,
                        refund_badge_html
                    )
            except Exception as e:
                html += "<tr><td colspan='5'>Error loading payers: {0}</td></tr>".format(str(e))
            
            html += """
                        </tbody>
                        <tfoot>
                            <tr class="pm-total">
                                <th colspan="2">Total Outstanding</th>
                                <th class="pm-currency">{0}</th>
                                <th colspan="2"></th>
                            </tr>
                        </tfoot>
                    </table>
                </div>
            </div>
            """.format(self.format_currency(total_outstanding))
            
            return html

        def render_email_history(self, people_id):
            """Render email history for a person"""
            emails = self.get_email_history(people_id)
            
            # Get person name
            person_name = "Unknown Person"
            try:
                person_data = q.QuerySql("SELECT Name FROM People WHERE PeopleId = {0}".format(people_id))
                if person_data and len(person_data) > 0:
                    person_name = self.safe_get_attr(person_data[0], 'Name', 'Unknown Person')
            except:
                pass
            
            html = """
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-envelope"></i> Email History - {0}</h3>
                    <div class="pm-actions">
                        <button class="btn btn-secondary" onclick="history.go(-1)">
                            <i class="fa fa-arrow-left"></i> Go Back
                        </button>
                        <button class="btn btn-primary" onclick="refreshData()">
                            <i class="fa fa-sync"></i> Refresh
                        </button>
                    </div>
                </div>
                
                <div class="pm-content">
                    <table class="pm-table">
                        <thead>
                            <tr>
                                <th>Sent Date</th>
                                <th>From</th>
                                <th>Subject</th>
                                <th>Opened</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody>
            """.format(person_name)
            
            try:
                if not emails:
                    html += "<tr><td colspan='5' class='pm-center'>No email history found</td></tr>"
                else:
                    for email in emails:
                        sent_date = self.safe_get_attr(email, 'Sent', '')
                        from_name = self.safe_get_attr(email, 'FromName', 'Unknown')
                        subject = self.safe_get_attr(email, 'Subject', 'No Subject')
                        opened = self.safe_get_attr(email, 'Opened', 0)
                        message_id = self.safe_get_attr(email, 'messageId', '')
                        
                        html += """
                                    <tr>
                                        <td>{0}</td>
                                        <td>{1}</td>
                                        <td>{2}</td>
                                        <td class="pm-center">{3}</td>
                                        <td class="pm-center">
                                            <button class="btn btn-sm btn-outline-primary" 
                                                    onclick="previewEmail({4}, {5})">
                                                <i class="fa fa-eye"></i> Preview
                                            </button>
                                            <button class="btn btn-sm btn-outline-success" 
                                                    onclick="resendEmail({4}, {5})">
                                                <i class="fa fa-paper-plane"></i> Resend
                                            </button>
                                        </td>
                                    </tr>
                        """.format(
                            sent_date,
                            from_name,
                            subject,
                            opened,
                            message_id,
                            people_id
                        )
            except Exception as e:
                html += "<tr><td colspan='5'>Error loading email history: {0}</td></tr>".format(str(e))
            
            html += """
                        </tbody>
                    </table>
                </div>
            </div>
            """
            
            return html

        def render_email_preview(self, message_id, people_id):
            """Render email preview"""
            try:
                sql = '''
                Select eq.Subject
                    ,eq.Body
                    ,eq.Sent
                    ,eq.FromName
                    ,eq.Id AS [messageId]
                    ,eqt.PeopleId
                    ,eq.QueuedBy
                    ,eq.FromAddr
                from EmailQueue eq
                left join dbo.EmailQueueTo eqt on (eqt.id = eq.id and eqt.PeopleId = {1})
                where eq.Id = {0}
                '''.format(message_id, people_id)
                
                # Use the same pattern as your original PM_EmailPreview
                emailTitle = ""
                emailBody = ""
                
                email_data = q.QuerySql(sql)
                if not email_data:
                    return "<div class='alert alert-warning'>Email not found</div>"
                
                # Use for loop like your original code
                for a in email_data:
                    return """
                    <div class="pm-container">
                        <div class="pm-header">
                            <h3><i class="fa fa-envelope-open"></i> Email Preview</h3>
                            <div class="pm-actions">
                                <button class="btn btn-secondary" onclick="history.go(-1)">
                                    <i class="fa fa-arrow-left"></i> Go Back
                                </button>
                                <button class="btn btn-success" onclick="resendEmail({0}, {1})">
                                    <i class="fa fa-paper-plane"></i> Send Copy
                                </button>
                                <button class="btn btn-primary" onclick="window.print()">
                                    <i class="fa fa-print"></i> Print
                                </button>
                            </div>
                        </div>
                        
                        <div class="pm-content">
                            <div class="email-meta">
                                <h4>Email Details</h4>
                                <table class="pm-table">
                                    <tr><th width="120">Subject:</th><td>{2}</td></tr>
                                    <tr><th>From:</th><td>{3}</td></tr>
                                    <tr><th>Sent:</th><td>{4}</td></tr>
                                </table>
                            </div>
                            
                            <div class="email-body">
                                <h4>Email Content</h4>
                                <div class="email-content">
                                    {5}
                                </div>
                            </div>
                        </div>
                    </div>
                    """.format(
                        message_id,
                        people_id,
                        getattr(a, 'Subject', 'No Subject'),
                        getattr(a, 'FromName', 'Unknown'),
                        getattr(a, 'Sent', ''),
                        getattr(a, 'Body', 'No content')
                    )
                
                # If no data found
                return "<div class='alert alert-warning'>Email not found</div>"
                
            except Exception as e:
                return "<div class='alert alert-danger'>Error loading email preview: {0}</div>".format(str(e))

        def render_transaction_history(self, people_id):
            """Render transaction history for a person"""
            transactions = self.get_transaction_history(people_id)
            
            # Get person name
            person_name = "Unknown Person"
            try:
                person_data = q.QuerySql("SELECT Name FROM People WHERE PeopleId = {0}".format(people_id))
                if person_data and len(person_data) > 0:
                    person_name = self.safe_get_attr(person_data[0], 'Name', 'Unknown Person')
            except:
                pass
            
            html = """
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-history"></i> Transaction History - {0}</h3>
                    <div class="pm-actions">
                        <button class="btn btn-secondary" onclick="history.go(-1)">
                            <i class="fa fa-arrow-left"></i> Go Back
                        </button>
                        <button class="btn btn-primary" onclick="refreshData()">
                            <i class="fa fa-sync"></i> Refresh
                        </button>
                    </div>
                </div>
                
                <div class="pm-search">
                    <input type="text" id="transactionSearch" placeholder="Search transactions..." 
                           class="form-control">
                </div>
                
                <div class="pm-content">
                    <table class="pm-table" id="transactionsTable">
                        <thead>
                            <tr>
                                <th>Date</th>
                                <th>Organization</th>
                                <th>Amount</th>
                                <th>Type</th>
                                <th>Direction</th>
                                <th>Description</th>
                            </tr>
                        </thead>
                        <tbody>
            """.format(person_name)
            
            try:
                if not transactions:
                    html += "<tr><td colspan='6' class='pm-center'>No transaction history found</td></tr>"
                else:
                    for trans in transactions:
                        trans_date = self.safe_get_attr(trans, 'TransactionDate', '')
                        org_name = self.safe_get_attr(trans, 'OrgName', 'Unknown')
                        amount = float(self.safe_get_attr(trans, 'Amount', 0) or 0)
                        trans_type = self.safe_get_attr(trans, 'TransactionType', 'Unknown')
                        direction = self.safe_get_attr(trans, 'TransactionDirection', '')
                        description = self.safe_get_attr(trans, 'Description', '')
                        message = self.safe_get_attr(trans, 'Message', '')
                        
                        # Combine description and message
                        full_desc = description
                        if message and message != description:
                            full_desc = description + " (" + message + ")" if description else message
                        
                        # Color code amounts
                        amount_class = "pm-positive" if amount > 0 else "pm-negative"
                        amount_display = self.format_currency(abs(amount))
                        
                        html += """
                                    <tr>
                                        <td>{0}</td>
                                        <td>{1}</td>
                                        <td class="pm-currency {2}">{3}</td>
                                        <td>{4}</td>
                                        <td>{5}</td>
                                        <td>{6}</td>
                                    </tr>
                        """.format(
                            trans_date,
                            org_name,
                            amount_class,
                            amount_display,
                            trans_type,
                            direction,
                            full_desc
                        )
            except Exception as e:
                html += "<tr><td colspan='6'>Error loading transaction history: {0}</td></tr>".format(str(e))
            
            html += """
                        </tbody>
                    </table>
                </div>
            </div>
            """
            
            return html

        # ==============================================================
        # RECEIPTS VIEW -- date-range search of past check/cash payments
        # with per-row Reprint (print popup) + Email (resend) buttons.
        # All work happens client-side via the find_receipts and
        # reprint_receipt AJAX actions.
        # ==============================================================
        def render_receipts_view(self):
            today = datetime.now().strftime('%Y-%m-%d')
            # Default to a 7-day window so the typical "what did I record
            # this week?" lookup needs zero typing.
            try:
                from datetime import timedelta
                seven_ago = (datetime.now() - timedelta(days=7)).strftime('%Y-%m-%d')
            except:
                seven_ago = today
            return """
            <div class="pm-container">
                <div class="pm-header">
                    <h3><i class="fa fa-receipt"></i> Reprint Receipts</h3>
                    <div class="pm-actions">
                        <button class="btn btn-secondary" onclick="viewPrograms()">
                            <i class="fa fa-arrow-left"></i> Back
                        </button>
                    </div>
                </div>
                <div class="pm-content">
                    <p style="color:#666;font-size:13px;margin:0 0 14px;">
                        Find past payments by date &mdash; <strong>check</strong>, <strong>cash</strong>,
                        <strong>credit card</strong>, <strong>coupon</strong>, or <strong>other</strong>
                        (manual entries, ACH, wire transfers, anything else that reduced a
                        balance). Reprint a popup receipt for the church files, re-email it to
                        the payer, or <strong>Customize</strong> to add a personal note and send
                        to any email. Re-emailed receipts use the original template with a
                        "Duplicate Receipt" banner so the recipient knows it isn't a new charge.
                        <em>Email is only enabled for check, cash and Square card payments recorded through
                        Payment Manager</em>; all others are view / print or Customize-and-send.
                    </p>
                    <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:end;
                                background:#f8f9fa;border:1px solid #e0e0e0;
                                border-radius:8px;padding:12px 14px;margin-bottom:14px;">
                        <div>
                            <label style="display:block;font-size:12px;color:#666;
                                          font-weight:600;margin-bottom:3px;">From date</label>
                            <input type="date" id="rcptFrom" value=\"""" + seven_ago + """\"
                                   style="padding:6px 8px;border:1px solid #ccc;border-radius:4px;">
                        </div>
                        <div>
                            <label style="display:block;font-size:12px;color:#666;
                                          font-weight:600;margin-bottom:3px;">To date</label>
                            <input type="date" id="rcptTo" value=\"""" + today + """\"
                                   style="padding:6px 8px;border:1px solid #ccc;border-radius:4px;">
                        </div>
                        <div>
                            <label style="display:block;font-size:12px;color:#666;
                                          font-weight:600;margin-bottom:3px;">Payment type</label>
                            <div id="rcptTypeDD" style="position:relative;display:inline-block;">
                                <button type="button" id="rcptTypeBtn" onclick="pmRcptTypeToggle(event)" style="cursor:pointer;padding:6px 28px 6px 10px;border:1px solid #ccc;border-radius:4px;background:#fff;min-width:200px;font-size:13px;position:relative;text-align:left;">
                                    <span id="rcptTypeLabel">All types</span>
                                    <i class="fa fa-caret-down" style="position:absolute;right:10px;top:50%;transform:translateY(-50%);color:#666;"></i>
                                </button>
                                <div id="rcptTypePanel" style="display:none;position:fixed;top:0;left:0;background:#fff;border:1px solid #ccc;border-radius:4px;box-shadow:0 2px 8px rgba(0,0,0,0.16);padding:8px 10px;z-index:99999;min-width:200px;">
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;">
                                        <input type="checkbox" class="rcpt-type-cb" value="check" checked> Check
                                    </label>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;">
                                        <input type="checkbox" class="rcpt-type-cb" value="cash" checked> Cash
                                    </label>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;">
                                        <input type="checkbox" class="rcpt-type-cb" value="credit" checked> Credit Card
                                    </label>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;" title="Card payments taken on a Square Terminal from Payment Manager">
                                        <input type="checkbox" class="rcpt-type-cb" value="square" checked> Square Terminal
                                    </label>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;">
                                        <input type="checkbox" class="rcpt-type-cb" value="coupon" checked> Coupon
                                    </label>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;" title="Payments TouchPoint didn't prefix with CHK|/CSH| (manual entries, ACH, wire transfers, etc.)">
                                        <input type="checkbox" class="rcpt-type-cb" value="other" checked> Other
                                    </label>
                                    <div style="border-top:1px solid #eee;margin:4px -2px 2px;"></div>
                                    <label style="display:flex;align-items:center;gap:6px;padding:3px 0;cursor:pointer;font-size:13px;font-weight:400;color:#a8071a;" title="Money-out reversals (refunds). Check this with another type to see both payments AND refunds; check alone to audit refunds only; uncheck to hide all refunds.">
                                        <input type="checkbox" class="rcpt-type-cb" value="refund"> Refund
                                    </label>
                                </div>
                            </div>
                        </div>
                        <div>
                            <label style="display:block;font-size:12px;color:#666;font-weight:600;margin-bottom:3px;">Payer (optional)</label>
                            <input type="text" id="rcptPayer" placeholder="Name contains..." style="padding:6px 8px;border:1px solid #ccc;border-radius:4px;width:160px;" onkeydown="if(event.key==='Enter') findReceipts();">
                        </div>
                        <div>
                            <label style="display:block;font-size:12px;color:#666;font-weight:600;margin-bottom:3px;">Involvement (optional)</label>
                            <input type="text" id="rcptOrg" placeholder="Org name contains..." style="padding:6px 8px;border:1px solid #ccc;border-radius:4px;width:180px;" onkeydown="if(event.key==='Enter') findReceipts();">
                        </div>
                        <div>
                            <label style="display:block;font-size:12px;color:#666;font-weight:600;margin-bottom:3px;">Last 4 (CC/ACH)</label>
                            <input type="text" id="rcptLast4" placeholder="1234" inputmode="numeric" maxlength="4" style="padding:6px 8px;border:1px solid #ccc;border-radius:4px;width:90px;font-family:Menlo,Consolas,monospace;" onkeydown="if(event.key==='Enter') findReceipts();" title="Search by the last 4 digits of the card or bank account number stored on the transaction">
                        </div>
                        <button class="btn btn-primary" onclick="findReceipts()">
                            <i class="fa fa-search"></i> Find Receipts
                        </button>
                        <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#666;cursor:pointer;margin-left:8px;">
                            <input type="checkbox" id="rcptIncludeExternal" checked>
                            <span title="Include payments recorded outside this tool (TouchPoint batch entry, syncs, etc.). Email reprint is disabled for those since no original receipt was ever sent.">
                                Include payments not recorded via Payment Manager
                            </span>
                        </label>
                    </div>
                    <div id="rcptResults" style="font-size:13px;color:#666;">
                        Pick a date range and click <strong>Find Receipts</strong>.
                    </div>
                </div>
            </div>
            """

        def _build_setup_banner_html(self):
            """Yellow callout listing missing/incomplete settings. Renders
            empty when everything is set up so it doesn't pollute the page."""
            try:
                issues = pm_setup_issues()
            except:
                return ''
            if not issues:
                return ''
            rows = []
            for problem, consequence in issues:
                rows.append(
                    '<li style="margin-bottom:4px;"><strong>' + problem + '</strong> '
                    '<span style="color:#7a5c00;font-style:italic;">' + consequence + '</span></li>'
                )
            return (
                '<div id="pmConfigBanner" style="max-width:1200px;margin:8px auto 0;padding:0 14px;">'
                '<div style="background:#fff4ce;border:1px solid #f4d35e;border-radius:8px;padding:12px 16px;color:#5a4500;font-size:13px;">'
                '<div style="display:flex;justify-content:space-between;align-items:flex-start;gap:14px;">'
                '<div style="flex:1;">'
                '<div style="font-weight:700;margin-bottom:6px;font-size:14px;">'
                '&#9888;&#65039; Payment Manager setup incomplete</div>'
                '<ul style="margin:0 0 6px 22px;padding:0;font-size:13px;">' + ''.join(rows) + '</ul>'
                '<div style="font-size:11px;color:#7a5c00;font-style:italic;">'
                'Use <strong>Open Settings</strong> to fix these. Everything else still works in the meantime.</div>'
                '</div>'
                '<button onclick="openSettings()" style="background:#1f4e79;color:#fff;border:0;padding:6px 14px;border-radius:4px;cursor:pointer;font-weight:600;white-space:nowrap;">&#9881; Open Settings</button>'
                '</div></div></div>'
            )

        def _pm_boot(self):
            """What the page script needs to know. Never includes the Square token."""
            try:
                sq = self._sq_public(pm_sq_config())
            except Exception:
                sq = {'ready': False, 'devices': [], 'admin': False}
            return ('<script>window.PM_BOOT=' + pm_safe_json({'program': str(self.program_id or ''), 'sq': sq,
                                                             'admin': pm_has_role(PM_ADMIN_ROLES),
                                                             'canRefund': pm_has_role(PM_REFUND_ROLES)}) + ';</script>')

        def render_page_structure(self, content):
            """Render the complete page with navigation and styling"""
            return '<div id="pm">' + PM_CSS + self._pm_boot() + """
            <script>
            // Helper function to get the correct form submission URL
            function getPyScriptAddress() {{
                let path = window.location.pathname;
                return path.replace("/PyScript/", "/PyScriptForm/");
            }}
            
            // Define all functions globally - before any HTML that uses them
            function showLoading() {{
                var loading = document.getElementById('pmLoading');
                if (loading) loading.style.display = 'flex';
            }}
            
            function hideLoading() {{
                var loading = document.getElementById('pmLoading');
                if (loading) loading.style.display = 'none';
            }}
            
            function showAlert(message, type) {{
                type = type || 'success';
                var alertContainer = document.getElementById('alertContainer');
                if (!alertContainer) return;
                
                var alertDiv = document.createElement('div');
                alertDiv.className = 'alert alert-' + type;
                alertDiv.innerHTML = '<button type="button" style="float: right; background: none; border: none; font-size: 18px; cursor: pointer;" onclick="this.parentNode.remove()">&times;</button>' + message;
                alertContainer.appendChild(alertDiv);
                
                setTimeout(function() {{
                    if (alertDiv.parentNode) {{
                        alertDiv.parentNode.removeChild(alertDiv);
                    }}
                }}, 5000);
            }}
            
            function viewPrograms() {{
                showLoading();
                pmGo(window.location.pathname + '?action=programs');
            }}
            
            function viewDivisions(programId) {{
                showLoading();
                pmGo(window.location.pathname + '?action=divisions&ProgramID=' + programId);
            }}
            
            function viewPayers(orgId, programId) {{
                showLoading();
                var url = window.location.pathname + '?action=payers';
                if (orgId && orgId !== 'null') url += '&OrganizationId=' + orgId;
                if (programId && programId !== 'null') url += '&ProgramID=' + programId;
                pmGo(url);
            }}

            function viewUnassignedPayers() {{
                showLoading();
                pmGo(window.location.pathname + '?action=payers&unassigned=1');
            }}

            // v2.6: Payment History navigation. Mirrors the Outstanding
            // drill-down (Programs -> Divisions -> Payers) but passes
            // the date range through every link so staff don't lose
            // their window when navigating.
            function viewHistoryPrograms(dateFrom, dateTo) {{
                showLoading();
                var url = window.location.pathname + '?action=history_programs';
                if (dateFrom) url += '&from=' + encodeURIComponent(dateFrom);
                if (dateTo)   url += '&to='   + encodeURIComponent(dateTo);
                pmGo(url);
            }}

            function viewHistoryDivisions(programId, dateFrom, dateTo) {{
                showLoading();
                var url = window.location.pathname + '?action=history_divisions&ProgramID=' + programId;
                if (dateFrom) url += '&from=' + encodeURIComponent(dateFrom);
                if (dateTo)   url += '&to='   + encodeURIComponent(dateTo);
                pmGo(url);
            }}

            function viewHistoryPayers(orgId, programId, dateFrom, dateTo, unassigned) {{
                showLoading();
                var url = window.location.pathname + '?action=history_payers';
                if (orgId && orgId !== 'null')         url += '&OrganizationId=' + orgId;
                if (programId && programId !== 'null') url += '&ProgramID='      + programId;
                if (unassigned)                          url += '&unassigned=1';
                if (dateFrom) url += '&from=' + encodeURIComponent(dateFrom);
                if (dateTo)   url += '&to='   + encodeURIComponent(dateTo);
                pmGo(url);
            }}
            
            // --- Modernization additions: Receipts, Settings, Help, Auto-update -----
            function viewReceipts() {{
                showLoading();
                pmGo(window.location.pathname + '?action=receipts');
            }}

            function pmEsc(s) {{
                if (s === null || s === undefined) return '';
                return String(s)
                    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
                    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
            }}

            function pmFmtMoney(n) {{
                var v = Math.abs(parseFloat(n) || 0);
                return '$' + v.toFixed(2).replace(/\\B(?=(\\d{{3}})+(?!\\d))/g, ',');
            }}

            // Toggle the Payment Type dropdown panel. Uses position:fixed
            // so the panel escapes ALL parent overflow / clipping
            // contexts; we compute its viewport coords from the button's
            // bounding rect each time it opens.
            function pmRcptTypeToggle(evt) {{
                if (evt) {{ evt.preventDefault(); evt.stopPropagation(); }}
                var panel = document.getElementById('rcptTypePanel');
                var btn   = document.getElementById('rcptTypeBtn');
                if (!panel || !btn) return;
                if (panel.style.display === 'block') {{
                    panel.style.display = 'none';
                    return;
                }}
                var rect = btn.getBoundingClientRect();
                panel.style.top   = (rect.bottom + 4) + 'px';
                panel.style.left  = rect.left + 'px';
                panel.style.minWidth = rect.width + 'px';
                panel.style.display = 'block';
            }}
            // Re-anchor on scroll/resize while open so the panel
            // tracks the button.
            window.addEventListener('scroll', function() {{
                var panel = document.getElementById('rcptTypePanel');
                var btn   = document.getElementById('rcptTypeBtn');
                if (!panel || !btn || panel.style.display !== 'block') return;
                var rect = btn.getBoundingClientRect();
                panel.style.top  = (rect.bottom + 4) + 'px';
                panel.style.left = rect.left + 'px';
            }}, true);
            // Close on outside click. Listens at document level; we
            // don't fire when the click landed inside #rcptTypeDD so
            // checkbox toggles still work.
            document.addEventListener('click', function(e) {{
                var dd = document.getElementById('rcptTypeDD');
                var panel = document.getElementById('rcptTypePanel');
                if (!dd || !panel) return;
                if (panel.style.display !== 'block') return;
                if (!dd.contains(e.target)) panel.style.display = 'none';
            }});
            // Close on Esc.
            document.addEventListener('keydown', function(e) {{
                if (e.key === 'Escape') {{
                    var panel = document.getElementById('rcptTypePanel');
                    if (panel && panel.style.display === 'block') panel.style.display = 'none';
                }}
            }});

            function pmRcptCollectTypes() {{
                // Read multi-select dropdown -> comma-separated codes.
                // Also keeps the summary label readable ("Check, Cash" /
                // "All types" / "2 selected").
                var boxes = document.querySelectorAll('.rcpt-type-cb');
                var picked = [];
                var labels = [];
                var nameByVal = {{ check:'Check', cash:'Cash', credit:'Credit Card', square:'Square Terminal', coupon:'Coupon', other:'Other', refund:'Refund' }};
                for (var i = 0; i < boxes.length; i++) {{
                    if (boxes[i].checked) {{
                        picked.push(boxes[i].value);
                        labels.push(nameByVal[boxes[i].value] || boxes[i].value);
                    }}
                }}
                var summary = document.getElementById('rcptTypeLabel');
                if (summary) {{
                    if (picked.length === 0) summary.textContent = 'None selected';
                    else if (picked.length === boxes.length) summary.textContent = 'All types';
                    else if (picked.length <= 2) summary.textContent = labels.join(', ');
                    else summary.textContent = picked.length + ' selected';
                }}
                return picked.join(',');
            }}

            // Live-update the summary label whenever a checkbox flips.
            document.addEventListener('change', function(e) {{
                if (e.target && e.target.classList && e.target.classList.contains('rcpt-type-cb')) {{
                    pmRcptCollectTypes();
                }}
            }});

            function findReceipts() {{
                var dFrom = document.getElementById('rcptFrom').value;
                var dTo   = document.getElementById('rcptTo').value;
                var rTypes = pmRcptCollectTypes();
                var incExt = document.getElementById('rcptIncludeExternal');
                var includeExternal = incExt && incExt.checked;
                var out = document.getElementById('rcptResults');
                if (!dFrom || !dTo) {{ showAlert('Pick both From and To dates', 'warning'); return; }}
                if (!rTypes) {{ showAlert('Pick at least one payment type', 'warning'); return; }}
                out.innerHTML = '<div style="padding:12px;color:#666;"><i class="fa fa-spinner fa-spin"></i> Searching...</div>';
                var payerEl = document.getElementById('rcptPayer');
                var orgEl   = document.getElementById('rcptOrg');
                var last4El = document.getElementById('rcptLast4');
                var fd = new FormData();
                fd.append('action', 'find_receipts');
                fd.append('date_from', dFrom);
                fd.append('date_to', dTo);
                fd.append('rcpt_types', rTypes);
                fd.append('include_external', includeExternal ? 'true' : 'false');
                if (payerEl && payerEl.value.trim()) fd.append('payer', payerEl.value.trim());
                if (orgEl && orgEl.value.trim())     fd.append('involvement', orgEl.value.trim());
                if (last4El && last4El.value.trim()) fd.append('last4', last4El.value.trim());
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r) {{ return r.text(); }})
                    .then(function(txt) {{
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{ throw new Error('Bad JSON'); }}
                        if (!d.success) {{ out.innerHTML = '<div class="alert alert-danger">' + pmEsc(d.message) + '</div>'; return; }}
                        var rows = (d.receipts || []);
                        if (!rows.length) {{
                            // Diagnostic empty-state -- explain WHY no rows
                            // came back so the staffer doesn't have to
                            // guess between "no data" and "filter bug".
                            var diag = d.diag || {{}};
                            var total = diag.totalTxns || 0;
                            var nonZero = diag.nonZeroAmt || 0;
                            var chk = diag.chkCount || 0;
                            var csh = diag.cshCount || 0;
                            var cc  = diag.ccCount || 0;
                            var cpn = diag.couponCount || 0;
                            var pm  = diag.pmCount || 0;
                            var ext = diag.extCount || 0;
                            var latest = diag.latestTxnDate || '';
                            var tableTotal = diag.tableTotal || 0;
                            var probeErr = diag.tableProbeErr || '';
                            var dfEcho = diag.dateFromEcho || '';
                            var dtEcho = diag.dateToEcho || '';
                            var inc = !!d.includeExternal;
                            var msg = '<div style="padding:20px;text-align:center;color:#666;">';
                            msg += '<div style="font-weight:600;margin-bottom:8px;">No matching receipts found in this date range.</div>';
                            msg += '<div style="font-size:12px;line-height:1.6;text-align:left;display:inline-block;background:#f8f9fa;border:1px solid #e1e5eb;border-radius:6px;padding:10px 14px;">';
                            msg += '<b>Diagnostic</b><br/>';
                            msg += 'Date range searched: <b>' + pmEsc(dfEcho) + '</b> to <b>' + pmEsc(dtEcho) + '</b><br/>';
                            if (diag.rawDateFrom !== undefined) {{
                                msg += '<span style="color:#999;">Raw POST values: from=' + pmEsc(diag.rawDateFrom) + ' to=' + pmEsc(diag.rawDateTo) + '</span><br/>';
                            }}
                            msg += 'Transactions in range (any amount): <b>' + total + '</b><br/>';
                            msg += 'With a non-zero amount: <b>' + nonZero + '</b><br/>';
                            var oth = diag.otherCount || 0;
                            msg += 'Check: <b>' + chk + '</b> &middot; Cash: <b>' + csh + '</b> &middot; Credit Card: <b>' + cc + '</b> &middot; Coupon: <b>' + cpn + '</b> &middot; Other: <b>' + oth + '</b><br/>';
                            msg += 'Of CHK/CSH, Payment Manager: <b>' + pm + '</b> &middot; External: <b>' + ext + '</b><br/>';
                            msg += 'Whole table: <b>' + tableTotal + '</b> rows';
                            if (latest) msg += ' &middot; latest <b>' + pmEsc(latest) + '</b>';
                            msg += '<br/>';
                            // Decision tree -- ordered most specific to most generic.
                            if (probeErr) {{
                                msg += '<div style="margin-top:8px;color:#a94442;">Database probe failed: <code>' + pmEsc(probeErr) + '</code>. The script may not have permission to read [Transaction] in this environment.</div>';
                            }} else if (tableTotal === 0) {{
                                msg += '<div style="margin-top:8px;color:#a94442;">The [Transaction] table appears empty (0 total rows). You are likely connected to a sandbox or test database.</div>';
                            }} else if (total === 0) {{
                                msg += '<div style="margin-top:8px;color:#7a5c00;">No transactions exist in the searched date range. ';
                                if (latest) {{
                                    msg += 'The most recent transaction in the database is <b>' + pmEsc(latest) + '</b>';
                                    msg += ' &mdash; if that is earlier than your "From date", widen the range or this DB snapshot is stale.';
                                }} else {{
                                    msg += 'Widen the date range to verify.';
                                }}
                                msg += '</div>';
                            }} else if (nonZero === 0) {{
                                msg += '<div style="margin-top:8px;color:#7a5c00;">' + total + ' transactions exist but none have a non-zero amount. Receipts are only shown for payments with money attached.</div>';
                            }} else if (!inc && ext > 0) {{
                                msg += '<div style="margin-top:8px;color:#7a5c00;">Tip: ' + ext + ' external CHK/CSH payment(s) exist -- enable <i>Include payments not recorded via Payment Manager</i> to see them.</div>';
                            }} else if (chk + csh + cc + cpn + oth === 0) {{
                                msg += '<div style="margin-top:8px;">Transactions exist in this range, but none match any of the payment types.</div>';
                            }} else {{
                                msg += '<div style="margin-top:8px;">Transactions of the requested types exist but no rows came back. Check your payment-type selection.</div>';
                            }}
                            msg += '</div></div>';
                            out.innerHTML = msg;
                            return;
                        }}
                        var pmCount = 0, extCount = 0;
                        for (var c = 0; c < rows.length; c++) {{ if (rows[c].source === 'pm') pmCount++; else extCount++; }}
                        var html = '<div style="font-size:12px;color:#666;margin-bottom:6px;">'
                                 + rows.length + ' receipt(s) found &middot; '
                                 + pmCount + ' from Payment Manager';
                        if (extCount) html += ', ' + extCount + ' from elsewhere (Email disabled)';
                        html += '.</div>';
                        html += '<table class="pm-table"><thead><tr>';
                        html += '<th>Date</th><th>Type</th><th>Source</th><th>Payer</th><th style="text-align:right;">Amount</th><th>Involvement</th><th>Email on file</th><th style="white-space:nowrap;">Actions</th>';
                        html += '</tr></thead><tbody>';
                        for (var i = 0; i < rows.length; i++) {{
                            var r = rows[i];
                            var hasEmail = !!r.email;
                            var isPM = (r.source === 'pm');
                            html += '<tr' + (isPM ? '' : ' style="background:#fffaf0;"') + '>';
                            html += '<td>' + pmEsc(r.tranDate) + '</td>';
                            var ptColors = {{ 'Check':'#cfe3ff', 'Cash':'#d4edda', 'Credit Card':'#ffe6cc', 'Coupon':'#f3e5f5', 'Other Payment':'#e2e3e5',
                                              'Card (Square)':'#e0e7ff', 'Square Refund':'#f8d7da',
                                              'Refund':'#f8d7da', 'Check Refund':'#f8d7da', 'Cash Refund':'#f8d7da' }};
                            var ptFgColors = {{ 'Refund':'#a8071a', 'Check Refund':'#a8071a', 'Cash Refund':'#a8071a', 'Square Refund':'#a8071a' }};
                            var ptBg = ptColors[r.paymentType] || '#e9ecef';
                            var ptFg = ptFgColors[r.paymentType] || '#1f4e79';
                            var last4 = (r.last4cc || r.last4ach || '').toString().trim();
                            var last4Chip = '';
                            if (last4) {{
                                var l4Label = r.last4ach ? 'ACH ****' : '****';
                                last4Chip = '<div style="margin-top:2px;font-family:Menlo,Consolas,monospace;font-size:10px;color:#666;">' + l4Label + ' ' + pmEsc(last4) + '</div>';
                            }}
                            html += '<td><span style="background:' + ptBg + ';color:' + ptFg + ';padding:2px 8px;border-radius:10px;font-size:11px;font-weight:700;">' + pmEsc(r.paymentType) + '</span>' + last4Chip + '</td>';
                            // Source column: PM = blue badge, External =
                            // amber badge with tooltip explaining the
                            // Email button limitation.
                            if (isPM) {{
                                html += '<td><span style="background:#deecf9;color:#1f4e79;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600;">Payment Manager</span></td>';
                            }} else {{
                                html += '<td><span title="Recorded outside Payment Manager (no original receipt was sent). Email is disabled; you can still Print for the church files." style="background:#fff4ce;color:#7a5c00;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600;cursor:help;">External</span></td>';
                            }}
                            // Payer cell -- name on top, then a sub-line
                            // that carries the most useful detail per
                            // type:
                            //   * Coupon  -> bare coupon code (TxnId)
                            //   * Other types -> staff note from Message,
                            //                    falls back to TxnId if
                            //                    truly nothing else
                            // Tooltip always carries the raw TransactionId
                            // for forensics.
                            var txIdShort = r.transactionId || '';
                            var couponMatch = /^Coupon\\((.+)\\)$/.exec(txIdShort);
                            var subLine = '';
                            var subStyle = 'font-size:10px;color:#999;font-family:Menlo,Consolas,monospace;margin-top:1px;';
                            if (couponMatch) {{
                                subLine = couponMatch[1];   // bare coupon code
                            }} else if ((r.note || '').trim()) {{
                                // Truncate long notes so the row stays tidy.
                                var n = r.note.trim();
                                subLine = n.length > 80 ? n.substring(0, 78) + '...' : n;
                                // Regular font for human-readable notes (not mono).
                                subStyle = 'font-size:11px;color:#777;font-style:italic;margin-top:1px;';
                            }} else {{
                                subLine = txIdShort;
                            }}
                            html += '<td>' + pmEsc(r.person) + '<div style="' + subStyle + '" title="Transaction ID: ' + pmEsc(r.transactionId) + (r.note ? ' | Full note: ' + pmEsc(r.note) : '') + '">' + pmEsc(subLine) + '</div>' + (window.pmSqRowNote ? window.pmSqRowNote(r) : '') + '</td>';
                            html += '<td style="text-align:right;font-weight:600;">' + pmFmtMoney(r.amount) + '</td>';
                            // Involvement cell -- always surface who was
                            // registered. Single name when it's just the
                            // payer's own registration; comma-separated
                            // list when a family registered together.
                            var orgCell = pmEsc(r.orgName);
                            var regs = (r.registrants || '').trim();
                            if (regs) {{
                                var icon = (regs.indexOf(',') >= 0) ? 'fa-users' : 'fa-user';
                                orgCell += '<div style="font-size:11px;color:#777;margin-top:2px;"><i class="fa ' + icon + '" style="opacity:0.6;"></i> Registered: ' + pmEsc(regs) + '</div>';
                            }}
                            html += '<td style="font-size:12px;color:#666;">' + orgCell + '</td>';
                            html += '<td style="font-size:12px;">' + (hasEmail ? pmEsc(r.email) : '<span style="color:#999;font-style:italic;">none</span>') + '</td>';
                            html += '<td style="white-space:nowrap;">';
                            var escTxId = pmEsc(r.transactionId).replace(/\\\\/g, '\\\\\\\\').replace(/\\'/g, "\\\\\\'");
                            if (r.txNum) escTxId = '#' + Number(r.txNum);   // unique; TransactionId repeats for every payment one person records
                            html += '<button class="btn btn-sm btn-secondary" onclick="reprintReceiptPrint(\\'' + escTxId + '\\')" style="padding:3px 8px;font-size:11px;"><i class="fa fa-print"></i> Print</button> ';
                            // Email + Customize buttons: both require
                            // PM-origin AND a valid email-on-file.
                            var emailDisabledReason = '';
                            var isRefund = (String(r.paymentType || '').indexOf('Refund') >= 0);
                            if (isRefund && r.paymentType !== 'Square Refund') emailDisabledReason = 'This is a refund -- emailing a payment receipt would be misleading';
                            else if (!isPM) emailDisabledReason = 'Recorded outside Payment Manager -- no original receipt was sent';
                            else if (!hasEmail) emailDisabledReason = 'No email on file';
                            var emailDisabled = !!emailDisabledReason;
                            html += '<button class="btn btn-sm btn-primary" onclick="reprintReceiptEmail(\\'' + escTxId + '\\')" style="padding:3px 8px;font-size:11px;"' + (emailDisabled ? ' disabled title="' + pmEsc(emailDisabledReason) + '"' : '') + '><i class="fa fa-envelope"></i> Email</button> ';
                            // Customize is always enabled -- it generates
                            // a fresh receipt the staffer edits and then
                            // prints or sends to any email. Unlike the
                            // direct Email button, it's not a duplicate
                            // of an original PM send.
                            html += '<button class="btn btn-sm" onclick="reprintReceiptCustomize(\\'' + escTxId + '\\')" style="padding:3px 8px;font-size:11px;background:#6c757d;color:#fff;border:none;" title="Edit the receipt before sending or printing -- add a personal note, change wording, send to any email."><i class="fa fa-edit"></i> Customize</button>';
                            html += (window.pmSqRefundBtn ? window.pmSqRefundBtn(r) : '');
                            html += '</td>';
                            html += '</tr>';
                        }}
                        html += '</tbody></table>';
                        out.innerHTML = html;
                    }})
                    .catch(function(err) {{ out.innerHTML = '<div class="alert alert-danger">Search failed: ' + pmEsc(err.message) + '</div>'; }});
            }}

            function _reprintInvoke(txId, mode, onOk) {{
                var fd = new FormData();
                fd.append('action', 'reprint_receipt');
                fd.append('transaction_id', txId);
                fd.append('mode', mode);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r) {{ return r.text(); }})
                    .then(function(txt) {{
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{ showAlert('Bad response from server', 'danger'); return; }}
                        if (!d.success) {{ showAlert(d.message || 'Failed', 'danger'); return; }}
                        if (onOk) onOk(d);
                    }})
                    .catch(function(err) {{ showAlert('Network error: ' + err.message, 'danger'); }});
            }}

            function reprintReceiptEmail(txId) {{
                if (!pmAsk('Re-email this receipt to the payer on file?', reprintReceiptEmail, arguments, 'Email it')) return;
                _reprintInvoke(txId, 'email', function(d) {{ showAlert(d.message || 'Sent', 'success'); }});
            }}

            function reprintReceiptPrint(txId) {{
                _reprintInvoke(txId, 'html', function(d) {{
                    var body = (d.html) || '';
                    var w = window.open('', '_blank');
                    if (!w) {{ showAlert('Popup blocked -- allow popups to print', 'warning'); return; }}
                    w.document.write('<!DOCTYPE html><html><head><title>' + pmEsc(d.subject || 'Receipt') + '</title>');
                    w.document.write('<style>*{{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important}}body{{font-family:Segoe UI,Tahoma,sans-serif;color:#333;max-width:680px;margin:24px auto;padding:0 18px;}}</style>');
                    w.document.write('</head><body>' + body + '</body></html>');
                    w.document.close();
                    w.focus();
                    setTimeout(function(){{ w.print(); }}, 300);
                }});
            }}

            // --- Customize-before-send: load the rendered receipt into
            // an editable modal so the staffer can add language
            // ("thank you for your gift", etc.) before firing it.
            var pmCustomTxId = '';
            var pmCustomOnFileEmail = '';  // email-on-file, used by "Use email on file"
            var pmCustomReceiptBody = ''; // immutable receipt HTML loaded once; we never edit it,
                                          // we just prepend the personal note on send + preview
            function reprintReceiptCustomize(txId) {{
                pmCustomTxId = txId;
                pmCustomOnFileEmail = '';
                pmCustomReceiptBody = '';
                document.getElementById('pmCustomTo').textContent      = 'Loading...';
                document.getElementById('pmCustomSubject').value       = '';
                document.getElementById('pmCustomNote').value          = '';
                document.getElementById('pmCustomToEmail').value       = '';
                document.getElementById('pmCustomToHint').textContent  = '(loading...)';
                document.getElementById('pmCustomPreview').innerHTML   = '<div style="padding:18px;color:#999;">Loading receipt...</div>';
                document.getElementById('pmCustomModal').style.display = 'flex';
                _reprintInvoke(txId, 'html', function(d) {{
                    pmCustomOnFileEmail = d.email || '';
                    pmCustomReceiptBody = d.html || '';
                    document.getElementById('pmCustomTo').textContent    = d.person || '';
                    document.getElementById('pmCustomSubject').value     = d.subject || 'Receipt (duplicate)';
                    document.getElementById('pmCustomToEmail').value     = pmCustomOnFileEmail;
                    pmCustomUpdateEmailHint();
                    pmCustomRefreshPreview();
                }});
            }}
            function pmCustomNoteToHtml(noteText) {{
                // Plain-text note -> HTML: blank lines become <p>, single
                // newlines become <br>. Escape HTML so the note never
                // injects markup.
                if (!noteText) return '';
                var esc = pmEsc(noteText);
                var paragraphs = esc.split(/\\n\\s*\\n/);
                var html = paragraphs.map(function(p) {{
                    return '<p style="margin:0 0 10px;">' + p.replace(/\\n/g, '<br>') + '</p>';
                }}).join('');
                // Wrap in a friendly callout so the note stands out
                // visually from the rest of the receipt.
                return '<div style="background:#eef5fb;border-left:4px solid #1f4e79;padding:12px 16px;margin:0 0 16px;border-radius:0 6px 6px 0;font-size:14px;color:#1f4e79;line-height:1.5;">' + html + '</div>';
            }}
            function pmCustomUpdateEmailHint() {{
                // Show whether the current "Send to" matches the email
                // on file, or is an override.
                var typed = (document.getElementById('pmCustomToEmail').value || '').trim().toLowerCase();
                var onFile = (pmCustomOnFileEmail || '').toLowerCase();
                var hint = document.getElementById('pmCustomToHint');
                if (!hint) return;
                if (!typed) {{
                    hint.textContent = onFile ? '(defaults to ' + pmCustomOnFileEmail + ')' : '(no email on file)';
                    hint.style.color = '#999';
                }} else if (typed === onFile) {{
                    hint.textContent = '(using email on file)';
                    hint.style.color = '#999';
                }} else {{
                    hint.textContent = '(override -- not the email on file)';
                    hint.style.color = '#7a5c00';
                }}
            }}
            function pmCustomResetEmail() {{
                document.getElementById('pmCustomToEmail').value = pmCustomOnFileEmail;
                pmCustomUpdateEmailHint();
            }}
            document.addEventListener('input', function(e) {{
                if (e.target && e.target.id === 'pmCustomToEmail') pmCustomUpdateEmailHint();
            }});
            function pmCustomClose() {{
                document.getElementById('pmCustomModal').style.display = 'none';
                pmCustomTxId = '';
            }}
            function pmCustomComposedBody() {{
                // Note (if any) prepended above the receipt body. Used
                // by preview, print, and as the rendering reference for
                // the server (which composes the same way).
                var noteHtml = pmCustomNoteToHtml(document.getElementById('pmCustomNote').value || '');
                return noteHtml + (pmCustomReceiptBody || '');
            }}
            function pmCustomRefreshPreview() {{
                document.getElementById('pmCustomPreview').innerHTML = pmCustomComposedBody();
            }}
            function pmCustomPrint() {{
                var body = pmCustomComposedBody();
                var subject = document.getElementById('pmCustomSubject').value || 'Receipt';
                if (!body.trim()) {{ showAlert('Receipt is still loading', 'warning'); return; }}
                var w = window.open('', '_blank');
                if (!w) {{ showAlert('Popup blocked -- allow popups to print', 'warning'); return; }}
                w.document.write('<!DOCTYPE html><html><head><title>' + pmEsc(subject) + '</title>');
                w.document.write('<style>*{{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important}}body{{font-family:Segoe UI,Tahoma,sans-serif;color:#333;max-width:680px;margin:24px auto;padding:0 18px;}}</style>');
                w.document.write('</head><body>' + body + '</body></html>');
                w.document.close();
                w.focus();
                setTimeout(function(){{ w.print(); }}, 300);
            }}
            function pmCustomSend() {{
                if (!pmCustomTxId) {{ showAlert('No transaction context', 'danger'); return; }}
                var subject = document.getElementById('pmCustomSubject').value.trim();
                var body    = pmCustomComposedBody();
                var altEmail = document.getElementById('pmCustomToEmail').value.trim();
                if (!altEmail) {{ showAlert('Recipient email is required', 'warning'); return; }}
                // Basic email format check -- server validates again.
                if (!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(altEmail)) {{
                    showAlert('That doesn\\'t look like a valid email address', 'warning');
                    return;
                }}
                if (!subject) {{ showAlert('Subject is required', 'warning'); return; }}
                if (!body.trim()) {{ showAlert('Receipt is still loading', 'warning'); return; }}
                var isOverride = altEmail.toLowerCase() !== (pmCustomOnFileEmail || '').toLowerCase();
                var confirmMsg = 'Send this customized receipt to ' + altEmail + '?';
                if (isOverride && pmCustomOnFileEmail) {{
                    confirmMsg += '\\n\\nNote: this is NOT the email on file (' + pmCustomOnFileEmail + ').';
                }}
                if (!pmAsk(confirmMsg, pmCustomSend, arguments, 'Send')) return;
                var btn = document.getElementById('pmCustomSendBtn');
                if (btn) {{ btn.disabled = true; btn.textContent = 'Sending...'; }}
                var fd = new FormData();
                fd.append('action', 'send_custom_receipt');
                fd.append('transaction_id', pmCustomTxId);
                fd.append('encoded', 'urlc');
                fd.append('subject', encodeURIComponent(subject));
                fd.append('body',    encodeURIComponent(body));
                fd.append('to_email', altEmail);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Send Customized Receipt'; }}
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{ showAlert('Bad response', 'danger'); return; }}
                        if (d.success) {{
                            showAlert(d.message || 'Sent', 'success');
                            pmCustomClose();
                        }} else {{
                            showAlert(d.message || 'Send failed', 'danger');
                        }}
                    }})
                    .catch(function(err){{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Send Customized Receipt'; }}
                        showAlert('Network error: ' + err.message, 'danger');
                    }});
            }}

            // --- Settings modal --------------------------------------------------
            var pmSettings = null;
            var pmTemplates = {{}};
            function openSettings(tab) {{
                document.getElementById('pmSettingsModal').style.display = 'flex';
                if (window.pmSetTab) pmSetTab(tab === 'square' ? 'square' : 'email');
                var fd = new FormData();
                fd.append('action', 'load_settings');
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        try {{
                            var d = JSON.parse(txt);
                            if (d.success && d.settings) {{
                                pmSettings = d.settings;
                                pmTemplates = d.templates || {{}};
                                pmRenderSettings();
                            }} else {{
                                showAlert(d.message || 'Failed to load settings', 'danger');
                            }}
                        }} catch(e) {{ showAlert('Bad settings response', 'danger'); }}
                    }});
            }}
            function closeSettings() {{ document.getElementById('pmSettingsModal').style.display = 'none'; }}

            function pmRenderSettings() {{
                if (!pmSettings) return;
                var ds = pmSettings.defaultSender || {{}};
                document.getElementById('pmSetSenderId').value     = ds.sender_id || '';
                document.getElementById('pmSetSenderEmail').value  = ds.sender_email || '';
                document.getElementById('pmSetSenderAlias').value  = ds.sender_alias || '';
                document.getElementById('pmSetSenderTitle').value  = ds.email_title || '';
                document.getElementById('pmSetSenderPhone').value  = ds.sender_phone || '';
                document.getElementById('pmSetTplConfirm').value   = pmSettings.paymentConfirmationTemplate || '';
                document.getElementById('pmSetTplNotify').value    = pmSettings.paymentNotificationTemplate || '';
                document.getElementById('pmSetSubjectPrefix').value = pmSettings.emailSubjectPrefix || '';
                // Template editor pre-fill. pmTemplates was populated by
                // load_settings (server reads HtmlContent for each name
                // and falls back to defaults so the editor never opens
                // empty even before any custom template exists).
                var conf = pmTemplates.confirmation || {{}};
                var notif = pmTemplates.notification || {{}};
                var ce = document.getElementById('pmTplConfirmBody');
                var ne = document.getElementById('pmTplNotifyBody');
                if (ce) ce.value = conf.body || '';
                if (ne) ne.value = notif.body || '';
                var cn = document.getElementById('pmTplConfirmName');
                var nn = document.getElementById('pmTplNotifyName');
                if (cn) cn.textContent = conf.name || '';
                if (nn) nn.textContent = notif.name || '';
                var cb = document.getElementById('pmTplConfirmBadge');
                var nb = document.getElementById('pmTplNotifyBadge');
                if (cb) cb.textContent = conf.isDefault ? '(using built-in default)' : '(custom HtmlContent)';
                if (nb) nb.textContent = notif.isDefault ? '(using built-in default)' : '(custom HtmlContent)';
                pmRenderSendersTable();
            }}

            // --- Template editor save / reset -----------------------------------
            function pmSaveTemplate(which) {{
                var body = document.getElementById(which === 'confirmation' ? 'pmTplConfirmBody' : 'pmTplNotifyBody').value;
                var fd = new FormData();
                fd.append('action', 'save_template');
                fd.append('which', which);
                fd.append('encoded', 'urlc');
                fd.append('body', encodeURIComponent(body));
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        try {{
                            var d = JSON.parse(txt);
                            if (d.success) {{
                                showAlert(d.message || 'Saved', 'success');
                                // Refresh the "(custom HtmlContent)" badge
                                if (which === 'confirmation') {{
                                    pmTemplates.confirmation = pmTemplates.confirmation || {{}};
                                    pmTemplates.confirmation.isDefault = false;
                                    var cb = document.getElementById('pmTplConfirmBadge');
                                    if (cb) cb.textContent = '(custom HtmlContent)';
                                }} else {{
                                    pmTemplates.notification = pmTemplates.notification || {{}};
                                    pmTemplates.notification.isDefault = false;
                                    var nb = document.getElementById('pmTplNotifyBadge');
                                    if (nb) nb.textContent = '(custom HtmlContent)';
                                }}
                            }} else {{
                                showAlert(d.message || 'Save failed', 'danger');
                            }}
                        }} catch(e) {{ showAlert('Bad response', 'danger'); }}
                    }});
            }}

            function pmResetTemplate(which) {{
                if (!pmAsk('Put back the built-in template? Your changes in the editor are replaced. Nothing is saved until you press Save.', pmResetTemplate, arguments, 'Put it back')) return;
                var fd = new FormData();
                fd.append('action', 'reset_template');
                fd.append('which', which);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        try {{
                            var d = JSON.parse(txt);
                            if (d.success && d.body !== undefined) {{
                                document.getElementById(which === 'confirmation' ? 'pmTplConfirmBody' : 'pmTplNotifyBody').value = d.body;
                                showAlert('Default loaded into editor -- click Save to apply', 'info');
                            }}
                        }} catch(e) {{}}
                    }});
            }}

            function pmPreviewTemplate(which) {{
                var body = document.getElementById(which === 'confirmation' ? 'pmTplConfirmBody' : 'pmTplNotifyBody').value;
                // Sample merge values so the admin can see what the email
                // will actually look like to a payer.
                var sample = body
                    .replace(/\\{{name\\}}/g, 'Sample Payer')
                    .replace(/\\{{chargeNotes\\}}/g, '$50.00 -- Check payment on 2026-05-21<br><span style="color:#666;font-size:13px;">For: <strong>Student Summer Camp 2026</strong></span><br><span style="color:#666;font-size:13px;">Registered: <strong>Sample Kid One, Sample Kid Two</strong></span>')
                    .replace(/\\{{orgName\\}}/g, 'Student Summer Camp 2026')
                    .replace(/\\{{registrants\\}}/g, 'Sample Kid One, Sample Kid Two')
                    .replace(/\\{{note\\}}/g, 'check #1234 -- spring camp deposit')
                    .replace(/\\{{previousDue\\}}/g, '$50.00 ........ Previous Balance')
                    .replace(/\\{{totalDue\\}}/g, '$0.00')
                    .replace(/\\{{newTotalDue\\}}/g, '$0.00')
                    .replace(/\\{{paylink\\}}/g, '#sample-paylink')
                    .replace(/\\{{sender_alias\\}}/g, 'Sample Sender')
                    .replace(/\\{{sender_phone\\}}/g, '(615) 555-1234')
                    .replace(/\\{{sender_email\\}}/g, 'sample@church.org');
                var w = window.open('', '_blank');
                if (!w) {{ showAlert('Popup blocked', 'warning'); return; }}
                w.document.write('<!DOCTYPE html><html><head><title>Template Preview</title>');
                w.document.write('<style>body{{font-family:Segoe UI,Tahoma,sans-serif;color:#333;max-width:680px;margin:24px auto;padding:0 18px;}}</style>');
                w.document.write('</head><body>');
                w.document.write('<div style="background:#eef5fb;border:1px solid #cfe3ff;padding:8px 12px;border-radius:6px;font-size:12px;color:#1f4e79;margin-bottom:14px;"><strong>Preview</strong> &mdash; merge fields filled with sample values. Real sends will use the actual payer name, amount, etc.</div>');
                w.document.write(sample);
                w.document.write('</body></html>');
                w.document.close();
            }}

            function pmRenderSendersTable() {{
                var tbody = document.getElementById('pmSendersTbody');
                var senders = (pmSettings && pmSettings.senders) || {{}};
                var html = '';
                var keys = Object.keys(senders);
                if (!keys.length) {{
                    html = '<tr><td colspan="6" style="padding:10px;color:#999;font-style:italic;text-align:center;">No per-program overrides. The Default sender above is used for every program.</td></tr>';
                }} else {{
                    keys.sort();
                    for (var i = 0; i < keys.length; i++) {{
                        var k = keys[i], s = senders[k] || {{}};
                        html += '<tr>';
                        html += '<td><input type="text" value="' + pmEsc(k) + '" data-key="' + pmEsc(k) + '" data-fld="_progId" style="width:70px;padding:3px 5px;"></td>';
                        html += '<td><input type="text" value="' + pmEsc(s.sender_id || '') + '" data-key="' + pmEsc(k) + '" data-fld="sender_id" style="width:70px;padding:3px 5px;"></td>';
                        html += '<td><input type="text" value="' + pmEsc(s.sender_email || '') + '" data-key="' + pmEsc(k) + '" data-fld="sender_email" style="width:100%;padding:3px 5px;"></td>';
                        html += '<td><input type="text" value="' + pmEsc(s.sender_alias || '') + '" data-key="' + pmEsc(k) + '" data-fld="sender_alias" style="width:100%;padding:3px 5px;"></td>';
                        html += '<td><input type="text" value="' + pmEsc(s.email_title || '') + '" data-key="' + pmEsc(k) + '" data-fld="email_title" style="width:100%;padding:3px 5px;"></td>';
                        html += '<td><button class="btn btn-sm" onclick="pmRemoveSender(\\'' + pmEsc(k) + '\\')" style="padding:2px 8px;color:#d13438;">Remove</button></td>';
                        html += '</tr>';
                    }}
                }}
                tbody.innerHTML = html;
            }}

            function pmAddSender(pid) {{
                if (!pmSettings) return;
                if (pid === undefined) {{
                    pmDialog({{title: 'Add a sender for one program', msg: 'Program ID (the number at the end of the program address in TouchPoint):',
                               input: true, placeholder: '1109', ok: 'Add',
                               onOk: function(v) {{ v = (v || '').trim(); if (v) pmAddSender(v); }}}});
                    return;
                }}
                pmSettings.senders = pmSettings.senders || {{}};
                if (pmSettings.senders[pid]) {{ showAlert('Program ID already has an override', 'warning'); return; }}
                pmSettings.senders[pid] = {{ sender_id:'', sender_email:'', sender_alias:'', email_title:'', sender_phone:'' }};
                pmRenderSendersTable();
            }}

            function pmRemoveSender(key) {{
                if (!pmSettings || !pmSettings.senders) return;
                if (!pmAsk('Remove the sender for program ' + key + '?', pmRemoveSender, arguments, 'Remove', true)) return;
                delete pmSettings.senders[key];
                pmRenderSendersTable();
            }}

            function pmSaveSettings() {{
                if (!pmSettings) {{ showAlert('Settings not loaded yet -- close and reopen the dialog', 'warning'); return; }}
                try {{
                    // Read all inputs back into pmSettings
                    pmSettings.defaultSender = pmSettings.defaultSender || {{}};
                    pmSettings.defaultSender.sender_id    = document.getElementById('pmSetSenderId').value;
                    pmSettings.defaultSender.sender_email = document.getElementById('pmSetSenderEmail').value;
                    pmSettings.defaultSender.sender_alias = document.getElementById('pmSetSenderAlias').value;
                    pmSettings.defaultSender.email_title  = document.getElementById('pmSetSenderTitle').value;
                    pmSettings.defaultSender.sender_phone = document.getElementById('pmSetSenderPhone').value;
                    pmSettings.paymentConfirmationTemplate  = document.getElementById('pmSetTplConfirm').value;
                    pmSettings.paymentNotificationTemplate = document.getElementById('pmSetTplNotify').value;
                    pmSettings.emailSubjectPrefix          = document.getElementById('pmSetSubjectPrefix').value;
                    // Read per-program rows (may have renamed program IDs)
                    var newSenders = {{}};
                    var inputs = document.querySelectorAll('#pmSendersTbody input');
                    var rowMap = {{}};
                    inputs.forEach(function(inp) {{
                        var k = inp.getAttribute('data-key'); var f = inp.getAttribute('data-fld');
                        if (!rowMap[k]) rowMap[k] = {{}};
                        rowMap[k][f] = inp.value;
                    }});
                    for (var k in rowMap) {{
                        var row = rowMap[k]; var newKey = (row._progId || k).toString();
                        delete row._progId;
                        if (newKey) newSenders[newKey] = row;
                    }}
                    pmSettings.senders = newSenders;
                }} catch(prepErr) {{
                    showAlert('Could not read settings form: ' + prepErr.message, 'danger');
                    return;
                }}
                var payload;
                try {{
                    payload = encodeURIComponent(JSON.stringify(pmSettings));
                }} catch(e) {{
                    showAlert('Could not serialize settings: ' + e.message, 'danger');
                    return;
                }}
                // URL-encode the JSON to dodge ASP.NET request validation
                // on any HTML the admin might put in a sender alias/title.
                var fd = new FormData();
                fd.append('action', 'save_settings');
                fd.append('encoded', 'urlc');
                fd.append('settings_json', payload);
                var btn = document.querySelector('button[onclick="pmSaveSettings()"]');
                if (btn) {{ btn.disabled = true; btn.textContent = 'Saving...'; }}
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{
                        if (!r.ok) throw new Error('HTTP ' + r.status + ' ' + r.statusText);
                        return r.text();
                    }})
                    .then(function(txt){{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Save Settings'; }}
                        if (!txt) {{ showAlert('Server returned an empty response (often means ASP.NET request validation blocked the POST). Check the templates / sender fields for raw &lt;script&gt; tags.', 'danger'); return; }}
                        var d;
                        try {{ d = JSON.parse(txt); }}
                        catch(e) {{ showAlert('Server returned non-JSON (' + txt.substring(0, 120) + '...)', 'danger'); return; }}
                        if (d.success) {{
                            showAlert('Settings saved', 'success');
                            closeSettings();
                            // Reset the missing-settings banner if it was up.
                            var b = document.getElementById('pmConfigBanner');
                            if (b) b.style.display = 'none';
                        }} else {{
                            showAlert(d.message || 'Save failed (no message)', 'danger');
                        }}
                    }})
                    .catch(function(err){{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Save Settings'; }}
                        showAlert('Save network error: ' + err.message, 'danger');
                    }});
            }}

            // --- Help modal ------------------------------------------------------
            function openHelp() {{ document.getElementById('pmHelpModal').style.display = 'flex'; }}
            function closeHelp() {{ document.getElementById('pmHelpModal').style.display = 'none'; }}

            // --- Auto-update check ----------------------------------------------
            var PM_APP_VERSION = '{3}';
            var PM_DC_SCRIPT_ID = '{4}';
            var PM_DC_API_BASE = '{5}';
            // A newer Payment Manager on the TPxi script service (the same check as TPxi Statement
            // Audit): asked from the browser, offered only when the published version is NEWER,
            // compared number by number so 2.10.0 beats 2.9.0 and a copy ahead of what is
            // published (one being tested) is never offered an older build.
            function pmVerCmp(a, b) {{
                var x = String(a || '').split('.'), y = String(b || '').split('.');
                for (var i = 0; i < Math.max(x.length, y.length); i++) {{
                    var p = parseInt(x[i], 10) || 0, q = parseInt(y[i], 10) || 0;
                    if (p !== q) return p > q ? 1 : -1;
                }}
                return 0;
            }}
            function pmCheckUpdate() {{
                try {{
                    var xhr = new XMLHttpRequest();
                    xhr.open('GET', PM_DC_API_BASE + '/script-versions?s=' + encodeURIComponent(PM_DC_SCRIPT_ID) + '&v=' + encodeURIComponent(PM_APP_VERSION), true);
                    xhr.timeout = 5000;
                    xhr.onreadystatechange = function() {{
                        if (xhr.readyState !== 4 || xhr.status !== 200) return;
                        try {{
                            var v = JSON.parse(xhr.responseText)[PM_DC_SCRIPT_ID];
                            if (!v || pmVerCmp(v, PM_APP_VERSION) <= 0) return;
                            var b = document.getElementById('pmUpdateBanner');
                            if (!b) return;
                            var can = !!(window.PM && window.PM.admin);
                            b.innerHTML = '<div style="background:#e8f0fd;border:1px solid #cfe3ff;border-radius:8px;padding:10px 14px;margin-bottom:12px;display:flex;align-items:center;gap:10px;flex-wrap:wrap;">'
                                + '<div style="flex:1;min-width:220px;font-size:13px;color:#1f4e79;"><strong>A newer Payment Manager is out: ' + pmEsc(v) + '.</strong> You have ' + pmEsc(PM_APP_VERSION) + '. '
                                + (can ? 'Updating replaces this script only; your settings are kept.' : 'Ask someone with the FinanceAdmin or Admin role to update it.') + '</div>'
                                + (can ? '<button type="button" onclick="pmApplyUpdate()" style="padding:6px 14px;background:#1f4e79;color:#fff;border:0;border-radius:6px;cursor:pointer;">Update now</button>' : '')
                                + '</div>';
                        }} catch(e) {{}}
                    }};
                    xhr.send();
                }} catch(e) {{}}
            }}
            function pmApplyUpdate() {{
                if (!pmAsk('Update Payment Manager to the newest version? Your settings are kept.', pmApplyUpdate, arguments, 'Update')) return;
                // the name this script is saved under, from the page address (it may have been renamed)
                var parts = location.pathname.split('/'), name = '';
                for (var i = 0; i < parts.length; i++) {{ if (parts[i] === 'PyScriptForm' || parts[i] === 'PyScript') name = decodeURIComponent(parts[i + 1] || ''); }}
                var fd = new FormData();
                fd.append('action', 'apply_update');
                if (name) fd.append('script_name', name);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        try {{
                            var d = JSON.parse(txt);
                            if (d.success) {{ pmNotice(d.message || 'Updated. The page will reload.'); setTimeout(function() {{ window.location.reload(true); }}, 1800); }}
                            else {{
                                // a notice, not a toast, so the manual-install address is not cut off
                                pmNotice(d.message || 'Update failed');
                            }}
                        }} catch(e) {{ showAlert('Bad update response', 'danger'); }}
                    }});
            }}
            window.addEventListener('load', pmCheckUpdate);

            function refreshData() {{
                pmGo(window.location.href, false);
            }}
            
            function sendPaymentLink(payerId, orgId, payerName, amount, ccEmails, channel) {{
                channel = channel || 'email';
                showLoading();

                var formData = new FormData();
                formData.append('action', 'send_payment_link');
                formData.append('pid', payerId);
                formData.append('PaymentOrg', orgId);
                formData.append('PayFee', amount);
                formData.append('payerName', payerName);
                formData.append('cc_emails', ccEmails || '');
                formData.append('ProgramID', pmCurrentProgram());
                formData.append('PaymentDescription', '{2}');
                formData.append('PaymentType', 'CreditCharge');
                formData.append('channel', channel);

                fetch(getPyScriptAddress(), {{
                    method: 'POST',
                    body: formData
                }})
                .then(function(response) {{
                    return response.text().then(function(text) {{
                        try {{
                            return JSON.parse(text);
                        }} catch (e) {{
                            throw new Error('Invalid JSON response: ' + text);
                        }}
                    }});
                }})
                .then(function(data) {{
                    hideLoading();
                    if (data.success) {{
                        showAlert(data.message || 'Payment link sent successfully!', 'success');
                    }} else {{
                        showAlert('Error: ' + data.message, 'danger');
                    }}
                }})
                .catch(function(error) {{
                    hideLoading();
                    showAlert('Network error: ' + error.message, 'danger');
                }});
            }}
            
            // --- Adjust balance modal ---
            // Zero out a refund-driven outstanding balance with one
            // click. Server posts an ADJ| credit equal to the
            // outstanding so the person disappears from the
            // Outstanding Balances list. Full audit trail in the
            // inline Payment History (the new line shows as
            // "Adjustment" with the reason text).
            function pmZeroOutRefund(payerId, orgId, payerName, outstanding, coregCount, coregNames) {{
                var amt = Math.abs(parseFloat(outstanding) || 0);
                if (amt <= 0) return;
                coregCount = parseInt(coregCount || 0);
                coregNames = coregNames || '';
                var confirmMsg;
                if (coregCount > 0) {{
                    confirmMsg = "Zero out this MULTI-PERSON registration?\\n\\n"
                        + "Clicking OK will clear the outstanding balance for ALL of these "
                        + "people (they share a registration that was refunded together):\\n\\n"
                        + "  - " + payerName + "\\n"
                        + "  - " + coregNames.replace(/, /g, "\\n  - ") + "\\n\\n"
                        + "An ADJ|Refund-cleared adjustment is posted per person so each "
                        + "row leaves the Outstanding Balances list. Original transactions "
                        + "remain in payment history for audit.";
                }} else {{
                    confirmMsg = "Zero out " + payerName + "'s outstanding balance of $"
                        + amt.toFixed(2) + "?\\n\\nThis posts an ADJ|Refund-cleared "
                        + "adjustment so they no longer appear here. The original "
                        + "transactions stay in the payment history for audit.";
                }}
                if (!pmAsk(confirmMsg, pmZeroOutRefund, arguments, 'Zero out', true)) return;
                var fd = new FormData();
                fd.append('action', 'zero_out_refund');
                fd.append('pid', payerId);
                fd.append('PaymentOrg', orgId);
                fd.append('amount', amt);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{ showAlert('Bad response', 'danger'); return; }}
                        if (!d.success) {{ showAlert(d.message || 'Failed', 'danger'); return; }}
                        showAlert(d.message || 'Cleared', 'success');
                        setTimeout(function() {{ refreshData(); }}, 700);
                    }})
                    .catch(function(err){{ showAlert('Network error: ' + err.message, 'danger'); }});
            }}

            function openAdjustBalance(payerId, orgId, payerName, currentBalance) {{
                var modal = document.getElementById('adjustModal');
                if (!modal) return;
                document.getElementById('adj-pid').value = payerId;
                document.getElementById('adj-org').value = orgId;
                document.getElementById('adj-payer-info').textContent = payerName;
                document.getElementById('adj-current-balance').textContent =
                    '$' + (parseFloat(currentBalance) || 0).toFixed(2);
                document.getElementById('adj-direction-charge').checked = true;
                document.getElementById('adj-amount').value = '';
                document.getElementById('adj-note').value = '';
                pmAdjustPreview();
                modal.style.display = 'flex';
                setTimeout(function() {{
                    var el = document.getElementById('adj-amount');
                    if (el) el.focus();
                }}, 50);
            }}
            function closeAdjustModal() {{
                var modal = document.getElementById('adjustModal');
                if (modal) modal.style.display = 'none';
            }}
            function pmAdjustPreview() {{
                var amt = parseFloat(document.getElementById('adj-amount').value) || 0;
                var current = parseFloat((document.getElementById('adj-current-balance').textContent || '$0').replace(/[^0-9.-]/g, '')) || 0;
                var dirEl = document.querySelector('input[name="adj-direction"]:checked');
                var dir = dirEl ? dirEl.value : 'charge';
                var newBal = (dir === 'charge') ? (current + amt) : (current - amt);
                var box = document.getElementById('adj-preview');
                if (!box) return;
                if (!amt) {{ box.innerHTML = '<span style="color:#999;">Enter an amount to see the new balance.</span>'; return; }}
                var verb = (dir === 'charge') ? 'Add charge of' : 'Apply credit of';
                box.innerHTML = '<div>' + verb + ' <strong>$' + amt.toFixed(2) + '</strong></div>'
                              + '<div style="color:#666;font-size:12px;">Current: $' + current.toFixed(2)
                              + ' &rarr; <strong style="color:' + (newBal >= 0 ? '#7a5c00' : '#155724') + ';">$' + newBal.toFixed(2) + '</strong></div>';
            }}
            function submitAdjust() {{
                var payerId = document.getElementById('adj-pid').value;
                var orgId   = document.getElementById('adj-org').value;
                var amount  = document.getElementById('adj-amount').value;
                var note    = document.getElementById('adj-note').value;
                var dirEl   = document.querySelector('input[name="adj-direction"]:checked');
                var direction = dirEl ? dirEl.value : 'charge';
                var emailCb = document.getElementById('adj-email-cb');
                var sendEmail = !emailCb || emailCb.checked;
                if (!amount || parseFloat(amount) <= 0) {{ showAlert('Enter an amount greater than zero', 'warning'); return; }}
                if (!note.trim()) {{ showAlert('Please describe the reason for this adjustment', 'warning'); return; }}
                var btn = document.getElementById('adj-submit-btn');
                if (btn) {{ btn.disabled = true; btn.textContent = 'Applying...'; }}
                var fd = new FormData();
                fd.append('action', 'adjust_balance');
                fd.append('pid', payerId);
                fd.append('PaymentOrg', orgId);
                fd.append('direction', direction);
                fd.append('amount', amount);
                fd.append('note', note);
                fd.append('send_email', sendEmail ? 'true' : 'false');
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r) {{ return r.text(); }})
                    .then(function(txt) {{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Apply Adjustment'; }}
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{ showAlert('Bad response from server', 'danger'); return; }}
                        if (!d.success) {{ showAlert(d.message || 'Adjustment failed', 'danger'); return; }}
                        showAlert(d.message || 'Adjustment applied', 'success');
                        closeAdjustModal();
                        // Refresh so balances + breakdowns reflect the change.
                        setTimeout(function() {{ refreshData(); }}, 700);
                    }})
                    .catch(function(err) {{
                        if (btn) {{ btn.disabled = false; btn.textContent = 'Apply Adjustment'; }}
                        showAlert('Network error: ' + err.message, 'danger');
                    }});
            }}
            // Live-preview hooks for direction radios + amount input.
            document.addEventListener('input', function(e) {{
                if (e.target && e.target.id === 'adj-amount') pmAdjustPreview();
            }});
            document.addEventListener('change', function(e) {{
                if (e.target && e.target.name === 'adj-direction') pmAdjustPreview();
            }});

            function recordPayment(payerId, orgId, payerName, amount) {{
                var modal = document.getElementById('paymentModal');
                if (!modal) return;
                
                document.getElementById('modal-pid').value = payerId;
                document.getElementById('modal-org').value = orgId;
                document.getElementById('modal-name').value = payerName;
                document.getElementById('modal-emails').value = '';
                document.getElementById('modal-payer-info').textContent = payerName;
                document.getElementById('modal-amount-due').textContent = pmFmtMoney(amount);
                document.getElementById('PaidAmount').value = amount.toFixed(2);
                if (window.pmPayReset) pmPayReset();
                modal.style.display = 'flex';
            }}
            
            function closePaymentModal() {{
                if (window.pmTermBusy && pmTermBusy()) {{
                    pmNotice('The Terminal is still waiting for the card. Use "Cancel on the Terminal" first, or wait for it to finish.');
                    return;
                }}
                var modal = document.getElementById('paymentModal');
                if (modal) modal.style.display = 'none';
            }}
            
            function submitPayment() {{
                var payerId = document.getElementById('modal-pid').value;
                var orgId = document.getElementById('modal-org').value;
                var payerName = document.getElementById('modal-name').value;
                var paymentTypeEl = document.querySelector('input[name="PaymentType"]:checked');
                var paymentType = paymentTypeEl ? paymentTypeEl.value : 'CHK|';
                var paymentDesc = document.getElementById('PaymentDescription').value;
                var paidAmount = document.getElementById('PaidAmount').value;

                if (paymentType === 'SQR|') {{
                    pmTermStart(payerId, orgId, payerName, paymentDesc, paidAmount);
                    return;
                }}
                if (!paymentDesc || !paidAmount) {{
                    showAlert('Please fill in all required fields', 'warning');
                    return;
                }}
                
                showLoading();
                closePaymentModal();
                
                var formData = new FormData();
                formData.append('action', 'record_payment');
                formData.append('pid', payerId);
                formData.append('PaymentOrg', orgId);
                formData.append('payerName', payerName);
                formData.append('PaymentType', paymentType);
                formData.append('PaymentDescription', paymentDesc);
                formData.append('PaidAmount', paidAmount);
                formData.append('ProgramID', pmCurrentProgram());
                formData.append('cc_emails', '');
                
                fetch(getPyScriptAddress(), {{
                    method: 'POST',
                    body: formData
                }})
                .then(function(response) {{
                    return response.text().then(function(text) {{
                        try {{
                            return JSON.parse(text);
                        }} catch (e) {{
                            throw new Error('Invalid JSON response: ' + text);
                        }}
                    }});
                }})
                .then(function(data) {{
                    hideLoading();
                    if (data.success) {{
                        showAlert('Payment recorded successfully!', 'success');
                        setTimeout(function() {{ refreshData(); }}, 1500);
                    }} else {{
                        showAlert('Error: ' + data.message, 'danger');
                    }}
                }})
                .catch(function(error) {{
                    hideLoading();
                    showAlert('Network error: ' + error.message, 'danger');
                }});
            }}
            
            function viewTransactions(payerId) {{
                showLoading();
                pmGo(window.location.pathname + '?action=transactions&PeopleId=' + payerId);
            }}

            // Inline expand on the Outstanding cell. Shows the chain of
            // charges + payments that produced the current balance,
            // without leaving the page.
            function pmToggleChargeDetails(anchor, peopleId, orgId) {{
                var row = anchor.closest('tr');
                var detailRow = row && row.nextElementSibling;
                var caret = anchor.querySelector('.pm-charge-toggle');
                if (!detailRow || !detailRow.classList.contains('pm-charge-row')) return;
                // Check current computed display state -- not just the
                // inline style, which can be '' once we've toggled and
                // the row inherits its default (table-row).
                var isOpen = window.getComputedStyle(detailRow).display !== 'none';
                if (isOpen) {{
                    detailRow.style.display = 'none';
                    if (caret) caret.style.transform = 'rotate(0deg)';
                    return;
                }}
                detailRow.style.display = 'table-row';
                if (caret) caret.style.transform = 'rotate(90deg)';
                var body = detailRow.querySelector('.pm-charge-body');
                if (!body) return;
                // If we've already loaded for this row, leave the cache
                // alone (toggle just shows/hides).
                if (detailRow.getAttribute('data-loaded') === '1') return;
                body.innerHTML = '<div style="padding:6px 0;color:#999;"><i class="fa fa-spinner fa-spin"></i> Loading charges...</div>';
                var fd = new FormData();
                fd.append('action', 'charge_details');
                fd.append('people_id', peopleId);
                fd.append('org_id', orgId);
                fetch(getPyScriptAddress(), {{ method: 'POST', body: fd }})
                    .then(function(r){{ return r.text(); }})
                    .then(function(txt){{
                        var d; try {{ d = JSON.parse(txt); }} catch(e) {{
                            body.innerHTML = '<div style="color:#a94442;">Bad response from server.</div>';
                            return;
                        }}
                        if (!d.success) {{
                            body.innerHTML = '<div style="color:#a94442;">' + pmEsc(d.message || 'Failed') + '</div>';
                            return;
                        }}
                        var rows = d.charges || [];
                        if (!rows.length) {{
                            body.innerHTML = '<div style="color:#999;">No transactions on file for this involvement.</div>';
                        }} else {{
                            // Server returns chronological so running
                            // balances are correct. Reverse for display
                            // so the newest activity sits at the top --
                            // typical accounting-ledger style.
                            rows.reverse();
                            var html = '<table style="width:100%;font-size:12px;border-collapse:collapse;">';
                            html += '<thead><tr style="text-align:left;color:#666;">';
                            html += '<th style="padding:4px 8px;font-weight:600;">Date</th>';
                            html += '<th style="padding:4px 8px;font-weight:600;">Kind</th>';
                            html += '<th style="padding:4px 8px;font-weight:600;">Note / Description</th>';
                            html += '<th style="padding:4px 8px;font-weight:600;text-align:right;">Charge</th>';
                            html += '<th style="padding:4px 8px;font-weight:600;text-align:right;">Payment</th>';
                            html += '<th style="padding:4px 8px;font-weight:600;text-align:right;">Balance after</th>';
                            html += '</tr></thead><tbody>';
                            for (var i = 0; i < rows.length; i++) {{
                                var r = rows[i];
                                var amt = Math.abs(parseFloat(r.amount) || 0);
                                var bal = parseFloat(r.runningBalance) || 0;
                                var balStr = (bal < 0 ? '-' : '') + pmFmtMoney(bal);
                                var balColor = bal > 0 ? '#7a5c00' : (bal < 0 ? '#3c763d' : '#666');
                                // Refunds get a red pill so they stand out --
                                // staff often miss them and chase a balance
                                // that was actually money returned to the
                                // payer. Other charges = amber, payments =
                                // green.
                                var kindStr = String(r.kind || '');
                                var isRefund = kindStr.indexOf('Refund') >= 0;
                                var kindBg, kindFg;
                                if (isRefund) {{ kindBg = '#f8d7da'; kindFg = '#a8071a'; }}
                                else if (r.isSupporter) {{ kindBg = '#d6e4f5'; kindFg = '#1f4e79'; }}
                                else if (r.isPayment) {{ kindBg = '#d4edda'; kindFg = '#155724'; }}
                                else {{ kindBg = '#fff4ce'; kindFg = '#7a5c00'; }}
                                html += '<tr style="border-top:1px solid #e1e5eb;">';
                                html += '<td style="padding:4px 8px;white-space:nowrap;">' + pmEsc(r.tranDate || '') + '</td>';
                                html += '<td style="padding:4px 8px;"><span style="background:' + kindBg + ';color:' + kindFg + ';padding:1px 6px;border-radius:8px;font-size:11px;font-weight:600;">' + pmEsc(r.kind || '') + '</span></td>';
                                // Description cell -- show the staff note
                                // first (italicized), then the involvement
                                // context underneath in a smaller dim font.
                                // Tooltip carries the raw Message in case
                                // someone needs to see the full string.
                                var noteText = (r.note || '').trim();
                                var descText = (r.description || '').trim();
                                var noteCell = '';
                                if (noteText) noteCell += '<div style="color:#444;font-style:italic;" title="' + pmEsc(r.message || '') + '">' + pmEsc(noteText) + '</div>';
                                if (descText) noteCell += '<div style="font-size:11px;color:#999;margin-top:1px;">' + pmEsc(descText) + '</div>';
                                if (!noteCell) noteCell = '<span style="color:#bbb;">&mdash;</span>';
                                html += '<td style="padding:4px 8px;">' + noteCell + '</td>';
                                html += '<td style="padding:4px 8px;text-align:right;color:#7a5c00;font-weight:600;">' + (r.isPayment ? '' : pmFmtMoney(amt)) + '</td>';
                                html += '<td style="padding:4px 8px;text-align:right;color:#155724;font-weight:600;">' + (r.isPayment ? pmFmtMoney(amt) : '') + '</td>';
                                html += '<td style="padding:4px 8px;text-align:right;font-weight:700;color:' + balColor + ';">' + balStr + '</td>';
                                html += '</tr>';
                            }}
                            html += '</tbody></table>';
                            var ending = parseFloat(d.endingBalance) || 0;
                            html += '<div style="margin-top:6px;font-size:11px;color:#666;font-style:italic;">' + rows.length + ' transaction(s), newest first -- current balance ' + (ending < 0 ? '-' : '') + pmFmtMoney(ending) + '. Positive = the person owes the church; "Balance after" is the running total in chronological order.</div>';
                            body.innerHTML = html;
                        }}
                        detailRow.setAttribute('data-loaded', '1');
                    }})
                    .catch(function(err){{
                        body.innerHTML = '<div style="color:#a94442;">Network error: ' + pmEsc(err.message) + '</div>';
                    }});
            }}
            
            function viewEmails(payerId) {{
                showLoading();
                pmGo(window.location.pathname + '?action=emails&PeopleId=' + payerId);
            }}
            
            function previewEmail(messageId, peopleId) {{
                showLoading();
                pmGo(window.location.pathname + '?action=email_preview&messageId=' + messageId + '&PeopleId=' + peopleId);
            }}
            
            function resendEmail(messageId, peopleId) {{
                if (!pmAsk('Resend this email?', resendEmail, arguments, 'Resend')) {{
                    return;
                }}
                
                showLoading();
                
                var formData = new FormData();
                formData.append('action', 'resend_email');
                formData.append('messageId', messageId);
                formData.append('PeopleId', peopleId);
                
                fetch(getPyScriptAddress(), {{
                    method: 'POST',
                    body: formData
                }})
                .then(function(response) {{
                    return response.text().then(function(text) {{
                        try {{
                            return JSON.parse(text);
                        }} catch (e) {{
                            throw new Error('Invalid JSON response: ' + text);
                        }}
                    }});
                }})
                .then(function(data) {{
                    hideLoading();
                    if (data.success) {{
                        showAlert('Email resent successfully!', 'success');
                    }} else {{
                        showAlert('Error: ' + data.message, 'danger');
                    }}
                }})
                .catch(function(error) {{
                    hideLoading();
                    showAlert('Network error: ' + error.message, 'danger');
                }});
            }}
            </script>
            
            <div class="pm-loading" id="pmLoading">
                <div class="pm-loading-spinner">
                    <div class="pm-spin"></div>
                    <div style="margin-top: 10px;">Working</div>
                </div>
            </div>
            
            <!-- Alert container for messages -->
            <div id="alertContainer" style="position: fixed; top: 20px; right: 20px; z-index: 10001;"></div>

            <!-- Auto-update banner (populated by pmCheckUpdate on load) -->
            <div id="pmUpdateBanner" style="max-width:1200px;margin:8px auto 0;padding:0 14px;"></div>

            <!-- Setup banner (server-rendered; empty when fully configured) -->
            {6}

            <!-- Top bar -->
            <div class="pm-top">
                <div class="pm-brand"><span class="pm-title">Payment Manager</span><span class="pm-ver">v{3}</span></div>
                <nav class="pm-tabs" aria-label="Payment Manager views">
                    <button type="button" data-tab="outstanding" onclick="viewPrograms()" title="What people still owe, by program">Outstanding</button>
                    <button type="button" data-tab="history" onclick="viewHistoryPrograms()" title="Payments in a date range, including paid in full">Payment history</button>
                    <button type="button" data-tab="receipts" onclick="viewReceipts()" title="Find, print or re-send a receipt">Receipts</button>
                </nav>
                <div class="pm-topr">
                    <span id="pmTermChip" class="pm-chip" hidden></span>
                    <button type="button" class="btn btn-ghost" onclick="openHelp()">Help</button>
                    <button type="button" class="btn btn-ghost" onclick="openSettings()"><i class="fa fa-cog"></i> Settings</button>
                </div>
            </div>

            <!-- Square Terminal payments that are paid but not recorded (filled in by the page script) -->
            <div id="pmSqBanner"></div>

            <div id="pmView">{0}</div>

            <!-- In-page confirmation (instead of the browser's pop-ups) -->
            <div id="pmAsk" class="pm-modal" style="z-index:10020;">
                <div class="pm-dialog" role="dialog" aria-modal="true" style="max-width:440px;">
                    <div class="pm-dhead"><h3>Please confirm</h3></div>
                    <div class="pm-dbody">
                        <div class="pm-ask-msg"></div>
                        <div class="pm-field"><input type="text" hidden></div>
                        <div class="pm-dfoot">
                            <button type="button" class="btn btn-secondary" data-no>Cancel</button>
                            <button type="button" class="btn btn-primary" data-ok>OK</button>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Customize-receipt modal -->
            <div id="pmCustomModal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,0.5);z-index:10003;align-items:center;justify-content:center;padding:20px;">
                <div style="background:#fff;border-radius:10px;max-width:1100px;width:100%;max-height:90vh;overflow:hidden;display:flex;flex-direction:column;">
                    <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #eee;padding:14px 22px;">
                        <div>
                            <h3 style="margin:0;color:#1f4e79;font-size:18px;"><i class="fa fa-edit"></i> Customize Receipt</h3>
                            <div style="font-size:12px;color:#666;margin-top:2px;">Payer: <strong id="pmCustomTo">&mdash;</strong></div>
                        </div>
                        <button onclick="pmCustomClose()" style="background:none;border:0;font-size:24px;color:#999;cursor:pointer;">&times;</button>
                    </div>
                    <div style="padding:14px 22px 4px;border-bottom:1px solid #eee;">
                        <div style="display:flex;gap:12px;margin-bottom:8px;align-items:flex-end;">
                            <div style="flex:1;">
                                <label style="display:block;font-size:12px;color:#666;font-weight:600;margin-bottom:3px;">Send to <span id="pmCustomToHint" style="font-weight:400;color:#999;">(defaults to email on file)</span></label>
                                <input type="email" id="pmCustomToEmail" placeholder="recipient@example.com" style="width:100%;padding:6px 8px;border:1px solid #ccc;border-radius:4px;font-size:13px;">
                            </div>
                            <button type="button" onclick="pmCustomResetEmail()" class="btn btn-sm" style="font-size:11px;padding:5px 10px;height:fit-content;">Use email on file</button>
                        </div>
                        <label style="display:block;font-size:12px;color:#666;font-weight:600;margin-bottom:3px;">Subject</label>
                        <input type="text" id="pmCustomSubject" style="width:100%;padding:6px 8px;border:1px solid #ccc;border-radius:4px;font-size:13px;">
                    </div>
                    <div style="display:flex;gap:14px;padding:14px 22px;flex:1;overflow:hidden;">
                        <div style="flex:1;display:flex;flex-direction:column;min-width:0;">
                            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                                <label style="font-size:12px;color:#666;font-weight:600;">Personal Note (optional)</label>
                                <span style="font-size:11px;color:#999;">Plain text &mdash; appears above the receipt</span>
                            </div>
                            <textarea id="pmCustomNote" oninput="pmCustomRefreshPreview()" placeholder="Add a note here -- e.g., 'Thank you for your generous gift to summer camp!' Leave blank to send the standard receipt." style="flex:1;width:100%;min-height:380px;font-family:Segoe UI,Tahoma,sans-serif;font-size:13px;padding:10px;border:1px solid #ccc;border-radius:4px;resize:vertical;line-height:1.4;"></textarea>
                            <div style="font-size:11px;color:#999;margin-top:4px;font-style:italic;">Tip: blank lines become paragraph breaks. The receipt below stays the same; your note is added above it.</div>
                        </div>
                        <div style="flex:1;display:flex;flex-direction:column;min-width:0;">
                            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                                <label style="font-size:12px;color:#666;font-weight:600;">Preview</label>
                                <span style="font-size:11px;color:#999;">Live as you type</span>
                            </div>
                            <div id="pmCustomPreview" style="flex:1;border:1px solid #ccc;border-radius:4px;padding:14px;overflow:auto;background:#fff;font-family:Segoe UI,Tahoma,sans-serif;font-size:13px;"></div>
                        </div>
                    </div>
                    <div style="display:flex;justify-content:flex-end;gap:8px;padding:12px 22px;border-top:1px solid #eee;background:#f8f9fa;">
                        <button onclick="pmCustomClose()" class="btn btn-secondary">Cancel</button>
                        <button onclick="pmCustomPrint()" class="btn"><i class="fa fa-print"></i> Print Edited</button>
                        <button id="pmCustomSendBtn" onclick="pmCustomSend()" class="btn btn-primary"><i class="fa fa-paper-plane"></i> Send Customized Receipt</button>
                    </div>
                </div>
            </div>

            <!-- Settings modal -->
            <div id="pmSettingsModal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,0.5);z-index:10002;align-items:center;justify-content:center;padding:20px;">
                <div style="background:#fff;border-radius:10px;max-width:820px;width:100%;max-height:88vh;overflow-y:auto;padding:18px 22px;">
                    <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #eee;padding-bottom:10px;margin-bottom:14px;">
                        <h3 style="margin:0;color:#1f4e79;">&#9881; Payment Manager Settings</h3>
                        <button onclick="closeSettings()" style="background:none;border:0;font-size:24px;color:#999;cursor:pointer;">&times;</button>
                    </div>
                    <div class="pm-tabs" style="margin-bottom:16px;display:inline-flex;">
                        <button type="button" data-set="email" class="on" onclick="pmSetTab('email')">Emails and receipts</button>
                        <button type="button" data-set="square" onclick="pmSetTab('square')">Square Terminal</button>
                    </div>
                    <div id="pmSetEmail" style="font-size:13px;color:#333;">
                        <div style="font-weight:700;color:#1f4e79;margin-bottom:6px;">Default Email Sender</div>
                        <p style="color:#666;font-size:12px;margin:0 0 8px;">Used for every program unless an override below matches. Replaces the old hardcoded values.</p>
                        <div style="display:grid;grid-template-columns:1fr 2fr;gap:6px 12px;margin-bottom:14px;">
                            <label>Sender PeopleId</label><input type="text" id="pmSetSenderId" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>From Email</label><input type="text" id="pmSetSenderEmail" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>From Name (Alias)</label><input type="text" id="pmSetSenderAlias" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>Email Title</label><input type="text" id="pmSetSenderTitle" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>Reply Phone</label><input type="text" id="pmSetSenderPhone" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                        </div>

                        <div style="font-weight:700;color:#1f4e79;margin-bottom:6px;">Email Templates</div>
                        <p style="color:#666;font-size:12px;margin:0 0 8px;">HTML Content names. Falls back to built-in defaults if the named template doesn't exist.</p>
                        <div style="display:grid;grid-template-columns:1fr 2fr;gap:6px 12px;margin-bottom:14px;">
                            <label>Payment Confirmation</label><input type="text" id="pmSetTplConfirm" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>Payment Notification</label><input type="text" id="pmSetTplNotify" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                            <label>Subject Prefix</label><input type="text" id="pmSetSubjectPrefix" style="padding:5px 8px;border:1px solid #ccc;border-radius:4px;">
                        </div>

                        <div style="font-weight:700;color:#1f4e79;margin:18px 0 6px;">Email Template Bodies</div>
                        <p style="color:#666;font-size:12px;margin:0 0 8px;">The editors below are pre-filled with a sensible default as a starter. Edit the HTML, then click <strong>Save</strong> to write it to TouchPoint's HTML Content under the names configured above. <strong>Reset</strong> reloads the built-in default into the editor. <strong>Preview</strong> opens a popup with sample merge values.</p>
                        <details style="margin:0 0 10px;background:#f6f8fa;border:1px solid #e0e0e0;border-radius:6px;padding:8px 12px;font-size:12px;">
                            <summary style="cursor:pointer;font-weight:600;color:#1f4e79;">Merge fields you can use</summary>
                            <table style="width:100%;margin-top:8px;border-collapse:collapse;">
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{name}}</code></td><td>Payer's name</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{chargeNotes}}</code></td><td>Payment details (type, amount, date) &mdash; includes the involvement + registered names</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{orgName}}</code></td><td>Involvement name (separately, in case you want it on its own line)</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{registrants}}</code></td><td>Comma-separated list of who was registered</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{note}}</code></td><td>Staff note attached to the payment (the text after the CHK| / CSH| / FEE| / ADJ| prefix)</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{previousDue}}</code></td><td>Previous balance</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{totalDue}}</code></td><td>Total now due (notification template)</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{newTotalDue}}</code></td><td>New balance after payment (confirmation template)</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{paylink}}</code></td><td>Payment link URL (notification template)</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{sender_alias}}</code></td><td>Sender display name</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{sender_phone}}</code></td><td>Sender phone</td></tr>
                                <tr><td style="padding:2px 8px 2px 0;white-space:nowrap;"><code>{{sender_email}}</code></td><td>Sender email</td></tr>
                            </table>
                        </details>

                        <div style="margin-bottom:12px;">
                            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                                <label style="font-weight:600;color:#1f4e79;">Payment Confirmation <span id="pmTplConfirmName" style="font-weight:400;color:#666;font-family:monospace;font-size:11px;"></span> <span id="pmTplConfirmBadge" style="font-weight:400;color:#999;font-size:11px;font-style:italic;"></span></label>
                                <div>
                                    <button class="btn btn-sm" onclick="pmPreviewTemplate('confirmation')" style="font-size:11px;padding:3px 10px;">Preview</button>
                                    <button class="btn btn-sm" onclick="pmResetTemplate('confirmation')" style="font-size:11px;padding:3px 10px;">Reset</button>
                                    <button class="btn btn-sm btn-primary" onclick="pmSaveTemplate('confirmation')" style="font-size:11px;padding:3px 10px;">Save</button>
                                </div>
                            </div>
                            <textarea id="pmTplConfirmBody" rows="8" style="width:100%;font-family:Menlo,Consolas,monospace;font-size:12px;padding:8px;border:1px solid #ccc;border-radius:4px;"></textarea>
                            <p style="font-size:11px;color:#666;margin:4px 0 0;font-style:italic;">Sent after a check / cash payment is recorded. Also used by the Receipts tab for duplicate reprints.</p>
                        </div>

                        <div style="margin-bottom:18px;">
                            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                                <label style="font-weight:600;color:#1f4e79;">Payment Notification <span id="pmTplNotifyName" style="font-weight:400;color:#666;font-family:monospace;font-size:11px;"></span> <span id="pmTplNotifyBadge" style="font-weight:400;color:#999;font-size:11px;font-style:italic;"></span></label>
                                <div>
                                    <button class="btn btn-sm" onclick="pmPreviewTemplate('notification')" style="font-size:11px;padding:3px 10px;">Preview</button>
                                    <button class="btn btn-sm" onclick="pmResetTemplate('notification')" style="font-size:11px;padding:3px 10px;">Reset</button>
                                    <button class="btn btn-sm btn-primary" onclick="pmSaveTemplate('notification')" style="font-size:11px;padding:3px 10px;">Save</button>
                                </div>
                            </div>
                            <textarea id="pmTplNotifyBody" rows="8" style="width:100%;font-family:Menlo,Consolas,monospace;font-size:12px;padding:8px;border:1px solid #ccc;border-radius:4px;"></textarea>
                            <p style="font-size:11px;color:#666;margin:4px 0 0;font-style:italic;">Sent when a payment link is generated for someone. Recipient gets a link to pay online.</p>
                        </div>

                        <div style="font-weight:700;color:#1f4e79;margin-bottom:6px;display:flex;justify-content:space-between;align-items:center;">
                            <span>Per-Program Sender Overrides</span>
                            <button onclick="pmAddSender()" class="btn btn-sm btn-primary" style="font-size:11px;padding:3px 10px;">+ Add Override</button>
                        </div>
                        <p style="color:#666;font-size:12px;margin:0 0 8px;">Optional. When set, payments from this program use these sender values instead of the Default above.</p>
                        <table class="pm-table" style="font-size:12px;">
                            <thead><tr><th>Program ID</th><th>Sender ID</th><th>From Email</th><th>Alias</th><th>Title</th><th></th></tr></thead>
                            <tbody id="pmSendersTbody"></tbody>
                        </table>

                    </div>
                    <div id="pmSetSquare" class="pm-sqtab" hidden>
                        <p class="pm-help" style="margin:0 0 4px;font-size:13px;">Take card payments at the desk on a Square Terminal. When it is set up, Record payment offers <b>Card on Square Terminal</b>, the amount goes to the Terminal, and the payment is recorded here (with the receipt emailed) once Square says it is paid. Everything on this tab saves as you go.</p>
                        <div id="pmSqSettings"></div>
                        <div class="pm-guide">
                            <h5 class="pm-sqh" id="pmGuideHead">Step by step</h5>
                            <details data-guide="token">
                                <summary>Get the Square access token</summary>
                                <ol>
                                    <li>On a computer, go to <b>developer.squareup.com</b> and sign in with the church&rsquo;s Square account (an owner or admin login).</li>
                                    <li>Open <b>Applications</b>. If there is no app yet, press <b>+</b> and name it something like <i>TouchPoint Payment Manager</i>. Payment Manager does not need anything else from the app.</li>
                                    <li>Open the app and switch the toggle at the top from <b>Sandbox</b> to <b>Production</b>.</li>
                                    <li>Choose <b>Credentials</b>. Next to <b>Production Access token</b>, press <b>Show</b> and copy the whole token.</li>
                                    <li>Paste it in <b>1. Connect to Square</b> above and press <b>Save token</b>. Payment Manager checks it with Square before saving it.</li>
                                </ol>
                                <p>The token can take payments and see your Square account, so treat it like a password: do not email it or paste it anywhere else. It is stored in TouchPoint&rsquo;s settings as SquareAccessToken (TPxi Square Finance uses the same one) and is never shown again. If it is ever exposed, replace it on that same Credentials page and paste the new one here. A Sandbox token does not work here; Square&rsquo;s Sandbox cannot use a real Terminal.</p>
                            </details>
                            <details data-guide="locations">
                                <summary>Choose which Square location each program uses</summary>
                                <ol>
                                    <li>In <b>2. Which Square location each program uses</b>, set the <b>Default location</b>. Programs left on <i>Use the default</i> send card payments there. Choose <i>No card payments</i> if programs should not take cards unless you list them.</li>
                                    <li>For each program that uses a different location, pick it in the list. Use <i>No card payments</i> to turn cards off for a program.</li>
                                    <li>Press <b>Save locations</b>.</li>
                                </ol>
                                <p>The payment lands in the Square location of the Terminal that takes it, so Record payment only offers Terminals at that program&rsquo;s location. A program comes from an involvement&rsquo;s main division, the same way the Outstanding view groups it. If you add a location in Square, press <b>Refresh the list from Square</b>.</p>
                            </details>
                            <details data-guide="items">
                                <summary>Ring payments up as Square items (optional)</summary>
                                <p style="margin-top:12px;">A card payment can be rung up as one of your Square items, such as <i>Fall Retreat</i>. Square&rsquo;s sales reports then show what it was for, and TPxi Square Finance can use the item&rsquo;s account (its SKU). Without an item, Square shows a custom amount and Square Finance uses the location&rsquo;s account.</p>
                                <ol>
                                    <li>In Square, create the items you want, with a <b>variable price</b> (the amount comes from Payment Manager). An item with a set price only works for that exact amount.</li>
                                    <li>In <b>3. Square items</b>, choose what happens when an involvement has no item: <i>stop and say an item is needed</i>, <i>use a default item</i>, or <i>send it with no item</i>.</li>
                                    <li>Give involvements their items: find the involvement, find the item, press <b>Save item</b>. An admin can also pick one right in Record payment when it asks.</li>
                                </ol>
                            </details>
                            <details data-guide="terminal">
                                <summary>Get the Square Terminal ready and pair it</summary>
                                <ol>
                                    <li>Turn the Terminal on and connect it to Wi&#8209;Fi.</li>
                                    <li>Update it: on the sign-in screen tap <b>Change Settings</b>, then <b>General</b>, then <b>About Terminal</b>, and install any updates.</li>
                                    <li>Get it to its <b>sign-in screen</b> (the one with a <b>Device Code</b> button). If it is already there, go on to step 4. If it is signed in, how you sign it out depends on how it was signed in. To tell: open its menu (tap <b>&#8801; More</b>, or swipe in from the top-left corner), then <b>Settings</b>, then <b>Account</b>.
                                        <ul>
                                            <li><b>The login is grayed out and there is no Sign out</b> (signed in with a device code from the Square Dashboard; usual for a shared Terminal): on a computer, open the <b>Square Dashboard</b>, then <b>Settings</b>, <b>Device management</b>, <b>Device codes</b>. Select the code this Terminal uses, press <b>Reset</b>, and press <b>Reset</b> again to confirm. The Terminal signs out and returns to its sign-in screen. Resetting gives that Dashboard code a new value; use the new one if you ever sign it back in as a regular register.</li>
                                            <li><b>There is a Sign out</b> (signed in with a person&rsquo;s Square login): tap <b>Sign out</b>.</li>
                                            <li><b>It shows &ldquo;Powered by Square&rdquo;</b> (connected to Square Point of Sale on a phone or iPad): in that app, tap <b>&#8801; More</b>, <b>Settings</b>, <b>Hardware</b>, <b>Square Terminal</b>, <b>Disconnect from this device</b>.</li>
                                        </ul>
                                    </li>
                                    <li>Here, in <b>4. Terminals</b>, pick the Terminal&rsquo;s location, give it a name people will recognize (like <i>Front desk</i>), and press <b>Get a pairing code</b>.</li>
                                    <li>On the Terminal&rsquo;s sign-in screen, tap <b>Device Code</b> and enter the code within 5 minutes. Use the code from Payment Manager, not one from the Square Dashboard; Dashboard codes do not work for this. (A Terminal can only be signed in one way at a time, which is why step 3 comes first.)</li>
                                    <li>The Terminal shows its Ready screen. Keep this window open; within a few seconds it says the Terminal is paired.</li>
                                </ol>
                                <p>Each computer can remember its own Terminal: in <b>4. Terminals</b>, set <b>This computer uses</b>. Record payment then starts on that Terminal. It is kept in this browser only, so set it once at each desk.</p>
                                <p>While it is paired with Payment Manager, the Terminal takes payments sent from here, not as a regular Square register. <b>To use it as a regular register again:</b> remove it under <b>4. Terminals</b>, sign it out on the Terminal (its menu, then <b>Settings</b>; <b>Sign out</b> may be under <b>Account</b>), then sign in with the Dashboard device code (the new one, if you reset it) or a Square login. <b>To pair it with Payment Manager again later:</b> sign it out the same way and get a new pairing code here. The guide is written for the Square Terminal (the handheld reader with a built-in receipt printer).</p>
                            </details>
                            <details data-guide="payment">
                                <summary>Take a card payment</summary>
                                <ol>
                                    <li>Find the person under Outstanding and press <b>Record Payment</b>.</li>
                                    <li>Choose <b>Card on Square Terminal</b>. The Terminals at that program&rsquo;s location are listed, starting with this computer&rsquo;s. The window also shows which Square item it will be rung up as.</li>
                                    <li>Check the amount, add a note if you like, and press <b>Send to the Terminal</b>.</li>
                                    <li>The person taps, inserts or swipes their card on the Terminal. The window follows along.</li>
                                    <li>When it says <b>Paid and recorded</b>, it is on their balance and the receipt email is on its way. Press <b>Done</b>.</li>
                                </ol>
                            </details>
                            <details data-guide="trouble">
                                <summary>If something goes wrong</summary>
                                <ul>
                                    <li><b>Changed your mind before they paid:</b> press <b>Cancel on the Terminal</b>. If the card was already tapped, the payment is still recorded.</li>
                                    <li><b>Nobody paid:</b> after 5 minutes the Terminal stops waiting and nothing is recorded.</li>
                                    <li><b>The page was closed while they paid:</b> the payment shows at the top of Payment Manager as <b>paid but not recorded</b>. Press <b>Record now</b>. A Square payment can never be recorded twice.</li>
                                    <li><b>The pairing code expired:</b> press <b>Get a pairing code</b> again.</li>
                                    <li><b>The program has no Terminal:</b> pair one at that program&rsquo;s location, or change the program&rsquo;s location above.</li>
                                    <li><b>A refund:</b> refund it in the Square Dashboard, then use <b>Adjust</b> in Payment Manager to put the amount back on their balance. Square refunds do not change TouchPoint.</li>
                                    <li><b>Square refused the access token:</b> it was replaced or revoked. Get the current one (first step above) and save it again.</li>
                                    <li><b>&ldquo;Square rang up the item as a different amount&rdquo;:</b> the item has a set price or a tax. Give it a variable price in Square, or pick a different item.</li>
                                    <li><b>&ldquo;This involvement needs a Square item&rdquo;:</b> pick one (admins can do it right in Record payment), or change the rule in <b>3. Square items</b>.</li>
                                </ul>
                            </details>
                        </div>
                    </div>
                    <div id="pmSetFootEmail" style="display:flex;justify-content:flex-end;gap:8px;margin-top:18px;padding-top:12px;border-top:1px solid #eee;">
                        <button onclick="closeSettings()" class="btn btn-secondary">Cancel</button>
                        <button onclick="pmSaveSettings()" class="btn btn-primary">Save Settings</button>
                    </div>
                    <div id="pmSetFootSq" style="display:none;justify-content:flex-end;gap:8px;margin-top:18px;padding-top:12px;border-top:1px solid #eee;">
                        <button onclick="closeSettings()" class="btn btn-primary">Close</button>
                    </div>
                </div>
            </div>

            <!-- Help modal -->
            <div id="pmHelpModal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,0.5);z-index:10002;align-items:center;justify-content:center;padding:20px;">
                <div style="background:#fff;border-radius:10px;max-width:720px;width:100%;max-height:88vh;overflow-y:auto;padding:18px 22px;">
                    <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #eee;padding-bottom:10px;margin-bottom:14px;">
                        <h3 style="margin:0;color:#1f4e79;">Payment Manager Help</h3>
                        <button onclick="closeHelp()" style="background:none;border:0;font-size:24px;color:#999;cursor:pointer;">&times;</button>
                    </div>
                    <div style="font-size:13.5px;color:#1f2937;line-height:1.55;">
                        <h4 style="margin:12px 0 4px;">Outstanding</h4>
                        <p>Who still owes, by program. Click a program to see its involvements, then click an involvement to see each person. From a person you can email or text them a pay link, record a payment, adjust the balance, or see their history. Click the amount to see every charge and payment behind it.</p>
                        <h4 style="margin:12px 0 4px;">Record a payment</h4>
                        <p><b>Check</b> and <b>Cash</b> are recorded right away and the person is emailed a receipt. <b>Card on Square Terminal</b> (when it is set up) sends the amount to the Terminal you pick. The window shows when the card is tapped; once Square says it is paid, the payment is recorded and the receipt is emailed. If you cancel, or nobody pays within 5 minutes, nothing is recorded.</p>
                        <p>If the page is closed while someone is paying, the payment shows at the top of Payment Manager as <b>paid but not recorded</b>, with a Record now button. A Square payment can never be recorded twice.</p>
                        <h4 style="margin:12px 0 4px;">Payment history and Receipts</h4>
                        <p>Payment history works like Outstanding for a date range, including people who are paid in full. Receipts finds past payments so you can print one or email a duplicate.</p>
                        <h4 style="margin:12px 0 4px;">Settings</h4>
                        <p><b>Emails and receipts</b>: who receipts come from and the email templates. <b>Square Terminal</b>: connecting to Square, which Square location each program&rsquo;s card payments go to, and pairing Terminals, with step-by-step instructions on that tab. Only FinanceAdmin or Admin can change them.</p>
                        <h4 style="margin:12px 0 4px;">Who can use it</h4>
                        <p>People with the Finance, FinanceAdmin, ManageTransactions or Admin role.</p>
                    </div>
                    <div style="display:flex;justify-content:flex-end;margin-top:18px;padding-top:12px;border-top:1px solid #eee;">
                        <button onclick="closeHelp()" class="btn btn-primary">Got it</button>
                    </div>
                </div>
            </div>
            
            <!-- Payment Modal -->
            <div id="paymentModal" class="pm-modal">
                <div class="pm-dialog" role="dialog" aria-modal="true" aria-labelledby="pmPayTitle">
                    <div class="pm-dhead">
                        <h3 id="pmPayTitle">Record a payment</h3>
                        <button type="button" class="pm-x" onclick="closePaymentModal()" aria-label="Close">&times;</button>
                    </div>
                    <div id="paymentForm" class="pm-dbody">
                        <input type="hidden" id="modal-pid">
                        <input type="hidden" id="modal-org">
                        <input type="hidden" id="modal-name">
                        <input type="hidden" id="modal-emails">
                        <div id="pmPayForm">
                            <div class="pm-payer">
                                <div id="modal-payer-info" class="pm-payer-name"></div>
                                <div class="pm-payer-due">Owes <span id="modal-amount-due"></span></div>
                            </div>
                            <div class="pm-field">
                                <span class="pm-lbl">How are they paying?</span>
                                <div class="pm-seg" id="pmPaySeg">
                                    <label><input type="radio" name="PaymentType" value="CHK|" checked><span>Check</span></label>
                                    <label><input type="radio" name="PaymentType" value="CSH|"><span>Cash</span></label>
                                    <label id="pmPayCardOpt" hidden><input type="radio" name="PaymentType" value="SQR|"><span>Card on Square Terminal</span></label>
                                </div>
                            </div>
                            <div class="pm-field" id="pmTermRow" hidden>
                                <label class="pm-lbl" for="pmTermDevice">Terminal</label>
                                <select id="pmTermDevice"></select>
                                <div class="pm-help" id="pmTermWhere"></div>
                                <div class="pm-help" id="pmItemLine"></div>
                                <div id="pmItemPick" hidden></div>
                            </div>
                            <div class="pm-field">
                                <label class="pm-lbl" for="PaidAmount">Amount</label>
                                <div class="pm-money"><span>$</span><input type="number" id="PaidAmount" step="0.01" min="0" inputmode="decimal" required></div>
                            </div>
                            <div class="pm-field">
                                <label class="pm-lbl" for="PaymentDescription" id="pmDescLbl">Check number or note</label>
                                <input type="text" id="PaymentDescription" maxlength="200" required>
                                <div class="pm-help" id="pmCardHelp" hidden>The amount goes to the Terminal. It is recorded here, with the receipt emailed, only after Square says it is paid.</div>
                            </div>
                            <div class="pm-dfoot">
                                <button type="button" onclick="closePaymentModal()" class="btn btn-secondary">Cancel</button>
                                <button type="button" id="pmPaySubmit" onclick="submitPayment()" class="btn btn-primary">Record payment</button>
                            </div>
                        </div>
                        <div id="pmTermWait" class="pm-term" hidden>
                            <div class="pm-term-amt" id="pmTermAmt"></div>
                            <div class="pm-term-who" id="pmTermWho"></div>
                            <div class="pm-term-state" id="pmTermState"></div>
                            <div class="pm-term-hint" id="pmTermHint"></div>
                            <div class="pm-dfoot" style="justify-content:center;">
                                <button type="button" id="pmTermCancel" class="btn btn-secondary" onclick="pmTermCancel()">Cancel on the Terminal</button>
                                <button type="button" id="pmTermAgain" class="btn btn-secondary" onclick="pmTermAgain()" hidden>Back</button>
                                <button type="button" id="pmTermDone" class="btn btn-primary" onclick="pmTermDone()" hidden>Done</button>
                            </div>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Adjust balance modal -->
            <div id="adjustModal" style="display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.5);z-index:10001;align-items:center;justify-content:center;">
                <div style="background:#fff;padding:24px;border-radius:8px;max-width:480px;width:90%;">
                    <div style="display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #eee;padding-bottom:10px;margin-bottom:16px;">
                        <h3 style="margin:0;color:#1f4e79;font-size:18px;"><i class="fa fa-pencil"></i> Adjust Balance</h3>
                        <button type="button" onclick="closeAdjustModal()" style="background:none;border:0;font-size:24px;color:#999;cursor:pointer;">&times;</button>
                    </div>
                    <input type="hidden" id="adj-pid">
                    <input type="hidden" id="adj-org">
                    <div style="margin-bottom:12px;">
                        <label style="color:#666;font-size:12px;">Payer</label>
                        <div id="adj-payer-info" style="font-weight:700;font-size:14px;"></div>
                    </div>
                    <div style="margin-bottom:14px;">
                        <label style="color:#666;font-size:12px;">Current Balance</label>
                        <div id="adj-current-balance" style="color:#7a5c00;font-weight:700;font-size:16px;"></div>
                    </div>
                    <div style="margin-bottom:14px;">
                        <label style="color:#666;font-size:12px;font-weight:600;display:block;margin-bottom:6px;">Adjustment type</label>
                        <label style="display:flex;align-items:center;gap:8px;padding:6px 10px;border:1px solid #ddd;border-radius:4px;margin-bottom:6px;cursor:pointer;">
                            <input type="radio" name="adj-direction" id="adj-direction-charge" value="charge" checked>
                            <span><strong>Add charge</strong> <span style="color:#666;font-size:12px;">&mdash; increases what they owe</span></span>
                        </label>
                        <label style="display:flex;align-items:center;gap:8px;padding:6px 10px;border:1px solid #ddd;border-radius:4px;cursor:pointer;">
                            <input type="radio" name="adj-direction" id="adj-direction-credit" value="credit">
                            <span><strong>Apply credit</strong> <span style="color:#666;font-size:12px;">&mdash; reduces what they owe</span></span>
                        </label>
                    </div>
                    <div style="margin-bottom:14px;">
                        <label for="adj-amount" style="color:#666;font-size:12px;font-weight:600;">Amount (positive)</label>
                        <input type="number" id="adj-amount" min="0.01" step="0.01" placeholder="0.00" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;font-size:14px;">
                    </div>
                    <div style="margin-bottom:14px;">
                        <label for="adj-note" style="color:#666;font-size:12px;font-weight:600;">Reason / description</label>
                        <input type="text" id="adj-note" placeholder="e.g., Scholarship approved by Pastor; partial refund; etc." style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;font-size:13px;">
                        <div style="font-size:11px;color:#999;margin-top:3px;font-style:italic;">Saved as ADJ|&lt;reason&gt; on the transaction.</div>
                    </div>
                    <div id="adj-preview" style="background:#f8f9fa;border:1px solid #e1e5eb;border-radius:6px;padding:10px 14px;margin-bottom:14px;font-size:13px;"></div>
                    <label style="display:flex;align-items:center;gap:8px;font-size:13px;color:#444;margin-bottom:14px;cursor:pointer;padding:8px 10px;background:#eef5fb;border:1px solid #cfe3ff;border-radius:6px;">
                        <input type="checkbox" id="adj-email-cb" checked>
                        <span><strong>Email the payer</strong> about this adjustment <span style="color:#666;font-size:11px;">&mdash; includes the reason, new balance, and a pay link if a balance remains</span></span>
                    </label>
                    <div style="text-align:right;">
                        <button type="button" onclick="closeAdjustModal()" class="btn btn-secondary">Cancel</button>
                        <button type="button" id="adj-submit-btn" onclick="submitAdjust()" class="btn btn-primary" style="margin-left:10px;">Apply Adjustment</button>
                    </div>
                </div>
            </div>

            <script>
            // Setup page functionality after DOM is loaded
            document.addEventListener('DOMContentLoaded', function() {{
                // Setup modal functionality
                var paymentModal = document.getElementById('paymentModal');
                if (paymentModal) {{
                    paymentModal.addEventListener('click', function(e) {{
                        if (e.target === this) {{
                            closePaymentModal();
                        }}
                    }});
                }}
                
                // Setup form submission
                var paymentForm = document.getElementById('paymentForm');
                if (paymentForm) {{
                    paymentForm.addEventListener('keypress', function(e) {{
                        if (e.key === 'Enter') {{
                            e.preventDefault();
                            submitPayment();
                        }}
                    }});
                }}
                
                hideLoading();
            }});
            </script>
            """.format(content, self.program_id, PAYMENT_LINK_DESCRIPTION, APP_VERSION, DC_SCRIPT_ID, DC_API_BASE, self._build_setup_banner_html()) + PM_JS + '</div>'
            
        def render(self):
            """Main render method - determines which view to show and handles POST requests"""
            # Roles first, before anything is read or changed (see PM_USE_ROLES)
            req_action = str(getattr(model.Data, 'action', '') or '')
            if not pm_has_role(PM_USE_ROLES):
                msg = 'You need the Finance, FinanceAdmin or ManageTransactions role to use Payment Manager.'
                if req_action and req_action not in ('programs', 'divisions', 'payers', 'history_programs',
                                                     'history_divisions', 'history_payers', 'emails',
                                                     'email_preview', 'transactions', 'receipts'):
                    return json.dumps({'success': False, 'message': msg})
                return pm_denied_page(msg)
            if req_action in PM_REFUND_ACTIONS and not pm_has_role(PM_REFUND_ROLES):
                return json.dumps({'success': False,
                                   'message': 'Only Finance, FinanceAdmin or Admin can refund card payments.'})
            if req_action in PM_ADMIN_ACTIONS and not pm_has_role(PM_ADMIN_ROLES):
                return json.dumps({'success': False,
                                   'message': 'Only FinanceAdmin or Admin can change settings, templates or install updates.'})
            try:
                # Handle POST requests (AJAX actions)
                if hasattr(model.Data, 'action'):
                    action = str(model.Data.action)
                    
                    # Check if this is a POST request for AJAX actions
                    POST_ACTIONS = [
                        'send_payment_link', 'record_payment', 'resend_email',
                        'find_receipts', 'reprint_receipt', 'send_custom_receipt',
                        'charge_details', 'adjust_balance', 'zero_out_refund',
                        'load_settings', 'save_settings',
                        'save_template', 'reset_template',
                        'apply_update',
                        'sq_config', 'sq_check', 'sq_save_token', 'sq_locations', 'sq_save_mapping', 'sq_terminals_for',
                        'sq_items', 'sq_orgs', 'sq_item_map', 'sq_item_rule',
                        'sq_pair_start', 'sq_pair_check', 'sq_pair_cancel', 'sq_remove_device',
                        'sq_checkout_start', 'sq_checkout_status', 'sq_checkout_cancel', 'sq_unrecorded',
                        'sq_refund_info', 'sq_refund', 'sq_refund_record',
                    ]
                    if action in POST_ACTIONS:
                        if action == 'send_payment_link':     return self.process_payment_link()
                        if action == 'record_payment':        return self.process_payment_record()
                        if action == 'resend_email':          return self.process_resend_email()
                        if action == 'find_receipts':         return self.process_find_receipts()
                        if action == 'reprint_receipt':       return self.process_reprint_receipt()
                        if action == 'send_custom_receipt':   return self.process_send_custom_receipt()
                        if action == 'charge_details':        return self.process_charge_details()
                        if action == 'adjust_balance':        return self.process_adjust_balance()
                        if action == 'zero_out_refund':       return self.process_zero_out_refund()
                        if action == 'load_settings':         return self.process_load_settings()
                        if action == 'save_settings':         return self.process_save_settings()
                        if action == 'save_template':         return self.process_save_template()
                        if action == 'reset_template':        return self.process_reset_template()
                        if action == 'apply_update':          return self.process_apply_update()
                        if action == 'sq_config':             return self.process_sq_config()
                        if action == 'sq_save_token':         return self.process_sq_save_token()
                        if action == 'sq_locations':          return self.process_sq_locations()
                        if action == 'sq_save_mapping':       return self.process_sq_save_mapping()
                        if action == 'sq_terminals_for':      return self.process_sq_terminals_for()
                        if action == 'sq_check':              return self.process_sq_check()
                        if action == 'sq_items':              return self.process_sq_items()
                        if action == 'sq_orgs':               return self.process_sq_orgs()
                        if action == 'sq_item_map':           return self.process_sq_item_map()
                        if action == 'sq_item_rule':          return self.process_sq_item_rule()
                        if action == 'sq_pair_start':         return self.process_sq_pair_start()
                        if action == 'sq_pair_check':         return self.process_sq_pair_check()
                        if action == 'sq_pair_cancel':        return self.process_sq_pair_cancel()
                        if action == 'sq_remove_device':      return self.process_sq_remove_device()
                        if action == 'sq_checkout_start':     return self.process_sq_checkout_start()
                        if action == 'sq_checkout_status':    return self.process_sq_checkout_status()
                        if action == 'sq_checkout_cancel':    return self.process_sq_checkout_cancel()
                        if action == 'sq_unrecorded':         return self.process_sq_unrecorded()
                        if action == 'sq_refund_info':        return self.process_sq_refund_info()
                        if action == 'sq_refund':             return self.process_sq_refund()
                        if action == 'sq_refund_record':      return self.process_sq_refund_record()
                
                # Handle GET requests (page views)
                content = ""
                
                # v2.6: read date range from query string for History
                # mode. Empty strings get defaulted later inside the
                # render methods.
                date_from = str(getattr(model.Data, 'from', '') or '').strip()
                date_to   = str(getattr(model.Data, 'to', '') or '').strip()
                if self.current_action == 'divisions':
                    program_id = str(getattr(model.Data, 'ProgramID', self.program_id))
                    content = self.render_divisions_view(program_id)
                elif self.current_action == 'payers':
                    org_id = getattr(model.Data, 'OrganizationId', None)
                    program_id = getattr(model.Data, 'ProgramID', None)
                    unassigned = str(getattr(model.Data, 'unassigned', '') or '').lower() in ('1', 'true', 'yes')
                    if org_id:
                        org_id = str(org_id)
                    if program_id:
                        program_id = str(program_id)
                    content = self.render_payers_view(org_id, program_id, unassigned=unassigned)
                # v2.6: Payment History mirrors of the same three views.
                elif self.current_action == 'history_programs':
                    content = self.render_programs_view(date_from=date_from, date_to=date_to, is_history=True)
                elif self.current_action == 'history_divisions':
                    program_id = str(getattr(model.Data, 'ProgramID', self.program_id))
                    content = self.render_divisions_view(program_id, date_from=date_from, date_to=date_to, is_history=True)
                elif self.current_action == 'history_payers':
                    org_id = getattr(model.Data, 'OrganizationId', None)
                    program_id = getattr(model.Data, 'ProgramID', None)
                    unassigned = str(getattr(model.Data, 'unassigned', '') or '').lower() in ('1', 'true', 'yes')
                    if org_id: org_id = str(org_id)
                    if program_id: program_id = str(program_id)
                    content = self.render_payers_view(org_id, program_id, unassigned=unassigned,
                                                       date_from=date_from, date_to=date_to,
                                                       is_history=True)
                elif self.current_action == 'emails':
                    people_id = str(getattr(model.Data, 'PeopleId', ''))
                    if people_id:
                        content = self.render_email_history(people_id)
                    else:
                        content = "<div class='alert alert-warning'>People ID is required for email history</div>"
                elif self.current_action == 'email_preview':
                    message_id = str(getattr(model.Data, 'messageId', ''))
                    people_id = str(getattr(model.Data, 'PeopleId', ''))
                    if message_id and people_id:
                        content = self.render_email_preview(message_id, people_id)
                    else:
                        content = "<div class='alert alert-warning'>Message ID and People ID are required for email preview</div>"
                elif self.current_action == 'transactions':
                    people_id = str(getattr(model.Data, 'PeopleId', ''))
                    if people_id:
                        content = self.render_transaction_history(people_id)
                    else:
                        content = "<div class='alert alert-warning'>People ID is required for transaction history</div>"
                elif self.current_action == 'receipts':
                    content = self.render_receipts_view()
                else:
                    content = self.render_programs_view()
                
                return self.render_page_structure(content)
                
            except Exception as e:
                return self.render_error_page(str(e))
            
        def render_error_page(self, error_message):
            """Render an error page with details"""
            import traceback
            error_details = traceback.format_exc()
            
            return """
            <div style="max-width: 800px; margin: 50px auto; padding: 20px;">
                <div style="background: #f8d7da; border: 1px solid #f5c6cb; border-radius: 8px; padding: 20px; color: #721c24;">
                    <h3><i class="fa fa-exclamation-triangle"></i> Error</h3>
                    <p>An error occurred while processing your request:</p>
                    <p><strong>{0}</strong></p>
                    <hr>
                    <details>
                        <summary>Technical Details</summary>
                        <pre style="background: white; padding: 10px; border-radius: 4px; overflow: auto;">{1}</pre>
                    </details>
                    <div style="margin-top: 20px;">
                        <button onclick="history.go(-1)" class="btn btn-primary">Go Back</button>
                        <button onclick="location.reload()" class="btn btn-secondary" style="margin-left: 10px;">Retry</button>
                    </div>
                </div>
            </div>
            """.format(error_message, error_details)

    # Main execution
    payment_manager = ModernPaymentManager()
    
    # Set page title
    model.Title = PAGE_TITLE
    
    # Print the rendered page
    print(payment_manager.render())

except Exception as e:
    # Print any errors
    import traceback
    print("<div style='max-width: 800px; margin: 50px auto; padding: 20px;'>")
    print("<div style='background: #f8d7da; border: 1px solid #f5c6cb; border-radius: 8px; padding: 20px; color: #721c24;'>")
    print("<h2><i class='fa fa-exclamation-triangle'></i> System Error</h2>")
    print("<p>An unexpected error occurred: <strong>{0}</strong></p>".format(str(e)))
    print("<hr>")
    print("<details><summary>Technical Details</summary>")
    print("<pre style='background: white; padding: 10px; border-radius: 4px;'>")
    traceback.print_exc()
    print("</pre></details>")
    print("<div style='margin-top: 20px;'>")
    print("<button onclick='history.go(-1)' style='padding: 8px 16px; background: #007bff; color: white; border: none; border-radius: 4px; cursor: pointer;'>Go Back</button>")
    print("<button onclick='location.reload()' style='padding: 8px 16px; background: #6c757d; color: white; border: none; border-radius: 4px; cursor: pointer; margin-left: 10px;'>Retry</button>")
    print("</div></div></div>")
