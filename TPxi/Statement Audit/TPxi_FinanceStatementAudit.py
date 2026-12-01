#Roles=Finance,FinanceAdmin

# TPxi Statement Audit Dashboard
# Checks every giving statement TouchPoint will make for a year, the way TouchPoint makes them,
# and lists what would stop one from reaching the giver, with tags for fixing them in bulk.

# Created by: Ben Swaby
# Email: bswaby@fbchtn.org
# Created on: 2025-12-11
# Updated on: 2026-12-01
#
# Changes
#   2.0.0  2026-12-01  Updates from the TPxi script service, like TPxi Texting and TPxi Benevolence:
#               the page shows when a newer version is published, and Update now saves it over this
#               script under whatever name it was saved as. Anyone who can use the page (Finance or
#               FinanceAdmin) can update it; TouchPoint does not limit who saves a Python script, and
#               the people who run statements are the ones who will see the notice.
#   2026-12-01  Counts statements, not givers, using TouchPoint's own statement rules (its
#               Contributors function and statement run):
#               - a married couple whose Statement Option is blank (or either chose Joint) gets one
#                 joint statement, made under the head of household's record, with that record's
#                 address and flags; a joint couple where neither spouse is head of household gets
#                 no statement at all
#               - the address is People.PrimaryAddress: the person's own address when they have
#                 one, otherwise their family's
#               - Statement Option None, a bad-address flag or Do Not Mail stops a mailed statement
#               - only tax-deductible gifts count toward the statement minimum (MinContributionAmount)
#               - "Electronic only" means the giver reads it in their TouchPoint account, so the
#                 check is whether they have an account, not an email; electronic givers are still
#                 mailed unless the statement run ticks "Exclude electronic only?" (a switch here)
#               - the Non-Givers card is replaced by "Gave last year, not yet this year"
#               - every list can be tagged (for TouchPoint's Update Fields, email or export) or
#                 downloaded, and says how to fix it
#               - Finance or FinanceAdmin role only (#Roles line for menus, and checked in the script
#                 too, since /PyScriptForm/ does not check #Roles); names with accents are safe

# --Upload Instructions Start--
# To upload code to Touchpoint, use the following steps:
# 1. Click Admin ~ Advanced ~ Special Content ~ Python
# 2. Click New Python Script File
# 3. Name the Python "TPxi_StatementAudit" and paste all this code
# 4. Test and optionally add to menu
# --Upload Instructions End--

import datetime
import re

SA_VERSION = '2.0.0'
# Updates come from the TPxi script service, like TPxi Texting and TPxi Benevolence: the page asks
# DC_API_BASE which version is newest, and Update now pulls the new code from
# DC_API_WORKER and saves it over this script, under whatever name it was saved as.
DC_SCRIPT_ID = 'TPxi_StatementAudit'
DC_API_BASE = 'https://scripts.displaycache.com/api/touchpoint'
DC_API_WORKER = 'https://touchpoint-scripts.bswaby.workers.dev/api/touchpoint'


def _json_escape_string(s):
    if not isinstance(s, (str, unicode)):
        s = unicode(s)
    parts = ['"']
    for ch in s:
        try:
            code = ord(ch)
        except Exception:
            parts.append('\\ufffd')
            continue
        if code == 0x22: parts.append('\\"')
        elif code == 0x5C: parts.append('\\\\')
        elif code == 0x0A: parts.append('\\n')
        elif code == 0x0D: parts.append('\\r')
        elif code == 0x09: parts.append('\\t')
        elif code < 0x20 or code >= 0x7F: parts.append('\\u%04x' % code)
        else: parts.append(chr(code))
    parts.append('"')
    return ''.join(parts)


def _json_encode(obj):
    if obj is None: return 'null'
    if obj is True: return 'true'
    if obj is False: return 'false'
    if isinstance(obj, (int, long)): return str(obj)
    if isinstance(obj, float): return 'null' if obj != obj else repr(obj)
    if isinstance(obj, (str, unicode)): return _json_escape_string(obj)
    if isinstance(obj, (datetime.datetime, datetime.date)): return _json_escape_string(obj.isoformat())
    if isinstance(obj, dict):
        return '{' + ','.join(_json_escape_string(unicode(k)) + ':' + _json_encode(v) for k, v in obj.items()) + '}'
    if isinstance(obj, (list, tuple)):
        return '[' + ','.join(_json_encode(x) for x in obj) + ']'
    return _json_escape_string(unicode(obj))


def safe_json(obj):
    try:
        return _json_encode(obj)
    except Exception as e:
        return '{"success":false,"message":' + _json_escape_string('safe_json: ' + repr(e)) + '}'


def param(name, default=''):
    try:
        v = getattr(Data, name)
    except Exception:
        return default
    v = unicode(v) if v is not None else ''
    return v if v != '' else default


def to_float(v, default):
    try:
        return float(unicode(v).replace('$', '').replace(',', '').strip())
    except Exception:
        return default


current_year = model.DateTime.Now.Year
year_options = [y for y in range(current_year, current_year - 5, -1)]

# Statement Options (lookup.EnvelopeOption): 0 not specified, 1 Individual, 2 Joint, 9 None
INDIV, JOINT, NONE = 1, 2, 9

ADDR_WORDS = {'DoNotMail': 'Do Not Mail', 'MissingStreet': 'Missing street', 'BadAddress': 'Bad address flag',
              'MissingCity': 'Missing city', 'MissingState': 'Missing state', 'MissingZip': 'Missing zip'}
NONE_WORDS = {'OptionNone': 'Statement Option is None', 'SpouseNone': 'Joint, but the spouse it goes under has Statement Option None',
              'JointNoHead': 'Joint, but neither spouse is head of household', 'UnderMinimum': 'Under the statement minimum'}


def gift_rules():
    """TouchPoint's statement amount: tax-deductible funds only, and non-tax gifts only when the
    church shows them (DisplayNonTaxOnStatement)."""
    nontax = unicode(model.Setting('DisplayNonTaxOnStatement', '') or '').lower() == 'true'
    minimum = to_float(model.Setting('MinContributionAmount', '5') or '5', 5.0)
    return nontax, minimum


def people_rows(year):
    """Every giver in the year and their spouse, with what TouchPoint needs to decide their statement."""
    fd, td = '%d-01-01' % year, '%d-01-01' % (year + 1)
    nontax, minimum = gift_rules()
    sql = '''
    WITH Gave AS (
        SELECT PeopleId, MAX(ContributionDate) LastGift
        FROM Contribution WITH (NOLOCK)
        WHERE ContributionDate >= '{fd}' AND ContributionDate < '{td}'
          AND ContributionTypeId NOT IN (6, 7, 8, 99) AND ContributionStatusId = 0 AND PeopleId IS NOT NULL
        GROUP BY PeopleId
    ),
    Amt AS (
        SELECT c.PeopleId, SUM(c.ContributionAmount) Amount
        FROM Contribution c WITH (NOLOCK)
        JOIN ContributionFund f ON f.FundId = c.FundId
        WHERE c.ContributionDate >= '{fd}' AND c.ContributionDate < '{td}'
          AND ISNULL(f.NonTaxDeductible, 0) = 0 AND ({nontax} OR c.ContributionTypeId <> 9)
          AND c.ContributionStatusId = 0 AND c.ContributionTypeId NOT IN (6, 7, 99) AND c.PeopleId IS NOT NULL
        GROUP BY c.PeopleId
    ),
    AllGifts AS (
        -- a spouse's share of a joint statement counts every gift, any fund (as TouchPoint does)
        SELECT PeopleId, SUM(ISNULL(ContributionAmount, 0)) Amount
        FROM Contribution WITH (NOLOCK)
        WHERE ContributionDate >= '{fd}' AND ContributionDate < '{td}'
          AND ContributionStatusId = 0 AND ContributionTypeId NOT IN (6, 7, 99) AND PeopleId IS NOT NULL
        GROUP BY PeopleId
    ),
    Cand AS (
        SELECT PeopleId FROM Gave
        UNION
        SELECT p.SpouseId FROM Gave g JOIN People p ON p.PeopleId = g.PeopleId WHERE p.SpouseId IS NOT NULL
    )
    SELECT p.PeopleId, p.Name2 AS Name, p.SpouseId, ISNULL(a.Amount, 0) AS Amount, ISNULL(sa.Amount, 0) AS SpAmount,
        CASE WHEN f.HeadOfHouseholdId = p.PeopleId THEN 1 WHEN f.HeadOfHouseholdSpouseId = p.PeopleId THEN 2 ELSE 3 END AS Hoh,
        CASE WHEN 2 IN (ISNULL(p.ContributionOptionsId, 0), ISNULL(sp.ContributionOptionsId, 0)) AND ISNULL(p.ContributionOptionsId, 0) <> 9 THEN 2
             WHEN ISNULL(p.ContributionOptionsId, 0) = 2 AND (sp.PeopleId IS NULL OR ISNULL(sp.ContributionOptionsId, 0) = 9) THEN 1
             ELSE ISNULL(p.ContributionOptionsId, 0) END AS FOpt,
        CASE WHEN 2 IN (ISNULL(p.ContributionOptionsId, 0), ISNULL(sp.ContributionOptionsId, 0)) AND p.ContributionOptionsId <> 9 THEN 2
             WHEN ISNULL(p.ContributionOptionsId, 0) = 2 AND (sp.PeopleId IS NULL OR ISNULL(sp.ContributionOptionsId, 0) = 9) THEN 1
             ELSE ISNULL(sp.ContributionOptionsId, 0) END AS SFOpt,
        ISNULL(p.ElectronicStatement, 0) AS Elec, ISNULL(p.DoNotMailFlag, 0) AS Dnm, ISNULL(p.PrimaryBadAddrFlag, 0) AS Bad,
        ISNULL(p.PrimaryAddress, '') AS Addr, ISNULL(p.PrimaryCity, '') AS City, ISNULL(p.PrimaryState, '') AS St,
        ISNULL(p.PrimaryZip, '') AS Zip, ISNULL(p.AddressTypeId, 10) AS AddrType,
        ISNULL(p.EmailAddress, '') AS Email, ISNULL(p.CellPhone, '') AS Cell,
        CASE WHEN EXISTS (SELECT 1 FROM Users u WHERE u.PeopleId = p.PeopleId) THEN 1 ELSE 0 END AS Acct,
        CASE WHEN p.IsDeceased = 1 THEN 'Deceased' WHEN p.ArchivedFlag = 1 THEN 'Archived' ELSE '' END AS Gone,
        CASE WHEN g.PeopleId IS NULL THEN 0 ELSE 1 END AS Gave, g.LastGift
    FROM Cand c
    JOIN People p ON p.PeopleId = c.PeopleId
    JOIN Families f ON f.FamilyId = p.FamilyId
    LEFT JOIN People sp ON sp.PeopleId = p.SpouseId
    LEFT JOIN Amt a ON a.PeopleId = p.PeopleId
    LEFT JOIN AllGifts sa ON sa.PeopleId = p.SpouseId
    LEFT JOIN Gave g ON g.PeopleId = p.PeopleId
    '''.format(fd=fd, td=td, nontax='1=1' if nontax else '1=0')
    rows = {}
    for r in q.QuerySql(sql):
        x = {'id': r.PeopleId, 'name': r.Name or '', 'spouse': r.SpouseId or 0, 'amount': float(r.Amount or 0),
             'spamount': float(r.SpAmount or 0), 'hoh': r.Hoh, 'elec': r.Elec == 1 or r.Elec is True,
             'dnm': r.Dnm == 1 or r.Dnm is True, 'bad': r.Bad == 1 or r.Bad is True,
             'addr': r.Addr or '', 'city': r.City or '', 'state': r.St or '', 'zip': r.Zip or '',
             'personal': r.AddrType == 30, 'email': r.Email or '', 'cell': r.Cell or '', 'acct': r.Acct == 1,
             'gone': r.Gone or '', 'gave': r.Gave == 1, 'last': r.LastGift}
        fopt, sfopt = r.FOpt or 0, r.SFOpt or 0
        # TouchPoint's Contributors(): a blank option is Joint for a married person (unless the
        # spouse chose Individual), else Individual
        x['opt'] = fopt if fopt != 0 else (JOINT if (x['spouse'] and sfopt != INDIV) else INDIV)
        rows[x['id']] = x
    return rows, minimum


def is_statement(x, minimum):
    """The row TouchPoint prints: Individual over the minimum, or Joint for the head of household
    with the couple's total over it."""
    if x['opt'] == NONE:
        return False
    if x['opt'] == INDIV:
        return x['amount'] >= minimum
    return x['hoh'] == 1 and (x['amount'] + x['spamount']) >= minimum


def addr_status(x):
    if x['dnm']: return 'DoNotMail'
    if not x['addr']: return 'MissingStreet'
    if x['bad']: return 'BadAddress'
    if not x['city']: return 'MissingCity'
    if not x['state']: return 'MissingState'
    if not x['zip']: return 'MissingZip'
    return 'Complete'


def analyze(year, excl):
    """Each statement TouchPoint makes for this year's givers, and each giver who gets none."""
    rows, minimum = people_rows(year)
    stmts = {}     # recipient id -> statement
    nostmt = []    # givers with no statement
    givers = 0
    for x in rows.values():
        # TouchPoint still makes a statement for a giver who has died or been archived
        if not x['gave']:
            continue
        givers += 1
        sp = rows.get(x['spouse'])
        rcpt = None
        if is_statement(x, minimum):
            rcpt = x
        elif x['opt'] == JOINT and sp and sp['opt'] == JOINT and is_statement(sp, minimum):
            rcpt = sp
        if rcpt is None:
            if x['opt'] == NONE:
                why = 'OptionNone'
            elif x['opt'] == JOINT and sp and sp['hoh'] == 1 and sp['opt'] == NONE:
                why = 'SpouseNone'
            elif x['opt'] == JOINT and x['hoh'] != 1 and not (sp and sp['hoh'] == 1):
                why = 'JointNoHead'
            else:
                why = 'UnderMinimum'
            nostmt.append({'x': x, 'why': why})
            continue
        st = stmts.get(rcpt['id'])
        if st is None:
            st = stmts[rcpt['id']] = {'r': rcpt, 'joint': rcpt['opt'] == JOINT and bool(rcpt['spouse']), 'gave': []}
        st['gave'].append(x)
    for st in stmts.values():
        r = st['r']
        sp = rows.get(r['spouse']) if st['joint'] else None
        st['mailed'] = not (r['elec'] and excl)
        st['addr'] = addr_status(r) if st['mailed'] else ''
        st['online'] = r['elec']
        st['acct'] = r['acct'] or bool(sp and sp['acct'])
        st['email'] = r['email'] or (sp['email'] if sp else '')
        st['gone'] = r['gone']
    return {'stmts': stmts, 'nostmt': nostmt, 'givers': givers, 'minimum': minimum}


def lapsed(year):
    """Gave last year, nothing yet this year, and no spouse whose gifts this year cover them."""
    sql = '''
    WITH Last AS (
        SELECT PeopleId, MAX(ContributionDate) LastGift FROM Contribution WITH (NOLOCK)
        WHERE ContributionDate >= '{a}' AND ContributionDate < '{b}'
          AND ContributionTypeId NOT IN (6, 7, 8, 99) AND ContributionStatusId = 0 AND PeopleId IS NOT NULL
        GROUP BY PeopleId
    ),
    ThisYear AS (
        SELECT DISTINCT PeopleId FROM Contribution WITH (NOLOCK)
        WHERE ContributionDate >= '{b}' AND ContributionDate < '{c}'
          AND ContributionTypeId NOT IN (6, 7, 8, 99) AND ContributionStatusId = 0 AND PeopleId IS NOT NULL
    )
    SELECT p.PeopleId, p.Name2 AS Name, ISNULL(p.EmailAddress, '') AS Email, ISNULL(p.CellPhone, '') AS Cell,
        ISNULL(p.PrimaryAddress, '') AS Addr, ISNULL(p.PrimaryCity, '') AS City, ISNULL(p.PrimaryState, '') AS St,
        ISNULL(p.PrimaryZip, '') AS Zip, ISNULL(p.AddressTypeId, 10) AS AddrType, l.LastGift
    FROM Last l
    JOIN People p ON p.PeopleId = l.PeopleId
    WHERE p.IsDeceased = 0 AND p.ArchivedFlag = 0
      AND NOT EXISTS (SELECT 1 FROM ThisYear t WHERE t.PeopleId = p.PeopleId)
      AND NOT EXISTS (SELECT 1 FROM ThisYear t WHERE t.PeopleId = p.SpouseId)
    ORDER BY p.Name2
    '''.format(a='%d-01-01' % (year - 1), b='%d-01-01' % year, c='%d-01-01' % (year + 1))
    out = []
    for r in q.QuerySql(sql):
        out.append({'id': r.PeopleId, 'name': r.Name or '', 'email': r.Email or '', 'cell': r.Cell or '',
                    'address': r.Addr or '', 'city': r.City or '', 'state': r.St or '', 'zip': r.Zip or '',
                    'from': 'Personal' if r.AddrType == 30 else 'Family',
                    'note': 'Last gift ' + (r.LastGift.ToString('M/d/yyyy') if hasattr(r.LastGift, 'ToString') and r.LastGift else '')})
    return out


def person_out(x, issue, note=''):
    return {'id': x['id'], 'name': x['name'], 'email': x['email'], 'cell': x['cell'], 'address': x['addr'],
            'city': x['city'], 'state': x['state'], 'zip': x['zip'], 'from': 'Personal' if x['personal'] else 'Family',
            'issue': issue, 'note': note}


def gave_note(st):
    """Who gave, when the statement is made under someone else's record."""
    others = [g['name'] for g in st['gave'] if g['id'] != st['r']['id']]
    if not others:
        return 'Joint statement' if st['joint'] else ''
    return 'Joint statement under this record; ' + ' and '.join(others) + ' gave'


def build_list(key, year, excl):
    """The people on one list: the record to fix for each statement or giver."""
    if key == 'lapsed':
        return lapsed(year)
    a = analyze(year, excl)
    out = []
    if key.startswith('addr:'):
        want = key[5:]
        for st in a['stmts'].values():
            if st['mailed'] and st['addr'] != 'Complete' and (want == 'all' or st['addr'] == want):
                out.append(person_out(st['r'], ADDR_WORDS.get(st['addr'], st['addr']), gave_note(st)))
    elif key == 'stmt:gone':
        for st in a['stmts'].values():
            if st['gone']:
                out.append(person_out(st['r'], st['gone'], gave_note(st)))
    elif key.startswith('online:'):
        want = key[7:]
        for st in a['stmts'].values():
            if not st['online'] or st['acct']:
                continue
            has = bool(st['email'])
            if (want == 'invite' and has) or (want == 'noemail' and not has):
                p = person_out(st['r'], 'No TouchPoint account' + ('' if has else ', no email'), gave_note(st))
                if has and not p['email']:
                    p['email'] = st['email']
                out.append(p)
    elif key.startswith('none:'):
        want = key[5:]
        for n in a['nostmt']:
            if want == 'all' or n['why'] == want:
                note = ''
                if n['why'] == 'UnderMinimum':
                    note = 'Tax-deductible gifts $%.2f' % n['x']['amount']
                out.append(person_out(n['x'], NONE_WORDS.get(n['why'], n['why']), note))
    out.sort(key=lambda p: p['name'].lower())
    return out


LIST_NAMES = {'addr:MissingStreet': 'Missing Street', 'addr:BadAddress': 'Bad Address', 'addr:DoNotMail': 'Do Not Mail',
              'addr:MissingCity': 'Missing City', 'addr:MissingState': 'Missing State', 'addr:MissingZip': 'Missing Zip',
              'addr:all': 'Address Issues', 'online:invite': 'No Account Invite', 'online:noemail': 'No Account No Email',
              'none:OptionNone': 'Option None', 'none:SpouseNone': 'Spouse Option None', 'none:JointNoHead': 'Joint No Head',
              'none:UnderMinimum': 'Under Minimum', 'none:all': 'No Statement', 'lapsed': 'Gave Last Year',
              'stmt:gone': 'Deceased or Archived'}


def dc_headers():
    """Sent with the update download: this church's TouchPoint address and the script and version,
    so the TPxi script service can say who is on what. No person, nothing from the database. The
    admin setting TPxiSendHost = 0 turns it off (shared with the other TPxi scripts)."""
    h = {}
    try:
        if str(model.Setting("TPxiSendHost", "1")).strip() in ("0", "false", "False"):
            return h
    except Exception:
        pass
    try:
        host = str(model.CmsHost or "").strip()
    except Exception:
        host = ""
    if host:
        h["X-CmsHost"] = host
    h["X-TPxi-Script"] = DC_SCRIPT_ID
    h["X-TPxi-Version"] = SA_VERSION
    return h


def apply_update():
    """Saves the newest Statement Audit over this script, under whatever name it was saved as."""
    name = re.sub(r'[^\w.\- ]', '', param('script_name')) or DC_SCRIPT_ID
    try:
        code = model.RestGet(DC_API_WORKER + '/scripts/' + DC_SCRIPT_ID, dc_headers()) or ''
    except Exception as e:
        return {'success': False, 'message': 'Could not download the update: %s' % e}
    code = unicode(code)
    # Never save something that is not this script: an error page, an empty reply or another tool
    # would break the page.
    if len(code) < 5000 or 'SA_VERSION' not in code or 'def analyze' not in code:
        return {'success': False, 'message': 'The download did not look like Statement Audit, so nothing was changed.'}
    m = re.search(r"SA_VERSION = '([\d.]+)'", code)
    model.WriteContentPython(name, code)
    return {'success': True, 'version': m.group(1) if m else '', 'message': 'Updated %s. Reloading.' % name}


# Finance only. #Roles at the top sets who sees it in menus; /PyScriptForm/ does not check it, so check here too.
ALLOWED = model.UserIsInRole('Finance') or model.UserIsInRole('FinanceAdmin')

if not ALLOWED:
    if model.HttpMethod == "post":
        print safe_json({'success': False, 'error': 'You need the Finance or FinanceAdmin role for the Statement Audit.'})
    else:
        model.Header = ''   # no TouchPoint title band; the page has its own heading
        model.Form = '<div style="padding:30px;font-family:sans-serif">You need the Finance or FinanceAdmin role to see the Statement Audit.</div>'

elif model.HttpMethod == "post":
    action = param('action')
    try:
        year = int(param('year', str(current_year)))
    except Exception:
        year = current_year
    excl = param('excl', '0') == '1'

    if action == 'get_data':
        a = analyze(year, excl)
        S = a['stmts'].values()
        addr = {}
        for st in S:
            if st['mailed']:
                addr[st['addr']] = addr.get(st['addr'], 0) + 1
        none = {}
        for n in a['nostmt']:
            none[n['why']] = none.get(n['why'], 0) + 1
        online = [st for st in S if st['online']]
        print safe_json({
            'success': True, 'year': year, 'excl': excl, 'minimum': a['minimum'],
            'givers': a['givers'], 'statements': len(a['stmts']),
            'joint': len([st for st in S if st['joint']]),
            'gone': len([st for st in S if st['gone']]),
            'mailed': len([st for st in S if st['mailed']]),
            'onlineOnly': len([st for st in online if not st['mailed']]),
            'mailedAndOnline': len([st for st in online if st['mailed']]),
            'address': addr,
            'onlineAcct': len([st for st in online if st['acct']]),
            'onlineInvite': len([st for st in online if not st['acct'] and st['email']]),
            'onlineNoEmail': len([st for st in online if not st['acct'] and not st['email']]),
            'none': none,
            'lapsed': len(lapsed(year))})

    elif action == 'apply_update':
        # reached only by Finance or FinanceAdmin (the role check above)
        print safe_json(apply_update())

    elif action == 'get_list':
        key = param('list')
        if key not in LIST_NAMES:
            print safe_json({'success': False, 'error': 'Unknown list'})
        else:
            print safe_json({'success': True, 'people': build_list(key, year, excl)})

    elif action == 'tag_list':
        key = param('list')
        me = model.UserPeopleId
        if key not in LIST_NAMES:
            print safe_json({'success': False, 'error': 'Unknown list'})
        elif not me:
            print safe_json({'success': False, 'error': 'No signed-in person to own the tag.'})
        else:
            ids = sorted(set(p['id'] for p in build_list(key, year, excl)))
            # only the people showing after the page's filters, and only people on this list
            picked = set(int(x) for x in re.findall(r'\d+', param('ids')))
            if param('ids'):
                ids = [i for i in ids if i in picked]
            suffix = re.sub(r'[^A-Za-z ]', '', param('suffix'))[:40].strip()
            name = 'Statement Audit %d %s' % (year, LIST_NAMES[key]) + (' ' + suffix if suffix else '')
            if ids:
                model.AddTag("PeopleIds='" + ','.join(str(i) for i in ids) + "'", name, me, True)
            else:
                model.ClearTag(name, me)
            print safe_json({'success': True, 'tag': name, 'count': len(ids)})

    else:
        print safe_json({'success': False, 'error': 'Unknown action'})

else:
    year_options_html = ''.join('<option value="{0}"{1}>{0}</option>'.format(y, ' selected' if y == current_year else '') for y in year_options)
    model.Header = ''   # no TouchPoint title band; the page has its own heading
    html = '''
<style>
    .sa { max-width: 1240px; margin: 0 auto; padding: 20px; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #222; }
    .sa .header-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 14px; flex-wrap: wrap; gap: 12px; }
    .sa .controls { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
    .sa select { padding: 7px 12px; font-size: 15px; border: 1px solid #ccc; border-radius: 4px; }
    .sa .switch { display: flex; align-items: center; gap: 6px; font-size: 14px; background: #f8f9fa; border: 1px solid #e0e0e0; border-radius: 6px; padding: 6px 10px; cursor: pointer; }
    .sa .refresh-btn, .sa .btn { padding: 7px 14px; background: #007bff; color: #fff; border: none; border-radius: 4px; cursor: pointer; font-size: 14px; }
    .sa .btn.ghost { background: #fff; color: #007bff; border: 1px solid #007bff; }
    .sa .btn:disabled { opacity: .6; cursor: default; }
    .sa .lead { color: #555; font-size: 14px; margin: 0 0 16px; max-width: 900px; }
    .sa .summary-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(340px, 1fr)); gap: 18px; margin-bottom: 30px; }
    .sa .summary-card { background: #fff; border: 1px solid #e0e0e0; border-radius: 8px; padding: 18px; box-shadow: 0 2px 4px rgba(0,0,0,0.05); }
    .sa .summary-card h3 { margin: 0 0 12px 0; color: #333; font-size: 16px; border-bottom: 2px solid #007bff; padding-bottom: 9px; }
    .sa .summary-card.issues h3 { border-bottom-color: #dc3545; }
    .sa .card-note { font-size: 12px; color: #666; margin: 10px 0 0; line-height: 1.45; }
    .sa .stat-table { width: 100%; border-collapse: collapse; }
    .sa .stat-table td { padding: 8px 10px; border-bottom: 1px solid #eee; font-size: 14px; }
    .sa .stat-table td.number { text-align: right; font-weight: 600; }
    .sa .stat-table tr.total td { background: #f8f9fa; font-weight: 700; }
    .sa .stat-table tr.clickable { cursor: pointer; }
    .sa .stat-table tr.clickable:hover td { background: #e3f2fd; }
    .sa .stat-table tr.warning td { background: #fff3cd; }
    .sa .stat-table tr.warning:hover td { background: #ffe69c; }
    .sa .stat-table td .go { color: #007bff; font-size: 12px; margin-left: 6px; }
    /* own class names, so TouchPoint's Bootstrap label colors never land on these */
    .sa .lbl { display: inline-flex; align-items: center; gap: 8px; color: #222; font-weight: 500; }
    .sa .lbl::before { content: ""; width: 10px; height: 10px; border-radius: 50%; flex: none; background: #adb5bd; }
    .sa .lbl.ok::before { background: #28a745; }
    .sa .lbl.bad::before { background: #dc3545; }
    .sa .lbl.warn::before { background: #f0ad4e; }
    .sa .lbl.info::before { background: #17a2b8; }
    .sa .key-issues { background: #fff3cd; border: 1px solid #ffc107; border-radius: 8px; padding: 14px 20px; margin-bottom: 18px; }
    .sa .key-issues h4 { margin: 0 0 8px 0; color: #856404; }
    .sa .key-issues ul { margin: 0; padding-left: 20px; }
    .sa .key-issues li { margin-bottom: 5px; color: #6b4f00; }
    .sa .sa-upd { display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap; background: #e8f4fd; border: 1px solid #b8daff; border-radius: 8px; padding: 12px 18px; margin-bottom: 18px; color: #0b3d6b; }
    .sa .sa-upd button { padding: 7px 14px; background: #007bff; color: #fff; border: 1px solid #007bff; border-radius: 4px; cursor: pointer; font-size: 14px; font-weight: 600; }
    .sa .sa-upd button:disabled { opacity: .6; cursor: default; }
    .sa .ver { color: #999; font-size: 12px; margin-top: 8px; }
    .sa .loading, .sa .no-data { text-align: center; padding: 30px; color: #777; }
    .sa-modal { display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.5); z-index: 1050; justify-content: center; align-items: center; }
    .sa-modal.active { display: flex; }
    .sa-modal .box { background: #fff; border-radius: 8px; width: 94%; max-width: 1180px; max-height: 86vh; display: flex; flex-direction: column; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
    .sa-modal .head { padding: 14px 20px; background: #f8f9fa; border-bottom: 1px solid #e0e0e0; display: flex; justify-content: space-between; align-items: center; gap: 10px; }
    .sa-modal .head h4 { margin: 0; font-size: 18px; }
    .sa-modal .close { background: none; border: none; font-size: 26px; cursor: pointer; color: #666; line-height: 1; }
    .sa-modal .fix { margin: 14px 20px 0; padding: 10px 14px; background: #e8f4fd; border-left: 4px solid #007bff; border-radius: 4px; font-size: 14px; color: #133; }
    .sa-modal .tools { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; padding: 12px 20px; border-bottom: 1px solid #eee; }
    .sa-modal .tools input { padding: 7px 10px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px; min-width: 220px; height: auto; }
    .sa-modal .tools select.mf { padding: 6px 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px; background: #fff; color: #222; height: auto; }
    .sa-modal .tools select.mf.on { border-color: #007bff; background: #e8f4fd; }
    .sa-modal .mbtn { padding: 7px 14px; background: #007bff; color: #fff; border: 1px solid #007bff; border-radius: 4px; cursor: pointer; font-size: 14px; font-weight: 600; line-height: 1.3; }
    .sa-modal .mbtn:hover { background: #0062cc; }
    .sa-modal .mbtn.ghost { background: #fff; color: #0062cc; }
    .sa-modal .mbtn.ghost:hover { background: #e8f4fd; }
    .sa-modal .mbtn:disabled { opacity: .55; cursor: default; }
    .sa-modal .mlink { background: none; border: none; color: #0062cc; cursor: pointer; font-size: 13px; padding: 0; text-decoration: underline; }
    .sa-modal .tagged { margin: 0 20px; padding: 10px 14px; background: #d4edda; border-radius: 4px; font-size: 14px; color: #155724; }
    .sa-modal .body { padding: 10px 20px 20px; overflow: auto; flex: 1; }
    .sa-modal table { width: 100%; border-collapse: collapse; font-size: 13px; }
    .sa-modal th, .sa-modal td { padding: 8px; text-align: left; border-bottom: 1px solid #eee; vertical-align: top; }
    .sa-modal th { background: #f8f9fa; position: sticky; top: 0; font-weight: 600; }
    .sa-modal a { color: #007bff; text-decoration: none; }
    .sa-modal .tagx { display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 12px; font-weight: 600; background: #fdecee; color: #8a1c27; border: 1px solid #f5c2c7; }
    .sa-modal .tagx.info { background: #e7f6f8; color: #0b5560; border-color: #b6e3ea; }
    .sa-modal .note { color: #666; font-size: 12px; }
</style>
<div class="sa">
    <div class="header-row">
        <h2 style="margin:0">Statement Audit</h2>
        <div class="controls">
            <label for="yearSelect"><strong>Giving year</strong></label>
            <select id="yearSelect">''' + year_options_html + '''</select>
            <label class="switch" title="Matches the checkbox on TouchPoint's Contribution Statements page"><input type="checkbox" id="exclSwitch"> My statement run ticks &quot;Exclude electronic only&quot;</label>
            <button class="refresh-btn" id="refreshBtn">Refresh</button>
        </div>
    </div>
    <p class="lead">Every statement TouchPoint will make for this year, worked out the way TouchPoint makes them: a married couple shares one joint statement under the head of household, the address is the person&#39;s own when they have one (otherwise the family&#39;s), and only tax-deductible gifts count. Click any row to see the people, tag them for bulk fixes, or download the list.</p>

    <div id="saUpd" class="sa-upd" style="display:none"></div>
    <div id="keyIssues" class="key-issues" style="display:none"><h4>Before statements go out</h4><ul id="issuesList"></ul></div>

    <div class="summary-grid">
        <div class="summary-card"><h3 id="stmtTitle">Statements</h3><table class="stat-table"><tbody id="stmtBody"><tr><td class="loading">Loading...</td></tr></tbody></table><p class="card-note" id="stmtNote"></p></div>
        <div class="summary-card issues"><h3>Mailed statements: address</h3><table class="stat-table"><tbody id="addrBody"><tr><td class="loading">Loading...</td></tr></tbody></table><p class="card-note">The address TouchPoint prints: the record&#39;s own address when it has one, otherwise the family&#39;s. A bad-address flag or Do Not Mail means TouchPoint leaves the statement out of the mailing.</p></div>
        <div class="summary-card issues"><h3>Electronic only: online access</h3><table class="stat-table"><tbody id="onlineBody"><tr><td class="loading">Loading...</td></tr></tbody></table><p class="card-note">TouchPoint does not email statements. Electronic-only givers read them in their own TouchPoint account (either spouse&#39;s account for a joint statement).</p></div>
        <div class="summary-card issues"><h3 id="noneTitle">Givers with no statement</h3><table class="stat-table"><tbody id="noneBody"><tr><td class="loading">Loading...</td></tr></tbody></table><p class="card-note" id="noneNote"></p></div>
        <div class="summary-card"><h3 id="lapsedTitle">Gave last year, not yet this year</h3><table class="stat-table"><tbody id="lapsedBody"><tr><td class="loading">Loading...</td></tr></tbody></table><p class="card-note">No gifts yet this year, and no spouse whose gifts cover them, so no statement unless they give before December 31.</p></div>
    </div>
    <div class="ver">Statement Audit ''' + SA_VERSION + '''</div>
</div>

<div class="sa-modal" id="saModal">
    <div class="box">
        <div class="head"><h4 id="mTitle">People</h4><button class="close" id="mClose" aria-label="Close">&times;</button></div>
        <div class="fix" id="mFix"></div>
        <div class="tools">
            <input type="search" id="mFilter" placeholder="Filter by name, address or email">
            <select class="mf" id="fEmail" aria-label="Email"><option value="">Email: any</option><option value="has">Has an email</option><option value="none">No email</option></select>
            <select class="mf" id="fCell" aria-label="Cell"><option value="">Cell: any</option><option value="has">Has a cell</option><option value="none">No cell</option></select>
            <select class="mf" id="fFrom" aria-label="Address from"><option value="">Address: any</option><option value="Personal">Personal address</option><option value="Family">Family address</option></select>
            <button class="mlink" id="fClear" style="display:none">Clear filters</button>
            <button class="mbtn" id="mTag">Tag these people</button>
            <button class="mbtn ghost" id="mCsv">Download CSV</button>
            <span class="note" id="mCount"></span>
        </div>
        <div class="tagged" id="mTagged" style="display:none"></div>
        <div class="body" id="mBody"><div class="loading">Loading...</div></div>
    </div>
</div>

<script>
(function(){
    var scriptUrl = window.location.pathname.replace('/PyScript/', '/PyScriptForm/');
    if (window.location.pathname.indexOf('/PyScript/') > -1) { window.location.href = scriptUrl + window.location.search; return; }
    var $ = function(id){ return document.getElementById(id); };
    var year = $('yearSelect').value, excl = false, list = '', people = [];
    try { excl = localStorage.getItem('tpxiStatementAuditExcl') === '1'; } catch (e) {}
    $('exclSwitch').checked = excl;

    // what each list means and how a church fixes it
    var LISTS = {
        'addr:MissingStreet': ['Missing street address', 'Add the street address on the record (or on the family, when the address comes from the family). If they want no paper statement, turn Electronic Statement on or set Statement Options to None.'],
        'addr:BadAddress': ['Bad address flag', 'Correct the address, then clear Bad Address Flag. With the people tagged, TouchPoint&#39;s Update Fields (blue toolbar) can clear the flag for all of them once the addresses are right.'],
        'addr:DoNotMail': ['Do Not Mail', 'Do Not Mail also stops the statement. Clear it for anyone who still wants a mailed statement, or switch them to Electronic Statement. Update Fields on the tag does either in bulk.'],
        'addr:MissingCity': ['Missing city', 'Finish the address on the record or its family.'],
        'addr:MissingState': ['Missing state', 'Finish the address on the record or its family.'],
        'addr:MissingZip': ['Missing zip', 'Finish the address on the record or its family.'],
        'addr:all': ['Every address problem', 'Each record is listed once, by its first problem.'],
        'online:invite': ['Electronic only, no TouchPoint account (has an email)', 'Invite them to make a TouchPoint account so they can see their statement online. Tag them and email the tag from TouchPoint, or turn Electronic Statement off so the statement is mailed.'],
        'online:noemail': ['Electronic only, no account and no email', 'Get an email address and invite them, or turn Electronic Statement off (Update Fields on the tag) so the statement is mailed.'],
        'none:OptionNone': ['Statement Option is None', 'They get no statement. If that is not what they want, set Statement Options to Individual or Joint (Update Fields on the tag does it in bulk).'],
        'none:SpouseNone': ['Joint, but the spouse has Statement Option None', 'A joint statement is made under the head of household, whose Statement Option is None, so the couple gets nothing. Set the spouse to Joint, or this giver to Individual.'],
        'none:JointNoHead': ['Joint, but neither spouse is head of household', 'Joint statements are made under the head of household. Set one spouse as head of household on the family, or set Statement Options to Individual.'],
        'none:UnderMinimum': ['Under the statement minimum', 'Their tax-deductible gifts are below the minimum set in Admin Settings (MinContributionAmount). Gifts to non-tax-deductible funds never count.'],
        'none:all': ['Every giver with no statement', ''],
        'stmt:gone': ['Statements under someone who has died or is archived', 'TouchPoint still makes these, to that record&#39;s address. Decide where each should go (the surviving spouse, or the estate), or set Statement Options to None once it is not needed.'],
        'lapsed': ['Gave last year, not yet this year', 'No statement this year unless they give. A good list for a year-end letter or call. Tag them and email the tag from TouchPoint.']
    };

    function esc(v){ return String(v == null ? '' : v).replace(/[&<>"']/g, function(c){ return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]; }); }
    function n(v){ return (v || 0).toLocaleString(); }
    function post(data, done){
        var fd = new FormData(); fd.append('year', year); fd.append('excl', excl ? '1' : '0');
        Object.keys(data).forEach(function(k){ fd.append(k, data[k]); });
        fetch(scriptUrl, {method: 'POST', body: fd, credentials: 'same-origin'}).then(function(r){ return r.text(); }).then(function(t){
            var d; try { d = JSON.parse(t); } catch (e) { d = {success: false, error: 'The server sent something unexpected.'}; }
            done(d);
        }).catch(function(){ done({success: false, error: 'Could not reach TouchPoint.'}); });
    }
    function row(label, count, key, warn, badge){
        var click = key && count > 0;
        return '<tr class="' + (warn && count > 0 ? 'warning ' : '') + (click ? 'clickable' : '') + '"' + (click ? ' data-list="' + key + '"' : '') + '><td>' +
            (badge ? '<span class="lbl ' + badge + '">' + label + '</span>' : label) + (click ? '<span class="go">View</span>' : '') + '</td><td class="number">' + n(count) + '</td></tr>';
    }

    function load(){
        year = $('yearSelect').value;
        ['stmtBody', 'addrBody', 'onlineBody', 'noneBody', 'lapsedBody'].forEach(function(id){ $(id).innerHTML = '<tr><td class="loading">Loading...</td></tr>'; });
        $('keyIssues').style.display = 'none';
        post({action: 'get_data'}, function(d){
            if (!d.success) { $('stmtBody').innerHTML = '<tr><td class="no-data">' + esc(d.error || 'Could not load') + '</td></tr>'; return; }
            render(d);
        });
    }

    function render(d){
        var y = d.year, A = d.address || {}, N = d.none || {};
        $('stmtTitle').textContent = y + ' statements';
        $('noneTitle').textContent = y + ' givers with no statement';
        $('lapsedTitle').textContent = 'Gave in ' + (y - 1) + ', not yet in ' + y;
        var h = row('Statements TouchPoint will make', d.statements) +
            row('&nbsp;&nbsp;Joint (one per couple)', d.joint) +
            row('&nbsp;&nbsp;Mailed', d.mailed) +
            (d.excl ? row('&nbsp;&nbsp;Online only (left out of the mailing)', d.onlineOnly) : row('&nbsp;&nbsp;Electronic only, but still mailed', d.mailedAndOnline)) +
            row('&nbsp;&nbsp;Under someone who has died or is archived', d.gone, 'stmt:gone', true) +
            row('Givers', d.givers);
        $('stmtBody').innerHTML = h;
        $('stmtNote').textContent = d.givers + ' people gave, and ' + d.statements + ' statements cover them: a couple shares one. ' +
            (d.excl ? 'Electronic-only givers are left out of the mailing, as your statement run does.' : 'Electronic-only givers are mailed too, because your statement run does not tick Exclude electronic only.');

        var addrIssues = 0; ['MissingStreet', 'BadAddress', 'DoNotMail', 'MissingCity', 'MissingState', 'MissingZip'].forEach(function(k){ addrIssues += A[k] || 0; });
        $('addrBody').innerHTML = row('Complete', A.Complete || 0, '', false, 'ok') +
            row('Missing street address', A.MissingStreet, 'addr:MissingStreet', true, 'bad') +
            row('Bad address flag', A.BadAddress, 'addr:BadAddress', true, 'bad') +
            row('Do Not Mail', A.DoNotMail, 'addr:DoNotMail', true, 'bad') +
            row('Missing city', A.MissingCity, 'addr:MissingCity', true, 'warn') +
            row('Missing state', A.MissingState, 'addr:MissingState', true, 'warn') +
            row('Missing zip', A.MissingZip, 'addr:MissingZip', true, 'warn') +
            '<tr class="total' + (addrIssues ? ' clickable" data-list="addr:all' : '') + '"><td>Will not be mailed or may not arrive' + (addrIssues ? '<span class="go">View</span>' : '') + '</td><td class="number">' + n(addrIssues) + '</td></tr>';

        $('onlineBody').innerHTML = row('Has a TouchPoint account', d.onlineAcct, '', false, 'ok') +
            row('No account, has email (invite them)', d.onlineInvite, 'online:invite', true, 'bad') +
            row('No account, no email', d.onlineNoEmail, 'online:noemail', true, 'bad');

        var noneTotal = 0; Object.keys(N).forEach(function(k){ noneTotal += N[k]; });
        $('noneBody').innerHTML = row('Statement Option is None', N.OptionNone, 'none:OptionNone', true, 'info') +
            row('Joint, spouse has Option None', N.SpouseNone, 'none:SpouseNone', true, 'bad') +
            row('Joint, no head of household', N.JointNoHead, 'none:JointNoHead', true, 'bad') +
            row('Under the $' + d.minimum + ' minimum', N.UnderMinimum, 'none:UnderMinimum', false, 'info') +
            '<tr class="total' + (noneTotal ? ' clickable" data-list="none:all' : '') + '"><td>Givers with no statement' + (noneTotal ? '<span class="go">View</span>' : '') + '</td><td class="number">' + n(noneTotal) + '</td></tr>';
        $('noneNote').textContent = 'Only tax-deductible gifts count toward the $' + d.minimum + ' minimum. Statement Option None is usually on purpose (a business, or someone who asked); check the list once a year.';

        $('lapsedBody').innerHTML = row('People', d.lapsed, 'lapsed', false);

        var issues = [];
        if (addrIssues) issues.push('<strong>' + addrIssues + ' mailed statements</strong> will not be mailed or may not arrive (address, bad-address flag or Do Not Mail).');
        if (d.onlineInvite + d.onlineNoEmail) issues.push('<strong>' + (d.onlineInvite + d.onlineNoEmail) + ' electronic-only statements</strong> have no TouchPoint account to read them in' + (d.excl ? '' : ' (they are still mailed, since your run does not exclude electronic only)') + '.');
        if (N.SpouseNone || N.JointNoHead) issues.push('<strong>' + ((N.SpouseNone || 0) + (N.JointNoHead || 0)) + ' married givers</strong> get no joint statement because of how the couple is set up.');
        if (d.gone) issues.push('<strong>' + d.gone + ' statements</strong> are made under someone who has died or is archived. Decide where each should go.');
        if (N.OptionNone) issues.push('<strong>' + N.OptionNone + ' givers</strong> have Statement Option None. Check that is what they want.');
        if (issues.length) { $('issuesList').innerHTML = issues.map(function(t){ return '<li>' + t + '</li>'; }).join(''); $('keyIssues').style.display = 'block'; }
    }

    // ---- a list
    function open(key){
        list = key; people = [];
        var L = LISTS[key] || [key, ''];
        $('mTitle').textContent = L[0] + ' (' + year + ')';
        $('mFix').innerHTML = L[1] ? '<strong>How to fix:</strong> ' + L[1] : ''; $('mFix').style.display = L[1] ? 'block' : 'none';
        $('mTagged').style.display = 'none'; $('mFilter').value = ''; $('mCount').textContent = '';
        ['fEmail', 'fCell', 'fFrom'].forEach(function(id){ $(id).value = ''; });
        $('mTag').disabled = true; $('mTag').textContent = 'Tag these people';
        $('mBody').innerHTML = '<div class="loading">Loading...</div>';
        $('saModal').classList.add('active');
        post({action: 'get_list', list: key}, function(d){
            if (!d.success) { $('mBody').innerHTML = '<div class="no-data">' + esc(d.error || 'Could not load') + '</div>'; return; }
            people = d.people || []; $('mTag').disabled = !people.length; draw();
        });
    }
    // column filters: has or has no email or cell, personal or family address
    function pick(v, has){ return !v || (v === 'has' ? !!has : !has); }
    function shown(){
        var f = $('mFilter').value.trim().toLowerCase(), fe = $('fEmail').value, fc = $('fCell').value, ff = $('fFrom').value;
        return people.filter(function(p){
            return pick(fe, p.email) && pick(fc, p.cell) && (!ff || p.from === ff) &&
                (!f || [p.name, p.address, p.city, p.email, p.note].join(' ').toLowerCase().indexOf(f) > -1);
        });
    }
    function filtered(){ return !!($('mFilter').value.trim() || $('fEmail').value || $('fCell').value || $('fFrom').value); }
    // the words added to the tag name, so a filtered tag is not mistaken for the whole list
    function suffix(){
        var w = [];
        if ($('fEmail').value) w.push($('fEmail').value === 'has' ? 'Has Email' : 'No Email');
        if ($('fCell').value) w.push($('fCell').value === 'has' ? 'Has Cell' : 'No Cell');
        if ($('fFrom').value) w.push($('fFrom').value);
        if ($('mFilter').value.trim()) w.push('Filtered');
        return w.join(' ');
    }
    function draw(){
        var P = shown();
        $('mCount').textContent = P.length === people.length ? people.length + ' people' : P.length + ' of ' + people.length + ' people';
        ['fEmail', 'fCell', 'fFrom'].forEach(function(id){ $(id).classList.toggle('on', !!$(id).value); });
        $('fClear').style.display = filtered() ? '' : 'none';
        $('mTag').textContent = 'Tag these ' + P.length + (P.length === 1 ? ' person' : ' people');
        $('mTag').disabled = !P.length; $('mCsv').disabled = !P.length;
        if (!P.length) { $('mBody').innerHTML = '<div class="no-data">No people match</div>'; return; }
        var h = '<table><thead><tr><th>Name</th><th>Address</th><th>From</th><th>Email</th><th>Cell</th><th>Problem</th><th>Note</th></tr></thead><tbody>';
        P.forEach(function(p){
            var addr = [p.address, p.city, p.state, p.zip].filter(function(x){ return x; }).join(', ');
            h += '<tr><td><a href="/Person2/' + p.id + '#tab-giving" target="_blank">' + esc(p.name) + '</a></td><td>' + (addr ? esc(addr) : '<span class="tagx">None</span>') + '</td>' +
                '<td>' + (p.from === 'Personal' ? '<span class="tagx info">Personal</span>' : esc(p.from)) + '</td><td>' + esc(p.email || '') + '</td><td>' + esc(p.cell || '') + '</td>' +
                '<td><span class="tagx">' + esc(p.issue) + '</span></td><td class="note">' + esc(p.note || '') + '</td></tr>';
        });
        $('mBody').innerHTML = h + '</tbody></table>';
    }
    function tag(){
        var P = shown();
        $('mTag').disabled = true; $('mTag').textContent = 'Tagging...';
        post({action: 'tag_list', list: list, ids: P.map(function(p){ return p.id; }).join(','), suffix: filtered() ? suffix() : ''}, function(d){
            draw();
            if (!d.success) { $('mTagged').style.display = 'block'; $('mTagged').textContent = d.error || 'Could not tag'; return; }
            $('mTagged').style.display = 'block';
            $('mTagged').innerHTML = 'Tagged ' + d.count + ' people as <strong>' + esc(d.tag) + '</strong> (running it again replaces the tag). ' +
                '<a href="/Tags?tag=' + encodeURIComponent(d.tag) + '" target="_blank">Open the tag</a>, then use the blue toolbar: Email to write to them, Update Fields to change Statement Options, Electronic Statement, Do Not Mail or Bad Address Flag for everyone at once, or Export.';
        });
    }
    function csv(){
        var cols = ['id', 'name', 'address', 'city', 'state', 'zip', 'from', 'email', 'cell', 'issue', 'note'];
        var q = function(v){ v = String(v == null ? '' : v); return /[",\\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
        var lines = [['PeopleId', 'Name', 'Address', 'City', 'State', 'Zip', 'Address from', 'Email', 'Cell', 'Problem', 'Note'].join(',')];
        shown().forEach(function(p){ lines.push(cols.map(function(c){ return q(p[c]); }).join(',')); });
        var a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([lines.join('\\r\\n')], {type: 'text/csv'}));
        a.download = 'statement-audit-' + year + '-' + list.replace(/[^a-z]+/gi, '-').toLowerCase() + '.csv';
        document.body.appendChild(a); a.click(); setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); }, 500);
    }
    function close(){ $('saModal').classList.remove('active'); }

    document.querySelector('.sa').addEventListener('click', function(e){ var r = e.target.closest('tr[data-list]'); if (r) open(r.getAttribute('data-list')); });
    $('yearSelect').addEventListener('change', load);
    $('refreshBtn').addEventListener('click', load);
    $('exclSwitch').addEventListener('change', function(){ excl = this.checked; try { localStorage.setItem('tpxiStatementAuditExcl', excl ? '1' : '0'); } catch (e) {} load(); });
    $('mClose').addEventListener('click', close);
    $('saModal').addEventListener('click', function(e){ if (e.target === this) close(); });
    document.addEventListener('keydown', function(e){ if (e.key === 'Escape') close(); });
    $('mFilter').addEventListener('input', draw);
    ['fEmail', 'fCell', 'fFrom'].forEach(function(id){ $(id).addEventListener('change', draw); });
    $('fClear').addEventListener('click', function(){ $('mFilter').value = ''; ['fEmail', 'fCell', 'fFrom'].forEach(function(id){ $(id).value = ''; }); draw(); });
    $('mTag').addEventListener('click', tag);
    $('mCsv').addEventListener('click', csv);
    // a newer Statement Audit on the TPxi script service: asked from the browser (TouchPoint's own
    // server calls are often challenged by Cloudflare), offered only when it is NEWER, compared
    // number by number so 2.10.0 beats 2.9.0
    (function(){
        var MINE = ''' + safe_json(SA_VERSION) + ''', SID = ''' + safe_json(DC_SCRIPT_ID) + ''';
        function cmp(a, b){ var x = String(a || '').split('.'), y = String(b || '').split('.');
            for (var i = 0; i < Math.max(x.length, y.length); i++) { var p = parseInt(x[i], 10) || 0, q = parseInt(y[i], 10) || 0; if (p !== q) return p > q ? 1 : -1; } return 0; }
        function show(v){
            var el = $('saUpd'); el.style.display = 'flex';
            el.innerHTML = '<span><strong>A newer Statement Audit is out: ' + esc(v) + '</strong> You have ' + esc(MINE) + '. Updating changes nothing in TouchPoint but this page.</span>' +
                '<span><button type="button" id="saUpdGo">Update now</button> <span id="saUpdSt"></span></span>';
            $('saUpdGo').onclick = function(){
                var b = this, st = $('saUpdSt'); b.disabled = true; st.textContent = 'Updating...';
                var parts = location.pathname.split('/'), name = '';
                for (var i = 0; i < parts.length; i++) { if (parts[i] === 'PyScriptForm' || parts[i] === 'PyScript') name = decodeURIComponent(parts[i + 1] || ''); }
                post({action: 'apply_update', script_name: name}, function(r){ st.textContent = r.message || ''; if (r.success) setTimeout(function(){ location.reload(); }, 800); else b.disabled = false; });
            };
        }
        try {
            var x = new XMLHttpRequest(); x.open('GET', ''' + safe_json(DC_API_BASE + '/script-versions?s=' + DC_SCRIPT_ID + '&v=' + SA_VERSION) + ''', true); x.timeout = 5000;
            x.onreadystatechange = function(){ if (x.readyState !== 4 || x.status !== 200) return; try { var v = JSON.parse(x.responseText)[SID]; if (v && cmp(v, MINE) > 0) show(v); } catch (e) {} };
            x.send();
        } catch (e) {}
    })();
    load();
})();
</script>
'''
    model.Form = html
