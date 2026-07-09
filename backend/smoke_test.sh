#!/bin/bash
# Smoke test script for gost-checker backend. Assumes server running on :8000
# and a fresh (or known-state) database.
set -e
BASE="http://localhost:8000"
DOCX_PATH="${1:-/sessions/festive-wonderful-ramanujan/localdata/test_doc.docx}"
EMAIL="admin_smoke_$(date +%s)@example.com"
PASSWORD="TestPass123!"

echo "=== 1. REGISTER (first user -> should be admin) ==="
REG_RESP=$(curl -s -X POST "$BASE/api/auth/register" -H "Content-Type: application/json" \
  -d "{\"email\":\"$EMAIL\",\"password\":\"$PASSWORD\",\"full_name\":\"Admin Smoke\"}")
echo "$REG_RESP"
ROLE=$(echo "$REG_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['user']['role'])")
echo "Role of first registered user: $ROLE"
if [ "$ROLE" == "admin" ]; then echo "PASS: first user is admin"; else echo "FAIL: first user role is $ROLE"; fi

echo
echo "=== 2. LOGIN ==="
LOGIN_RESP=$(curl -s -X POST "$BASE/api/auth/login" -H "Content-Type: application/json" \
  -d "{\"email\":\"$EMAIL\",\"password\":\"$PASSWORD\"}")
TOKEN=$(echo "$LOGIN_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['access_token'])")
if [ -n "$TOKEN" ]; then echo "PASS: login returned token"; else echo "FAIL: no token"; fi
AUTH="Authorization: Bearer $TOKEN"

echo
echo "=== 2b. GET /api/auth/me ==="
curl -s "$BASE/api/auth/me" -H "$AUTH"
echo

echo
echo "=== 3. GET /api/rulesets ==="
RULESETS=$(curl -s "$BASE/api/rulesets" -H "$AUTH")
echo "$RULESETS"
GOST_ID=$(echo "$RULESETS" | python3 -c "import json,sys
data=json.load(sys.stdin)
for r in data:
    if r['code']=='STO_02068410_004':
        print(r['id'])")
CUSTOM_ID=$(echo "$RULESETS" | python3 -c "import json,sys
data=json.load(sys.stdin)
for r in data:
    if r['code']=='CUSTOM_STO_DEMO':
        print(r['id'])")
echo "GOST ruleset id=$GOST_ID, CUSTOM ruleset id=$CUSTOM_ID"
if [ -n "$GOST_ID" ] && [ -n "$CUSTOM_ID" ]; then echo "PASS: both rulesets found"; else echo "FAIL: rulesets missing"; fi

echo
echo "=== 4. Upload test docx ==="
UPLOAD_RESP=$(curl -s -X POST "$BASE/api/documents" -H "$AUTH" -F "file=@$DOCX_PATH;type=application/vnd.openxmlformats-officedocument.wordprocessingml.document")
echo "$UPLOAD_RESP" | python3 -m json.tool | head -40
DOC_ID=$(echo "$UPLOAD_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['id'])")
PAGE_COUNT=$(echo "$UPLOAD_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['page_count_approx'])")
echo "Uploaded doc id=$DOC_ID page_count_approx=$PAGE_COUNT"
if [ -n "$DOC_ID" ]; then echo "PASS: document uploaded and parsed"; else echo "FAIL: upload failed"; fi
if [ "$PAGE_COUNT" == "2" ]; then echo "PASS: page count approx = 2 (page break detected)"; else echo "WARN: page count approx = $PAGE_COUNT (expected 2)"; fi

echo
echo "=== 5. Run check against STO_02068410_004 (no exclusions) ==="
CHECK_RESP=$(curl -s -X POST "$BASE/api/checks" -H "$AUTH" -H "Content-Type: application/json" \
  -d "{\"document_id\":$DOC_ID,\"ruleset_id\":$GOST_ID,\"excluded_pages\":[]}")
echo "$CHECK_RESP" | python3 -m json.tool
CHECK_ID=$(echo "$CHECK_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['check_run']['id'])")
RESULT=$(echo "$CHECK_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['check_run']['result'])")
ISSUE_COUNT=$(echo "$CHECK_RESP" | python3 -c "import json,sys;print(len(json.load(sys.stdin)['issues']))")
RULE_CODES=$(echo "$CHECK_RESP" | python3 -c "import json,sys;print(sorted(set(i['rule_code'] for i in json.load(sys.stdin)['issues'])))")
echo "check_id=$CHECK_ID result=$RESULT issue_count=$ISSUE_COUNT"
echo "rule codes flagged: $RULE_CODES"
if [ "$RESULT" == "has_issues" ]; then echo "PASS: result=has_issues as expected"; else echo "FAIL: expected has_issues"; fi
for code in margins font_name font_size alignment_justify list_markers structural_heading_format; do
  if echo "$RULE_CODES" | grep -q "$code"; then
    echo "PASS: rule '$code' triggered"
  else
    echo "FAIL: rule '$code' NOT triggered"
  fi
done

echo
echo "=== 5b. Verify the well-formatted paragraph (p5, GOST-compliant) was NOT flagged for font/justify/indent/spacing ==="
echo "$CHECK_RESP" | python3 -c "
import json,sys
data=json.load(sys.stdin)
good_text_snippet = 'оформлен полностью в соответствии'
paras = data['paragraphs']
target = [p for p in paras if good_text_snippet in p['text']]
if not target:
    print('FAIL: could not find the well-formatted paragraph in response')
else:
    p = target[0]
    if len(p['issue_ids']) == 0:
        print('PASS: well-formatted paragraph has zero issues (index=%d)' % p['index'])
    else:
        print('FAIL: well-formatted paragraph flagged with issue_ids=%s' % p['issue_ids'])
        for iss in data['issues']:
            if iss['id'] in p['issue_ids']:
                print('  ->', iss['rule_code'], iss['message'])
"

echo
echo "=== 6. Run check with page 2 excluded, confirm page-2 issues removed ==="
CHECK_RESP_EXCL=$(curl -s -X POST "$BASE/api/checks" -H "$AUTH" -H "Content-Type: application/json" \
  -d "{\"document_id\":$DOC_ID,\"ruleset_id\":$GOST_ID,\"excluded_pages\":[2]}")
echo "$CHECK_RESP_EXCL" | python3 -c "
import json,sys
data=json.load(sys.stdin)
issues = data['issues']
page2 = [i for i in issues if i['page_number']==2]
if len(page2)==0:
    print('PASS: no issues remain on excluded page 2 (total issues now: %d)' % len(issues))
else:
    print('FAIL: found %d issues still on page 2' % len(page2))
"
ISSUE_COUNT_BEFORE=$ISSUE_COUNT
ISSUE_COUNT_AFTER=$(echo "$CHECK_RESP_EXCL" | python3 -c "import json,sys;print(len(json.load(sys.stdin)['issues']))")
echo "issue_count before exclusion=$ISSUE_COUNT_BEFORE, after excluding page 2=$ISSUE_COUNT_AFTER"
if [ "$ISSUE_COUNT_AFTER" -lt "$ISSUE_COUNT_BEFORE" ]; then echo "PASS: excluding page 2 reduced issue count"; else echo "FAIL: issue count did not decrease"; fi

echo
echo "=== 7. Run check against CUSTOM_STO_DEMO (zero rules) ==="
CUSTOM_RESP=$(curl -s -X POST "$BASE/api/checks" -H "$AUTH" -H "Content-Type: application/json" \
  -d "{\"document_id\":$DOC_ID,\"ruleset_id\":$CUSTOM_ID,\"excluded_pages\":[]}")
echo "$CUSTOM_RESP" | python3 -m json.tool | head -20
CUSTOM_MSG=$(echo "$CUSTOM_RESP" | python3 -c "import json,sys;print(json.load(sys.stdin)['issues'][0]['message'])")
echo "message: $CUSTOM_MSG"
if [[ "$CUSTOM_MSG" == *"пока не заданы"* ]]; then echo "PASS: custom empty ruleset returns info placeholder"; else echo "FAIL: unexpected message"; fi

echo
echo "=== 8. GET /api/checks (history) ==="
curl -s "$BASE/api/checks" -H "$AUTH" | python3 -m json.tool

echo
echo "=== 9. GET /api/checks/{id} (detail re-view) ==="
curl -s "$BASE/api/checks/$CHECK_ID" -H "$AUTH" | python3 -c "import json,sys;d=json.load(sys.stdin);print('issues:',len(d['issues']),'paragraphs:',len(d['paragraphs']))"

echo
echo "=== 10. Admin: disable rule 'font_name' then re-run check, confirm rule no longer reported ==="
ADMIN_RULESETS=$(curl -s "$BASE/api/admin/rulesets" -H "$AUTH")
FONT_RULE_ID=$(echo "$ADMIN_RULESETS" | python3 -c "
import json,sys
data=json.load(sys.stdin)
for rs in data:
    if rs['code']=='STO_02068410_004':
        for r in rs['rules']:
            if r['code']=='font_name':
                print(r['id'])
")
echo "font_name rule id = $FONT_RULE_ID"
curl -s -X PATCH "$BASE/api/admin/rules/$FONT_RULE_ID" -H "$AUTH" -H "Content-Type: application/json" -d '{"is_enabled": false}'
echo
CHECK_RESP_2=$(curl -s -X POST "$BASE/api/checks" -H "$AUTH" -H "Content-Type: application/json" \
  -d "{\"document_id\":$DOC_ID,\"ruleset_id\":$GOST_ID,\"excluded_pages\":[]}")
RULE_CODES_2=$(echo "$CHECK_RESP_2" | python3 -c "import json,sys;print(sorted(set(i['rule_code'] for i in json.load(sys.stdin)['issues'])))")
echo "rule codes after disabling font_name: $RULE_CODES_2"
if echo "$RULE_CODES_2" | grep -q "font_name"; then
  echo "FAIL: font_name still reported after disabling"
else
  echo "PASS: font_name no longer reported after disabling"
fi

echo
echo "=== 11. Admin users list ==="
curl -s "$BASE/api/admin/users" -H "$AUTH" | python3 -m json.tool

echo
echo "=== 12. Non-admin cannot access /api/admin/users ==="
EMAIL2="user2_smoke_$(date +%s)@example.com"
curl -s -X POST "$BASE/api/auth/register" -H "Content-Type: application/json" \
  -d "{\"email\":\"$EMAIL2\",\"password\":\"$PASSWORD\",\"full_name\":\"Regular User\"}" > /tmp/reg2.json
ROLE2=$(python3 -c "import json;print(json.load(open('/tmp/reg2.json'))['user']['role'])")
echo "second registered user role = $ROLE2"
if [ "$ROLE2" == "user" ]; then echo "PASS: second user is NOT admin"; else echo "FAIL: second user role=$ROLE2"; fi
TOKEN2=$(python3 -c "import json;print(json.load(open('/tmp/reg2.json'))['access_token'])")
STATUS2=$(curl -s -o /dev/null -w "%{http_code}" "$BASE/api/admin/users" -H "Authorization: Bearer $TOKEN2")
echo "status for non-admin hitting /api/admin/users: $STATUS2"
if [ "$STATUS2" == "403" ]; then echo "PASS: non-admin gets 403"; else echo "FAIL: expected 403, got $STATUS2"; fi

echo
echo "=== SMOKE TEST COMPLETE ==="
