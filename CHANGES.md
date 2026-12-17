# Christmas Loan Promo form: pending edits

These are the changes worked out for the JFC Coop Christmas Loan Promo web app
(Google Apps Script: `Index.html` + `Code.gs`). Apply each one with
**Ctrl + F** (search) and paste, then **Save** and redeploy:
**Deploy → Manage deployments → ✏️ → Version: New version → Deploy**.

`Code.gs` in this repository already has the Code.gs edits below (1, F and G)
applied. Its sheet ID and email addresses are placeholders
(`YOUR_RESPONSES_SHEET_ID`, `loans@example.com`): put the real values back in
the Apps Script editor before saving, or the form will not work.

`Index.html` is not in this repository. It embeds the logo as a long base64
image, so edit it in place rather than retyping it.

---

## 1. Confirmation wording: "Please expect an update until December 22, 2026."

### Index.html: success screen

Search `var done = function(res){` and replace the whole block (down to its `};`) with:

```javascript
    var done = function(res){
      $('sName').textContent = d.firstName;
      $('sRef').textContent = res.ref;
      $('sEmail').textContent = d.email;
      $('sNext').innerHTML = '📎 Your documents were uploaded securely. Please expect an update until December 22, 2026.';
      form.style.display = 'none'; $('nav').style.display = 'none'; $('progress').style.display = 'none';
      $('success').classList.add('show');
      $('card').scrollIntoView({ behavior:'smooth', block:'start' });
      confetti();
    };
```

### Code.gs: confirmation email

Search `contact you` and replace that line with:

```javascript
    '<p>Thank you! We received your Multi-Purpose Loan application. Please expect an update until December 22, 2026.</p>' +
```

---

## 2. Step 9 document option follows the company chosen in Step 5

- Any SBU (including Member's Dependent): only "upload payslip & ID" can be chosen.
- Retained Member: only "I am a Retained Member" can be chosen.
- Changing the company clears a choice that is no longer allowed, and its uploads.

## 3. Member's Dependent also answers "current status"

Same Employed / With Business / Unemployed choice as Retained Members, with the
heading "Member's Dependent: what is your current status?". Shown on the Review
page and saved in the sheet's "Retained Member Status" column.

### Index.html, edit A: hint line under the Step 9 options

Search `id="docsSum"` and replace the two lines with:

```html
        <small class="err">Please choose one.</small>
        <small class="hint" id="docHint"></small>
        <div class="docs-sum" id="docsSum"></div>
```

### Index.html, edit B: status heading gets an id

Search `what is your current status` and replace the line with:

```html
          <span class="lbl" id="statusLbl">⭐ Retained Member: what is your current status? <span class="req">*</span></span>
```

### Index.html, edit C: replace the whole `applyRetainedLock` function

From `function applyRetainedLock(){` down to the line before
`co.addEventListener('change', applyRetainedLock);`:

```javascript
  function applyRetainedLock(){
    var sel = (form.querySelector('[name=company]:checked') || {}).value, ret = sel === 'Retained Member';
    var dep = sel === "Member's Dependent", askStatus = ret || dep;
    EMP_IDS.forEach(function(id){
      var el = $(id);
      if (ret) el.value = '';
      el.disabled = ret; el.required = !ret;
      el.closest('.field').classList.remove('invalid');
    });
    $('empFields').style.display = ret ? 'none' : '';
    // Step 6: superior name & position not applicable for Retained Members (contact number stays open)
    ['supName', 'supPosition'].forEach(function(id){
      var el = $(id), f = el.closest('.field');
      if (ret) el.value = '';
      el.disabled = ret; el.required = !ret;
      el.placeholder = ret ? 'Not applicable for Retained Members' : '';
      f.classList.toggle('locked-field', ret); f.classList.remove('invalid');
    });
    $('supNote').style.display = ret ? '' : 'none';
    // Current status: asked of Retained Members and Member's Dependents
    $('statusLbl').innerHTML = (ret ? '⭐ Retained Member' : "👨‍👩‍👧 Member's Dependent") + ': what is your current status? <span class="req">*</span>';
    $('retainedBox').style.display = askStatus ? '' : 'none';
    $('retainedBox').classList.remove('invalid');
    [].forEach.call(document.querySelectorAll('[name=retainedStatus]'), function(r, k){
      if (!askStatus) r.checked = false;
      r.required = askStatus && k === 0;
    });
    // Step 9: SBU employees must upload payslip + ID; only Retained Members can choose the Retained option
    var cleared = false;
    [].forEach.call(document.querySelectorAll('[name=payslip]'), function(r){
      var allowed = ret ? r.value === 'retained' : r.value === 'send';
      r.disabled = !allowed;
      r.closest('.opt').classList.toggle('locked', !allowed);
      r.closest('.opt').title = allowed ? '' : (ret ? 'Not available for Retained Members' : 'Only for members who chose "Retained Member" as their company');
      if (!allowed && r.checked) { r.checked = false; cleared = true; }
    });
    if (cleared) { savedMode = null; DOCS.payslip = []; DOCS.id = []; }
    $('docHint').textContent = ret
      ? '⭐ As a Retained Member, please upload your latest company ID.'
      : '📎 The Retained Member option is only for members who chose "Retained Member" as their company.';
    updateDocsSummary();
  }
```

### Index.html, edit D: keep the dependent's status when sending

Search `else d.retainedStatus = '';` and replace with:

```javascript
    else if (d.company !== "Member's Dependent") d.retainedStatus = '';
```

### Index.html, edit E: show the status on the Review page

Search `['Employment', 4,` and replace that whole line with:

```javascript
      ['Employment', 4, d.company === 'Retained Member' ? [['Company', d.company], ['Current status', d.retainedStatus || '—']]
        : [['Company', d.company]].concat(d.company === "Member's Dependent" ? [['Current status', d.retainedStatus || '—']] : [],
          [['Location', d.location || '—'], ['Position', d.position || '—'], ['Employee/SAP No.', d.employeeNo || '—'], ['Date of employment', fmtDate(d.dateEmployed)]])],
```

### Code.gs, edit F: server check for the document option

Search `Invalid document option` and replace that line with:

```javascript
  if (['send', 'retained'].indexOf(d.payslip) < 0) throw new Error('Invalid document option.');
  if (retainedCo && d.payslip !== 'retained') throw new Error('Retained Members must choose "I am a Retained Member" and upload their latest company ID.');
  if (!retainedCo && d.payslip !== 'send') throw new Error('Please upload your 1-month recent payslip and valid ID. The Retained Member option is only for Retained Members.');
```

### Code.gs, edit G: accept the dependent's status

Search `} else { d.retainedStatus = ''; }` and replace with:

```javascript
  } else if (d.company === "Member's Dependent") {
    if (RETAINED_STATUSES.indexOf(d.retainedStatus) < 0) throw new Error('Please choose your current status (Employed, With Business or Unemployed).');
  } else { d.retainedStatus = ''; }
```

---

## Status

None of these edits have been run or tested. After applying and redeploying,
test one SBU application, one Retained Member application and one Member's
Dependent application, and check the confirmation email wording.
