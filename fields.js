// How spreadsheet columns appear in the app. `match` is tested against the
// column heading (lower case, dots removed, spaces collapsed). Headings that
// match nothing are treated as daily doses, so new columns added in Excel
// show up on their own.
window.FIELD_DEFS = {
  groups: [
    { id: 'body', title: 'Weight' },
    { id: 'day', title: 'Food & training', stack: true },
    { id: 'vitals', title: 'Vitals', hideUnused: true },
    { id: 'doses', title: 'Doses', hideUnused: true },
    { id: 'notes', title: 'Notes', stack: true },
    { id: 'other', title: 'Other' },
  ],
  fields: [
    { key: 'wtam', match: /^(weight|am weight|wt am|am)$/, group: 'body', type: 'number', label: 'Morning', unit: 'lb' },
    { key: 'wtpm', match: /^(pm weight|wt pm|pm)$/, group: 'body', type: 'number', label: 'Evening', unit: 'lb' },
    { key: 'nutrition', match: /^nutrition$/, group: 'day', type: 'choice', label: 'Nutrition', chips: 4 },
    { key: 'training', match: /^training$/, group: 'day', type: 'choice', label: 'Training', chips: 6 },
    { key: 'cardio', match: /^cardio$/, group: 'day', type: 'choice', label: 'Cardio', chips: 4 },
    { key: 'bpam', match: /^(bp|bp am|am bp)$/, group: 'vitals', type: 'bp', label: 'Blood pressure' },
    { key: 'bppm', match: /^(bp pm|pm bp)$/, group: 'vitals', type: 'bp', label: 'Blood pressure PM' },
    { key: 'bgam', match: /^(bg|bg am|glucose)$/, group: 'vitals', type: 'number', label: 'Glucose', unit: 'mg/dL' },
    { key: 'bgpm', match: /^(bg pm|glucose pm)$/, group: 'vitals', type: 'number', label: 'Glucose PM', unit: 'mg/dL' },
    { key: 'hr', match: /^(hr|heart rate)$/, group: 'vitals', type: 'number', label: 'Heart rate', unit: 'bpm' },
    { key: 'bm', match: /^bm$/, group: 'vitals', type: 'text', label: 'BM' },
    { key: 'notes', match: /^notes$/, group: 'notes', type: 'textarea', label: 'Notes' },
  ],
  // Later heading rows in the sheet leave these blank, so they keep the
  // column they had in the heading row before.
  inherited: ['nutrition', 'training', 'cardio', 'notes'],
  // Always shown even when unused lately.
  alwaysShow: ['bpam', 'bgam', 'hr'],
  dose: { key: 'dose', group: 'doses', type: 'dose' },
  unlabelled: { key: 'unlabelled', group: 'other', type: 'text' },
};
