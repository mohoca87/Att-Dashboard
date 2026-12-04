const { normalizeText } = require('./timeConverter');

function normalizeLob(value) {
  return normalizeText(value || 'Unspecified')
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function getUniqueLobs(records) {
  const map = new Map();

  for (const record of records) {
    const lob = record.lob || 'Unspecified';
    const key = normalizeLob(lob);

    if (!map.has(key)) {
      map.set(key, lob);
    }
  }

  return Array.from(map.values()).sort((a, b) => a.localeCompare(b));
}

function filterRecordsByLob(records, selectedLobs = []) {
  if (!Array.isArray(selectedLobs) || selectedLobs.length === 0) {
    return records;
  }

  const normalized = selectedLobs.map(normalizeLob);

  if (normalized.includes('all lobs') || normalized.includes('all')) {
    return records;
  }

  return records.filter((record) =>
    normalized.includes(normalizeLob(record.lob || 'Unspecified'))
  );
}

function normalizeTl(value) {
  return normalizeText(value || 'Unassigned')
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function getUniqueTls(records) {
  const map = new Map();

  for (const record of records) {
    const tl = normalizeText(record.tl) || 'Unassigned';
    const key = normalizeTl(tl);

    if (!map.has(key)) {
      map.set(key, tl);
    }
  }

  return Array.from(map.values()).sort((a, b) => a.localeCompare(b));
}

function filterRecordsByTl(records, selectedTls = []) {
  if (!Array.isArray(selectedTls) || selectedTls.length === 0) {
    return records;
  }

  const normalized = selectedTls.map(normalizeTl);

  if (normalized.includes('all tls') || normalized.includes('all')) {
    return records;
  }

  return records.filter((record) =>
    normalized.includes(normalizeTl(record.tl || 'Unassigned'))
  );
}

module.exports = {
  normalizeLob,
  getUniqueLobs,
  filterRecordsByLob,
  normalizeTl,
  getUniqueTls,
  filterRecordsByTl
};