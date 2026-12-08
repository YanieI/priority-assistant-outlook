import test from 'node:test';
import assert from 'node:assert/strict';
import {mailRangeBounds,rangeDateDefaults,selectMailRange} from '../public/mail-range.js';

test('the default is a moving seven-day window rather than a demonstration date',()=>{
  const first=mailRangeBounds({}, {now:'2026-11-12T10:20:00Z'});
  assert.deepEqual(first,{range:'7d',since:'2026-11-05T10:20:00.000Z',until:null});
  assert.equal(mailRangeBounds({}, {now:'2026-11-13T10:20:00Z'}).since,'2026-11-06T10:20:00.000Z');
  assert.deepEqual(rangeDateDefaults({now:'2026-12-31T18:00:00Z',timeZone:'Asia/Shanghai'}),{startDate:'2026-12-26',endDate:'2027-01-01'});
});
test('custom dates include the whole last day in the chosen timezone',()=>{
  const bounds=mailRangeBounds({range:'custom',startDate:'2025-02-03',endDate:'2025-02-03'},{timeZone:'Asia/Shanghai'});
  assert.equal(bounds.since,'2025-02-02T16:00:00.000Z');assert.equal(bounds.until,'2025-02-03T16:00:00.000Z');
  const items=[{id:'before',receivedAt:'2025-02-02T15:59:59Z'},{id:'first',receivedAt:bounds.since},{id:'last',receivedAt:'2025-02-03T15:59:59.999Z'},{id:'after',receivedAt:bounds.until},{id:'unknown',receivedAt:null}];
  const result=selectMailRange(items,bounds);
  assert.deepEqual(result.emails.map(e=>e.id),['first','last']);assert.equal(result.excluded,2);assert.equal(result.unknownDates,1);
  assert.equal(selectMailRange(items,mailRangeBounds({range:'all'})).emails.length,5);
});
test('a daylight-saving date uses calendar midnights rather than adding 24 hours',()=>{
  const bounds=mailRangeBounds({range:'custom',startDate:'2026-03-08',endDate:'2026-03-08'},{timeZone:'America/New_York'});
  assert.equal(Date.parse(bounds.until)-Date.parse(bounds.since),23*60*60*1000);
});
test('incomplete, impossible and inverted custom date ranges fail before importing',()=>{
  for(const selection of [{range:'custom'},{range:'custom',startDate:'2026-02-30',endDate:'2026-03-01'},{range:'custom',startDate:'2026-11-12',endDate:'2026-11-11'},{range:'invalid'}])assert.throws(()=>mailRangeBounds(selection));
});
