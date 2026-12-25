// node heavier/test.cjs : checks the import parsers against each supported shape
const P = require('./parse.js'), a = require('assert');
const n = P.notes('Chest\nIncline bench haltère 34kg 11 reps\nTri ext 8 reps 82kg\nChest fly 107jg 15 reps\nHammer dumbbell curl 20kg 10 reps each\n150 pull-ups\n12/03/2026\nSquat 100kg x 8 x 3\nBench 3x10 60kg\nRow 80x8\nLeg curl').lifts;
a.deepEqual(n[0], { d: '', ex: 'Incline bench haltère', w: 34, r: 11 }); a.deepEqual(n[1], { d: '', ex: 'Tri ext', w: 82, r: 8 });
a.equal(n[2].w, 107); a.equal(n[3].ex, 'Hammer dumbbell curl'); a.deepEqual(n[4], { d: '', ex: 'Pull-ups', w: 0, r: 150 });
a.equal(n.filter(x => x.ex === 'Squat' && x.d === '2026-03-12' && x.r === 8).length, 3); a.equal(n.filter(x => x.ex === 'Bench' && x.w === 60 && x.r === 10).length, 3);
a.deepEqual(n.at(-1), { d: '2026-03-12', ex: 'Row', w: 80, r: 8 });
const t = s => P.table(P.csv(s));
a.deepEqual(t('Date,Workout Name,Duration,Exercise Name,Set Order,Weight,Reps\n2026-01-05 18:00:00,"Push, A",1h,"Bench Press (Barbell)",1,100,8').lifts, [{ d: '2026-01-05', ex: 'Bench Press (Barbell)', w: 100, r: 8 }]);
a.deepEqual(t('"title","start_time","exercise_title","exercise_notes","weight_lbs","reps"\n"Push","5 Jan 2026, 18:00","Squat","",225,5').lifts, [{ d: '2026-01-05', ex: 'Squat', w: 102.1, r: 5 }]);
const m = t('Date,Meal,Calories,Fat (g),Saturated Fat,Protein (g),Carbohydrates (g)\n2026-01-05,Lunch,"1,040",20,5,40,50\n2026-01-05,Lunch,100,1,1,2,3');
a.deepEqual(m.food, [{ d: '2026-01-05', n: 'Lunch', k: 1140, p: 42, c: 53, f: 21 }]);
a.deepEqual(t('Date,Weight\n01/05/2026,80.5\n01/15/2026,80').kg, { '2026-01-05': 80.5, '2026-01-15': 80 });
const mf = P.table([['Date', 'Expenditure', 'Calories (kcal)', 'Target Calories (kcal)', 'Protein (g)'], [new Date(2026, 0, 5), 2800, 2500, 2400, 180]]);
a.deepEqual([mf.food[0].d, mf.food[0].k, mf.food[0].p], ['2026-01-05', 2500, 180]);
const h = P.health(), x = '<Record type="HKQuantityTypeIdentifierBodyMass" unit="kg" startDate="2026-01-05 08:00:00 +0000" value="81.2"/><Record type="HKQuantityTypeIdentifierDietaryEnergyConsumed" unit="kcal" startDate="2026-01-05 12:00:00 +0000" value="640"/><Correlation type="Food"><Record type="HKQuantityTypeIdentifierDietaryEnergyConsumed" unit="kcal" startDate="2026-01-05 12:00:00 +0000" value="640"/></Correlation>';
for (let i = 0; i < x.length; i += 37) h.push(x.slice(i, i + 37));
const r = h.done(); a.equal(r.kg['2026-01-05'], 81.2); a.equal(r.food[0].k, 640);
console.log('parsers ok');
