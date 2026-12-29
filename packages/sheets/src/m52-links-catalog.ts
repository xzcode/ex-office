// SPDX-License-Identifier: MIT
const rows=[
 ['ECMA.CEILING','math','number, significance','=ECMA.CEILING(-7,2)',false,false],
 ['HYPERLINK','lookup','link_location, [friendly_name]','=HYPERLINK("#A1","Go to A1")',false,false],
 ['INFO','information','type_text','=INFO("recalc")',false,false],
 ['PHONETIC','text','reference','=PHONETIC(A1)',false,false],
 ['FILTERXML','text','xml, xpath','=FILTERXML("<r><v>one</v><v>two</v></r>","//v")',true,true],
] as const;
export const M52_LINKS_FUNCTIONS=rows.map(([name,category,parameters,example,future,array])=>({name,category,parameters,example,future,array}));
export const M52_LINKS_NAMES=M52_LINKS_FUNCTIONS.map(f=>f.name);
export const M52_LINKS_FUTURE_NAMES=M52_LINKS_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_LINKS_ARRAY_NAMES:ReadonlySet<string>=new Set(M52_LINKS_FUNCTIONS.filter(f=>f.array).map(f=>f.name));
