// SPDX-License-Identifier: MIT
/** Fifth M52 slice: special functions and reference/random utilities. */
const rows=[
 ['BESSELJ','engineering','x, n','=BESSELJ(1.9,2)',false,false],
 ['BESSELI','engineering','x, n','=BESSELI(1.5,1)',false,false],
 ['BESSELK','engineering','x, n','=BESSELK(1.5,1)',false,false],
 ['BESSELY','engineering','x, n','=BESSELY(2.5,1)',false,false],
 ['RANDARRAY','math','[rows], [columns], [min], [max], [whole_number]','=RANDARRAY(2,3,1,10,TRUE)',true,true],
 ['FORMULATEXT','lookup','reference','=FORMULATEXT(A1)',true,false],
 ['ISOMITTED','logical','argument','=ISOMITTED(A1)',true,false],
] as const;
export const M52_ENGINEERING_FUNCTIONS=rows.map(([name,category,parameters,example,future,array])=>({name,category,parameters,example,future,array}));
export const M52_ENGINEERING_NAMES=M52_ENGINEERING_FUNCTIONS.map(f=>f.name);
export const M52_ENGINEERING_FUTURE_NAMES=M52_ENGINEERING_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_ENGINEERING_ARRAY_NAMES:ReadonlySet<string>=new Set(M52_ENGINEERING_FUNCTIONS.filter(f=>f.array).map(f=>f.name));
