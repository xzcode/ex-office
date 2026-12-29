// SPDX-License-Identifier: MIT
/** Fourth M52 slice: contextual aggregates, lookup and text utilities. */
const rows=[
 ['SUBTOTAL','math','function_num, ref1, [ref2], …','=SUBTOTAL(109,A1:A10)',false,false],
 ['AGGREGATE','math','function_num, options, ref1, [ref2], …','=AGGREGATE(9,7,A1:A10)',true,false],
 ['LOOKUP','lookup','lookup_value, lookup_vector, [result_vector]','=LOOKUP(2,A1:A5,B1:B5)',false,false],
 ['TEXTSPLIT','text','text, [col_delimiter], [row_delimiter], [ignore_empty], [match_mode], [pad_with]','=TEXTSPLIT("a,b;c,d",",",";")',true,true],
 ['DOLLAR','text','number, [decimals]','=DOLLAR(1234.567,2)',false,false],
] as const;
export const M52_UTILITY_FUNCTIONS=rows.map(([name,category,parameters,example,future,array])=>({name,category,parameters,example,future,array,mode:'range' as const}));
export const M52_UTILITY_NAMES=M52_UTILITY_FUNCTIONS.map(f=>f.name);
export const M52_UTILITY_FUTURE_NAMES=M52_UTILITY_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_UTILITY_ARRAY_NAMES:ReadonlySet<string>=new Set(M52_UTILITY_FUNCTIONS.filter(f=>f.array).map(f=>f.name));
