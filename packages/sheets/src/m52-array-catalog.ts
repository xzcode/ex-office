// SPDX-License-Identifier: MIT
/** Second M52 slice: bounded native worksheet matrix and regression arrays. */
const rows=[
 ['MDETERM','math','array','=MDETERM({1,2;3,4})',1,1,false,false],
 ['MINVERSE','math','array','=MINVERSE({1,2;3,4})',1,1,false,true],
 ['MMULT','math','array1, array2','=MMULT({1,2;3,4},{5;6})',2,2,false,true],
 ['MUNIT','math','dimension','=MUNIT(3)',1,1,true,true],
 ['FREQUENCY','statistical','data_array, bins_array','=FREQUENCY(A1:A10,B1:B3)',2,2,false,true],
 ['LINEST','statistical','known_y, [known_x], [const], [stats]','=LINEST(A1:A5,B1:B5)',1,4,false,true],
 ['LOGEST','statistical','known_y, [known_x], [const], [stats]','=LOGEST(A1:A5,B1:B5)',1,4,false,true],
 ['TREND','statistical','known_y, [known_x], [new_x], [const]','=TREND(A1:A5,B1:B5,C1:C3)',1,4,false,true],
 ['GROWTH','statistical','known_y, [known_x], [new_x], [const]','=GROWTH(A1:A5,B1:B5,C1:C3)',1,4,false,true],
] as const;
export const M52_ARRAY_FUNCTIONS=rows.map(([name,category,parameters,example,min,max,future,array])=>({name,category,parameters,example,min,max,future,array,mode:'range' as const}));
export const M52_ARRAY_NAMES=M52_ARRAY_FUNCTIONS.map(f=>f.name);
export const M52_ARRAY_FUTURE_NAMES=M52_ARRAY_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_ARRAY_RESULT_NAMES:ReadonlySet<string>=new Set(M52_ARRAY_FUNCTIONS.filter(f=>f.array).map(f=>f.name));
export const M52_ARRAY_BY_NAME:ReadonlyMap<string,typeof M52_ARRAY_FUNCTIONS[number]>=new Map(M52_ARRAY_FUNCTIONS.map(f=>[f.name,f]));
