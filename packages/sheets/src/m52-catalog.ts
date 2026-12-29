// SPDX-License-Identifier: MIT
/** Statistical compatibility functions using the existing bounded range evaluator. */
const rows=[
 ['PERCENTRANK','array, x, [significance]','=PERCENTRANK(A1:A5,3)',2,3,false],
 ['PERCENTRANK.INC','array, x, [significance]','=PERCENTRANK.INC(A1:A5,3)',2,3,true],
 ['PERCENTRANK.EXC','array, x, [significance]','=PERCENTRANK.EXC(A1:A5,3)',2,3,true],
 ['PROB','x_range, prob_range, lower_limit, [upper_limit]','=PROB(A1:A4,B1:B4,1,3)',3,4,false],
 ['CHITEST','actual_range, expected_range','=CHITEST(A1:B2,C1:D2)',2,2,false],
 ['CHISQ.TEST','actual_range, expected_range','=CHISQ.TEST(A1:B2,C1:D2)',2,2,true],
 ['FTEST','array1, array2','=FTEST(A1:A5,B1:B5)',2,2,false],
 ['F.TEST','array1, array2','=F.TEST(A1:A5,B1:B5)',2,2,true],
 ['TTEST','array1, array2, tails, type','=TTEST(A1:A5,B1:B5,2,1)',4,4,false],
 ['T.TEST','array1, array2, tails, type','=T.TEST(A1:A5,B1:B5,2,3)',4,4,true],
 ['ZTEST','array, x, [sigma]','=ZTEST(A1:A5,3)',2,3,false],
 ['Z.TEST','array, x, [sigma]','=Z.TEST(A1:A5,3)',2,3,true],
] as const;
export const M52_FUNCTIONS=rows.map(([name,parameters,example,min,max,future])=>({name,category:'statistical' as const,parameters,example,min,max,future,mode:'range' as const}));
export type M52Function=typeof M52_FUNCTIONS[number];
export const M52_NAMES=M52_FUNCTIONS.map(f=>f.name);
export const M52_FUTURE_NAMES=M52_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_BY_NAME:ReadonlyMap<string,M52Function>=new Map(M52_FUNCTIONS.map(f=>[f.name,f]));
