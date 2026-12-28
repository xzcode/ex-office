// SPDX-License-Identifier: MIT
/** Sixth M52 slice: width conversion, locale-safe legacy text and pivot references. */
const rows=[
 ['ASC','text','text','=ASC("ＡＢＣカタカナ")',false],
 ['JIS','text','text','=JIS("ABCｶﾀｶﾅ")',false],
 ['DBCS','text','text','=DBCS("ABCｶﾀｶﾅ")',false],
 ['BAHTTEXT','text','number','=BAHTTEXT(1234)',false],
 ['LENB','text','text','=LENB("Excel")',false],
 ['LEFTB','text','text, [num_bytes]','=LEFTB("Excel",2)',false],
 ['RIGHTB','text','text, [num_bytes]','=RIGHTB("Excel",2)',false],
 ['MIDB','text','text, start_num, num_bytes','=MIDB("Excel",2,3)',false],
 ['FINDB','text','find_text, within_text, [start_num]','=FINDB("c","Excel")',false],
 ['SEARCHB','text','find_text, within_text, [start_num]','=SEARCHB("C","Excel")',false],
 ['REPLACEB','text','old_text, start_num, num_bytes, new_text','=REPLACEB("Excel",1,2,"A")',false],
 ['CELL','information','info_type, [reference]','=CELL("address",A1)',false],
 ['GETPIVOTDATA','lookup','data_field, pivot_table, [field1], [item1], …','=GETPIVOTDATA("Sales",A3,"Region","East")',false],
] as const;
export const M52_TEXT_PIVOT_FUNCTIONS=rows.map(([name,category,parameters,example,future])=>({name,category,parameters,example,future}));
export const M52_TEXT_PIVOT_NAMES=M52_TEXT_PIVOT_FUNCTIONS.map(f=>f.name);
