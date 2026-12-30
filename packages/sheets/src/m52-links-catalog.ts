// SPDX-License-Identifier: MIT
const rows=[
 ['ECMA.CEILING','math','number, significance','=ECMA.CEILING(-7,2)',false,false],
 ['HYPERLINK','lookup','link_location, [friendly_name]','=HYPERLINK("#A1","Go to A1")',false,false],
 ['INFO','information','type_text','=INFO("recalc")',false,false],
 ['PHONETIC','text','reference','=PHONETIC(A1)',false,false],
 ['CUBEMEMBER','cube','connection, member_expression, [caption]','=CUBEMEMBER("EXCUBE_Sales","[Region].&[East]")',false,false],
 ['CUBEMEMBERPROPERTY','cube','connection, member_expression, property','=CUBEMEMBERPROPERTY("EXCUBE_Sales",A1,"MEMBER_UNIQUE_NAME")',false,false],
 ['CUBESET','cube','connection, set_expression, [caption], [sort_order], [sort_by]','=CUBESET("EXCUBE_Sales","[Region].Members","Regions")',false,false],
 ['CUBESETCOUNT','cube','set','=CUBESETCOUNT(A1)',false,false],
 ['CUBERANKEDMEMBER','cube','connection, set_expression, rank, [caption]','=CUBERANKEDMEMBER("EXCUBE_Sales",A1,1)',false,false],
 ['CUBEVALUE','cube','connection, [member_expression1], …','=CUBEVALUE("EXCUBE_Sales","[Measures].[Sales]","[Region].&[East]")',false,false],
 ['CUBEKPIMEMBER','cube','connection, kpi_name, kpi_property, [caption]','=CUBEKPIMEMBER("EXCUBE_Sales","Sales",1)',false,false],
 ['RTD','lookup','prog_id, server, topic1, [topic2], …','=RTD("EXOffice.LocalFeed","","Market","Price")',false,false],
 ['FILTERXML','text','xml, xpath','=FILTERXML("<r><v>one</v><v>two</v></r>","//v")',true,true],
] as const;
export const M52_LINKS_FUNCTIONS=rows.map(([name,category,parameters,example,future,array])=>({name,category,parameters,example,future,array}));
export const M52_LINKS_NAMES=M52_LINKS_FUNCTIONS.map(f=>f.name);
export const M52_LINKS_FUTURE_NAMES=M52_LINKS_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M52_LINKS_ARRAY_NAMES:ReadonlySet<string>=new Set(M52_LINKS_FUNCTIONS.filter(f=>f.array).map(f=>f.name));
