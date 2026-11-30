// SPDX-License-Identifier: MIT
import {createDocument,type CellBorderLine,type SheetsDocument} from '@office-ex/core';
export const legacyLines:readonly CellBorderLine[]=['thin','medium','dashed','dotted','thick','double','hair','mediumDashed','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot'];
export const rgb=(red:number,green:number,blue:number)=>({kind:'rgba' as const,red,green,blue,alpha:255});
export function legacyBorderFixture():SheetsDocument{
 const d=createDocument('sheets','biff8-borders','Legacy borders'),s=d.sheets[0]!;
 for(const [i,line]of legacyLines.entries()){
  s.cells[(i+1)+':1']={value:{kind:'number',value:i+1},style:{borderEdges:{left:{line,color:rgb(10,20,30)},right:{line:'double',color:rgb(80,90,100)},top:{line:'dotted',color:rgb(110,120,130)},bottom:{line:'mediumDashDot',color:rgb(140,150,160)}},diagonalBorder:{line,color:rgb(31,80,160),...(i%3!==1?{up:true}:{}),...(i%3!==0?{down:true}:{})}}};
 }
 s.cells['1:2']={value:{kind:'formula',source:'=SUM(A1:A13)'},numberFormat:'0.00',style:{border:{width:9525,color:rgb(22,44,66)},fill:rgb(230,230,230)}};
 return d;
}
