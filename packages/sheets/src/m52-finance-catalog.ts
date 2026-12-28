// SPDX-License-Identifier: MIT
/** Third M52 slice: regular coupon securities, interest-at-maturity and VDB. */
const rows=[
 ['COUPDAYBS','settlement, maturity, frequency, [basis]','=COUPDAYBS(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,false],
 ['COUPDAYS','settlement, maturity, frequency, [basis]','=COUPDAYS(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,false],
 ['COUPDAYSNC','settlement, maturity, frequency, [basis]','=COUPDAYSNC(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,false],
 ['COUPNCD','settlement, maturity, frequency, [basis]','=COUPNCD(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,true],
 ['COUPPCD','settlement, maturity, frequency, [basis]','=COUPPCD(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,true],
 ['COUPNUM','settlement, maturity, frequency, [basis]','=COUPNUM(DATE(2024,2,15),DATE(2026,11,15),2,0)',3,4,false],
 ['PRICE','settlement, maturity, rate, yld, redemption, frequency, [basis]','=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)',6,7,false],
 ['YIELD','settlement, maturity, rate, pr, redemption, frequency, [basis]','=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)',6,7,false],
 ['DURATION','settlement, maturity, coupon, yld, frequency, [basis]','=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',5,6,false],
 ['MDURATION','settlement, maturity, coupon, yld, frequency, [basis]','=MDURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',5,6,false],
 ['ACCRINTM','issue, settlement, rate, [par], [basis]','=ACCRINTM(39539,39614,0.1,1000,3)',3,5,false],
 ['PRICEMAT','settlement, maturity, issue, rate, yld, [basis]','=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)',5,6,false],
 ['YIELDMAT','settlement, maturity, issue, rate, pr, [basis]','=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)',5,6,false],
 ['VDB','cost, salvage, life, start_period, end_period, [factor], [no_switch]','=VDB(2400,300,10,0,1)',5,7,false],
 ['ACCRINT','issue, first_interest, settlement, rate, [par], frequency, [basis], [calc_method]','=ACCRINT(DATE(2008,3,1),DATE(2008,9,1),DATE(2008,5,1),0.1,1000,2,0)',6,8,false],
 ['AMORLINC','cost, date_purchased, first_period, salvage, period, rate, [basis]','=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)',6,7,false],
 ['AMORDEGRC','cost, date_purchased, first_period, salvage, period, rate, [basis]','=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)',6,7,false],
 ['ODDFPRICE','settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]','=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)',8,9,false],
 ['ODDFYIELD','settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]','=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)',8,9,false],
 ['ODDLPRICE','settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]','=ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)',7,8,false],
 ['ODDLYIELD','settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]','=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)',7,8,false],
] as const;
export const M52_FINANCE_FUNCTIONS=rows.map(([name,parameters,example,min,max,date])=>({name,category:'financial' as const,parameters,example,min,max,date,mode:'scalar' as const,future:false}));
export type M52FinanceFunction=typeof M52_FINANCE_FUNCTIONS[number];
export const M52_FINANCE_NAMES=M52_FINANCE_FUNCTIONS.map(f=>f.name);
export const M52_FINANCE_BY_NAME:ReadonlyMap<string,M52FinanceFunction>=new Map(M52_FINANCE_FUNCTIONS.map(f=>[f.name,f]));
