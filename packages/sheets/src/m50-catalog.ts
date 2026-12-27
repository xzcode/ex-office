// SPDX-License-Identifier: MIT
/** Bounded probability-distribution and discounted-security function family. */
const rows=[
 ['BETADIST','statistical','x, alpha, beta, [A], [B]','=BETADIST(0.5,2,2)',3,5,false],
 ['BETAINV','statistical','probability, alpha, beta, [A], [B]','=BETAINV(0.5,2,2)',3,5,false],
 ['BETA.DIST','statistical','x, alpha, beta, cumulative, [A], [B]','=BETA.DIST(0.5,2,2,TRUE)',4,6,true],
 ['BETA.INV','statistical','probability, alpha, beta, [A], [B]','=BETA.INV(0.5,2,2)',3,5,true],
 ['GAMMADIST','statistical','x, alpha, beta, cumulative','=GAMMADIST(2,1,2,TRUE)',4,4,false],
 ['GAMMAINV','statistical','probability, alpha, beta','=GAMMAINV(0.5,1,2)',3,3,false],
 ['GAMMA.DIST','statistical','x, alpha, beta, cumulative','=GAMMA.DIST(2,1,2,TRUE)',4,4,true],
 ['GAMMA.INV','statistical','probability, alpha, beta','=GAMMA.INV(0.5,1,2)',3,3,true],
 ['CHIDIST','statistical','x, deg_freedom','=CHIDIST(2,2)',2,2,false],
 ['CHIINV','statistical','probability, deg_freedom','=CHIINV(0.5,2)',2,2,false],
 ['CHISQ.DIST','statistical','x, deg_freedom, cumulative','=CHISQ.DIST(2,2,TRUE)',3,3,true],
 ['CHISQ.DIST.RT','statistical','x, deg_freedom','=CHISQ.DIST.RT(2,2)',2,2,true],
 ['CHISQ.INV','statistical','probability, deg_freedom','=CHISQ.INV(0.5,2)',2,2,true],
 ['CHISQ.INV.RT','statistical','probability, deg_freedom','=CHISQ.INV.RT(0.5,2)',2,2,true],
 ['FDIST','statistical','x, deg_freedom1, deg_freedom2','=FDIST(1,2,2)',3,3,false],
 ['FINV','statistical','probability, deg_freedom1, deg_freedom2','=FINV(0.5,2,2)',3,3,false],
 ['F.DIST','statistical','x, deg_freedom1, deg_freedom2, cumulative','=F.DIST(1,2,2,TRUE)',4,4,true],
 ['F.DIST.RT','statistical','x, deg_freedom1, deg_freedom2','=F.DIST.RT(1,2,2)',3,3,true],
 ['F.INV','statistical','probability, deg_freedom1, deg_freedom2','=F.INV(0.5,2,2)',3,3,true],
 ['F.INV.RT','statistical','probability, deg_freedom1, deg_freedom2','=F.INV.RT(0.5,2,2)',3,3,true],
 ['TDIST','statistical','x, deg_freedom, tails','=TDIST(1,1,2)',3,3,false],
 ['TINV','statistical','probability, deg_freedom','=TINV(0.5,1)',2,2,false],
 ['T.DIST','statistical','x, deg_freedom, cumulative','=T.DIST(1,1,TRUE)',3,3,true],
 ['T.DIST.RT','statistical','x, deg_freedom','=T.DIST.RT(1,1)',2,2,true],
 ['T.DIST.2T','statistical','x, deg_freedom','=T.DIST.2T(1,1)',2,2,true],
 ['T.INV','statistical','probability, deg_freedom','=T.INV(0.75,1)',2,2,true],
 ['T.INV.2T','statistical','probability, deg_freedom','=T.INV.2T(0.5,1)',2,2,true],
 ['CONFIDENCE.T','statistical','alpha, standard_dev, size','=CONFIDENCE.T(0.5,2,2)',3,3,true],
 ['DISC','financial','settlement, maturity, pr, redemption, [basis]','=DISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',4,5,false],
 ['INTRATE','financial','settlement, maturity, investment, redemption, [basis]','=INTRATE(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',4,5,false],
 ['RECEIVED','financial','settlement, maturity, investment, discount, [basis]','=RECEIVED(DATE(2024,1,1),DATE(2024,7,1),95,0.05,2)',4,5,false],
 ['PRICEDISC','financial','settlement, maturity, discount, redemption, [basis]','=PRICEDISC(DATE(2024,1,1),DATE(2024,7,1),0.05,100,2)',4,5,false],
 ['YIELDDISC','financial','settlement, maturity, pr, redemption, [basis]','=YIELDDISC(DATE(2024,1,1),DATE(2024,7,1),95,100,2)',4,5,false],
 ['TBILLPRICE','financial','settlement, maturity, discount','=TBILLPRICE(DATE(2024,1,1),DATE(2024,4,1),0.05)',3,3,false],
 ['TBILLYIELD','financial','settlement, maturity, pr','=TBILLYIELD(DATE(2024,1,1),DATE(2024,4,1),98)',3,3,false],
 ['TBILLEQ','financial','settlement, maturity, discount','=TBILLEQ(DATE(2024,1,1),DATE(2024,4,1),0.05)',3,3,false],
] as const;
export const M50_FUNCTIONS=rows.map(([name,category,parameters,example,min,max,future])=>({name,category,parameters,example,min,max,future,mode:'scalar' as const}));
export type M50Function=typeof M50_FUNCTIONS[number];
export const M50_NAMES=M50_FUNCTIONS.map(f=>f.name);
export const M50_FUTURE_NAMES=M50_FUNCTIONS.filter(f=>f.future).map(f=>f.name);
export const M50_BY_NAME:ReadonlyMap<string,M50Function>=new Map(M50_FUNCTIONS.map(f=>[f.name,f]));
