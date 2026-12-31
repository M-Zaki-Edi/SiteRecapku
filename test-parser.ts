import { parseSiteInfo } from './src/lib/siteInfoParser';

const sampleWA = `
RIGGERNAME : Dansu/bagas
VISIT DATE : 28/12/2026

SITE ID: JAW-JB-IDM-1261

SITE NAME : TULUNGAGUNG KERTASMAYA

LONGLAT : -6.5310,108.3496
============================
RNO PIC : ADUN
Activity : SITE AUDIT CICO EHS
=============================
TYPE ANT : AQU

H TOWER : 52M

H ANT : 46m

AZM : 30/110/310 --> 70/140/330

MT :0/0/0

ET  : RET
`;

const result = parseSiteInfo(sampleWA);
console.log(JSON.stringify(result, null, 2));