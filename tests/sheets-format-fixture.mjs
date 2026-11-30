import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixture} from './sheets-format-fixture.ts';
import {writeSheetsXlsx} from '@office-ex/ooxml';
import {writeLegacyXls,openLegacyXls,saveLegacyXls} from '@office-ex/format-service';
import {DocumentSession} from '@office-ex/core';
import {setCellDiagonalBorder} from '@office-ex/sheets';
import {legacyBorderFixture,rgb} from './m78c-m79c-fixture.ts';
const out=process.argv[2];if(!out)throw Error('output directory required');
writeFileSync(join(out,'workbook.xlsx'),writeSheetsXlsx(fixture()));
writeFileSync(join(out,'workbook.xls'),writeLegacyXls(fixture()));

const legacy=legacyBorderFixture(),original=writeLegacyXls(legacy);
writeFileSync(join(out,'border-workbook.xls'),original);
const source=openLegacyXls(original,legacy.documentId,legacy.title),session=new DocumentSession(source.document),id=source.document.sheets[0].id;
session.execute(setCellDiagonalBorder(session.snapshot(),id,{row:1,column:1,rowCount:1,columnCount:1},null));
session.execute(setCellDiagonalBorder(session.snapshot(),id,{row:1,column:2,rowCount:1,columnCount:1},{line:'mediumDashDotDot',color:rgb(22,88,144),up:true,down:true}));
writeFileSync(join(out,'border-edited.xls'),saveLegacyXls(original,session.snapshot().document));
