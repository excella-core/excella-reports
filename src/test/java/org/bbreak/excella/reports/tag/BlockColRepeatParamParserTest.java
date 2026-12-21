/*-
 * #%L
 * excella-reports
 * %%
 * Copyright (C) 2009 - 2019 bBreak Systems and contributors
 * %%
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 * 
 *      http://www.apache.org/licenses/LICENSE-2.0
 * 
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 * #L%
 */

package org.bbreak.excella.reports.tag;

import static org.junit.Assert.assertArrayEquals;
import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;

import org.apache.poi.EncryptedDocumentException;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.bbreak.excella.core.exception.ParseException;
import org.bbreak.excella.core.util.PoiUtil;
import org.bbreak.excella.reports.ReportsTestUtil;
import org.bbreak.excella.reports.model.ConvertConfiguration;
import org.bbreak.excella.reports.model.ParamInfo;
import org.bbreak.excella.reports.model.ParsedReportInfo;
import org.bbreak.excella.reports.model.ReportBook;
import org.bbreak.excella.reports.model.ReportSheet;
import org.bbreak.excella.reports.processor.CellObject;
import org.bbreak.excella.reports.processor.ReportCreateHelper;
import org.bbreak.excella.reports.processor.ReportsCheckException;
import org.bbreak.excella.reports.processor.ReportsParserInfo;
import org.bbreak.excella.reports.processor.ReportsWorkbookTest;
import org.junit.Test;

/**
 * {@link org.bbreak.excella.reports.tag.BlockColRepeatParamParser} のためのテスト・クラス。
 *
 */
public class BlockColRepeatParamParserTest extends ReportsWorkbookTest {
    
    

    /**
     * コンストラクタ
     * @param version エクセルバージョン
     */
    public BlockColRepeatParamParserTest( String version) {
        super(version);
    }

    
    @Test
    public void testParseSheetCellObject() throws ParseException {
        Workbook workbook = null;
        
        ReportBook reportBook = new ReportBook( "", "test", new ConvertConfiguration[] {});
        ReportSheet reportSheet1 = new ReportSheet( "sheet1", "Sheet1");
        reportBook.addReportSheet( reportSheet1);
        ReportSheet reportSheet2 = new ReportSheet( "sheet1", "Sheet2");
        reportBook.addReportSheet( reportSheet2);
        
        ReportSheet[] reportSheets = new ReportSheet[] {reportSheet1, reportSheet2};
        
        // -----------------------
        // テストデータ
        // -----------------------
        
        //子BCブロック1データ
        ParamInfo inBlockInfo1 = new ParamInfo();
        inBlockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC1-C-A1", "inBC1-C-A2", "inBC1-C-A3"});
        inBlockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"inBC1-C-B1", "inBC1-C-B1"});
        inBlockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"inBC1-C-C1"});
        
        inBlockInfo1.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC1-R-A1"});
        
        inBlockInfo1.addParam(SingleParamParser.DEFAULT_TAG, "D", "inBC1-S-DDD");
        
        //子BCブロック2データ
        ParamInfo inBlockInfo2 = new ParamInfo();
        inBlockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC2-C-A1"});
        inBlockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"inBC2-C-B1", "inBC2-C-B2"});
        inBlockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"inBC2-C-C1", "inBC2-C-C2", "inBC2-C-C3"});
        
        inBlockInfo2.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC2-R-A1", "inBC2-R-A2", "inBC2-R-A3"});
        
        inBlockInfo2.addParam(SingleParamParser.DEFAULT_TAG, "D", "inBC2-S-DDD");
        
        //子BCブロック3データ
        ParamInfo inBlockInfo3 = new ParamInfo();
        inBlockInfo3.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC3-C-A1", "inBC3-C-A2", "inBC3-C-A3"});
        inBlockInfo3.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"inBC3-C-B1", "inBC3-C-B2", "inBC3-C-B3", "inBC3-C-B4"});
        inBlockInfo3.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"inBC3-C-C1", "inBC3-C-C2", "inBC3-C-C3", "inBC3-C-C4", "inBC3-C-C5"});
        
        inBlockInfo3.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC3-R-A1", "inBC3-R-A2", "inBC3-R-A3", "inBC3-R-A4", "inBC3-R-A5"});
        
        inBlockInfo3.addParam(SingleParamParser.DEFAULT_TAG, "D", "inBC3-S-DDD");
        
        //子BCブロック4データ
        ParamInfo inBlockInfo4 = new ParamInfo();
        inBlockInfo4.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC4-C-A1", "inBC4-C-A2", "inBC4-C-A3", "inBC4-C-A4", "inBC4-C-A5"});
        inBlockInfo4.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"inBC4-C-B1", "inBC4-C-B2", "inBC4-C-B3", "inBC4-C-B4"});
        inBlockInfo4.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"inBC4-C-C1", "inBC4-C-C2", "inBC4-C-C3"});
        
        inBlockInfo4.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"inBC4-R-A1", "inBC4-R-A2"});
        
        inBlockInfo4.addParam(SingleParamParser.DEFAULT_TAG, "D", "inBC4-S-DDD");
        
        //BCブロック1データ
        ParamInfo blockInfo1 = new ParamInfo();
        blockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"BC1-C-A1", "BC1-C-A2", "BC1-C-A3", "BC1-C-A4", "BC1-C-A5"});
        blockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"BC1-C-B1", "BC1-C-B2", "BC1-C-B3", "BC1-C-B4"});
        blockInfo1.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"BC1-C-C1", "BC1-C-C2", "BC1-C-C3"});
        
        blockInfo1.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"BC1-R-A1", "BC1-R-A2", "BC1-R-A3", "BC1-R-A4", "BC1-R-A5"});
        blockInfo1.addParam( RowRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"BC1-R-B1", "BC1-R-B2", "BC1-R-B3", "BC1-R-B4"});
        blockInfo1.addParam( RowRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"BC1-R-C1", "BC1-R-C2", "BC1-R-C3"});
        
        blockInfo1.addParam(SingleParamParser.DEFAULT_TAG, "D", "BC1-S-DDD");
        blockInfo1.addParam(SingleParamParser.DEFAULT_TAG, "D2", "BC1-S-DDD2");
        
        blockInfo1.addParam(BlockColRepeatParamParser.DEFAULT_TAG, "inBC1", new Object[] {inBlockInfo1, inBlockInfo2});
        blockInfo1.addParam(BlockRowRepeatParamParser.DEFAULT_TAG, "inBC1", new Object[] {inBlockInfo1, inBlockInfo2});
        
        //BCブロック2データ
        ParamInfo blockInfo2 = new ParamInfo();
        blockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"BC2-C-A1", "BC2-C-A2", "BC2-C-A3", "BC2-C-A4"});
        blockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"BC2-C-B1", "BC2-C-B2", "BC2-C-B3", "BC2-C-B4", "BC2-C-B5"});
        blockInfo2.addParam( ColRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"BC2-C-C1", "BC2-C-C2", "BC2-C-C3"});
        
        blockInfo2.addParam( RowRepeatParamParser.DEFAULT_TAG, "A", new Object[] {"BC2-R-A1", "BC2-R-A2", "BC2-R-A3", "BC2-R-A4"});
        blockInfo2.addParam( RowRepeatParamParser.DEFAULT_TAG, "B", new Object[] {"BC2-R-B1", "BC2-R-B2", "BC2-R-B3", "BC2-R-B4", "BC2-R-B5"});
        blockInfo2.addParam( RowRepeatParamParser.DEFAULT_TAG, "C", new Object[] {"BC2-R-C1", "BC2-R-C2", "BC2-R-C3"});
        
        blockInfo2.addParam(SingleParamParser.DEFAULT_TAG, "D", "BC2-S-DDD");
        blockInfo2.addParam(SingleParamParser.DEFAULT_TAG, "D2", "BC2-S-DDD2");
        
        blockInfo2.addParam(BlockColRepeatParamParser.DEFAULT_TAG, "inBC1", new Object[] {inBlockInfo3, inBlockInfo4});
        blockInfo2.addParam(BlockRowRepeatParamParser.DEFAULT_TAG, "inBC1", new Object[] {inBlockInfo3, inBlockInfo4});
        
        //BCブロック3データ
        ParamInfo blockInfo3 = new ParamInfo();
        blockInfo3.addParam(SingleParamParser.DEFAULT_TAG, "D", "BC2-S-DDD");
        blockInfo3.addParam(SingleParamParser.DEFAULT_TAG, "D2", "BC2-S-DDD2");

        //BCブロック4データ
        ParamInfo blockInfo4 = new ParamInfo();
        blockInfo4.addParam(SingleParamParser.DEFAULT_TAG, "D", "BC2-S-DDD");
        blockInfo4.addParam(SingleParamParser.DEFAULT_TAG, "D2", "BC2-S-DDD2");

        //BCブロック5データ
        ParamInfo blockInfo5 = new ParamInfo();
        blockInfo5.addParam(SingleParamParser.DEFAULT_TAG, "D", "BC5-S-DDD");
        blockInfo5.addParam(SingleParamParser.DEFAULT_TAG, "D2", "BC5-S-DDD2");
        
        for (int i = 0; i < reportSheets.length; i++) {
            ParamInfo info = reportSheets[i].getParamInfo();
            if (i == 1) {
                info.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "BC1", new Object[]{blockInfo1, blockInfo2, blockInfo3, blockInfo4, blockInfo5});
            } else {
                info.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "BC1", new Object[]{blockInfo1, blockInfo2});    
            }
        }

        BlockColRepeatParamParser parser = new BlockColRepeatParamParser();
        ReportsParserInfo reportsParserInfo = new ReportsParserInfo();
        reportsParserInfo.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo.setReportBook( reportBook);
        reportsParserInfo.setParamInfo( reportSheets[0].getParamInfo());
        
        
        // 解析処理
        List<ParsedReportInfo> results = null;
        CellObject[] expectBeCells = null;
        CellObject[] expectAfCells = null;
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-C
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet1 = workbook.getSheetAt( 0);
        results = parseSheet( parser, sheet1, reportsParserInfo);
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 3, 14)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "Sheet1", sheet1, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-C2
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet2 = workbook.getSheetAt( 1);
        
        results = parseSheet( parser, sheet2, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 3, 17)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "Sheet2", sheet2, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-R
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet3 = workbook.getSheetAt( 2);
        
        results = parseSheet( parser, sheet3, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 10, 6)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "Sheet3", sheet3, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-R2
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet4 = workbook.getSheetAt( 3);
        
        results = parseSheet( parser, sheet4, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 12, 6)};
        checkResult( expectBeCells, expectAfCells, results);
        
        checkSheet( "Sheet4", sheet4, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-CR
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet5 = workbook.getSheetAt( 4);
        
        results = parseSheet( parser, sheet5, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 4, 3)};
        expectAfCells = new CellObject[] {new CellObject( 8, 14)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "Sheet5", sheet5, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-BC
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet6 = workbook.getSheetAt( 5);
        
        results = parseSheet( parser, sheet6, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 8, 5), new CellObject( -1, -1), new CellObject( -1, -1)};
        expectAfCells = new CellObject[] {new CellObject( 12, 28), new CellObject( -1, -1), new CellObject( -1, -1)};
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkResult( expectBeCells, expectAfCells, results);
        
        checkSheet( "Sheet6", sheet6, true);
        
        
        // -----------------------
        // □[正常系]オプション指定なし
        // BC-BR
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet7 = workbook.getSheetAt( 6);
        
        results = parseSheet( parser, sheet7, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 8, 5)};
        expectAfCells = new CellObject[] {new CellObject( 17, 18)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet7", sheet7, true);
        
        
        // -----------------------
        // □[正常系]オプション指定
        // ・重複非表示
        // ・上限回数
        // -----------------------
        ReportsParserInfo reportsParserInfo8 = new ReportsParserInfo();
        reportsParserInfo8.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo8.setReportBook( reportBook);
        reportsParserInfo8.setParamInfo( reportSheets[1].getParamInfo());
        
        workbook = getWorkbook();
        Sheet sheet8 = workbook.getSheetAt( 7);
        
        results = parseSheet( parser, sheet8, reportsParserInfo8);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 3, 12)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet8", sheet8, true);
        
        
        // -----------------------
        // □[異常系]チェック
        // ・必須パラメータなし：fromCellなし、toCellなし
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet9 = workbook.getSheetAt( 8);
        try {
            results = parseSheet( parser, sheet9, reportsParserInfo);
            fail( "fromCell必須チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet9", sheet9, true);
        
        
        workbook = getWorkbook();
        Sheet sheet10 = workbook.getSheetAt( 9);
        try {
            results = parseSheet( parser, sheet10, reportsParserInfo);
            fail( "toCell必須チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet10", sheet10, true);
        
        
        // -----------------------
        // □[異常系]チェック
        // ・値不正：fromCell、toCell
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet11 = workbook.getSheetAt( 10);
        
        try {
            results = parseSheet( parser, sheet11, reportsParserInfo);
            fail( "fromCellの値の個数チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet11", sheet11, true);
        
        workbook = getWorkbook();
        Sheet sheet12 = workbook.getSheetAt( 11);
        
        try {
            results = parseSheet( parser, sheet12, reportsParserInfo);
            fail( "toCellの値の個数チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet12", sheet12, true);
        
        
        // -----------------------
        // □[異常系]チェック
        // ・値不正：fromCell、toCell
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet13 = workbook.getSheetAt( 12);
        
        try {
            results = parseSheet( parser, sheet13, reportsParserInfo);
            fail( "fromCellのマイナス値チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet13", sheet13, true);
        
        workbook = getWorkbook();
        Sheet sheet14 = workbook.getSheetAt( 13);
        
        try {
            results = parseSheet( parser, sheet14, reportsParserInfo);
            fail( "toCellのマイナス値チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet14", sheet14, true);
        
        
        // -----------------------
        // □[異常系]チェック
        // ・値不正：fromCell > toCell
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet15 = workbook.getSheetAt( 14);
        
        try {
            results = parseSheet( parser, sheet15, reportsParserInfo);
            fail( "fromCell > toCellチェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet15", sheet15, true);
        
        
        workbook = getWorkbook();
        Sheet sheet17 = workbook.getSheetAt( 16);
        
        try {
            results = parseSheet( parser, sheet17, reportsParserInfo);
            fail( "fromCell > toCellチェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet17", sheet17, true);
        
        
        // -----------------------
        // □[異常系]チェック
        // ・値不正：repeatNum
        // -----------------------
        workbook = getWorkbook();
        Sheet sheet16 = workbook.getSheetAt( 15);
        
        try {
            results = parseSheet( parser, sheet16, reportsParserInfo);
            fail( "repeatNumの数値チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet16", sheet16, true);
        
        
        workbook = getWorkbook();
        Sheet sheet18 = workbook.getSheetAt( 17);
        
        try {
            results = parseSheet( parser, sheet18, reportsParserInfo);
            fail( "repeatNumの数値チェックにかかっていない");
        } catch (ParseException e) {
        }
        checkSheet( "sheet18", sheet18, true);
        
        // ----------------------------------
        // □[正常系]チェック
        //   １．指定範囲(toCell)に
        //       タイプ、値、スタイルのない行が存在
        //
        //   ２．指定範囲(toCell)に
        //       ある行において、値、スタイルの設定はないが、
        //       タイプの設定がある行が存在
        //
        //   ３．指定範囲外に列方向の結合セルが存在
        // ----------------------------------
        workbook = getWorkbook();
        Sheet sheet19 = workbook.getSheetAt( 18);
        
        results = parseSheet( parser, sheet19, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 6, 3)};
        expectAfCells = new CellObject[] {new CellObject( 6, 6)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet19", sheet19, true);
        
        // ----------------------------------
        // □[正常系]チェック
        //   行結合セルと列結合セル混在
        // ----------------------------------
        workbook = getWorkbook();
        Sheet sheet20 = workbook.getSheetAt( 19);
        
        results = parseSheet( parser, sheet20, reportsParserInfo);
        
        expectBeCells = new CellObject[] {new CellObject( 11, 7)};
        expectAfCells = new CellObject[] {new CellObject( 19, 27)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet20", sheet20, true);
        
        // ----------------------------------
        // ■[異常系]チェック
        //   Rタグの同列後方に
        //   列方向の結合セルが存在する場合に
        //   発生する例外処理の確認
        // ----------------------------------
        workbook = getWorkbook();
        Sheet sheet21 = workbook.getSheetAt( 20);
        
        try {
            results = parseSheet( parser, sheet21, reportsParserInfo);
            fail( "例外処理が発生していない");
        } catch ( ParseException e) {
            // org.bbreak.excella.core.util.PoiUtil#getMergedAddress( Sheet sheet, CellRangeAddress rangeAddress)
            // でthrowした想定例外であることを確認する
            // ※補足
            //   BR、BCの場合には子タグから親タグに例外がスローされた時に
            //   ParseExceptionをさらに入れ子にして例外をスローするため、
            //   getCauseによるinstanceofは使用せずにgetMessageで評価を行いました。
            assertTrue( e.getMessage().contains("IllegalArgumentException"));
            assertTrue( e.getMessage().contains("There are crossing merged regions in the range."));
        }
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet21", sheet21, true);

        // ----------------------------------
        // ■[異常系]チェック
        //   Cタグの同行後方に
        //   行方向の結合セルが存在する場合に
        //   発生する例外処理の確認
        // ----------------------------------
        workbook = getWorkbook();
        Sheet sheet22 = workbook.getSheetAt( 21);
        
        try {
            results = parseSheet( parser, sheet22, reportsParserInfo);
            fail( "例外処理が発生していない");
        } catch ( ParseException e) {
            // org.bbreak.excella.core.util.PoiUtil#getMergedAddress( Sheet sheet, CellRangeAddress rangeAddress)
            // でthrowした想定例外であることを確認する
            // ※補足
            //   BR、BCの場合には子タグから親タグに例外がスローされた時に
            //   ParseExceptionをさらに入れ子にして例外をスローするため、
            //   getCauseによるinstanceofは使用せずにgetMessageで評価を行いました。
            assertTrue( e.getMessage().contains("IllegalArgumentException"));
            assertTrue( e.getMessage().contains("There are crossing merged regions in the range."));
        }
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet22", sheet22, true);

        // -----------------------
        // □[正常系]オプション指定
        // ・最低繰返回数(最低繰返数=paramInfo数)
        // -----------------------
        ReportsParserInfo reportsParserInfo23 = new ReportsParserInfo();
        reportsParserInfo23.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo23.setReportBook( reportBook);
        reportsParserInfo23.setParamInfo( reportSheets[0].getParamInfo());
        
        workbook = getWorkbook();
        Sheet sheet23 = workbook.getSheetAt( 22);
        
        results = parseSheet( parser, sheet23, reportsParserInfo23);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 3, 6)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet23", sheet23, true);
        
        // -----------------------
        // □[正常系]オプション指定
        // ・最低繰返回数(最低繰返数=paramInfo数+1)
        // -----------------------
        ReportsParserInfo reportsParserInfo24 = new ReportsParserInfo();
        reportsParserInfo24.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo24.setReportBook( reportBook);
        reportsParserInfo24.setParamInfo( reportSheets[0].getParamInfo());
        
        workbook = getWorkbook();
        Sheet sheet24 = workbook.getSheetAt( 23);
        
        results = parseSheet( parser, sheet24, reportsParserInfo24);
        
        expectBeCells = new CellObject[] {new CellObject( 3, 3)};
        expectAfCells = new CellObject[] {new CellObject( 3, 9)};
        checkResult( expectBeCells, expectAfCells, results);
        
        // 不要シートを削除
        if ( version.equals( "2007")) {
            int index = workbook.getSheetIndex( PoiUtil.TMP_SHEET_NAME);
            if ( index > 0) {
                workbook.removeSheetAt( index);
            }
        }
        
        checkSheet( "sheet24", sheet24, true);
    }
    
    
    /**
     * {@link org.bbreak.excella.reports.tag.BlockColRepeatParamParser#useControlRow()} のためのテスト・メソッド。
     */
    @Test
    public void testUseControlRow() {
        // -----------------------
        // □制御行使用有無：無
        // -----------------------
        BlockColRepeatParamParser parser = new BlockColRepeatParamParser();
        assertTrue( parser.useControlRow());
    }
    
    
    /**
     * {@link org.bbreak.excella.reports.tag.BlockColRepeatParamParser#BlockColRepeatParamParser(java.lang.String)} のためのテスト・メソッド。
     */
    @Test
    public void testBlockColRepeatParamParserString() {

        BlockColRepeatParamParser parser = new BlockColRepeatParamParser( "てすと");

        assertEquals( "てすと", parser.getTag());
    }
    
    private void checkSheet( String expectedSheetName, Sheet actualSheet, boolean outputExcel) {
        Workbook expectedWorkbook = getExpectedWorkbook();
        checkSheet( expectedWorkbook, expectedSheetName, actualSheet, outputExcel);
    }

    private void checkSheet( Workbook expectedWorkbook, String expectedSheetName, Sheet actualSheet, boolean outputExcel) {

        // 期待値ブックの読み込み
        Sheet expectedSheet = expectedWorkbook.getSheet( expectedSheetName);
        
        expectedSheet.getPrintSetup().getCopies();

        try {
            // チェック
            ReportsTestUtil.checkSheet( expectedSheet, actualSheet, false);
        } catch ( ReportsCheckException e) {
            fail( e.getCheckMessagesToString());
        } finally {
            String tmpDirPath = ReportsTestUtil.getTestOutputDir();
            try {
                Date now = new Date();
                String filepath = tmpDirPath + this.getClass().getSimpleName() + now.getTime() + getSuffix();
                PoiUtil.writeBook( actualSheet.getWorkbook(), filepath);

            } catch ( IOException e) {
                e.printStackTrace();
            }
        }
    }

    private void checkResult( CellObject[] exceptedBeforeCells, CellObject[] exceptedAfterCells, List<ParsedReportInfo> results) {
        // 処理結果のチェック
        assertEquals( exceptedAfterCells.length, results.size());

        CellObject[] actualBreforeCells = new CellObject[results.size()];
        CellObject[] actualAfterCells = new CellObject[results.size()];

        for ( int i = 0; i < results.size(); i++) {
            ParsedReportInfo parsedReportInfo = results.get( i);
            // 処理前値のチェック
            actualBreforeCells[i] = new CellObject( parsedReportInfo.getDefaultRowIndex(), parsedReportInfo.getDefaultColumnIndex());
            actualAfterCells[i] = new CellObject( parsedReportInfo.getRowIndex(), parsedReportInfo.getColumnIndex());
        }
        // 処理後値のチェック
        assertArrayEquals( exceptedBeforeCells, actualBreforeCells);
        assertArrayEquals( exceptedAfterCells, actualAfterCells);

    }

    /**
     * Test case for <a href="https://github.com/excella-core/excella-reports/issues/57">Issue #57</a>.
     */
    @Test
    public void testRepeatFormulas() throws ParseException, EncryptedDocumentException, IOException {
        List<ParamInfo> params = new ArrayList<>();
        for ( int i = 0; i < 3; i++) {
            ParamInfo param = new ParamInfo();
            param.addParam( SingleParamParser.DEFAULT_TAG, "row1", BigDecimal.valueOf( 1).movePointRight( i));
            param.addParam( SingleParamParser.DEFAULT_TAG, "row2", BigDecimal.valueOf( 2).movePointRight( i));
            param.addParam( SingleParamParser.DEFAULT_TAG, "row3", BigDecimal.valueOf( 3).movePointRight( i));
            params.add( param);
        }
        Workbook workbook = WorkbookFactory.create( getClass().getResourceAsStream( "BlockColRepeatParamParser_formulas" + getSuffix()));

        ReportBook reportBook = new ReportBook( "", "test", new ConvertConfiguration[] {});
        ReportSheet reportSheet = new ReportSheet( "issue57");
        reportSheet.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "data", params.toArray());

        Sheet sheet = workbook.getSheet( "issue-57");
        ReportsParserInfo reportsParserInfo = new ReportsParserInfo();
        reportsParserInfo.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo.setReportBook( reportBook);
        reportsParserInfo.setParamInfo( reportSheet.getParamInfo());
        BlockColRepeatParamParser parser = new BlockColRepeatParamParser();

        parseSheet( parser, sheet, reportsParserInfo);
        
        Workbook expectedWorkbook = WorkbookFactory.create( //
            getClass().getResourceAsStream( "BlockColRepeatParamParser_formulas_expected" + getSuffix()));
        checkSheet( expectedWorkbook, "issue-57", sheet, true);
    }

    @Test
    public void testNestedBlockRowShiftsCellsBelowBlockOnce() throws ParseException, IOException {
        try ( InputStream templateStream = getClass().getResourceAsStream( "BlockColRepeatParamParser_issue66" + getSuffix());
                Workbook workbook = WorkbookFactory.create( templateStream);
                InputStream expectedStream = getClass().getResourceAsStream( "BlockColRepeatParamParser_issue66_expected" + getSuffix());
                Workbook expectedWorkbook = WorkbookFactory.create( expectedStream)) {
            Sheet sheet = workbook.getSheet( "nested-block-row");
            float baseRowHeight = ".xls".equals( getSuffix()) ? 12.75f : 15f;

            ParamInfo firstItem = new ParamInfo();
            firstItem.addParam( SingleParamParser.DEFAULT_TAG, "text", "item1");
            ParamInfo secondItem = new ParamInfo();
            secondItem.addParam( SingleParamParser.DEFAULT_TAG, "text", "item2");
            ParamInfo thirdItem = new ParamInfo();
            thirdItem.addParam( SingleParamParser.DEFAULT_TAG, "text", "item3");

            ParamInfo block = new ParamInfo();
            block.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", new ParamInfo[] {firstItem, secondItem, thirdItem});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, sheet.getRow( 0).getCell( 0), createReportsParserInfo( paramInfo, "nested-block-row"));

            assertEquals( "Right-side shift inserted extra rows", 8, sheet.getLastRowNum());
            assertEquals( "item1", sheet.getRow( 2).getCell( 1).getStringCellValue());
            assertEquals( "item2", sheet.getRow( 4).getCell( 1).getStringCellValue());
            assertEquals( "item3", sheet.getRow( 6).getCell( 1).getStringCellValue());
            assertEquals( "Row 3 height changed", baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( "Row 5 (item2) height contaminated", baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( "Row 7 (item3) height changed", baseRowHeight, sheet.getRow( 6).getHeightInPoints(), 0.01f);
            assertEquals( "Right-side value is not aligned below the expanded block", "RIGHT", sheet.getRow( 8).getCell( 3).getStringCellValue());
            assertEquals( "Right-side row height changed", 37f, sheet.getRow( 8).getHeightInPoints(), 0.01f);
            checkSheet( expectedWorkbook, "nested-block-row", sheet, true);
        }
    }

    @Test
    public void testNestedBlockRowMultiRepeatPreservesRowHeights() throws ParseException, IOException {
        assertNestedBlockRowMultiRepeat( 3, 1);
        assertNestedBlockRowMultiRepeat( 1, 3);
    }

    private void assertNestedBlockRowMultiRepeat( int firstRepeatItems, int secondRepeatItems) throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "multi-repeat");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{details,fromCell=1:0,toCell=2:1}");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "${text}");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 3).setCellValue( "RIGHT");

            ParamInfo b1 = new ParamInfo();
            b1.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", createTextItems( "A", firstRepeatItems));
            ParamInfo b2 = new ParamInfo();
            b2.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", createTextItems( "B", secondRepeatItems));
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {b1, b2});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "multi-repeat"));

            assertEquals( 8, sheet.getLastRowNum());
            for ( int i = 0; i < firstRepeatItems; i++) {
                int rowIdx = 2 + i * 2;
                assertEquals( "A" + (i + 1), sheet.getRow( rowIdx).getCell( 1).getStringCellValue());
                assertEquals( "Block 1 row " + rowIdx + " height contaminated", baseRowHeight, sheet.getRow( rowIdx).getHeightInPoints(), 0.01f);
            }
            for ( int i = 0; i < secondRepeatItems; i++) {
                int rowIdx = 2 + i * 2;
                assertEquals( "B" + (i + 1), sheet.getRow( rowIdx).getCell( 4).getStringCellValue());
                assertEquals( "Block 2 row " + rowIdx + " height contaminated", baseRowHeight, sheet.getRow( rowIdx).getHeightInPoints(), 0.01f);
            }
            assertEquals( "RIGHT", sheet.getRow( 8).getCell( 6).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 8).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testNestedBlockRowVerticalAndHorizontalExpansionNoColumnDrift() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-br-vh");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{details,fromCell=1:0,toCell=2:1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$C[]{cols}");
            r2.createCell( 3).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW");
            r4.createCell( 3).setCellValue( "BRIGHT");

            ParamInfo d1 = new ParamInfo();
            d1.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"a1", "a2", "a3"});
            ParamInfo d2 = new ParamInfo();
            d2.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"b1", "b2", "b3"});
            ParamInfo d3 = new ParamInfo();
            d3.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"c1", "c2", "c3"});

            ParamInfo block = new ParamInfo();
            block.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", new ParamInfo[] {d1, d2, d3});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-br-vh"));

            assertEquals( 8, sheet.getLastRowNum());
            // Template col 2 is blank between $C[] at col 1 and right side at col 3, so +2 shift moves right side from col 3 to col 5
            assertEquals( "R0", sheet.getRow( 0).getCell( 5).getStringCellValue());
            assertEquals( "R1", sheet.getRow( 1).getCell( 5).getStringCellValue());
            assertEquals( "R2", sheet.getRow( 2).getCell( 5).getStringCellValue());
            assertEquals( "R3", sheet.getRow( 3).getCell( 5).getStringCellValue());
            assertEquals( "a3", sheet.getRow( 2).getCell( 3).getStringCellValue());
            assertEquals( "b3", sheet.getRow( 4).getCell( 3).getStringCellValue());
            assertEquals( "c3", sheet.getRow( 6).getCell( 3).getStringCellValue());
            assertEquals( baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 6).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 8).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT", sheet.getRow( 8).getCell( 5).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 8).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testNestedBlockColTracksExpandedColumnLimit() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-bc");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{outer,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BC[]{inner,fromCell=1:0,toCell=2:1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$R[]{rows}");
            r2.createCell( 2).setCellValue( "$C[]{cols}");
            r2.createCell( 3).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW");
            r4.createCell( 3).setCellValue( "BRIGHT");

            ParamInfo in1 = new ParamInfo();
            in1.addParam( RowRepeatParamParser.DEFAULT_TAG, "rows", new Object[] {"r1", "r2", "r3"});
            in1.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"c1", "c2"});
            ParamInfo in2 = new ParamInfo();
            in2.addParam( RowRepeatParamParser.DEFAULT_TAG, "rows", new Object[] {"r4", "r5"});
            in2.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"c3", "c4"});

            ParamInfo outer = new ParamInfo();
            outer.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "inner", new ParamInfo[] {in1, in2});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "outer", new ParamInfo[] {outer});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-bc"));

            assertEquals( 6, sheet.getLastRowNum());
            // R0..R3 stay at their original rows (not shifted down by inner BC expansion).
            // Pre-existing BlockColRepeatParamParser L486 behavior (matching Sheet6 HEAD 10G@C47) shifts R1 late and BRIGHT right in both inner and outer BC.
            assertEquals( 7, findCol( sheet.getRow( 0), "R0"));
            assertEquals( 4, findCol( sheet.getRow( 1), "R1"));
            assertEquals( 7, findCol( sheet.getRow( 2), "R2"));
            assertEquals( 7, findCol( sheet.getRow( 3), "R3"));
            assertEquals( baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 3).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 6).getCell( 1).getStringCellValue());
            assertEquals( 11, findCol( sheet.getRow( 6), "BRIGHT"));
            assertEquals( 37f, sheet.getRow( 6).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testThreeLevelNestingBcBrBc() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-br-bc");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{outer,fromCell=1:0,toCell=4:3}");
            r0.createCell( 4).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{mid,fromCell=1:0,toCell=3:2}");
            r1.createCell( 4).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 2).setCellValue( "$BC[]{inner,fromCell=1:0,toCell=1:0}");
            r2.createCell( 4).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 2).setCellValue( "$R[]{items}");
            r3.createCell( 4).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( baseRowHeight);
            r4.createCell( 4).setCellValue( "R4");
            Row r5 = sheet.createRow( 5); r5.setHeightInPoints( 37f);
            r5.createCell( 1).setCellValue( "BELOW");
            r5.createCell( 4).setCellValue( "BRIGHT");

            ParamInfo in1 = new ParamInfo();
            in1.addParam( RowRepeatParamParser.DEFAULT_TAG, "items", new Object[] {"i1", "i2", "i3"});
            ParamInfo in2 = new ParamInfo();
            in2.addParam( RowRepeatParamParser.DEFAULT_TAG, "items", new Object[] {"i4"});
            ParamInfo mid1 = new ParamInfo();
            mid1.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "inner", new ParamInfo[] {in1, in2});
            ParamInfo outer = new ParamInfo();
            outer.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "mid", new ParamInfo[] {mid1});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "outer", new ParamInfo[] {outer});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-br-bc"));

            assertEquals( 7, sheet.getLastRowNum());
            // R0..R4 stay at their original rows (not shifted down by inner BC expansion).
            // Pre-existing BlockColRepeatParamParser L486 behavior (matching Sheet6 HEAD) shifts BRIGHT right once per BC level.
            assertEquals( 5, findCol( sheet.getRow( 0), "R0"));
            assertEquals( 5, findCol( sheet.getRow( 1), "R1"));
            assertEquals( 5, findCol( sheet.getRow( 3), "R3"));
            assertEquals( 5, findCol( sheet.getRow( 4), "R4"));
            assertEquals( baseRowHeight, sheet.getRow( 3).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 7).getCell( 1).getStringCellValue());
            assertEquals( 6, findCol( sheet.getRow( 7), "BRIGHT"));
            assertEquals( 37f, sheet.getRow( 7).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testThreeLevelNestingBcBcBr() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-bc-br");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{outer,fromCell=1:0,toCell=4:3}");
            r0.createCell( 4).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BC[]{mid,fromCell=1:0,toCell=3:2}");
            r1.createCell( 4).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 2).setCellValue( "$BR[]{inner,fromCell=1:0,toCell=1:0}");
            r2.createCell( 4).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 2).setCellValue( "${text}");
            r3.createCell( 4).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( baseRowHeight);
            r4.createCell( 4).setCellValue( "R4");
            Row r5 = sheet.createRow( 5); r5.setHeightInPoints( 37f);
            r5.createCell( 1).setCellValue( "BELOW");
            r5.createCell( 4).setCellValue( "BRIGHT");

            ParamInfo mid1 = new ParamInfo();
            mid1.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "inner", createTextItems( "A", 3));
            ParamInfo mid2 = new ParamInfo();
            mid2.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "inner", createTextItems( "B", 2));
            ParamInfo outer = new ParamInfo();
            outer.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "mid", new ParamInfo[] {mid1, mid2});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "outer", new ParamInfo[] {outer});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-bc-br"));

            assertEquals( 7, sheet.getLastRowNum());
            // R0..R4 stay at their original rows (not shifted down by middle BC / inner BR expansion).
            // Pre-existing BlockColRepeatParamParser L486 behavior (matching Sheet6 HEAD) leaves R1 at C4 and shifts BRIGHT right once per BC level.
            assertEquals( 7, findCol( sheet.getRow( 0), "R0"));
            assertEquals( 4, findCol( sheet.getRow( 1), "R1"));
            assertEquals( 7, findCol( sheet.getRow( 2), "R2"));
            assertEquals( 7, findCol( sheet.getRow( 3), "R3"));
            assertEquals( 7, findCol( sheet.getRow( 4), "R4"));
            assertEquals( baseRowHeight, sheet.getRow( 5).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 7).getCell( 1).getStringCellValue());
            assertEquals( 10, findCol( sheet.getRow( 7), "BRIGHT"));
            assertEquals( 37f, sheet.getRow( 7).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testNestedBlockRowNonUniformWidthsAlignsBelowRight() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-br-nonuniform");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{details,fromCell=1:0,toCell=2:1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$C[]{cols}");
            r2.createCell( 3).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW");
            r4.createCell( 3).setCellValue( "BRIGHT");

            ParamInfo d1 = new ParamInfo();
            d1.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"a1", "a2", "a3", "a4"});
            ParamInfo d2 = new ParamInfo();
            d2.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"b1"});
            ParamInfo d3 = new ParamInfo();
            d3.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"c1"});

            ParamInfo block = new ParamInfo();
            block.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", new ParamInfo[] {d1, d2, d3});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-br-nonuniform"));

            assertEquals( 8, sheet.getLastRowNum());
            assertEquals( "R0", sheet.getRow( 0).getCell( 6).getStringCellValue());
            assertEquals( "R1", sheet.getRow( 1).getCell( 6).getStringCellValue());
            assertEquals( "R2", sheet.getRow( 2).getCell( 6).getStringCellValue());
            assertEquals( "R3", sheet.getRow( 3).getCell( 6).getStringCellValue());
            assertEquals( baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 6).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 8).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT", sheet.getRow( 8).getCell( 6).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 8).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testNestedBlockRowMultipleBelowRowsPreserveHeights() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-br-multi-below");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{details,fromCell=1:0,toCell=2:1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$C[]{cols}");
            r2.createCell( 3).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW1");
            r4.createCell( 3).setCellValue( "BRIGHT1");
            Row r5 = sheet.createRow( 5); r5.setHeightInPoints( 42f);
            r5.createCell( 1).setCellValue( "BELOW2");
            r5.createCell( 3).setCellValue( "BRIGHT2");

            ParamInfo d1 = new ParamInfo();
            d1.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"a1"});
            ParamInfo d2 = new ParamInfo();
            d2.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"b1", "b2", "b3", "b4"});

            ParamInfo block = new ParamInfo();
            block.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", new ParamInfo[] {d1, d2});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-br-multi-below"));

            assertEquals( 7, sheet.getLastRowNum());
            assertEquals( "R0", sheet.getRow( 0).getCell( 6).getStringCellValue());
            assertEquals( "R1", sheet.getRow( 1).getCell( 6).getStringCellValue());
            assertEquals( "R2", sheet.getRow( 2).getCell( 6).getStringCellValue());
            assertEquals( "R3", sheet.getRow( 3).getCell( 6).getStringCellValue());
            assertEquals( baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW1", sheet.getRow( 6).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT1", sheet.getRow( 6).getCell( 6).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 6).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW2", sheet.getRow( 7).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT2", sheet.getRow( 7).getCell( 6).getStringCellValue());
            assertEquals( 42f, sheet.getRow( 7).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testBlockColSecondHorizontalExpansionAlignsBelowRight() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-second-h");
            float baseRowHeight = 15f;
            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$C[]{c1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$R[]{r1}");
            r2.createCell( 2).setCellValue( "$C[]{c2}");
            r2.createCell( 3).setCellValue( "R2");
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW");
            r4.createCell( 3).setCellValue( "BRIGHT");

            ParamInfo block = new ParamInfo();
            block.addParam( ColRepeatParamParser.DEFAULT_TAG, "c1", new Object[] {"h1", "h2"});
            block.addParam( RowRepeatParamParser.DEFAULT_TAG, "r1", new Object[] {"v1", "v2", "v3"});
            block.addParam( ColRepeatParamParser.DEFAULT_TAG, "c2", new Object[] {"w1", "w2", "w3", "w4"});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-second-h"));

            assertEquals( 6, sheet.getLastRowNum());
            assertEquals( "R0", sheet.getRow( 0).getCell( 6).getStringCellValue());
            assertEquals( "R1", sheet.getRow( 1).getCell( 6).getStringCellValue());
            assertEquals( "R2", sheet.getRow( 2).getCell( 6).getStringCellValue());
            assertEquals( "R3", sheet.getRow( 3).getCell( 6).getStringCellValue());
            assertEquals( "BELOW", sheet.getRow( 6).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT", sheet.getRow( 6).getCell( 6).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 6).getHeightInPoints(), 0.01f);
        }
    }

    @Test
    public void testNestedBlockRowPreservesStyledBlankCells() throws ParseException, IOException {
        try ( Workbook workbook = createEmptyWorkbook()) {
            Sheet sheet = workbook.createSheet( "bc-br-styled-blank");
            float baseRowHeight = 15f;
            CellStyle thinBottom = workbook.createCellStyle();
            thinBottom.setBorderBottom( BorderStyle.THIN);

            Row r0 = sheet.createRow( 0); r0.setHeightInPoints( baseRowHeight);
            r0.createCell( 0).setCellValue( "$BC[]{blocks,fromCell=1:0,toCell=3:2}");
            r0.createCell( 3).setCellValue( "R0");
            Row r1 = sheet.createRow( 1); r1.setHeightInPoints( baseRowHeight);
            r1.createCell( 1).setCellValue( "$BR[]{details,fromCell=1:0,toCell=2:1}");
            r1.createCell( 3).setCellValue( "R1");
            Row r2 = sheet.createRow( 2); r2.setHeightInPoints( baseRowHeight);
            r2.createCell( 1).setCellValue( "$C[]{cols}");
            r2.createCell( 3).setCellStyle( thinBottom);
            Row r3 = sheet.createRow( 3); r3.setHeightInPoints( baseRowHeight);
            r3.createCell( 3).setCellValue( "R3");
            Row r4 = sheet.createRow( 4); r4.setHeightInPoints( 37f);
            r4.createCell( 1).setCellValue( "BELOW");
            r4.createCell( 3).setCellValue( "BRIGHT");

            ParamInfo d1 = new ParamInfo();
            d1.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"a1", "a2"});
            ParamInfo d2 = new ParamInfo();
            d2.addParam( ColRepeatParamParser.DEFAULT_TAG, "cols", new Object[] {"b1", "b2"});
            ParamInfo block = new ParamInfo();
            block.addParam( BlockRowRepeatParamParser.DEFAULT_TAG, "details", new ParamInfo[] {d1, d2});
            ParamInfo paramInfo = new ParamInfo();
            paramInfo.addParam( BlockColRepeatParamParser.DEFAULT_TAG, "blocks", new ParamInfo[] {block});

            new BlockColRepeatParamParser().parse( sheet, r0.getCell( 0), createReportsParserInfo( paramInfo, "bc-br-styled-blank"));

            assertEquals( 6, sheet.getLastRowNum());
            assertEquals( "R0", sheet.getRow( 0).getCell( 4).getStringCellValue());
            assertEquals( "R1", sheet.getRow( 1).getCell( 4).getStringCellValue());
            assertEquals( "R3", sheet.getRow( 3).getCell( 4).getStringCellValue());
            Cell styledCell = sheet.getRow( 2).getCell( 4);
            assertEquals( BorderStyle.THIN, styledCell.getCellStyle().getBorderBottom());
            assertEquals( baseRowHeight, sheet.getRow( 2).getHeightInPoints(), 0.01f);
            assertEquals( baseRowHeight, sheet.getRow( 4).getHeightInPoints(), 0.01f);
            assertEquals( "BELOW", sheet.getRow( 6).getCell( 1).getStringCellValue());
            assertEquals( "BRIGHT", sheet.getRow( 6).getCell( 4).getStringCellValue());
            assertEquals( 37f, sheet.getRow( 6).getHeightInPoints(), 0.01f);
        }
    }

    private Workbook createEmptyWorkbook() {
        return ".xls".equals( getSuffix()) ? new HSSFWorkbook() : new XSSFWorkbook();
    }

    private ParamInfo[] createTextItems( String prefix, int count) {
        ParamInfo[] items = new ParamInfo[count];
        for ( int i = 0; i < count; i++) {
            ParamInfo item = new ParamInfo();
            item.addParam( SingleParamParser.DEFAULT_TAG, "text", prefix + (i + 1));
            items[i] = item;
        }
        return items;
    }

    private int findCol( Row row, String value) {
        for ( int c = 0; c < row.getLastCellNum(); c++) {
            if ( row.getCell( c) != null && value.equals( row.getCell( c).getStringCellValue())) {
                return c;
            }
        }
        fail( "Cell value not found in row " + row.getRowNum() + ": " + value);
        return -1;
    }

    private ReportsParserInfo createReportsParserInfo( ParamInfo paramInfo, String sheetName) {
        ReportBook reportBook = new ReportBook( "", "test", new ConvertConfiguration[] {});
        reportBook.addReportSheet( new ReportSheet( sheetName));

        ReportsParserInfo reportsParserInfo = new ReportsParserInfo();
        reportsParserInfo.setReportParsers( new ArrayList<ReportsTagParser<?>>( ReportCreateHelper.createDefaultParsers().values()));
        reportsParserInfo.setReportBook( reportBook);
        reportsParserInfo.setParamInfo( paramInfo);
        return reportsParserInfo;
    }

}
