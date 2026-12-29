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

import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertSame;
import static org.junit.Assert.assertThrows;
import static org.junit.Assert.assertTrue;

import java.io.IOException;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.bbreak.excella.core.exception.ParseException;
import org.bbreak.excella.reports.model.ReportSheet;
import org.bbreak.excella.reports.processor.ReportsParserInfo;
import org.bbreak.excella.reports.processor.ReportsWorkbookTest;
import org.junit.Test;

/**
 * 繰り返しタグに配列以外の値を渡した場合のエラーメッセージを確認する。
 */
public class RepeatParamTypeTest extends ReportsWorkbookTest {

    public RepeatParamTypeTest( String version) {
        super( version);
    }

    @Test
    public void testRow() throws IOException {
        assertInvalidParam( new RowRepeatParamParser(), "", 12345);
    }

    @Test
    public void testColumn() throws IOException {
        assertInvalidParam( new ColRepeatParamParser(), "", "private value");
    }

    @Test
    public void testBlockRow() throws IOException {
        assertInvalidParam( new BlockRowRepeatParamParser(), ",fromCell=1:0,toCell=3:2", new int[] {1, 2});
    }

    @Test
    public void testBlockColumn() throws IOException {
        assertInvalidParam( new BlockColRepeatParamParser(), ",fromCell=1:0,toCell=3:2", 12345);
    }

    private void assertInvalidParam( ReportsTagParser<?> parser, String options, Object value) throws IOException {
        try ( Workbook workbook = "2003".equals( version) ? new HSSFWorkbook() : new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet( "Sheet1");
            Cell cell = sheet.createRow( 0).createCell( 0);
            cell.setCellValue( parser.getTag() + "{items" + options + "}");

            ReportSheet reportSheet = new ReportSheet( "Sheet1", "Sheet1");
            reportSheet.addParam( parser.getTag(), "items", value);
            ReportsParserInfo info = new ReportsParserInfo();
            info.setParamInfo( reportSheet.getParamInfo());

            ParseException error = assertThrows( ParseException.class, () -> parser.parse( sheet, cell, info));
            assertSame( cell, error.getCell());
            assertTrue( error.getCause() instanceof ClassCastException);
            String message = error.getMessage();
            assertTrue( message, message.contains( parser.getTag()));
            assertTrue( message, message.contains( "items"));
            assertTrue( message, message.contains( "Object[]"));
            assertTrue( message, message.contains( value.getClass().getTypeName()));
            assertFalse( message, message.contains( value.toString()));
        }
    }
}
