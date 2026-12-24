/*-
 * #%L
 * excella-reports
 * %%
 * Copyright (C) 2009 - 2026 bBreak Systems and contributors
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

package org.bbreak.excella.reports.processor;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNull;

import java.io.IOException;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;

/**
 * {@link BlockShiftContext} のためのテスト・クラス。
 */
public class BlockShiftContextTest {

    /**
     * ネストした縦シフト列制限下で {@code firstCol > nodeLastCol + 1} の場合に、
     * 開始列より左の列を誤って下シフトしないことを確認する。
     */
    @Test
    public void testInsertRangeDownDoesNotDecreaseCurFirstCol() throws IOException {
        try ( Workbook hssfWb = new HSSFWorkbook(); Workbook xssfWb = new XSSFWorkbook()) {
            assertInsertRangeDownRespectsFirstCol( hssfWb);
            assertInsertRangeDownRespectsFirstCol( xssfWb);
        }
    }

    private void assertInsertRangeDownRespectsFirstCol( Workbook workbook) {
        Sheet sheet = workbook.createSheet( "nested-limit");
        sheet.createRow( 5).createCell( 4).setCellValue( "COL4");
        sheet.getRow( 5).createCell( 5).setCellValue( "COL5");

        BlockShiftContext outerChild = BlockShiftContext.createChild( null, 3, 5);
        BlockShiftContext grandChild = BlockShiftContext.createChild( outerChild, 3, 5);

        BlockShiftContext.insertRangeDown( grandChild, sheet, 5, 6, 5);

        assertEquals( "COL4 must not shift down", "COL4", sheet.getRow( 5).getCell( 4).getStringCellValue());
        assertNull( "COL5 should shift out of row 5", sheet.getRow( 5).getCell( 5));
        assertEquals( "COL5 must shift down by 2 rows", "COL5", sheet.getRow( 7).getCell( 5).getStringCellValue());
    }

    /**
     * {@code null} コンテキストに対する静的ヘルパーのデフォルト動作と、
     * 階層間の列制限補正の伝播を確認する。
     */
    @Test
    public void testNullSafetyAndAncestorPropagation() {
        assertEquals( 10, BlockShiftContext.getVerticalShiftLastCol( null, 10));
        BlockShiftContext.shiftVerticalShiftLastCol( null, 3);

        BlockShiftContext outer = BlockShiftContext.createChild( null, 8, 5);
        BlockShiftContext inner = BlockShiftContext.createChild( outer, 4, 5);

        assertEquals( 4, BlockShiftContext.getVerticalShiftLastCol( inner, 20));
        BlockShiftContext.shiftVerticalShiftLastCol( inner, 2);
        assertEquals( 6, BlockShiftContext.getVerticalShiftLastCol( inner, 20));
        assertEquals( 10, BlockShiftContext.getVerticalShiftLastCol( outer, 20));
        assertEquals( 2, inner.getShiftedCols());
        assertEquals( 2, outer.getShiftedCols());
    }

}
