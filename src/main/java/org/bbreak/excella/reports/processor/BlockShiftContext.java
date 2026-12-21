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

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.bbreak.excella.core.util.PoiUtil;

/**
 * ネストしたブロック繰り返し処理における縦シフト列制限と、
 * 親BCより下の右側セルの同期シフト状態を階層ごとに追跡するコンテキスト
 */
public final class BlockShiftContext {

    private final BlockShiftContext parent;
    private int lastCol;
    private int belowStartRow;
    private int shiftedBelowRows;
    private int shiftedCols;

    private BlockShiftContext( BlockShiftContext parent, int lastCol, int belowStartRow) {
        this.parent = parent;
        this.lastCol = lastCol;
        this.belowStartRow = belowStartRow;
        this.shiftedBelowRows = 0;
        this.shiftedCols = 0;
    }

    /**
     * 親コンテキストを継承した子コンテキストを作成する。
     * 
     * @param parent 親コンテキスト（ルート階層の場合は {@code null}）
     * @param lastCol 縦シフトを許可する最大列インデックス
     * @param belowStartRow 親BCのブロック最終行より下に位置する右側セルの開始行インデックス
     * @return 作成した子コンテキスト
     */
    public static BlockShiftContext createChild( BlockShiftContext parent, int lastCol, int belowStartRow) {
        return new BlockShiftContext( parent, lastCol, belowStartRow);
    }

    /**
     * 縦シフト時の最大列インデックスを返す。コンテキストが {@code null} の場合は {@code defaultLastCol} をそのまま返す。
     * 
     * @param context コンテキスト（{@code null} 可）
     * @param defaultLastCol デフォルトの最終列インデックス
     * @return 実際に縦シフトすべき最終列インデックス
     */
    public static int getVerticalShiftLastCol( BlockShiftContext context, int defaultLastCol) {
        if ( context == null) {
            return defaultLastCol;
        }
        return Math.min( defaultLastCol, context.getEffectiveLastCol());
    }

    /**
     * 下方行を含む横シフトが発生した際に、継承中の縦シフト最大列インデックスを右方向へ補正する。
     * 
     * @param context コンテキスト（{@code null} 可）
     * @param deltaCols 右方向にシフトした列数
     */
    public static void shiftVerticalShiftLastCol( BlockShiftContext context, int deltaCols) {
        if ( context != null && deltaCols != 0) {
            context.advance( deltaCols);
        }
    }

    /**
     * 縦シフト時の列制限を考慮してセル範囲を下方向へ挿入シフトする。
     * 親BCのブロック行内にある右側セルは下シフトせず、親BCより下の右側セルのみ同期して下シフトする。
     * 
     * @param context コンテキスト（{@code null} 可）
     * @param sheet 対象シート
     * @param firstRow 挿入開始行インデックス
     * @param lastRow 挿入終了行インデックス
     * @param firstCol 挿入開始列インデックス
     */
    public static void insertRangeDown( BlockShiftContext context, Sheet sheet, int firstRow, int lastRow, int firstCol) {
        if ( firstRow > lastRow) {
            return;
        }
        int defaultLastCol = PoiUtil.getLastColNum( sheet);
        int shiftLastCol = getVerticalShiftLastCol( context, defaultLastCol);
        if ( firstCol <= shiftLastCol) {
            PoiUtil.insertRangeDown( sheet, new CellRangeAddress( firstRow, lastRow, firstCol, shiftLastCol));
        }
        if ( context != null) {
            context.shiftBelowRightDown( sheet, firstRow, lastRow, Math.max( firstCol, shiftLastCol + 1), defaultLastCol);
        }
    }

    /**
     * 子パーサ処理中に、このコンテキストの親BCより下の右側セルを既に下シフトした行数を返す。
     * 
     * @return 既に下シフトした行数
     */
    public int getShiftedBelowRows() {
        return shiftedBelowRows;
    }

    /**
     * 子パーサ処理中に、下方行を含めて既に右シフトした列数を返す。
     * 
     * @return 既に右シフトした列数
     */
    public int getShiftedCols() {
        return shiftedCols;
    }

    private int getEffectiveLastCol() {
        int effective = lastCol;
        BlockShiftContext current = parent;
        while ( current != null) {
            if ( current.lastCol < effective) {
                effective = current.lastCol;
            }
            current = current.parent;
        }
        return effective;
    }

    private void advance( int deltaCols) {
        BlockShiftContext current = this;
        while ( current != null) {
            current.lastCol += deltaCols;
            current.shiftedCols += deltaCols;
            current = current.parent;
        }
    }

    private void shiftBelowRightDown( Sheet sheet, int firstRow, int lastRow, int rightStartCol, int defaultLastCol) {
        int curFirstCol = rightStartCol;
        for ( BlockShiftContext node = this; node != null; node = node.parent) {
            int nodeLastCol = (node.parent == null) ? defaultLastCol : Math.min( defaultLastCol, node.parent.getEffectiveLastCol());
            if ( lastRow >= node.belowStartRow && curFirstCol <= nodeLastCol) {
                int segFirstRow = Math.max( firstRow, node.belowStartRow);
                int segShiftRows = lastRow - segFirstRow + 1;
                if ( segShiftRows > 0) {
                    PoiUtil.insertRangeDown( sheet, new CellRangeAddress( segFirstRow, segFirstRow + segShiftRows - 1, curFirstCol, nodeLastCol));
                    node.belowStartRow += segShiftRows;
                    node.shiftedBelowRows += segShiftRows;
                }
            }
            curFirstCol = Math.max( curFirstCol, nodeLastCol + 1);
        }
    }

}
