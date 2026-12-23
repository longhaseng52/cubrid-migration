/*
 * Copyright (C) 2016 CUBRID Corporation.
 *
 * Redistribution and use in source and binary forms, with or without modification,
 * are permitted provided that the following conditions are met:
 *
 * - Redistributions of source code must retain the above copyright notice,
 *   this list of conditions and the following disclaimer.
 *
 * - Redistributions in binary form must reproduce the above copyright notice,
 *   this list of conditions and the following disclaimer in the documentation
 *   and/or other materials provided with the distribution.
 *
 * - Neither the name of the copyright holder nor the names of its contributors
 *   may be used to endorse or promote products derived from this software without
 *   specific prior written permission.
 *
 * THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
 * ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
 * WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
 * IN NO EVENT SHALL THE COPYRIGHT OWNER OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT,
 * INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING,
 * BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA,
 * OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY,
 * WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE)
 * ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY
 * OF SUCH DAMAGE.
 *
 */
package com.cubrid.cubridmigration.core.engine.importer.impl;

import static org.assertj.core.api.Assertions.assertThat;
import static org.mockito.ArgumentMatchers.any;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.verify;
import static org.mockito.Mockito.when;

import com.cubrid.cubridmigration.core.dbobject.Catalog;
import com.cubrid.cubridmigration.core.dbobject.Record;
import com.cubrid.cubridmigration.core.dbobject.Table;
import com.cubrid.cubridmigration.core.dbtype.DatabaseType;
import com.cubrid.cubridmigration.core.engine.IMigrationEventHandler;
import com.cubrid.cubridmigration.core.engine.MigrationContext;
import com.cubrid.cubridmigration.core.engine.MigrationDirAndFilesManager;
import com.cubrid.cubridmigration.core.engine.MigrationStatusManager;
import com.cubrid.cubridmigration.core.engine.config.MigrationConfiguration;
import com.cubrid.cubridmigration.core.engine.config.SourceEntryTableConfig;
import com.cubrid.cubridmigration.core.engine.config.SourceTableConfig;
import com.cubrid.cubridmigration.core.engine.event.MigrationXLSNoSupportEvent;
import com.cubrid.cubridmigration.core.engine.task.FileMergeRunnable;
import com.cubrid.cubridmigration.testutil.TestTableFactory;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipFile;

@DisplayName("OfflineImporter")
class OfflineImporterTest {

    private final IMigrationEventHandler events = mock(IMigrationEventHandler.class);

    @Test
    @DisplayName("an XLSX file keeps literal _xHHHH_ text")
    void xlsxWriteData_keepsEscapeLikeText(@TempDir Path dir) throws Exception {
        Path file = dir.resolve("batch.xlsx");
        String vml = "<v:shapetype id=\"_x0000_t75\" ...>";

        int total = writeXlsx(file, vml, "a_x0041_b", "plain text", null);

        assertThat(total).isEqualTo(1);
        assertThat(readFirstRow(file)).containsExactly(vml, "a_x0041_b", "plain text", "");
    }

    @Test
    @DisplayName("the merged XLSX file escapes literal _xHHHH_ text once, as shared strings only")
    void xlsxWriteData_mergedFileKeepsEscapeLikeText(@TempDir Path dir) throws Exception {
        Path merged = dir.resolve("merged.xlsx");
        String vml = "<v:shapetype id=\"_x0000_t75\" ...>";

        writeAndMergeXlsx(dir, merged, vml, "a_x0041_b", "plain text", "_x0000_t75");

        assertThat(readFirstRow(merged))
                .containsExactly(vml, "a_x0041_b", "plain text", "_x0000_t75");
        // Apple Numbers decodes the escape in shared strings but not in inline ones.
        assertThat(readZipEntry(merged, "xl/sharedStrings.xml"))
                .contains("<t>a_x005F_x0041_b</t>", "<t>_x005F_x0000_t75</t>")
                .doesNotContain("_x005F_x005F_", "plain text");
        assertThat(readZipEntry(merged, "xl/worksheets/sheet1.xml"))
                .contains("<t>plain text</t>")
                .doesNotContain("_x005F_");
    }

    @Test
    @DisplayName("values without an _xHHHH_ sequence are unchanged and need no shared strings")
    void xlsxWriteData_leavesOtherValuesInline(@TempDir Path dir) throws Exception {
        Path merged = dir.resolve("merged.xlsx");
        String[] values = {
            "",
            " spaces ",
            "line1\nline2",
            "12.50",
            "2026-12-22 10:00:00",
            "=1+1",
            "lob/t/1.txt",
            "<a>&\"'",
            "\uD55C\uAE00 \uD83D\uDE00",
            "_x41_",
            "_X0041_"
        };

        writeAndMergeXlsx(dir, merged, values);

        assertThat(readFirstRow(merged)).containsExactly(values);
        assertThat(readZipEntry(merged, "xl/sharedStrings.xml")).doesNotContain("<si>");
    }

    @Test
    @DisplayName("the XLSX cell limit applies to the original text, not to its longer escaped form")
    void xlsxWriteData_keepsLongestValueThatNeedsEscape(@TempDir Path dir) throws Exception {
        Path merged = dir.resolve("merged.xlsx");
        String longest = "_x0041_" + StringUtils.repeat('a', 32767 - 7);

        int total = writeAndMergeXlsx(dir, merged, longest);

        assertThat(total).isEqualTo(1);
        assertThat(readFirstRow(merged)).containsExactly(longest);
    }

    @Test
    @DisplayName("a value longer than the XLSX cell limit is reported and its row skipped")
    void xlsxWriteData_reportsTooLongValue(@TempDir Path dir) throws Exception {
        int total = writeXlsx(dir.resolve("batch.xlsx"), StringUtils.repeat('a', 32768));

        assertThat(total).isZero();
        verify(events).handleEvent(any(MigrationXLSNoSupportEvent.class));
    }

    private int writeAndMergeXlsx(Path dir, Path merged, String... values) throws Exception {
        Path batch = dir.resolve("batch.xlsx");
        int total = writeXlsx(batch, values);
        new FileMergeRunnable(batch.toString(), merged.toString(), "UTF-8", null, false, false)
                .run();
        FileMergeRunnable.flushAndCloseXLSX(merged.toString());
        return total;
    }

    private int writeXlsx(Path file, String... values) throws Exception {
        Catalog catalog = new Catalog();
        catalog.setDatabaseType(DatabaseType.CUBRID);
        MigrationConfiguration config = mock(MigrationConfiguration.class);
        when(config.getSrcCatalog()).thenReturn(catalog);
        when(config.targetIsXLSX()).thenReturn(true);
        MigrationContext context = mock(MigrationContext.class);
        when(context.getConfig()).thenReturn(config);
        when(context.getStatusMgr()).thenReturn(new MigrationStatusManager());
        when(context.getDirAndFilesMgr()).thenReturn(mock(MigrationDirAndFilesManager.class));
        when(context.getEventsHandler()).thenReturn(events);

        OfflineImporter importer = new FixedRowImporter(context, values);
        OfflineImporter.XLSXFileWriter writer = importer.new XLSXFileWriter();
        return writer.writeData(
                new SourceEntryTableConfig(),
                Collections.singletonList(new Record()),
                file.toFile(),
                TestTableFactory.createTable("t5121"));
    }

    private static List<String> readFirstRow(Path file) throws Exception {
        try (XSSFWorkbook workbook = new XSSFWorkbook(file.toFile())) {
            List<String> values = new ArrayList<String>();
            workbook.getSheetAt(0).getRow(0).forEach(cell -> values.add(cell.getStringCellValue()));
            return values;
        }
    }

    private static String readZipEntry(Path file, String entry) throws Exception {
        try (ZipFile zip = new ZipFile(file.toFile());
                InputStream in = zip.getInputStream(zip.getEntry(entry))) {
            return new String(in.readAllBytes(), StandardCharsets.UTF_8);
        }
    }

    /** Hands the writer a fixed row, so that no column mapping or type conversion is involved. */
    private static final class FixedRowImporter extends LoadFileImporter {
        private final String[] values;

        FixedRowImporter(MigrationContext context, String... values) {
            super(context);
            this.values = values;
        }

        @Override
        protected List<String> getRecordString(
                SourceTableConfig stc,
                Table tt,
                Record re,
                List<String> lobFiles,
                Map<String, ColumnMapping> columnMappings) {
            return new ArrayList<String>(Arrays.asList(values));
        }
    }
}
