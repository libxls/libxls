/* * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * * *
 *
 * Copyright 2004 Komarov Valery
 * Copyright 2006 Christophe Leitienne
 * Copyright 2008-2017 David Hoerl
 * Copyright 2013 Bob Colbert
 * Copyright 2013-2018 Evan Miller
 *
 * This file is part of libxls -- A multiplatform, C/C++ library for parsing
 * Excel(TM) files.
 *
 * Redistribution and use in source and binary forms, with or without
 * modification, are permitted provided that the following conditions are met:
 *
 *    1. Redistributions of source code must retain the above copyright notice,
 *    this list of conditions and the following disclaimer.
 *
 *    2. Redistributions in binary form must reproduce the above copyright
 *    notice, this list of conditions and the following disclaimer in the
 *    documentation and/or other materials provided with the distribution.
 *
 * THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS ''AS
 * IS'' AND ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO,
 * THE IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR
 * PURPOSE ARE DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT HOLDERS OR
 * CONTRIBUTORS BE LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL,
 * EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO,
 * PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA, OR PROFITS;
 * OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY,
 * WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR
 * OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF
 * ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
 *
 */

#include <stdio.h>
#include <stdlib.h>
#include <stdint.h>
#include <string.h>
#include <ctype.h>

#include "../include/xls.h"

static void put_u16(BYTE *p, WORD v) { memcpy(p, &v, 2); }
static void put_u32(BYTE *p, DWORD v) { memcpy(p, &v, 4); }

static void init_ole_header(BYTE *buf, DWORD cfat, DWORD dirstart,
                            DWORD cutoff, DWORD msat0)
{
    memset(buf, 0xFF, 512);
    put_u32(buf + 0, 0xE011CFD0u);
    put_u32(buf + 4, 0xE11AB1A1u);
    memset(buf + 8, 0, 16);
    put_u16(buf + 24, 0x003E);
    put_u16(buf + 26, 0x0003);
    put_u16(buf + 28, 0xFFFE);
    put_u16(buf + 30, 9); /* lsector = 512 */
    put_u16(buf + 32, 6); /* lssector = 64 */
    memset(buf + 34, 0, 10);
    put_u32(buf + 44, cfat);
    put_u32(buf + 48, dirstart);
    put_u32(buf + 52, 0);
    put_u32(buf + 56, cutoff);
    put_u32(buf + 60, 0xFFFFFFFEu); /* sfatstart */
    put_u32(buf + 64, 0);           /* csfat */
    put_u32(buf + 68, 0xFFFFFFFEu); /* difstart */
    put_u32(buf + 72, 0);           /* cdif */
    put_u32(buf + 76, msat0);
}

static void write_dir_entry(BYTE *entry, const char *ascii_name,
                            BYTE type, DWORD sstart, DWORD size)
{
    size_t i, n = strlen(ascii_name);
    memset(entry, 0, 128);
    for (i = 0; i < n; i++) {
        entry[i * 2] = (BYTE)ascii_name[i];
        entry[i * 2 + 1] = 0;
    }
    put_u16(entry + 64, (WORD)((n + 1) * 2));
    entry[66] = type;
    entry[67] = 1; /* BLACK */
    put_u32(entry + 68, 0xFFFFFFFFu);
    put_u32(entry + 72, 0xFFFFFFFFu);
    put_u32(entry + 76, 0xFFFFFFFFu);
    put_u32(entry + 116, sstart);
    put_u32(entry + 120, size);
}

static int test_ole_bounds(void)
{
    /* 1. read_MSAT: cfat * lsector overflow must be rejected */
    {
        BYTE buf[2048];
        memset(buf, 0, sizeof(buf));
        init_ole_header(buf, 0x00800001u, 1, 0x1000, 0);
        memset(buf + 512, 0xFF, 512);
        put_u32(buf + 512 + 4, 0xFFFFFFFEu);
        write_dir_entry(buf + 1024, "Root Entry", PS_USER_ROOT, 0xFFFFFFFEu, 0);
        OLE2 *ole = ole2_open_buffer(buf, sizeof(buf));
        if (ole != NULL) {
            fprintf(stderr, "Expected cfat overflow to fail\n");
            ole2_close(ole);
            return 1;
        }
    }

    /* 2. sector_pos: sid * lsector 32-bit wrap must not alias sector 0 */
    {
        BYTE buf[1536];
        memset(buf, 0, sizeof(buf));
        init_ole_header(buf, 1, 1, 0x1000, 0x00800000u);
        memset(buf + 512, 0xFF, 512);
        put_u32(buf + 512 + 4, 0xFFFFFFFEu);
        write_dir_entry(buf + 1024, "Root Entry", PS_USER_ROOT, 0xFFFFFFFEu, 0);
        OLE2 *ole = ole2_open_buffer(buf, sizeof(buf));
        if (ole != NULL) {
            fprintf(stderr, "Expected sector_pos overflow to fail\n");
            ole2_close(ole);
            return 1;
        }
    }

    /* 3. ole2_sopen: start == ENDOFCHAIN must start at EOF with 0 bytes readable */
    {
        BYTE buf[2048];
        memset(buf, 0, sizeof(buf));
        init_ole_header(buf, 1, 1, 0x1000, 0);
        memset(buf + 512, 0xFF, 512);
        put_u32(buf + 512 + 4, 0xFFFFFFFEu);
        write_dir_entry(buf + 1024, "Root Entry", PS_USER_ROOT, 0xFFFFFFFEu, 0);
        write_dir_entry(buf + 1024 + 128, "Workbook", PS_USER_STREAM, 0xFFFFFFFEu, 4096);
        OLE2 *ole = ole2_open_buffer(buf, sizeof(buf));
        if (!ole) {
            fprintf(stderr, "Unexpected open failure in ENDOFCHAIN test\n");
            return 1;
        }
        OLE2Stream *st = ole2_fopen(ole, "Workbook");
        BYTE out[4] = {0};
        if (!st || !st->eof || ole2_read(out, 1, 4, st) != 0) {
            fprintf(stderr, "ENDOFCHAIN stream did not report EOF with 0 bytes\n");
            if (st) ole2_fclose(st);
            ole2_close(ole);
            return 1;
        }
        ole2_fclose(st);
        ole2_close(ole);
    }

    /* 4. ole2_seek past size and ole2_read EOF handling without unsigned underflow */
    {
        BYTE buf[2560];
        memset(buf, 0, sizeof(buf));
        init_ole_header(buf, 1, 1, 0, 0);
        memset(buf + 512, 0xFF, 512);
        put_u32(buf + 512 + 4, 0xFFFFFFFEu);
        put_u32(buf + 512 + 8, 3);
        put_u32(buf + 512 + 12, 0xFFFFFFFEu);
        write_dir_entry(buf + 1024, "Root Entry", PS_USER_ROOT, 0xFFFFFFFEu, 0);
        write_dir_entry(buf + 1024 + 128, "Workbook", PS_USER_STREAM, 2, 600);
        memset(buf + 1536, 0x41, 512);
        memset(buf + 2048, 0x42, 512);
        OLE2 *ole = ole2_open_buffer(buf, sizeof(buf));
        if (!ole) {
            fprintf(stderr, "Unexpected open failure in seek bounds test\n");
            return 1;
        }
        OLE2Stream *st = ole2_fopen(ole, "Workbook");
        BYTE out[8] = {0};
        if (!st || ole2_seek(st, 700) != -1) {
            fprintf(stderr, "ole2_seek past stream size should fail\n");
            if (st) ole2_fclose(st);
            ole2_close(ole);
            return 1;
        }
        if (ole2_seek(st, 596) != 0 || ole2_read(out, 1, 8, st) != 4 ||
                ole2_read(out, 1, 4, st) != 0 || !st->eof) {
            fprintf(stderr, "ole2_read at tail of stream misbehaved\n");
            ole2_fclose(st);
            ole2_close(ole);
            return 1;
        }
        ole2_fclose(st);
        ole2_close(ole);
    }

    /* 5. ole2_seek past end of FAT chain onto ENDOFCHAIN must fail */
    {
        BYTE buf[2048];
        memset(buf, 0, sizeof(buf));
        init_ole_header(buf, 1, 1, 0, 0);
        memset(buf + 512, 0xFF, 512);
        put_u32(buf + 512 + 4, 0xFFFFFFFEu);
        put_u32(buf + 512 + 8, 0xFFFFFFFEu);
        write_dir_entry(buf + 1024, "Root Entry", PS_USER_ROOT, 0xFFFFFFFEu, 0);
        write_dir_entry(buf + 1024 + 128, "Workbook", PS_USER_STREAM, 2, 1024);
        memset(buf + 1536, 0xAB, 512);
        OLE2 *ole = ole2_open_buffer(buf, sizeof(buf));
        if (!ole) {
            fprintf(stderr, "Unexpected open failure in seek ENDOFCHAIN test\n");
            return 1;
        }
        OLE2Stream *st = ole2_fopen(ole, "Workbook");
        if (!st || ole2_seek(st, 512) != -1) {
            fprintf(stderr, "ole2_seek onto ENDOFCHAIN should fail\n");
            if (st) ole2_fclose(st);
            ole2_close(ole);
            return 1;
        }
        ole2_fclose(st);
        ole2_close(ole);
    }

    return 0;
}

int main(int argc, char *argv[])
{

    xlsWorkBook* pWB;
    xlsWorkSheet* pWS;
    FILE *f;
    unsigned int i;

    xls_error_t code = LIBXLS_OK;
    struct st_row_data* row;
    WORD t,tt;
    char *srcdir = getenv("srcdir");
    char path[2048];
    char *css;
    char rule[32];
    snprintf(path, sizeof(path), "%s/test/files/test2.xls", srcdir ? srcdir : ".");
    pWB=xls_open_file(path, "UTF-8", &code);

    if (pWB == NULL) {
        fprintf(stderr, "Unable to open %s: %s\n", path, xls_getError(code));
        return 1;
    }

    f=fopen ("test.htm", "w");
    for (i=0;i<pWB->sheets.count;i++)
        printf("Sheet N%i (%s) pos %i\n",i,pWB->sheets.sheet[i].name,pWB->sheets.sheet[i].filepos);

    pWS=xls_getWorkSheet(pWB,0);
    if(!pWS) return 1;
    
    if ((code = xls_parseWorkSheet(pWS)) != LIBXLS_OK) {
        fprintf(stderr, "Error parsing worksheet: %s\n", xls_getError(code));
        return 1;
    }

    fprintf(f,"<style type=\"text/css\">\n%s</style>\n",xls_getCSS(pWB));
    fprintf(f,"<table border=0 cellspacing=0 cellpadding=2>");

    for (t=0;t<=pWS->rows.lastrow;t++)
    {
        row=&pWS->rows.row[t];
        //		xls_showROW(row->row);
        fprintf(f,"<tr>");
        for (tt=0;tt<=pWS->rows.lastcol;tt++)
        {
            if (!row->cells.cell[tt].isHidden)
            {
                fprintf(f,"<td");
                if (row->cells.cell[tt].colspan)
                    fprintf(f," colspan=%i",row->cells.cell[tt].colspan);
                //				if (t==0) fprintf(f," width=%i",row->cells.cell[tt].width/35);
                if (row->cells.cell[tt].rowspan)
                    fprintf(f," rowspan=%i",row->cells.cell[tt].rowspan);
                fprintf(f," class=xf%i",row->cells.cell[tt].xf);
                fprintf(f,">");
                if (row->cells.cell[tt].str!=NULL && row->cells.cell[tt].str[0]!='\0')
                    fprintf(f,"%s",row->cells.cell[tt].str);
                else
                    fprintf(f,"%s","&nbsp;");
                fprintf(f,"</td>");
            }
        }
        fprintf(f,"</tr>\n");
    }
    fprintf(f,"</table>");
    printf("Count of rows: %i\n",pWS->rows.lastrow);
    printf("Max col: %i\n",pWS->rows.lastcol);
    printf("Count of sheets: %i\n",pWB->sheets.count);

    fclose(f);
    xls_showBookInfo(pWB);
    xls_close_WS(pWS);
    xls_close_WB(pWB);

    /* Regression test for #104: a Root Entry whose mini stream is empty but
     * whose start sector is 0 rather than ENDOFCHAIN. */
    snprintf(path, sizeof(path), "%s/test/files/test2_empty_ministream.xls", srcdir ? srcdir : ".");
    pWB=xls_open_file(path, "UTF-8", &code);
    if (pWB == NULL) {
        fprintf(stderr, "Unable to open %s: %s\n", path, xls_getError(code));
        return 1;
    }
    pWS=xls_getWorkSheet(pWB,0);
    if(!pWS) return 1;
    if ((code = xls_parseWorkSheet(pWS)) != LIBXLS_OK) {
        fprintf(stderr, "Error parsing worksheet: %s\n", xls_getError(code));
        return 1;
    }
    if (pWS->rows.lastrow == 0 || pWS->rows.row[0].cells.cell[0].str == NULL ||
            strcmp(pWS->rows.row[0].cells.cell[0].str, "a") != 0) {
        fprintf(stderr, "Unexpected contents in %s\n", path);
        return 1;
    }
    xls_close_WS(pWS);
    xls_close_WB(pWB);

    /* Regression test for xls_getCSS, which writes one rule per XF record
     * and used to append them all to a fixed 65535-byte buffer:
     * many_styles.xls has enough distinct cell styles to outgrow it. */
    snprintf(path, sizeof(path), "%s/test/files/many_styles.xls", srcdir ? srcdir : ".");
    pWB=xls_open_file(path, "UTF-8", &code);
    if (pWB == NULL) {
        fprintf(stderr, "Unable to open %s: %s\n", path, xls_getError(code));
        return 1;
    }
    css=xls_getCSS(pWB);
    snprintf(rule, sizeof(rule), ".xf%i{", (int)pWB->xfs.count - 1);
    if (css == NULL || strlen(css) < 65535 || strstr(css, rule) == NULL) {
        fprintf(stderr, "Unexpected style sheet for %s\n", path);
        return 1;
    }
    free(css);
    xls_close_WB(pWB);

    if (test_ole_bounds() != 0) {
        return 1;
    }

    return 0;
}
