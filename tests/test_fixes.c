// 本轮修复的回归测试：精度、UTF-8 截断、非数值类型保留、数字截断信号、丢表检测。
// 构建运行：make test-fixes
#include "../excel_cleaner.c"

static int g_fail = 0;
static int g_pass = 0;
#define CHECK(cond, what) do { \
    if (cond) { g_pass++; printf("  [PASS] %s\n", what); } \
    else { g_fail++; printf("  [FAIL] %s  (%s:%d)\n", what, __FILE__, __LINE__); } \
} while (0)

static wchar_t g_log[1 << 16];
static void test_cb(void* user, int pct, const wchar_t* msg) {
    (void)user; (void)pct;
    if (!msg) return;
    size_t n = wcslen(g_log);
    if (n + wcslen(msg) + 2 < sizeof(g_log) / sizeof(g_log[0])) {
        wcscat(g_log, msg);
        wcscat(g_log, L"\n");
    }
}

static wchar_t g_dir[MAX_PATH];

static void path_in_dir(const wchar_t* name, wchar_t* out) {
    swprintf(out, DC_PATH, L"%ls\\%ls", g_dir, name);
}

static int run_one(const wchar_t* in, CleanMode mode, FileJob* job) {
    memset(job, 0, sizeof(*job));
    wcscpy(job->input, in);
    CleanOptions o;
    memset(&o, 0, sizeof(o));
    o.mode = mode;
    wcscpy(o.separator, L", ");
    g_log[0] = 0;
    g_cancel_requested = 0;
    run_clean_jobs(job, 1, &o, test_cb, NULL, NULL);
    return job->result;
}

static char* read_part(const wchar_t* xlsx, const char* part) {
    DcZip z;
    if (dc_zip_load(xlsx, &z, NULL) != 0) return NULL;
    DcZipEntry* e = dc_zip_find(&z, part);
    char* s = e ? (char*)dc_zip_read(&z, e, NULL) : NULL;
    dc_zip_free(&z);
    return s;
}

static int file_exists(const wchar_t* p) {
    DWORD a = GetFileAttributesW(p);
    return a != INVALID_FILE_ATTRIBUTES;
}

static char* utf8(const wchar_t* w) { return wchar_to_utf8(w); }

// ---------- 1. 精度：%.6g -> %.15g ----------
static void test_precision(void) {
    printf("precision (percent-6g regression)\n");
    CleanOptions o;
    memset(&o, 0, sizeof(o));
    o.mode = CLEAN_MODE_DEFAULT;
    wcscpy(o.separator, L", ");

    char out[256];
    int is_num = 0, found = 0, trunc = 0;
    double num = 0;

    clean_cell_value_c("1234567.89", &o, out, sizeof out, &is_num, &num, &found, &trunc);
    CHECK(strstr(out, "1234567.89") != NULL, "1234567.89 not degraded to 1.23457e+06");
    CHECK(strstr(out, "e+") == NULL, "no scientific notation for 1234567.89");

    clean_cell_value_c("3.14159265358979", &o, out, sizeof out, &is_num, &num, &found, &trunc);
    CHECK(strstr(out, "3.14159265358979") != NULL, "pi keeps 15 significant digits");
}

// ---------- 2. UTF-8 安全截断 ----------
static void test_utf8_truncation(void) {
    printf("utf8 safe truncation\n");

    char small[8];
    int t = utf8_copy_bounded(small, "abc", sizeof small);
    CHECK(t == 0 && strcmp(small, "abc") == 0, "ascii fits without truncation");

    char buf2[8];
    t = utf8_copy_bounded(buf2, "\xC3\xA9\xC3\xA9\xC3\xA9\xC3\xA9", sizeof buf2);
    CHECK(t == 1, "2-byte chars report truncation");
    CHECK(strlen(buf2) % 2 == 0, "2-byte chars cut at character boundary");

    char buf3[10];
    t = utf8_copy_bounded(buf3, "\xE4\xB8\xAD\xE4\xB8\xAD\xE4\xB8\xAD\xE4\xB8\xAD", sizeof buf3);
    CHECK(t == 1, "3-byte chars report truncation");
    CHECK(strlen(buf3) % 3 == 0, "3-byte chars cut at character boundary");

    char buf4[8];
    utf8_copy_bounded(buf4, "", sizeof buf4);
    CHECK(buf4[0] == '\0', "empty string handled");
    utf8_copy_bounded(buf4, NULL, sizeof buf4);
    CHECK(buf4[0] == '\0', "NULL handled");
}

// ---------- 3. 数字截断信号 ----------
static void test_number_truncation_signal(void) {
    printf("number truncation signal\n");

    char big[1024];
    big[0] = '\0';
    for (int i = 0; i < 200; i++) strcat(big, "1 ");

    double nums[MAX_NUMS_PER_CELL];
    char raws[MAX_NUMS_PER_CELL][64];
    int truncated = 0;
    int count = extract_numbers(big, nums, raws, MAX_NUMS_PER_CELL, &truncated);

    CHECK(count == MAX_NUMS_PER_CELL, "extract stops at MAX_NUMS_PER_CELL");
    CHECK(truncated == 1, "truncation signalled when numbers exceed cap");

    truncated = 0;
    count = extract_numbers("1 2 3", nums, raws, MAX_NUMS_PER_CELL, &truncated);
    CHECK(count == 3 && truncated == 0, "no false truncation signal under cap");
}

// ---------- 4. 非数值类型单元格原样保留 ----------
static void test_nontext_cell_preserved(void) {
    printf("non-text cell types preserved\n");

    wchar_t in[DC_PATH], out[DC_PATH];
    path_in_dir(L"types.xlsx", in);
    path_in_dir(L"types_Cleaned.xlsx", out);

    char* u = utf8(in);
    lxw_workbook* wb = workbook_new(u);
    lxw_worksheet* ws = workbook_add_worksheet(wb, NULL);
    worksheet_write_number(ws, 0, 0, 42, NULL);            // A1 普通数值（对照）
    worksheet_write_boolean(ws, 1, 0, 1, NULL);            // A2 t="b"
    worksheet_write_formula_num(ws, 2, 0, "=1/0", NULL, 0); // A3 错误值 t="e"
    workbook_close(wb);
    free(u);

    FileJob job;
    int rc = run_one(in, CLEAN_MODE_ADD, &job);
    CHECK(rc == 0, "types.xlsx processed");

    char* xml = read_part(out, "xl/worksheets/sheet1.xml");
    CHECK(xml != NULL, "output sheet1.xml readable");
    if (xml) {
        // 布尔单元格必须保留 t="b"，不能被改成裸 <v>1</v>
        CHECK(strstr(xml, "t=\"b\"") != NULL, "boolean cell keeps t=\"b\"");
        // 公式单元格（含错误缓存）必须整格原样保留
        CHECK(strstr(xml, "<f>1/0</f>") != NULL, "error-formula cell kept verbatim");
        free(xml);
    }
    DeleteFileW(out);
    DeleteFileW(in);
}

// ---------- 5. 丢表检测：工作表列表打不开必须报失败 ----------
static void test_lost_sheet_detection(void) {
    printf("lost-sheet detection\n");

    wchar_t src[DC_PATH], broken[DC_PATH], out[DC_PATH];
    path_in_dir(L"sheets_src.xlsx", src);
    path_in_dir(L"sheets_broken.xlsx", broken);
    path_in_dir(L"sheets_broken_Cleaned.xlsx", out);

    // 先生成一个正常双表文件
    char* u = utf8(src);
    lxw_workbook* wb = workbook_new(u);
    lxw_worksheet* ws1 = workbook_add_worksheet(wb, "S1");
    worksheet_write_string(ws1, 0, 0, "IMPORTANT DATA", NULL);
    lxw_worksheet* ws2 = workbook_add_worksheet(wb, "S2");
    worksheet_write_string(ws2, 0, 0, "CRITICAL ROW", NULL);
    workbook_close(wb);
    free(u);

    // 破坏 workbook.xml 里的 sheet 引用，使 sheetlist 无法枚举
    DcZip z;
    if (dc_zip_load(src, &z, NULL) != 0) { CHECK(0, "fixture load"); return; }
    DcZipEntry* e = dc_zip_find(&z, "xl/workbook.xml");
    char* xml = e ? (char*)dc_zip_read(&z, e, NULL) : NULL;
    CHECK(xml != NULL, "workbook.xml readable");
    if (xml) {
        // 把 <sheets>...</sheets> 段整体删除，令工作表列表为空
        char* s = strstr(xml, "<sheets>");
        char* t = strstr(xml, "</sheets>");
        if (s && t) {
            size_t tail = strlen(t + 9);
            memmove(s, t + 9, tail + 1);
        }
        e->new_data = (unsigned char*)xml;
        e->new_len = strlen(xml);
    }
    int wrote = xml ? dc_zip_write(&z, broken) : -1;
    dc_zip_free(&z);
    CHECK(wrote == 0, "crafted broken sample written");

    FileJob job;
    int rc = run_one(broken, CLEAN_MODE_DEFAULT, &job);
    CHECK(rc != 0, "broken sheetlist reports failure instead of silent success");
    CHECK(!file_exists(out), "no output produced when sheets cannot be enumerated");

    DeleteFileW(out);
    DeleteFileW(broken);
    DeleteFileW(src);
}

// ---------- 6. inf/nan 不得写入 <v> ----------
static void test_nonfinite_guarded(void) {
    printf("non-finite values guarded\n");

    CleanOptions o;
    memset(&o, 0, sizeof(o));
    o.mode = CLEAN_MODE_ADD;
    wcscpy(o.separator, L", ");

    CellContext ctx;
    memset(&ctx, 0, sizeof(ctx));
    CleanStats stats;
    memset(&stats, 0, sizeof(stats));
    ctx.opts = &o;
    ctx.stats = &stats;

    char out[256];
    int is_num = 0;
    double num = 0;

    // 1e400 溢出为 inf
    clean_and_stat("1e400", &ctx, out, sizeof out, &is_num, &num);
    CHECK(is_num == 0, "inf is not treated as a valid number");
    CHECK(stats.nonfinite_cells == 1, "inf counted as non-finite");
    CHECK(strstr(out, "inf") == NULL, "no literal 'inf' in output");

    // 正常数值不应被误判
    clean_and_stat("42", &ctx, out, sizeof out, &is_num, &num);
    CHECK(is_num == 1 && num == 42.0, "finite number still parsed as number");
    CHECK(stats.nonfinite_cells == 1, "non-finite counter unchanged by finite value");
}

// ---------- 7. CSV 引号未闭合必须报失败 ----------
static void test_csv_unclosed_quote(void) {
    printf("csv unclosed quote detection\n");

    wchar_t in[DC_PATH], out[DC_PATH];
    path_in_dir(L"bad.csv", in);
    path_in_dir(L"bad_Cleaned.csv", out);

    // 构造未闭合引号：a,"b,c
    FILE* f = _wfopen(in, L"wb");
    if (!f) { CHECK(0, "fixture write"); return; }
    fputs("a,\"b,c\n", f);
    fclose(f);

    FileJob job;
    int rc = run_one(in, CLEAN_MODE_DEFAULT, &job);
    CHECK(rc != 0, "unclosed quote reports failure");
    CHECK(!file_exists(out), "no output produced for malformed csv");

    DeleteFileW(out);
    DeleteFileW(in);

    // 正常 CSV 不应误报
    wchar_t ok_in[DC_PATH], ok_out[DC_PATH];
    path_in_dir(L"ok.csv", ok_in);
    path_in_dir(L"ok_Cleaned.csv", ok_out);
    f = _wfopen(ok_in, L"wb");
    if (f) { fputs("a,\"b,c\",d\n", f); fclose(f); }
    FileJob job2;
    int rc2 = run_one(ok_in, CLEAN_MODE_DEFAULT, &job2);
    CHECK(rc2 == 0, "well-formed quoted csv still succeeds");
    DeleteFileW(ok_out);
    DeleteFileW(ok_in);
}

// ---------- 8. 进度值不得倒退 ----------
static int g_last_pct = -1;
static int g_pct_regressions = 0;
static void pct_cb(void* user, int pct, const wchar_t* msg) {
    (void)user; (void)msg;
    if (pct < g_last_pct) g_pct_regressions++;
    g_last_pct = pct;
}

static void test_progress_monotonic(void) {
    printf("progress monotonicity\n");

    wchar_t in[DC_PATH], out[DC_PATH];
    path_in_dir(L"prog.xlsx", in);
    path_in_dir(L"prog_Cleaned.xlsx", out);

    char* u = utf8(in);
    lxw_workbook* wb = workbook_new(u);
    lxw_worksheet* ws = workbook_add_worksheet(wb, NULL);
    worksheet_write_number(ws, 0, 0, 1, NULL);
    worksheet_write_formula_num(ws, 1, 0, "=A1+1", NULL, 2);  // 触发公式路径
    workbook_close(wb);
    free(u);

    FileJob job;
    memset(&job, 0, sizeof(job));
    wcscpy(job.input, in);
    CleanOptions o;
    memset(&o, 0, sizeof(o));
    o.mode = CLEAN_MODE_ADD;
    wcscpy(o.separator, L", ");

    g_last_pct = -1;
    g_pct_regressions = 0;
    g_cancel_requested = 0;
    run_clean_jobs(&job, 1, &o, pct_cb, NULL, NULL);

    CHECK(g_pct_regressions == 0, "progress never goes backwards");
    CHECK(g_last_pct == 100, "progress reaches 100");

    DeleteFileW(out);
    DeleteFileW(in);
}

int main(void) {
    if (!GetTempPathW(MAX_PATH, g_dir)) return 1;
    wcscat(g_dir, L"dc_fixes_");
    CreateDirectoryW(g_dir, NULL);

    printf("=== fix regression tests ===\n");
    test_precision();
    test_utf8_truncation();
    test_number_truncation_signal();
    test_nonfinite_guarded();
    test_csv_unclosed_quote();
    test_nontext_cell_preserved();
    test_lost_sheet_detection();
    test_progress_monotonic();

    printf("\n%d passed, %d failed\n", g_pass, g_fail);
    RemoveDirectoryW(g_dir);
    return g_fail ? 1 : 0;
}
