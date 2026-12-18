/*
 * spreadsheet-torch.xll: the core's functions (spreadsheet_torch) as native Excel worksheet
 * functions, TORCH_DEVICE, TORCH_COSSIM, TORCH_FORECAST and TORCH_RSQ, with CPython embedded
 * in Excel's own process. No VBA, no COM server, no xlwings: Excel loads the XLL (File >
 * Options > Add-ins, or Application.RegisterXLL), which registers the functions and starts
 * Python.
 *
 * Self-contained: the few Excel C API types and constants needed are defined here from
 * Microsoft's documentation of the Excel 2007+ C API (XLOPER12, xlfRegister, ...), and
 * Python is loaded at run time, by the path in the `.ini` beside the XLL (written by
 * repkgs/package.nix), through the stable ABI and PEP 741's configuration API (Python 3.14+),
 * so nothing here is compiled against Python's headers or linked to its import library.
 *
 * The functions are registered as not thread-safe, so Excel calls them on its main thread
 * only, one at a time; each still takes the GIL for its call (Python runs no thread of its
 * own here, but PyTorch may).
 */

#define WIN32_LEAN_AND_MEAN
#define _CRT_SECURE_NO_WARNINGS /* strtok, strcat: on our own bounded buffers */
#include <windows.h>
#include <stdarg.h>
#include <stdint.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

/* ---- The Excel C API (xlcall.h), what is used of it ---------------------------------- */

typedef INT32 RW;
typedef INT32 COL;
typedef DWORD_PTR IDSHEET;

typedef struct {
  RW rwFirst, rwLast;
  COL colFirst, colLast;
} XLREF12;

typedef struct xloper12 {
  union {
    double num;
    wchar_t *str; /* str[0] is the length, no terminator */
    BOOL xbool;
    int err;
    int w;
    struct {
      WORD count;
      XLREF12 ref;
    } sref;
    struct {
      void *lpmref;
      IDSHEET idSheet;
    } mref;
    struct {
      struct xloper12 *lparray; /* rows * columns, row by row */
      RW rows;
      COL columns;
    } array;
    struct {
      union {
        int level;
        int tbctrl;
        IDSHEET idSheet;
      } valflow;
      RW rw;
      COL col;
      BYTE xlflow;
    } flow;
    struct {
      union {
        BYTE *lpbData;
        HANDLE hdata;
      } h;
      long cbData;
    } bigdata;
  } val;
  DWORD xltype;
} XLOPER12;

enum {
  xltypeNum = 0x0001,
  xltypeStr = 0x0002,
  xltypeBool = 0x0004,
  xltypeRef = 0x0008,
  xltypeErr = 0x0010,
  xltypeMulti = 0x0040,
  xltypeMissing = 0x0080,
  xltypeNil = 0x0100,
  xltypeSRef = 0x0400,
  xltypeInt = 0x0800,
  xlbitXLFree = 0x1000,
  xlbitDLLFree = 0x4000,
};

enum {
  xlerrNull = 0,
  xlerrDiv0 = 7,
  xlerrValue = 15,
  xlerrRef = 23,
  xlerrName = 29,
  xlerrNum = 36,
  xlerrNA = 42,
};

enum {
  xlretSuccess = 0,
  xlSpecial = 0x4000,
  xlFree = 0 | xlSpecial,
  xlCoerce = 2 | xlSpecial,
  xlGetName = 9 | xlSpecial,
  xlfRegister = 149,
  xlfUnregister = 201,
};

/* Excel exports its callback from Excel.exe itself (what the SDK's xlcall.cpp looks up) */
typedef int(__stdcall *MdCallBack12)(int xlfn, int count, XLOPER12 **opers, XLOPER12 *result);

static int excel12v(int xlfn, XLOPER12 *result, int count, XLOPER12 **opers) {
  static MdCallBack12 callback;
  if (!callback)
    callback = (MdCallBack12)(void *)GetProcAddress(GetModuleHandleW(NULL), "MdCallBack12");
  return callback ? callback(xlfn, count, opers, result) : -1;
}

static int excel12(int xlfn, XLOPER12 *result, int count, ...) {
  XLOPER12 *opers[32];
  va_list ap;
  if (count > 32)
    return -1;
  va_start(ap, count);
  for (int i = 0; i < count; i++)
    opers[i] = va_arg(ap, XLOPER12 *);
  va_end(ap);
  return excel12v(xlfn, result, count, opers);
}

/* An XLOPER12 string over `buf` (at least wcslen(s) + 1 long), truncated to Excel's limit */
static XLOPER12 xl_str(wchar_t *buf, size_t cap, const wchar_t *s) {
  size_t n = wcslen(s);
  if (n > cap - 1)
    n = cap - 1;
  if (n > 32767)
    n = 32767;
  buf[0] = (wchar_t)n;
  wmemcpy(buf + 1, s, n);
  XLOPER12 x = {.xltype = xltypeStr};
  x.val.str = buf;
  return x;
}

static XLOPER12 xl_num(double d) {
  XLOPER12 x = {.xltype = xltypeNum};
  x.val.num = d;
  return x;
}

/* ---- What is used of CPython's stable ABI, loaded at run time ------------------------ */

typedef struct PyObject PyObject;
typedef struct PyInitConfig PyInitConfig;
typedef intptr_t Py_ssize_t;
enum { Py_CONSTANT_NONE = 0 };

#define PY_FUNCTIONS(X)                                                                       \
  X(PyInitConfig *, PyInitConfig_Create, (void))                                              \
  X(void, PyInitConfig_Free, (PyInitConfig *))                                                \
  X(int, PyInitConfig_GetError, (PyInitConfig *, const char **))                              \
  X(int, PyInitConfig_SetInt, (PyInitConfig *, const char *, int64_t))                        \
  X(int, PyInitConfig_SetStr, (PyInitConfig *, const char *, const char *))                   \
  X(int, Py_InitializeFromInitConfig, (PyInitConfig *))                                       \
  X(int, Py_IsInitialized, (void))                                                            \
  X(void *, PyEval_SaveThread, (void))                                                        \
  X(int, PyGILState_Ensure, (void))                                                           \
  X(void, PyGILState_Release, (int))                                                          \
  X(PyObject *, PyImport_ImportModule, (const char *))                                        \
  X(PyObject *, PyObject_GetAttrString, (PyObject *, const char *))                           \
  X(PyObject *, PyObject_CallObject, (PyObject *, PyObject *))                                \
  X(int, PyObject_IsInstance, (PyObject *, PyObject *))                                       \
  X(PyObject *, PyObject_Str, (PyObject *))                                                   \
  X(PyObject *, PyObject_Type, (PyObject *))                                                  \
  X(PyObject *, PyTuple_New, (Py_ssize_t))                                                    \
  X(int, PyTuple_SetItem, (PyObject *, Py_ssize_t, PyObject *))                               \
  X(PyObject *, PyList_New, (Py_ssize_t))                                                     \
  X(int, PyList_SetItem, (PyObject *, Py_ssize_t, PyObject *))                                \
  X(int, PyList_Insert, (PyObject *, Py_ssize_t, PyObject *))                                 \
  X(PyObject *, PySys_GetObject, (const char *))                                              \
  X(PyObject *, PyUnicode_FromString, (const char *))                                         \
  X(PyObject *, PyFloat_FromDouble, (double))                                                 \
  X(double, PyFloat_AsDouble, (PyObject *))                                                   \
  X(PyObject *, PyBool_FromLong, (long))                                                      \
  X(PyObject *, PyUnicode_FromWideChar, (const wchar_t *, Py_ssize_t))                        \
  X(wchar_t *, PyUnicode_AsWideCharString, (PyObject *, Py_ssize_t *))                        \
  X(void, PyMem_Free, (void *))                                                               \
  X(PyObject *, Py_GetConstant, (unsigned int))                                               \
  X(PyObject *, PyErr_GetRaisedException, (void))                                             \
  X(PyObject *, PyErr_Occurred, (void))                                                       \
  X(void, Py_DecRef, (PyObject *))

#define DECLARE(ret, name, args) static ret(*p_##name) args;
PY_FUNCTIONS(DECLARE)
#undef DECLARE

/* ---- State (Excel's main thread only) ------------------------------------------------ */

static PyObject *g_core;            /* the module spreadsheet_torch */
static PyObject *g_str, *g_bool;    /* builtins.str, builtins.bool */
static wchar_t g_error[2048];       /* the last error, what TORCH_ERROR() shows */
static double g_ids[8];             /* xlfRegister's ids, for xlfUnregister */
static int g_nids;
static XLOPER12 g_result;           /* a function's result: Excel copies it at once */
static wchar_t g_result_str[32769];

static void set_error(const wchar_t *fmt, ...) {
  va_list ap;
  va_start(ap, fmt);
  _vsnwprintf_s(g_error, _countof(g_error), _TRUNCATE, fmt, ap);
  va_end(ap);
  OutputDebugStringW(L"spreadsheet-torch.xll: ");
  OutputDebugStringW(g_error);
  OutputDebugStringW(L"\n");
}

/* The pending Python exception as `Type: message` into g_error, and cleared. GIL held */
static void set_python_error(const wchar_t *what) {
  PyObject *exc = p_PyErr_GetRaisedException();
  wchar_t *type = NULL, *msg = NULL;
  if (exc) {
    PyObject *t = p_PyObject_Type(exc);
    PyObject *name = t ? p_PyObject_GetAttrString(t, "__name__") : NULL;
    PyObject *s = p_PyObject_Str(exc);
    if (name)
      type = p_PyUnicode_AsWideCharString(name, NULL);
    if (s)
      msg = p_PyUnicode_AsWideCharString(s, NULL);
    /* whatever failed in there is not worth reporting over the original */
    if (p_PyErr_Occurred())
      p_Py_DecRef(p_PyErr_GetRaisedException());
    if (s)
      p_Py_DecRef(s);
    if (name)
      p_Py_DecRef(name);
    if (t)
      p_Py_DecRef(t);
    p_Py_DecRef(exc);
  }
  set_error(L"%ls: %ls: %ls", what, type ? type : L"(unknown exception)", msg ? msg : L"");
  if (type)
    p_PyMem_Free(type);
  if (msg)
    p_PyMem_Free(msg);
}

/* ---- Starting Python ----------------------------------------------------------------- */

static wchar_t *widen(const char *s) {
  int n = MultiByteToWideChar(CP_UTF8, 0, s, -1, NULL, 0);
  wchar_t *w = malloc(n * sizeof(wchar_t));
  if (w)
    MultiByteToWideChar(CP_UTF8, 0, s, -1, w, n);
  return w;
}

/* The XLL's `.ini` (its path with `.xll` replaced): UTF-8 lines `key=value`. `home` is the
 * Python installation, `dll` its DLL, each `path` a directory for sys.path (site-packages
 * with spreadsheet_torch and PyTorch), put first on it as PYTHONPATH would put them */
typedef struct {
  char *home, *dll, *path; /* path: `;`-separated */
} Config;

static int read_config(const wchar_t *xll, Config *c, char **text) {
  wchar_t ini[MAX_PATH + 8];
  size_t n = wcslen(xll);
  if (n < 4 || n + 1 > MAX_PATH)
    return set_error(L"unexpected XLL path %ls", xll), 0;
  wmemcpy(ini, xll, n - 4);
  wcscpy_s(ini + n - 4, _countof(ini) - (n - 4), L".ini");

  HANDLE f = CreateFileW(ini, GENERIC_READ, FILE_SHARE_READ, NULL, OPEN_EXISTING, 0, NULL);
  if (f == INVALID_HANDLE_VALUE)
    return set_error(L"cannot open %ls (error %lu)", ini, GetLastError()), 0;
  DWORD size = GetFileSize(f, NULL), got = 0;
  char *t = calloc(size + 1, 1);
  /* the paths, joined, are at most the file's size */
  char *path = calloc(size + 1, 1);
  BOOL ok = t && path && ReadFile(f, t, size, &got, NULL) && got == size;
  CloseHandle(f);
  if (!ok)
    return set_error(L"cannot read %ls", ini), 0;

  memset(c, 0, sizeof *c);
  c->path = path;
  for (char *line = strtok(t, "\r\n"); line; line = strtok(NULL, "\r\n")) {
    char *eq = strchr(line, '=');
    if (!eq)
      continue;
    *eq = 0;
    if (!strcmp(line, "home"))
      c->home = eq + 1;
    else if (!strcmp(line, "dll"))
      c->dll = eq + 1;
    else if (!strcmp(line, "path")) {
      if (*path)
        strcat(path, ";");
      strcat(path, eq + 1);
    }
  }
  *text = t;
  if (!c->home || !c->dll)
    return set_error(L"%ls names no `home` or no `dll`", ini), 0;
  return 1;
}

static int load_python(const char *dll) {
  wchar_t *w = widen(dll);
  /* its own directory first, for the DLLs it imports (vcruntime140.dll) */
  HMODULE h = w ? LoadLibraryExW(w, NULL, LOAD_WITH_ALTERED_SEARCH_PATH) : NULL;
  if (!h) {
    set_error(L"cannot load %ls (error %lu)", w ? w : L"?", GetLastError());
    free(w);
    return 0;
  }
  free(w);
#define RESOLVE(ret, name, args)                                                             \
  if (!(p_##name = (ret(*) args)(void *)GetProcAddress(h, #name)))                           \
    return set_error(L"%hs has no %hs (Python 3.14 or later is needed)", dll, #name), 0;
  PY_FUNCTIONS(RESOLVE)
#undef RESOLVE
  return 1;
}

static int init_config(PyInitConfig *cfg, const Config *c) {
  const char *err;
  if (p_PyInitConfig_SetStr(cfg, "home", c->home) < 0 ||
      /* Excel's process: Ctrl+C and the like are not Python's to take */
      p_PyInitConfig_SetInt(cfg, "install_signal_handlers", 0) < 0 ||
      p_Py_InitializeFromInitConfig(cfg) < 0) {
    if (p_PyInitConfig_GetError(cfg, &err) < 0 || !err)
      err = "(no message)";
    set_error(L"cannot start Python: %hs", err);
    return 0;
  }
  return 1;
}

/* The `path` entries at the front of sys.path, in order. GIL held */
static void add_paths(char *paths) {
  PyObject *sys_path = p_PySys_GetObject("path"); /* borrowed */
  Py_ssize_t i = 0;
  for (char *p = strtok(paths, ";"); sys_path && p; p = strtok(NULL, ";")) {
    PyObject *s = p_PyUnicode_FromString(p);
    if (s) {
      p_PyList_Insert(sys_path, i++, s);
      p_Py_DecRef(s);
    }
  }
}

/* Python and spreadsheet_torch, imported now, so that the first recalculation is not the one
 * waiting for PyTorch to load. Python is started once per process: never finalized (PyTorch
 * and CUDA do not survive Py_Finalize), so if Excel loads the XLL again Python is still up */
static void start_python(const wchar_t *xll) {
  Config c = {0};
  char *text = NULL;
  if (!read_config(xll, &c, &text) || !load_python(c.dll))
    goto out;
  int fresh = !p_Py_IsInitialized();
  if (fresh) {
    PyInitConfig *cfg = p_PyInitConfig_Create();
    if (!cfg) {
      set_error(L"cannot start Python: out of memory");
      goto out;
    }
    int ok = init_config(cfg, &c);
    p_PyInitConfig_Free(cfg);
    if (!ok)
      goto out;
    /* Py_Initialize leaves this thread with the GIL: each call takes it from now on */
    p_PyEval_SaveThread();
  }

  int gil = p_PyGILState_Ensure();
  if (fresh)
    add_paths(c.path);
  PyObject *builtins = p_PyImport_ImportModule("builtins");
  if (builtins) {
    g_str = p_PyObject_GetAttrString(builtins, "str");
    g_bool = p_PyObject_GetAttrString(builtins, "bool");
    p_Py_DecRef(builtins);
  }
  g_core = p_PyImport_ImportModule("spreadsheet_torch");
  if (!g_core || !g_str || !g_bool)
    set_python_error(L"cannot import spreadsheet_torch");
  else
    g_error[0] = 0;
  p_PyGILState_Release(gil);
out:
  free(c.path);
  free(text);
}

/* ---- Calls --------------------------------------------------------------------------- */

static XLOPER12 *result_err(int err) {
  g_result.xltype = xltypeErr;
  g_result.val.err = err;
  return &g_result;
}

/* An argument as Python sees a spreadsheet's values (as xlwings and Calc hand them to the
 * core): numbers as float, text as str, empty as None, a range as a list of rows. NULL with
 * *err set for an error value, which the function then returns, as Excel's own do */
static PyObject *to_python(const XLOPER12 *x, int *err) {
  switch (x->xltype & 0x0FFF) {
  case xltypeNum:
    return p_PyFloat_FromDouble(x->val.num);
  case xltypeInt:
    return p_PyFloat_FromDouble(x->val.w);
  case xltypeStr:
    return p_PyUnicode_FromWideChar(x->val.str + 1, (unsigned short)x->val.str[0]);
  case xltypeBool:
    return p_PyBool_FromLong(x->val.xbool);
  case xltypeNil:
  case xltypeMissing:
    return p_Py_GetConstant(Py_CONSTANT_NONE);
  case xltypeErr:
    *err = x->val.err;
    return NULL;
  case xltypeMulti: {
    RW rows = x->val.array.rows;
    COL cols = x->val.array.columns;
    PyObject *list = p_PyList_New(rows);
    for (RW r = 0; list && r < rows; r++) {
      PyObject *row = p_PyList_New(cols);
      for (COL col = 0; row && col < cols; col++) {
        PyObject *v = to_python(&x->val.array.lparray[(size_t)r * cols + col], err);
        if (!v) {
          p_Py_DecRef(row);
          row = NULL;
        } else
          p_PyList_SetItem(row, col, v);
      }
      if (!row) {
        p_Py_DecRef(list);
        return NULL;
      }
      p_PyList_SetItem(list, r, row);
    }
    return list;
  }
  default:
    *err = xlerrValue;
    return NULL;
  }
}

/* The result as a cell value: str as text, bool, None as empty text, anything else as a
 * number (float, int, NumPy's); NaN and infinities are #NUM! */
static XLOPER12 *from_python(PyObject *r) {
  PyObject *none = p_Py_GetConstant(Py_CONSTANT_NONE);
  p_Py_DecRef(none); /* immortal: only its address is wanted */
  if (r == none) {
    g_result = xl_str(g_result_str, _countof(g_result_str), L"");
    return &g_result;
  }
  if (p_PyObject_IsInstance(r, g_str) > 0) {
    wchar_t *s = p_PyUnicode_AsWideCharString(r, NULL);
    if (!s)
      return set_python_error(L"result"), result_err(xlerrValue);
    g_result = xl_str(g_result_str, _countof(g_result_str), s);
    p_PyMem_Free(s);
    return &g_result;
  }
  if (p_PyObject_IsInstance(r, g_bool) > 0) {
    g_result.xltype = xltypeBool;
    g_result.val.xbool = p_PyFloat_AsDouble(r) != 0;
    return &g_result;
  }
  double d = p_PyFloat_AsDouble(r);
  if (d == -1.0 && p_PyErr_Occurred())
    return set_python_error(L"result"), result_err(xlerrValue);
  if (d != d || d - d != 0)
    return result_err(xlerrNum);
  g_result = xl_num(d);
  return &g_result;
}

/* spreadsheet_torch.<name>(*args). Errors are #VALUE! (or the argument's own error), the
 * Python exception kept for TORCH_ERROR() */
static XLOPER12 *call(const char *name, const wchar_t *formula, int n, XLOPER12 **args) {
  if (!g_core)
    return result_err(xlerrValue); /* Python did not start: g_error says why */
  int gil = p_PyGILState_Ensure();
  XLOPER12 *res;
  int err = -1;
  PyObject *tuple = p_PyTuple_New(n), *f = NULL, *r = NULL;
  for (int i = 0; tuple && i < n; i++) {
    PyObject *v = to_python(args[i], &err);
    if (!v) {
      p_Py_DecRef(tuple);
      tuple = NULL;
    } else
      p_PyTuple_SetItem(tuple, i, v);
  }
  if (!tuple) {
    if (err < 0)
      set_python_error(formula);
    res = result_err(err < 0 ? xlerrValue : err);
  } else if (!(f = p_PyObject_GetAttrString(g_core, name)) ||
             !(r = p_PyObject_CallObject(f, tuple))) {
    set_python_error(formula);
    res = result_err(xlerrValue);
  } else
    res = from_python(r);
  if (r)
    p_Py_DecRef(r);
  if (f)
    p_Py_DecRef(f);
  if (tuple)
    p_Py_DecRef(tuple);
  p_PyGILState_Release(gil);
  return res;
}

__declspec(dllexport) XLOPER12 *__stdcall torch_device(void) {
  return call("DEVICE", L"TORCH_DEVICE", 0, NULL);
}

__declspec(dllexport) XLOPER12 *__stdcall torch_cossim(XLOPER12 *a, XLOPER12 *b) {
  XLOPER12 *args[] = {a, b};
  return call("COSSIM", L"TORCH_COSSIM", 2, args);
}

__declspec(dllexport) XLOPER12 *__stdcall torch_forecast(XLOPER12 *x, XLOPER12 *ys,
                                                         XLOPER12 *xs) {
  XLOPER12 *args[] = {x, ys, xs};
  return call("FORECAST", L"TORCH_FORECAST", 3, args);
}

__declspec(dllexport) XLOPER12 *__stdcall torch_rsq(XLOPER12 *ys, XLOPER12 *xs) {
  XLOPER12 *args[] = {ys, xs};
  return call("RSQ", L"TORCH_RSQ", 2, args);
}

__declspec(dllexport) XLOPER12 *__stdcall torch_error(void) {
  g_result = xl_str(g_result_str, _countof(g_result_str), g_error);
  return &g_result;
}

/* ---- The add-in's entry points ------------------------------------------------------- */

static const struct {
  const wchar_t *proc, *type, *name, *args, *help, *arg_help[3];
} FUNCTIONS[] = {
    /* `Q`: an XLOPER12 by value, ranges as their values (xltypeMulti), returned likewise */
    {L"torch_device", L"Q", L"TORCH_DEVICE", L"",
     L"Where PyTorch computes: cpu, or cuda: and the GPU's name"},
    {L"torch_cossim", L"QQQ", L"TORCH_COSSIM", L"a,b",
     L"Cosine similarity of two ranges taken as vectors",
     {L"A range of numbers", L"A range of as many numbers"}},
    {L"torch_forecast", L"QQQQ", L"TORCH_FORECAST", L"x,known_ys,known_xs",
     L"Least-squares linear prediction at x, as FORECAST, computed by PyTorch",
     {L"The point to predict at", L"The known values", L"The known points"}},
    {L"torch_rsq", L"QQQ", L"TORCH_RSQ", L"known_ys,known_xs",
     L"Coefficient of determination of the least-squares fit, as RSQ, computed by PyTorch",
     {L"The known values", L"The known points"}},
    /* `!`: volatile, so it shows the latest error, recalculated with everything else */
    {L"torch_error", L"Q!", L"TORCH_ERROR", L"",
     L"The last error of a TORCH_ function or of starting Python, empty if none"},
};

#define ADDIN_NAME L"Spreadsheet Torch (PyTorch worksheet functions)"

__declspec(dllexport) int __stdcall xlAutoOpen(void) {
  XLOPER12 dll;
  if (excel12(xlGetName, &dll, 0) != xlretSuccess || dll.xltype != xltypeStr)
    return 0;
  wchar_t path[MAX_PATH + 1];
  size_t n = (unsigned short)dll.val.str[0];
  if (n > MAX_PATH)
    n = MAX_PATH;
  wmemcpy(path, dll.val.str + 1, n);
  path[n] = 0;

  g_nids = 0;
  for (size_t i = 0; i < _countof(FUNCTIONS); i++) {
    wchar_t b[14][256];
    XLOPER12 x[14], id;
    int k = 0;
    x[k] = dll, k++;
    x[k] = xl_str(b[k], 256, FUNCTIONS[i].proc), k++;
    x[k] = xl_str(b[k], 256, FUNCTIONS[i].type), k++;
    x[k] = xl_str(b[k], 256, FUNCTIONS[i].name), k++;
    x[k] = xl_str(b[k], 256, FUNCTIONS[i].args), k++;
    x[k] = xl_num(1), k++; /* a worksheet function */
    x[k] = xl_str(b[k], 256, L"Spreadsheet Torch"), k++;
    x[k] = xl_str(b[k], 256, L""), k++; /* shortcut */
    x[k] = xl_str(b[k], 256, L""), k++; /* help topic */
    x[k] = xl_str(b[k], 256, FUNCTIONS[i].help), k++;
    for (int a = 0; a < 3 && FUNCTIONS[i].arg_help[a]; a++)
      x[k] = xl_str(b[k], 256, FUNCTIONS[i].arg_help[a]), k++;
    XLOPER12 *p[14];
    for (int j = 0; j < k; j++)
      p[j] = &x[j];
    if (excel12v(xlfRegister, &id, k, p) == xlretSuccess && id.xltype == xltypeNum)
      g_ids[g_nids++] = id.val.num;
  }
  excel12(xlFree, NULL, 1, &dll);

  start_python(path);
  return 1;
}

__declspec(dllexport) int __stdcall xlAutoClose(void) {
  for (int i = 0; i < g_nids; i++) {
    XLOPER12 id = xl_num(g_ids[i]);
    excel12(xlfUnregister, NULL, 1, &id);
  }
  g_nids = 0;
  /* Python stays up (see start_python); this module's references to it are dropped */
  if (g_core) {
    int gil = p_PyGILState_Ensure();
    p_Py_DecRef(g_core);
    p_Py_DecRef(g_str);
    p_Py_DecRef(g_bool);
    g_core = g_str = g_bool = NULL;
    p_PyGILState_Release(gil);
  }
  return 1;
}

/* No result is marked xlbitDLLFree (they are all static), so there is nothing to free */
__declspec(dllexport) void __stdcall xlAutoFree12(XLOPER12 *x) { (void)x; }

__declspec(dllexport) XLOPER12 *__stdcall xlAddInManagerInfo12(XLOPER12 *action) {
  XLOPER12 type = {.xltype = xltypeInt}, n;
  type.val.w = xltypeInt;
  if (excel12(xlCoerce, &n, 2, action, &type) == xlretSuccess && n.xltype == xltypeInt &&
      n.val.w == 1) {
    g_result = xl_str(g_result_str, _countof(g_result_str), ADDIN_NAME);
    return &g_result;
  }
  return result_err(xlerrValue);
}
