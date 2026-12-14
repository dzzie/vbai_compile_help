/*
 * cdlltest.c - a stdcall C DLL that exercises every common VB6 <-> C data passing case.
 * Built x86 by build.bat. Exports are listed in cdlltest.def (undecorated names).
 * The VB side is modDllTest.bas; its output is recorded in expected_output.txt.
 */
#include <windows.h>
#include <oleauto.h>
/* No C runtime calls at all (lstrlen*, CopyBytes), so it links with or without the CRT. */

static void CopyBytes(void* dst, const void* src, UINT n)
{
    BYTE* d = (BYTE*)dst; const BYTE* s = (const BYTE*)src;
    while (n--) *d++ = *s++;
}

/* ---------------------------------------------------------------- numbers */

int __stdcall AddTwo(int a, int b) { return a + b; }

int __cdecl AddTwoCdecl(int a, int b) { return a + b; }        /* wrong convention on purpose */

BOOL __stdcall IsPositive(int x) { return x > 0; }              /* Win32 BOOL: TRUE == 1 */

short __stdcall IsPositiveVB(int x) { return x > 0 ? VARIANT_TRUE : VARIANT_FALSE; }  /* VB Boolean: -1 */

unsigned __int64 __stdcall To64(unsigned int hi, unsigned int lo)
{
    ULARGE_INTEGER u;                 /* same as ((unsigned __int64)hi << 32) | lo, without a CRT shift helper */
    u.HighPart = hi; u.LowPart = lo;
    return u.QuadPart;
}

int __stdcall FailWith(int code) { SetLastError((DWORD)code); return 0; }

/* A C/C++ `bool` is ONE byte, returned in AL. The rest of EAX is whatever was left there.
 * Simulate a real `return false;` whose upper bits are junk, so the result is deterministic. */
__declspec(naked) int __stdcall CBoolFalseDirtyEax(void)
{
    __asm mov eax, 0xABCD1200      /* AL = 0 (false), AH and above = leftovers */
    __asm ret
}

/* ---------------------------------------------------------------- strings via Declare (ANSI) */

/* ByVal String: C gets char*, but it is really an ANSI BSTR so the length prefix is there */
int __stdcall AnsiInfo(const char* psz, int* pByteLen)
{
    *pByteLen = psz ? (int)SysStringByteLen((BSTR)psz) : -1;
    return psz ? lstrlenA(psz) : -1;
}

int __stdcall FirstByte(const char* psz) { return psz ? (unsigned char)psz[0] : -1; }

void __stdcall FillString(char* psz, int cSize)
{
    const char msg[] = "Hello from C";
    if (psz != NULL && cSize > lstrlenA(msg)) lstrcpyA(psz, msg);
}

/* ByRef String: BSTR* to the ANSI temp. Replace it to change the length. */
void __stdcall SetString(BSTR* pbs)
{
    const char* s = "a new value of any length";
    SysFreeString(*pbs);
    *pbs = SysAllocStringByteLen(s, (UINT)lstrlenA(s));
}

/* As String return: the runtime treats the BSTR as ANSI and widens it */
BSTR __stdcall RetAnsi(void)
{
    const char* s = "ansi return";
    return SysAllocStringByteLen(s, (UINT)lstrlenA(s));
}

BSTR __stdcall RetWide(void) { return SysAllocString(L"wide return"); }   /* the classic mistake */

/* ---------------------------------------------------------------- strings without conversion */

int __stdcall WideLen(const wchar_t* s) { return s ? lstrlenW(s) : -1; }   /* ByVal p As Long = StrPtr(s) */
int __stdcall WideFirst(const wchar_t* s) { return s ? s[0] : -1; }

/* ByVal pp As Long = VarPtr(s): the real unicode BSTR*, append " +C" */
void __stdcall AppendW(BSTR* pbs)
{
    UINT n = SysStringLen(*pbs);
    BSTR r = SysAllocStringLen(NULL, n + 3);
    if (r == NULL) return;
    if (n) CopyBytes(r, *pbs, n * sizeof(WCHAR));
    CopyBytes(r + n, L" +C", 3 * sizeof(WCHAR));
    SysFreeString(*pbs);
    *pbs = r;
}

/* declared As Long, VB takes ownership with CopyMemory */
BSTR __stdcall RetWideOwned(void) { return SysAllocString(L"owned \x03A9"); }

/* ---------------------------------------------------------------- variants */

void __stdcall GetTextV(VARIANT* pv)
{
    VariantClear(pv);
    pv->vt = VT_BSTR;
    pv->bstrVal = SysAllocString(L"variant \x03A9 text");
}

VARIANT __stdcall RetVar(void)
{
    VARIANT v;
    VariantInit(&v);
    v.vt = VT_BSTR;
    v.bstrVal = SysAllocString(L"returned variant \x03A9");
    return v;
}

int __stdcall VariantType(VARIANT* pv) { return pv ? pv->vt : -1; }

/* ---------------------------------------------------------------- arrays */

long __stdcall SumPtr(const long* p, long n)
{
    long i, s = 0;
    for (i = 0; i < n; i++) s += p[i];
    return s;
}

int __stdcall SumSA(SAFEARRAY** ppsa, long* pSum)
{
    SAFEARRAY* psa = *ppsa;
    long* data;
    long lb, ub, i;
    *pSum = 0;
    if (psa == NULL) return 1;
    if (SafeArrayGetDim(psa) != 1 || psa->cbElements != 4) return 2;
    SafeArrayGetLBound(psa, 1, &lb);
    SafeArrayGetUBound(psa, 1, &ub);
    if (FAILED(SafeArrayAccessData(psa, (void**)&data))) return 3;
    for (i = 0; i <= ub - lb; i++) *pSum += data[i];
    SafeArrayUnaccessData(psa);
    return 0;
}

SAFEARRAY* __stdcall GetBytes(void)
{
    static const unsigned char src[] = { 0x4D, 0x5A, 0x90, 0x00, 0xFF };
    void* p;
    SAFEARRAY* psa = SafeArrayCreateVector(VT_UI1, 0, sizeof(src));
    if (psa == NULL) return NULL;
    SafeArrayAccessData(psa, &p);
    CopyBytes(p, src, sizeof(src));
    SafeArrayUnaccessData(psa);
    return psa;
}

int __stdcall ArrayFeatures(SAFEARRAY** ppsa) { return *ppsa ? (*ppsa)->fFeatures : -1; }

int __stdcall FillBytes(SAFEARRAY** ppsa)
{
    const char msg[] = "hello";
    void* p;
    SAFEARRAY* psa;
    if (*ppsa != NULL) {
        if ((*ppsa)->fFeatures & (FADF_FIXEDSIZE | FADF_STATIC | FADF_EMBEDDED)) return 0;
        if (FAILED(SafeArrayDestroy(*ppsa))) return -1;
        *ppsa = NULL;
    }
    psa = SafeArrayCreateVector(VT_UI1, 0, sizeof(msg) - 1);
    if (psa == NULL) return -2;
    SafeArrayAccessData(psa, &p);
    CopyBytes(p, msg, sizeof(msg) - 1);
    SafeArrayUnaccessData(psa);
    *ppsa = psa;
    return 1;
}

void __stdcall GetNames(VARIANT* pv)
{
    const wchar_t* names[] = { L"alpha", L"beta", L"gamma \x03A9" };
    SAFEARRAY* psa;
    LONG i;
    VariantClear(pv);
    psa = SafeArrayCreateVector(VT_BSTR, 0, 3);
    if (psa == NULL) return;
    for (i = 0; i < 3; i++) {
        BSTR b = SysAllocString(names[i]);
        SafeArrayPutElement(psa, &i, b);          /* stores a copy */
        SysFreeString(b);
    }
    pv->vt = VT_ARRAY | VT_BSTR;
    pv->parray = psa;
}

/* ---------------------------------------------------------------- callbacks */

typedef long (__stdcall *VBCB)(long, long);
long __stdcall CallMe(VBCB fn, long a, long b) { return fn(a, b); }

/* ---------------------------------------------------------------- UDTs */

#pragma pack(push, 4)
typedef struct { BYTE b; long l; short i; double d; char s[5]; long tail; } T4;
#pragma pack(pop)

typedef struct { BYTE b; long l; short i; double d; char s[5]; long tail; } T8;  /* compiler default (8) */

int __stdcall StructPack4(T4* p, long* offs)
{
    offs[0] = FIELD_OFFSET(T4, l); offs[1] = FIELD_OFFSET(T4, i); offs[2] = FIELD_OFFSET(T4, d);
    offs[3] = FIELD_OFFSET(T4, s); offs[4] = FIELD_OFFSET(T4, tail);
    p->d = p->d * 2;                 /* VB sends 1.25, expects 2.5 back */
    p->s[0] = 'Z';
    p->tail = 0x11223344;
    return (int)sizeof(T4);
}

int __stdcall StructPack8(T8* p)
{
    p->d = p->d * 2;
    p->tail = 0x11223344;
    return (int)sizeof(T8);
}

/* ---------------------------------------------------------------- leak calibration */

void __stdcall LeakOne(void) { SysAllocString(L"this BSTR is never freed, on purpose"); }

/* ---------------------------------------------------------------- crash safety */

/* An access violation inside a DLL is not a VB error: it kills the whole process (and the IDE). */
int __stdcall Crash(void)
{
    *(volatile int*)0 = 1;
    return 0;
}
