/* Instalar Convertidor (Mellapps)
   Consigue por su cuenta una copia privada de Python y abre el instalador. */
#define WINVER 0x0601
#define _WIN32_WINNT 0x0601
#include <windows.h>
#include <commctrl.h>
#include <stdio.h>
#include <ctype.h>
#include <string.h>

#define URL_INFO "https://raw.githubusercontent.com/astral-sh/python-build-standalone/latest-release/latest-release.json"
#define MARCA "-x86_64-pc-windows-msvc-install_only"

static HWND gVent, gTexto, gBarra;
static char gProg[MAX_PATH], gTmp[MAX_PATH], gSys[MAX_PATH];
static int gFallo = 0;
static char gError[512] = "";

static void decir(const char *t) {
    if (gTexto) { SetWindowTextA(gTexto, t); UpdateWindow(gTexto); }
}

/* Ejecuta un programa sin mostrar ventana negra. Devuelve su codigo de salida. */
static DWORD correr(const char *cmd) {
    STARTUPINFOA si; PROCESS_INFORMATION pi; DWORD cod = 1;
    char *copia = _strdup(cmd);
    ZeroMemory(&si, sizeof si); si.cb = sizeof si;
    si.dwFlags = STARTF_USESHOWWINDOW; si.wShowWindow = SW_HIDE;
    if (CreateProcessA(NULL, copia, NULL, NULL, FALSE, CREATE_NO_WINDOW, NULL, NULL, &si, &pi)) {
        WaitForSingleObject(pi.hProcess, INFINITE);
        GetExitCodeProcess(pi.hProcess, &cod);
        CloseHandle(pi.hProcess); CloseHandle(pi.hThread);
    }
    free(copia);
    return cod;
}

static char *leer_todo(const char *ruta, long *largo) {
    FILE *f = fopen(ruta, "rb");
    if (!f) return NULL;
    fseek(f, 0, SEEK_END); long n = ftell(f); fseek(f, 0, SEEK_SET);
    char *b = (char *)malloc(n + 1);
    if (b) { n = (long)fread(b, 1, n, f); b[n] = 0; if (largo) *largo = n; }
    fclose(f);
    return b;
}

static int bajar(const char *url, const char *destino) {
    char cmd[2048];
    sprintf(cmd, "\"%s\\curl.exe\" -fsSL --retry 3 --connect-timeout 30 -o \"%s\" \"%s\"", gSys, destino, url);
    return correr(cmd) == 0;
}

/* Saca el valor de "clave": "valor" de un texto JSON sencillo. */
static int sacar_json(const char *texto, const char *clave, char *salida, size_t tam) {
    char busca[128]; sprintf(busca, "\"%s\"", clave);
    const char *p = strstr(texto, busca);
    if (!p) return 0;
    p = strchr(p + strlen(busca), ':'); if (!p) return 0;
    p = strchr(p, '"'); if (!p) return 0;
    const char *fin = strchr(++p, '"'); if (!fin) return 0;
    size_t n = (size_t)(fin - p); if (n >= tam) return 0;
    memcpy(salida, p, n); salida[n] = 0;
    return 1;
}

static void a_mayusculas(char *s) { for (; *s; s++) if (*s >= 'a' && *s <= 'f') *s -= 32; }

/* Comprueba que lo descargado llegue intacto (certutil viene con Windows). */
static int suma_correcta(const char *archivo, const char *esperada) {
    char salida[MAX_PATH], cmd[2048];
    sprintf(salida, "%s\\suma.txt", gTmp);
    sprintf(cmd, "cmd.exe /c \"\"%s\\certutil.exe\" -hashfile \"%s\" SHA256 > \"%s\"\"", gSys, archivo, salida);
    if (correr(cmd) != 0) return 0;
    long n; char *txt = leer_todo(salida, &n);
    if (!txt) return 0;
    char quiero[128]; strncpy(quiero, esperada, 127); quiero[127] = 0; a_mayusculas(quiero);
    int ok = 0;
    /* certutil escribe el codigo en su propia linea: se busca la linea de 64 digitos. */
    for (char *linea = strtok(txt, "\r\n"); linea && !ok; linea = strtok(NULL, "\r\n")) {
        char limpio[80]; int k = 0, malo = 0;
        for (char *p = linea; *p; p++) {
            if (*p == ' ' || *p == '\t') continue;
            if (!isxdigit((unsigned char)*p) || k >= 64) { malo = 1; break; }
            limpio[k++] = *p;
        }
        if (malo || k != 64) continue;
        limpio[64] = 0; a_mayusculas(limpio);
        if (strcmp(limpio, quiero) == 0) ok = 1;
    }
    free(txt);
    return ok;
}

static void error(const char *t) { gFallo = 1; strncpy(gError, t, sizeof gError - 1); }

static int conseguir_python(void) {
    char ruta[MAX_PATH];
    sprintf(ruta, "%s\\python\\pythonw.exe", gProg);
    if (GetFileAttributesA(ruta) != INVALID_FILE_ATTRIBUTES) return 1;

    decir("Buscando la descarga...");
    char archivo[MAX_PATH], prefijo[512];
    sprintf(archivo, "%s\\info.json", gTmp);
    if (!bajar(URL_INFO, archivo)) { error("No se pudo conectar a internet."); return 0; }
    long n; char *txt = leer_todo(archivo, &n);
    if (!txt || !sacar_json(txt, "asset_url_prefix", prefijo, sizeof prefijo)) {
        free(txt); error("No se encontro la descarga."); return 0;
    }
    free(txt);

    char url[1024], sumas[MAX_PATH];
    sprintf(sumas, "%s\\sumas.txt", gTmp);
    sprintf(url, "%s/SHA256SUMS", prefijo);
    if (!bajar(url, sumas)) { error("No se pudo descargar la lista."); return 0; }
    txt = leer_todo(sumas, &n);
    if (!txt) { error("No se pudo leer la lista."); return 0; }

    char suma[128] = "", nombre[512] = "";
    for (char *linea = strtok(txt, "\r\n"); linea; linea = strtok(NULL, "\r\n")) {
        if (!strstr(linea, MARCA) || !strstr(linea, "cpython-3.13.")) continue;
        char *esp = strrchr(linea, ' ');
        if (!esp || strlen(linea) < 66) continue;
        char *arch = esp + 1; if (*arch == '*') arch++;
        if (strstr(nombre, "stripped") && !strstr(arch, "stripped")) continue;
        memcpy(suma, linea, 64); suma[64] = 0;
        strncpy(nombre, arch, sizeof nombre - 1);
        if (strstr(arch, "stripped")) break;
    }
    free(txt);
    if (!nombre[0]) { error("No se encontro la version para este PC."); return 0; }

    decir("Descargando componentes (unos 30 MB)...");
    char tgz[MAX_PATH];
    sprintf(tgz, "%s\\python.tar.gz", gTmp);
    sprintf(url, "%s/%s", prefijo, nombre);
    if (!bajar(url, tgz)) { error("Se corto la descarga. Revisa tu internet."); return 0; }

    decir("Comprobando la descarga...");
    if (!suma_correcta(tgz, suma)) { error("La descarga llego danada. Intenta de nuevo."); return 0; }

    decir("Preparando...");
    char cmd[2048];
    sprintf(cmd, "\"%s\\tar.exe\" -xzf \"%s\" -C \"%s\"", gSys, tgz, gTmp);
    if (correr(cmd) != 0) { error("No se pudo descomprimir."); return 0; }

    char origen[MAX_PATH], destino[MAX_PATH];
    sprintf(origen, "%s\\python", gTmp);
    sprintf(destino, "%s\\python", gProg);
    sprintf(cmd, "cmd.exe /c move /y \"%s\" \"%s\" >nul", origen, destino);
    correr(cmd);
    DeleteFileA(tgz);
    if (GetFileAttributesA(ruta) == INVALID_FILE_ATTRIBUTES) { error("No se pudo guardar en este PC."); return 0; }
    return 1;
}

/* Deja el programa (guardado dentro de este .exe) en una carpeta temporal. */
static int soltar_script(char *salida) {
    HRSRC r = FindResourceA(NULL, MAKEINTRESOURCEA(1), MAKEINTRESOURCEA(10));
    if (!r) return 0;
    HGLOBAL h = LoadResource(NULL, r);
    DWORD tam = SizeofResource(NULL, r);
    const void *datos = LockResource(h);
    if (!datos || !tam) return 0;
    sprintf(salida, "%s\\Convertidor.pyw", gTmp);
    FILE *f = fopen(salida, "wb");
    if (!f) return 0;
    fwrite(datos, 1, tam, f);
    fclose(f);
    return 1;
}

static DWORD WINAPI trabajo(LPVOID _) {
    (void)_;
    char script[MAX_PATH], cmd[2048];
    if (conseguir_python() && soltar_script(script)) {
        decir("Abriendo el instalador...");
        STARTUPINFOA si; PROCESS_INFORMATION pi;
        ZeroMemory(&si, sizeof si); si.cb = sizeof si;
        sprintf(cmd, "\"%s\\python\\pythonw.exe\" \"%s\"", gProg, script);
        if (CreateProcessA(NULL, cmd, NULL, NULL, FALSE, 0, NULL, gTmp, &si, &pi)) {
            CloseHandle(pi.hProcess); CloseHandle(pi.hThread);
            Sleep(2500);
        } else {
            error("No se pudo abrir el instalador.");
        }
    }
    PostMessage(gVent, WM_CLOSE, 0, 0);
    return 0;
}

static LRESULT CALLBACK proc(HWND h, UINT m, WPARAM w, LPARAM l) {
    if (m == WM_DESTROY) { PostQuitMessage(0); return 0; }
    if (m == WM_CTLCOLORSTATIC) { SetBkColor((HDC)w, RGB(11, 12, 22)); SetTextColor((HDC)w, RGB(238, 240, 255)); return (LRESULT)GetStockObject(BLACK_BRUSH); }
    return DefWindowProc(h, m, w, l);
}

int WINAPI WinMain(HINSTANCE inst, HINSTANCE p, LPSTR cmd, int mostrar) {
    (void)p; (void)cmd; (void)mostrar;
    char base[MAX_PATH];
    GetSystemDirectoryA(gSys, MAX_PATH);
    if (!GetEnvironmentVariableA("LOCALAPPDATA", base, MAX_PATH)) return 1;
    sprintf(gProg, "%s\\Programs\\Mellapps\\Convertidor", base);
    char cre[MAX_PATH * 2];
    sprintf(cre, "cmd.exe /c mkdir \"%s\" 2>nul", gProg);
    correr(cre);
    GetTempPathA(MAX_PATH, base);
    sprintf(gTmp, "%sMellapps-instalador", base);
    CreateDirectoryA(gTmp, NULL);

    INITCOMMONCONTROLSEX ic = { sizeof ic, ICC_PROGRESS_CLASS };
    InitCommonControlsEx(&ic);
    WNDCLASSA wc; ZeroMemory(&wc, sizeof wc);
    wc.lpfnWndProc = proc; wc.hInstance = inst; wc.lpszClassName = "MellappsInst";
    wc.hbrBackground = CreateSolidBrush(RGB(11, 12, 22));
    wc.hIcon = LoadIconA(inst, MAKEINTRESOURCEA(2));
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    RegisterClassA(&wc);
    int an = 460, al = 180;
    int x = (GetSystemMetrics(SM_CXSCREEN) - an) / 2, y = (GetSystemMetrics(SM_CYSCREEN) - al) / 2;
    gVent = CreateWindowA("MellappsInst", "Instalar Convertidor  -  Mellapps",
                          WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU, x, y, an, al, NULL, NULL, inst, NULL);
    HFONT fuente = CreateFontA(18, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, 0, "Segoe UI");
    gTexto = CreateWindowA("STATIC", "Preparando...", WS_CHILD | WS_VISIBLE | SS_CENTER, 20, 34, an - 56, 26, gVent, NULL, inst, NULL);
    SendMessage(gTexto, WM_SETFONT, (WPARAM)fuente, TRUE);
    gBarra = CreateWindowA(PROGRESS_CLASSA, NULL, WS_CHILD | WS_VISIBLE | PBS_MARQUEE, 40, 74, an - 96, 16, gVent, NULL, inst, NULL);
    SendMessage(gBarra, PBM_SETMARQUEE, TRUE, 30);
    ShowWindow(gVent, SW_SHOW); UpdateWindow(gVent);

    CreateThread(NULL, 0, trabajo, NULL, 0, NULL);
    MSG msg;
    while (GetMessage(&msg, NULL, 0, 0) > 0) { TranslateMessage(&msg); DispatchMessage(&msg); }
    if (gFallo) MessageBoxA(NULL, gError, "Instalar Convertidor", MB_OK | MB_ICONWARNING);
    return 0;
}
