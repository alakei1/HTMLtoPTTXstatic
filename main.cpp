#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif

#include <windows.h>
#include <commctrl.h>
#include <shellapi.h>
#include <commdlg.h>

#include <string>
#include <vector>
#include <fstream>
#include <filesystem>
#include <algorithm>
#include <cwctype>
#include <cstdint>
#include <process.h>
#include <memory>
#include <unordered_set>
#include <stdexcept>
#include <system_error>
#include <new>
#include <iterator>
#include <utility>

namespace fs = std::filesystem;

namespace {
    constexpr UINT_PTR ID_BTN_CREATE = 1;
    constexpr UINT_PTR ID_BTN_CLEAR  = 2;
    constexpr UINT_PTR ID_BTN_PICK   = 3;
    constexpr UINT_PTR ID_COMBO_EXT  = 4;
    constexpr UINT_PTR ID_EDIT_NAME  = 5;

    constexpr UINT WM_APP_STATUS = WM_APP + 1;
    constexpr UINT WM_APP_PROGRESS = WM_APP + 2;
    constexpr UINT WM_APP_CONVERSION_DONE = WM_APP + 3;

    struct OutputFormat {
        const wchar_t* ext;
        const char* mainContentType;
    };

    constexpr OutputFormat kFormats[] = {
        { L"pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml" },
        { L"ppsx", "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml" },
        { L"potx", "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml" }
    };

    constexpr COLORREF COL_BG    = RGB(248, 249, 251);
    constexpr COLORREF COL_CARD  = RGB(255, 255, 255);
    constexpr COLORREF COL_TEXT  = RGB(33, 37, 41);
    constexpr COLORREF COL_MUTED = RGB(108, 117, 125);
}

HWND hListBox = nullptr;
HWND hStatusLabel = nullptr;
HWND hBtnCreate = nullptr;
HWND hBtnPick = nullptr;
HWND hBtnClear = nullptr;
HWND hComboExt = nullptr;
HWND hEditName = nullptr;
HWND hProgress = nullptr;

HFONT hFontTitle = nullptr;
HFONT hFontUI = nullptr;
HFONT hFontSmall = nullptr;
HBRUSH hBrushBg = nullptr;
HBRUSH hBrushCard = nullptr;

std::vector<fs::path> droppedFiles;
std::unordered_set<std::wstring> knownFiles;
HANDLE hConversionThread = nullptr;
bool isConverting = false;

struct ConversionResult {
    bool success = false;
    fs::path outputFile;
    std::wstring message;
};

struct ConversionTask {
    HWND hwnd = nullptr;
    std::vector<fs::path> inputFiles;
    fs::path browser;
    OutputFormat format{};
    std::wstring baseName;
};

struct ScopedPathCleanup {
    fs::path path;
    bool recursive = false;

    ~ScopedPathCleanup() {
        std::error_code ec;
        if (recursive) fs::remove_all(path, ec);
        else fs::remove(path, ec);
    }
};

void postStatus(HWND hwnd, std::wstring text) {
    auto* value = new (std::nothrow) std::wstring(std::move(text));
    if (!value) return;
    if (!PostMessageW(hwnd, WM_APP_STATUS, 0, reinterpret_cast<LPARAM>(value))) {
        delete value;
    }
}

void postProgress(HWND hwnd, int value) {
    PostMessageW(hwnd, WM_APP_PROGRESS, static_cast<WPARAM>(value), 0);
}

bool runHiddenProcess(const std::wstring& cmdLine, DWORD timeoutMs = 60000) {
    STARTUPINFOW si{};
    si.cb = sizeof(si);
    si.dwFlags = STARTF_USESHOWWINDOW;
    si.wShowWindow = SW_HIDE;

    PROCESS_INFORMATION pi{};
    std::wstring mutableCmd = cmdLine;

    if (!CreateProcessW(nullptr, mutableCmd.data(), nullptr, nullptr, FALSE,
                        CREATE_NO_WINDOW, nullptr, nullptr, &si, &pi)) {
        return false;
    }

    const DWORD waitResult = WaitForSingleObject(pi.hProcess, timeoutMs);
    if (waitResult != WAIT_OBJECT_0) {
        TerminateProcess(pi.hProcess, waitResult == WAIT_TIMEOUT ? ERROR_TIMEOUT : ERROR_GEN_FAILURE);
        WaitForSingleObject(pi.hProcess, 5000);
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
        return false;
    }

    DWORD exitCode = ERROR_GEN_FAILURE;
    const bool gotExitCode = waitResult == WAIT_OBJECT_0 &&
                             GetExitCodeProcess(pi.hProcess, &exitCode);

    CloseHandle(pi.hThread);
    CloseHandle(pi.hProcess);
    return gotExitCode && exitCode == 0;
}

bool isValidPng(const fs::path& file) {
    std::error_code ec;
    if (!fs::is_regular_file(file, ec) || ec) return false;

    const auto size = fs::file_size(file, ec);
    if (ec || size < 100) return false;

    std::ifstream in(file, std::ios::binary);
    if (!in) return false;

    constexpr unsigned char signature[8] = {
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A
    };
    unsigned char actual[8]{};
    in.read(reinterpret_cast<char*>(actual), sizeof(actual));
    if (in.gcount() != static_cast<std::streamsize>(sizeof(actual)) ||
        !std::equal(std::begin(signature), std::end(signature), std::begin(actual))) {
        return false;
    }

    // A complete PNG must end with the IEND chunk marker and its CRC.
    constexpr unsigned char endMarker[8] = {
        0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82
    };
    in.seekg(-static_cast<std::streamoff>(sizeof(endMarker)), std::ios::end);
    unsigned char actualEnd[8]{};
    in.read(reinterpret_cast<char*>(actualEnd), sizeof(actualEnd));
    return in.gcount() == static_cast<std::streamsize>(sizeof(actualEnd)) &&
           std::equal(std::begin(endMarker), std::end(endMarker), std::begin(actualEnd));
}

fs::path findHeadlessBrowser() {
    const wchar_t* pf86 = _wgetenv(L"PROGRAMFILES(X86)");
    const wchar_t* pf   = _wgetenv(L"PROGRAMFILES");
    const wchar_t* lad  = _wgetenv(L"LOCALAPPDATA");

    std::vector<fs::path> candidates;
    if (pf86) {
        candidates.push_back(fs::path(pf86) / L"Microsoft\\Edge\\Application\\msedge.exe");
        candidates.push_back(fs::path(pf86) / L"Google\\Chrome\\Application\\chrome.exe");
    }
    if (pf) {
        candidates.push_back(fs::path(pf) / L"Microsoft\\Edge\\Application\\msedge.exe");
        candidates.push_back(fs::path(pf) / L"Google\\Chrome\\Application\\chrome.exe");
    }
    if (lad) {
        candidates.push_back(fs::path(lad) / L"Microsoft\\Edge\\Application\\msedge.exe");
        candidates.push_back(fs::path(lad) / L"Google\\Chrome\\Application\\chrome.exe");
    }

    std::error_code ec;
    for (const auto& p : candidates) {
        if (!p.empty() && fs::exists(p, ec)) return p;
    }
    return {};
}

std::wstring toFileUrl(const fs::path& htmlFile) {
    std::wstring fullPath = fs::absolute(htmlFile).wstring();
    if (fullPath.empty()) return L"";
    std::replace(fullPath.begin(), fullPath.end(), L'\\', L'/');

    const int utf8Length = WideCharToMultiByte(
        CP_UTF8, WC_ERR_INVALID_CHARS, fullPath.data(),
        static_cast<int>(fullPath.size()), nullptr, 0, nullptr, nullptr);
    if (utf8Length <= 0) return L"";

    std::string utf8(static_cast<size_t>(utf8Length), '\0');
    if (WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, fullPath.data(),
                            static_cast<int>(fullPath.size()), utf8.data(),
                            utf8Length, nullptr, nullptr) <= 0) {
        return L"";
    }

    static constexpr char hex[] = "0123456789ABCDEF";
    std::string encoded;
    encoded.reserve(utf8.size() + 16);

    for (unsigned char ch : utf8) {
        const bool unreserved =
            (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') ||
            (ch >= '0' && ch <= '9') || ch == '-' || ch == '_' ||
            ch == '.' || ch == '~' || ch == '/' || ch == ':';

        if (unreserved) {
            encoded.push_back(static_cast<char>(ch));
        } else {
            encoded.push_back('%');
            encoded.push_back(hex[ch >> 4]);
            encoded.push_back(hex[ch & 0x0F]);
        }
    }

    const bool isUncPath = encoded.size() >= 2 &&
                          encoded[0] == '/' && encoded[1] == '/';
    const std::string url = isUncPath
        ? ("file:" + encoded)
        : ("file:///" + encoded);
    const int wideLength = MultiByteToWideChar(
        CP_UTF8, MB_ERR_INVALID_CHARS, url.data(),
        static_cast<int>(url.size()), nullptr, 0);
    if (wideLength <= 0) return L"";

    std::wstring result(static_cast<size_t>(wideLength), L'\0');
    if (MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, url.data(),
                            static_cast<int>(url.size()), result.data(),
                            wideLength) <= 0) {
        return L"";
    }
    return result;
}

void appendErrorLog(const std::wstring& line) {
    std::wofstream log(fs::temp_directory_path() / L"html2pptx_error.txt", std::ios::app);
    if (log) {
        log << line << L"\n";
    }
}

bool renderSlidePng(const fs::path& browser,
                    const fs::path& profileDir,
                    const fs::path& htmlFile,
                    const fs::path& outPng,
                    bool useNewHeadless,
                    bool useProfile) {
    const std::wstring url = toFileUrl(htmlFile);
    if (url.empty()) return false;

    std::error_code ec;
    fs::remove(outPng, ec); // Never accept a screenshot left by a previous attempt.

    const std::wstring headlessFlag = useNewHeadless
        ? L"--headless=new "
        : L"--headless --disable-gpu ";
    const std::wstring profileArg = useProfile
        ? (L"--user-data-dir=\"" + profileDir.wstring() + L"\" ")
        : L"";

    const std::wstring cmd =
        L"\"" + browser.wstring() + L"\" " + headlessFlag +
        L"--hide-scrollbars --no-first-run --disable-extensions " + profileArg +
        L"--window-size=1920,1080 --screenshot=\"" + outPng.wstring() +
        L"\" \"" + url + L"\"";

    const bool processOk = runHiddenProcess(cmd, 45000);
    if (isValidPng(outPng)) return true;

    appendErrorLog(L"processOk=" + std::to_wstring(processOk) +
                   L" error=" + std::to_wstring(GetLastError()) +
                   L" newHeadless=" + std::to_wstring(useNewHeadless) +
                   L" cmd=" + cmd);
    return false;
}

void writeUtf8File(const fs::path& path, const std::string& content) {
    std::ofstream out(path, std::ios::binary | std::ios::trunc);
    if (!out) throw std::runtime_error("Не удалось создать файл Open XML.");

    out.write(content.data(), static_cast<std::streamsize>(content.size()));
    out.flush();
    if (!out) throw std::runtime_error("Не удалось записать файл Open XML.");
}

std::wstring escapePsSingleQuotes(const std::wstring& s) {
    std::wstring out = s;
    size_t pos = 0;
    while ((pos = out.find(L'\'', pos)) != std::wstring::npos) {
        out.replace(pos, 1, L"''");
        pos += 2;
    }
    return out;
}

std::wstring sanitizeFileName(const std::wstring& raw) {
    std::wstring out;
    out.reserve(raw.size());
    const std::wstring forbidden = L"\\/:*?\"<>|";
    for (wchar_t ch : raw) {
        if (forbidden.find(ch) == std::wstring::npos && ch >= 32) {
            out.push_back(ch);
        }
    }
    const auto first = out.find_first_not_of(L" \t");
    if (first == std::wstring::npos) return L"presentation";
    const auto last = out.find_last_not_of(L" \t.");
    if (last == std::wstring::npos || last < first) return L"presentation";
    out = out.substr(first, last - first + 1);
    if (out.empty()) return L"presentation";

    std::wstring deviceName = out.substr(0, out.find(L'.'));
    std::transform(deviceName.begin(), deviceName.end(), deviceName.begin(),
                   [](wchar_t ch) { return static_cast<wchar_t>(std::towupper(ch)); });
    const bool reserved = deviceName == L"CON" || deviceName == L"PRN" ||
                          deviceName == L"AUX" || deviceName == L"NUL" ||
                          (deviceName.size() == 4 &&
                           (deviceName.compare(0, 3, L"COM") == 0 ||
                            deviceName.compare(0, 3, L"LPT") == 0) &&
                           deviceName[3] >= L'1' && deviceName[3] <= L'9');
    if (reserved) out.insert(out.begin(), L'_');
    return out;
}

bool zipDirectoryOpenXml(const fs::path& sourceDir, const fs::path& outZip) {
    std::error_code ec;
    fs::remove(outZip, ec);

    std::wstring src = escapePsSingleQuotes(fs::absolute(sourceDir).wstring());
    std::wstring dst = escapePsSingleQuotes(fs::absolute(outZip).wstring());

    std::wstring psCmd =
        L"powershell.exe -NoProfile -NonInteractive -Command \""
        L"Add-Type -AssemblyName System.IO.Compression.FileSystem; "
        L"[System.IO.Compression.ZipFile]::CreateFromDirectory('" + src + L"', '" + dst + L"', "
        L"[System.IO.Compression.CompressionLevel]::NoCompression, $false)\"";

    if (!runHiddenProcess(psCmd, 60000)) return false;

    std::error_code checkEc;
    return fs::is_regular_file(outZip, checkEc) && !checkEc &&
           fs::file_size(outZip, checkEc) > 0 && !checkEc;
}

OutputFormat getSelectedFormat() {
    LRESULT idx = SendMessageW(hComboExt, CB_GETCURSEL, 0, 0);
    if (idx < 0 || idx >= static_cast<LRESULT>(std::size(kFormats))) {
        return kFormats[0];
    }
    return kFormats[idx];
}

std::wstring getOutputBaseName() {
    int len = GetWindowTextLengthW(hEditName);
    if (len <= 0) return L"presentation";
    std::wstring buf(len + 1, L'\0');
    GetWindowTextW(hEditName, buf.data(), len + 1);
    buf.resize(len);
    return sanitizeFileName(buf);
}

bool buildPresentationFromImages(const std::vector<fs::path>& pngFiles,
                                   const fs::path& outFile,
                                   const OutputFormat& fmt) {
    if (pngFiles.empty()) return false;

    const uint64_t tick = GetTickCount64();
    fs::path tempDir = fs::temp_directory_path() /
        (L"html2pptx_build_" + std::to_wstring(GetCurrentProcessId()) + L"_" + std::to_wstring(tick));
    ScopedPathCleanup tempDirCleanup{ tempDir, true };
    std::error_code ec;
    fs::remove_all(tempDir, ec);

    fs::create_directories(tempDir / L"_rels");
    fs::create_directories(tempDir / L"ppt" / L"_rels");
    fs::create_directories(tempDir / L"ppt" / L"slides" / L"_rels");
    fs::create_directories(tempDir / L"ppt" / L"media");
    fs::create_directories(tempDir / L"ppt" / L"slideLayouts" / L"_rels");
    fs::create_directories(tempDir / L"ppt" / L"slideMasters" / L"_rels");
    fs::create_directories(tempDir / L"ppt" / L"theme");

    const int count = static_cast<int>(pngFiles.size());

    std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n"
        "  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n"
        "  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n"
        "  <Default Extension=\"png\" ContentType=\"image/png\"/>\n"
        "  <Override PartName=\"/ppt/presentation.xml\" ContentType=\"" + std::string(fmt.mainContentType) + "\"/>\n"
        "  <Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml\"/>\n"
        "  <Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml\"/>\n"
        "  <Override PartName=\"/ppt/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>\n";
    for (int i = 1; i <= count; ++i) {
        contentTypes += "  <Override PartName=\"/ppt/slides/slide" + std::to_string(i) +
                        ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>\n";
    }
    contentTypes += "</Types>";
    writeUtf8File(tempDir / L"[Content_Types].xml", contentTypes);

    writeUtf8File(tempDir / L"_rels" / L".rels",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"ppt/presentation.xml\"/>\n"
        "</Relationships>");

    writeUtf8File(tempDir / L"ppt" / L"theme" / L"theme1.xml",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\">\n"
        "  <a:themeElements>\n"
        "    <a:clrScheme name=\"Office\">"
        "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1>"
        "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
        "<a:dk2><a:srgbClr val=\"1F1F1F\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>"
        "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>"
        "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>"
        "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>"
        "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>"
        "</a:clrScheme>\n"
        "    <a:fontScheme name=\"Office\">"
        "<a:majorFont><a:latin typeface=\"Aptos Display\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>"
        "<a:minorFont><a:latin typeface=\"Aptos\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>"
        "</a:fontScheme>\n"
        "    <a:fmtScheme name=\"Office\">"
        "<a:fillStyleLst>"
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
        "<a:gradFill rotWithShape=\"1\"><a:gsLst>"
        "<a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"50000\"/><a:satMod val=\"300000\"/></a:schemeClr></a:gs>"
        "<a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"90000\"/><a:satMod val=\"200000\"/></a:schemeClr></a:gs>"
        "</a:gsLst><a:lin ang=\"16200000\" scaled=\"1\"/></a:gradFill>"
        "<a:gradFill rotWithShape=\"1\"><a:gsLst>"
        "<a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:shade val=\"90000\"/></a:schemeClr></a:gs>"
        "<a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:tint val=\"80000\"/></a:schemeClr></a:gs>"
        "</a:gsLst><a:lin ang=\"0\" scaled=\"1\"/></a:gradFill>"
        "</a:fillStyleLst>"
        "<a:lnStyleLst>"
        "<a:ln w=\"6350\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>"
        "<a:ln w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>"
        "<a:ln w=\"19050\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>"
        "</a:lnStyleLst>"
        "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
        "<a:bgFillStyleLst>"
        "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
        "<a:solidFill><a:schemeClr val=\"phClr\"><a:tint val=\"95000\"/><a:satMod val=\"170000\"/></a:schemeClr></a:solidFill>"
        "<a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"93000\"/><a:satMod val=\"150000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"85000\"/><a:satMod val=\"150000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"16200000\" scaled=\"1\"/></a:gradFill>"
        "</a:bgFillStyleLst>"
        "</a:fmtScheme>\n"
        "  </a:themeElements>\n"
        "</a:theme>");

    writeUtf8File(tempDir / L"ppt" / L"slideLayouts" / L"_rels" / L"slideLayout1.xml.rels",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/>\n"
        "</Relationships>");

    writeUtf8File(tempDir / L"ppt" / L"slideLayouts" / L"slideLayout1.xml",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<p:sldLayout xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" type=\"blank\" preserve=\"1\">\n"
        "  <p:cSld name=\"Blank\"><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>\n"
        "  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n"
        "</p:sldLayout>");

    writeUtf8File(tempDir / L"ppt" / L"slideMasters" / L"_rels" / L"slideMaster1.xml.rels",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>\n"
        "  <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"../theme/theme1.xml\"/>\n"
        "</Relationships>");

    writeUtf8File(tempDir / L"ppt" / L"slideMasters" / L"slideMaster1.xml",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<p:sldMaster xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">\n"
        "  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>\n"
        "  <p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>\n"
        "  <p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>\n"
        "</p:sldMaster>");

    std::string presXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<p:presentation xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">\n"
        "  <p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rIdMaster\"/></p:sldMasterIdLst>\n"
        "  <p:sldIdLst>\n";
    for (int i = 1; i <= count; ++i) {
        presXml += "    <p:sldId id=\"" + std::to_string(255 + i) + "\" r:id=\"rId" + std::to_string(i) + "\"/>\n";
    }
    presXml +=
        "  </p:sldIdLst>\n"
        "  <p:sldSz cx=\"12192000\" cy=\"6858000\" type=\"screen16x9\"/>\n"
        "  <p:notesSz cx=\"6858000\" cy=\"9144000\"/>\n"
        "</p:presentation>";
    writeUtf8File(tempDir / L"ppt" / L"presentation.xml", presXml);

    std::string presRels =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
        "  <Relationship Id=\"rIdMaster\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/>\n";
    for (int i = 1; i <= count; ++i) {
        presRels += "  <Relationship Id=\"rId" + std::to_string(i) +
                    "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide" +
                    std::to_string(i) + ".xml\"/>\n";
    }
    presRels += "</Relationships>";
    writeUtf8File(tempDir / L"ppt" / L"_rels" / L"presentation.xml.rels", presRels);

    for (int i = 1; i <= count; ++i) {
        std::wstring imgName = L"image" + std::to_wstring(i) + L".png";
        fs::copy_file(pngFiles.at(i - 1), tempDir / L"ppt" / L"media" / imgName, fs::copy_options::overwrite_existing);

        writeUtf8File(tempDir / L"ppt" / L"slides" / L"_rels" / (L"slide" + std::to_wstring(i) + L".xml.rels"),
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
            "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>\n"
            "  <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image" +
            std::to_string(i) + ".png\"/>\n"
            "</Relationships>");

        std::string slideXml =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            "<p:sld xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">\n"
            "  <p:cSld>\n"
            "    <p:spTree>\n"
            "      <p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\n"
            "      <p:grpSpPr/>\n"
            "      <p:pic>\n"
            "        <p:nvPicPr>\n"
            "          <p:cNvPr id=\"2\" name=\"SlideImage\"/>\n"
            "          <p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr>\n"
            "          <p:nvPr/>\n"
            "        </p:nvPicPr>\n"
            "        <p:blipFill>\n"
            "          <a:blip r:embed=\"rId2\"/>\n"
            "          <a:stretch><a:fillRect/></a:stretch>\n"
            "        </p:blipFill>\n"
            "        <p:spPr>\n"
            "          <a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"12192000\" cy=\"6858000\"/></a:xfrm>\n"
            "          <a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>\n"
            "        </p:spPr>\n"
            "      </p:pic>\n"
            "    </p:spTree>\n"
            "  </p:cSld>\n"
            "  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>\n"
            "</p:sld>";
        writeUtf8File(tempDir / L"ppt" / L"slides" / (L"slide" + std::to_wstring(i) + L".xml"), slideXml);
    }

    fs::path tempZip = fs::temp_directory_path() /
        (L"html2pptx_out_" + std::to_wstring(GetCurrentProcessId()) + L"_" + std::to_wstring(tick) + L".zip");
    ScopedPathCleanup tempZipCleanup{ tempZip, false };

    if (!zipDirectoryOpenXml(tempDir, tempZip)) return false;

    std::error_code copyEc;
    fs::copy_file(tempZip, outFile, fs::copy_options::overwrite_existing, copyEc);
    if (copyEc) return false;

    return fs::is_regular_file(outFile, ec) && !ec && fs::file_size(outFile, ec) > 0 && !ec;
}

std::wstring fileIdentity(const fs::path& path) {
    std::error_code ec;
    fs::path normalized = fs::weakly_canonical(path, ec);
    if (ec) normalized = fs::absolute(path, ec).lexically_normal();

    std::wstring key = normalized.wstring();
    std::transform(key.begin(), key.end(), key.begin(), [](wchar_t ch) {
        return static_cast<wchar_t>(std::towlower(ch));
    });
    return key;
}

bool isHtmlFile(const fs::path& path) {
    std::wstring ext = path.extension().wstring();
    std::transform(ext.begin(), ext.end(), ext.begin(), [](wchar_t ch) {
        return static_cast<wchar_t>(std::towlower(ch));
    });
    return ext == L".html" || ext == L".htm";
}

void addFileToList(const fs::path& path) {
    if (path.empty()) return;

    std::error_code ec;
    if (fs::is_directory(path, ec) && !ec) {
        std::vector<fs::path> found;
        fs::directory_iterator it(path, fs::directory_options::skip_permission_denied, ec);
        const fs::directory_iterator end;

        for (; !ec && it != end; it.increment(ec)) {
            std::error_code entryEc;
            if (it->is_regular_file(entryEc) && !entryEc && isHtmlFile(it->path())) {
                found.push_back(it->path());
            }
        }

        std::sort(found.begin(), found.end());
        for (const auto& file : found) addFileToList(file);
        return;
    }

    if (!isHtmlFile(path) || !fs::is_regular_file(path, ec) || ec) return;

    const std::wstring key = fileIdentity(path);
    if (!knownFiles.insert(key).second) return;

    droppedFiles.push_back(path);
    const std::wstring displayName = path.filename().wstring();
    SendMessageW(hListBox, LB_ADDSTRING, 0,
                 reinterpret_cast<LPARAM>(displayName.c_str()));
}

void updateStatus(const std::wstring& text) {
    SetWindowTextW(hStatusLabel, text.c_str());
}

void setControlsEnabled(bool enabled) {
    EnableWindow(hBtnCreate, enabled ? TRUE : FALSE);
    EnableWindow(hBtnPick, enabled ? TRUE : FALSE);
    EnableWindow(hBtnClear, enabled ? TRUE : FALSE);
    EnableWindow(hComboExt, enabled ? TRUE : FALSE);
    EnableWindow(hEditName, enabled ? TRUE : FALSE);
}

void openFileDialog(HWND hwnd) {
    std::vector<wchar_t> buffer(32768, L'\0');
    OPENFILENAMEW ofn{};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hwnd;
    ofn.lpstrFilter = L"HTML файлы (*.html;*.htm)\0*.html;*.htm\0Все файлы (*.*)\0*.*\0";
    ofn.lpstrFile = buffer.data();
    ofn.nMaxFile = static_cast<DWORD>(buffer.size());
    ofn.Flags = OFN_ALLOWMULTISELECT | OFN_EXPLORER | OFN_FILEMUSTEXIST;

    if (GetOpenFileNameW(&ofn)) {
        const wchar_t* p = buffer.data();
        std::wstring dir = p;
        p += dir.length() + 1;
        if (*p == L'\0') {
            addFileToList(fs::path(dir));
        } else {
            while (*p != L'\0') {
                std::wstring file = p;
                addFileToList(fs::path(dir) / file);
                p += file.length() + 1;
            }
        }
        updateStatus(L"Готово к сборке. Файлов: " + std::to_wstring(droppedFiles.size()));
    }
}

unsigned int __stdcall conversionWorker(void* rawTask) {
    std::unique_ptr<ConversionTask> task(static_cast<ConversionTask*>(rawTask));
    const HWND hwnd = task->hwnd;
    const std::vector<fs::path>& inputFiles = task->inputFiles;
    const fs::path& browser = task->browser;
    const OutputFormat format = task->format;
    const std::wstring& baseName = task->baseName;

    auto result = std::make_unique<ConversionResult>();

    try {
        const uint64_t tick = GetTickCount64();
        fs::path pngDir = fs::temp_directory_path() /
            (L"html2pptx_pngs_" + std::to_wstring(GetCurrentProcessId()) + L"_" + std::to_wstring(tick));
        ScopedPathCleanup pngCleanup{ pngDir, true };
        fs::create_directories(pngDir);

        std::vector<fs::path> pngFiles;
        pngFiles.reserve(inputFiles.size());

        for (size_t i = 0; i < inputFiles.size(); ++i) {
            postStatus(hwnd, L"Рендер слайда " + std::to_wstring(i + 1) +
                       L" из " + std::to_wstring(inputFiles.size()) + L"...");
            postProgress(hwnd, static_cast<int>(((i + 1) * 85) / inputFiles.size()));

            const fs::path outPng = pngDir / (L"slide_" + std::to_wstring(i + 1) + L".png");
            const fs::path profileDir = pngDir / (L"profile_" + std::to_wstring(i + 1));

            const bool rendered =
                renderSlidePng(browser, profileDir, inputFiles[i], outPng, false, false) ||
                renderSlidePng(browser, profileDir, inputFiles[i], outPng, false, true) ||
                renderSlidePng(browser, profileDir, inputFiles[i], outPng, true, true);

            if (rendered) pngFiles.push_back(outPng);
        }

        if (pngFiles.empty()) {
            result->message = L"Не удалось создать PNG. Проверьте HTML и журнал %TEMP%\\html2pptx_error.txt.";
        } else {
            const std::wstring fileName = baseName + L"." + format.ext;
            postStatus(hwnd, L"Упаковка " + fileName + L"...");
            postProgress(hwnd, 92);

            result->outputFile = fs::absolute(inputFiles.front()).parent_path() / fileName;
            result->success = buildPresentationFromImages(pngFiles, result->outputFile, format);
            if (result->success) {
                result->message = L"Готово! Создан " + result->outputFile.filename().wstring();
            } else {
                result->message = L"Не удалось собрать презентацию. Проверьте доступ к файлу и журнал ошибок.";
            }
        }
    } catch (const std::exception& ex) {
        (void)ex;
        result->success = false;
        result->message = L"Ошибка обработки файлов или создания презентации.";
    } catch (...) {
        result->success = false;
        result->message = L"Произошла неизвестная ошибка.";
    }

    ConversionResult* rawResult = result.release();
    if (!PostMessageW(hwnd, WM_APP_CONVERSION_DONE, 0,
                      reinterpret_cast<LPARAM>(rawResult))) {
        delete rawResult;
    }
    return 0;
}

void runConversion(HWND hwnd) {
    if (isConverting) return;

    if (droppedFiles.empty()) {
        MessageBoxW(hwnd, L"Сначала добавьте хотя бы один .html файл!",
                    L"Внимание", MB_ICONWARNING);
        return;
    }

    const fs::path browser = findHeadlessBrowser();
    if (browser.empty()) {
        MessageBoxW(hwnd, L"Не найден Microsoft Edge или Google Chrome.",
                    L"Ошибка", MB_ICONERROR);
        return;
    }

    const OutputFormat format = getSelectedFormat();
    const std::wstring baseName = getOutputBaseName();
    std::vector<fs::path> inputFiles = droppedFiles;

    auto task = std::make_unique<ConversionTask>();
    task->hwnd = hwnd;
    task->inputFiles = std::move(inputFiles);
    task->browser = browser;
    task->format = format;
    task->baseName = baseName;

    setControlsEnabled(false);
    SendMessageW(hProgress, PBM_SETPOS, 0, 0);
    updateStatus(L"Подготовка к конвертации...");
    isConverting = true;

    const uintptr_t threadHandle = _beginthreadex(
        nullptr, 0, conversionWorker, task.get(), 0, nullptr);

    if (threadHandle == 0) {
        isConverting = false;
        setControlsEnabled(true);
        updateStatus(L"Не удалось запустить поток конвертации.");
        MessageBoxW(hwnd, L"Не удалось запустить поток конвертации.",
                    L"Ошибка", MB_ICONERROR);
        return;
    }

    hConversionThread = reinterpret_cast<HANDLE>(threadHandle);
    task.release();
}

LRESULT CALLBACK WindowProc(HWND hwnd, UINT uMsg, WPARAM wParam, LPARAM lParam) {
    switch (uMsg) {
    case WM_APP_STATUS: {
        std::unique_ptr<std::wstring> text(reinterpret_cast<std::wstring*>(lParam));
        if (text) updateStatus(*text);
        return 0;
    }
    case WM_APP_PROGRESS:
        SendMessageW(hProgress, PBM_SETPOS, wParam, 0);
        return 0;
    case WM_APP_CONVERSION_DONE: {
        std::unique_ptr<ConversionResult> result(reinterpret_cast<ConversionResult*>(lParam));
        if (hConversionThread) {
            WaitForSingleObject(hConversionThread, INFINITE);
            CloseHandle(hConversionThread);
            hConversionThread = nullptr;
        }
        isConverting = false;
        setControlsEnabled(true);

        if (result && result->success) {
            SendMessageW(hProgress, PBM_SETPOS, 100, 0);
            updateStatus(result->message);
            ShellExecuteW(nullptr, L"open", result->outputFile.c_str(),
                          nullptr, nullptr, SW_SHOWNORMAL);
        } else {
            SendMessageW(hProgress, PBM_SETPOS, 0, 0);
            updateStatus(result ? result->message : L"Ошибка конвертации.");
        }
        return 0;
    }
    case WM_CLOSE:
        if (isConverting) {
            MessageBoxW(hwnd, L"Конвертация ещё выполняется. Дождитесь её завершения.",
                        L"Конвертация", MB_ICONINFORMATION);
            return 0;
        }
        DestroyWindow(hwnd);
        return 0;
    case WM_CREATE: {
        DragAcceptFiles(hwnd, TRUE);

        hBrushBg   = CreateSolidBrush(COL_BG);
        hBrushCard = CreateSolidBrush(COL_CARD);

        hFontTitle = CreateFontW(-20, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
                                 DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                 CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
        hFontUI    = CreateFontW(-14, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                                 DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                 CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
        hFontSmall = CreateFontW(-12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                                 DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                 CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_SWISS, L"Segoe UI");

        auto setFont = [](HWND ctrl, HFONT f) {
            SendMessageW(ctrl, WM_SETFONT, reinterpret_cast<WPARAM>(f), TRUE);
        };

        HWND hTitle = CreateWindowW(L"STATIC", L"HTML в презентацию",
                                    WS_VISIBLE | WS_CHILD, 24, 18, 492, 28,
                                    hwnd, nullptr, nullptr, nullptr);
        setFont(hTitle, hFontTitle);

        HWND hSub = CreateWindowW(L"STATIC", L"Перетащите .html файлы или папку в список ниже",
                                  WS_VISIBLE | WS_CHILD, 24, 48, 492, 20,
                                  hwnd, nullptr, nullptr, nullptr);
        setFont(hSub, hFontSmall);

        hListBox = CreateWindowW(L"LISTBOX", nullptr,
                                 WS_VISIBLE | WS_CHILD | WS_BORDER | WS_VSCROLL | LBS_NOINTEGRALHEIGHT,
                                 24, 76, 492, 186, hwnd, nullptr, nullptr, nullptr);
        setFont(hListBox, hFontUI);

        HWND hLblName = CreateWindowW(L"STATIC", L"Имя файла:",
                                      WS_VISIBLE | WS_CHILD, 24, 278, 86, 22,
                                      hwnd, nullptr, nullptr, nullptr);
        setFont(hLblName, hFontUI);

        hEditName = CreateWindowW(L"EDIT", L"presentation",
                                  WS_VISIBLE | WS_CHILD | WS_BORDER | ES_AUTOHSCROLL,
                                  110, 274, 232, 28, hwnd,
                                  reinterpret_cast<HMENU>(ID_EDIT_NAME), nullptr, nullptr);
        setFont(hEditName, hFontUI);

        HWND hLblFmt = CreateWindowW(L"STATIC", L"Формат:",
                                     WS_VISIBLE | WS_CHILD, 356, 278, 60, 22,
                                     hwnd, nullptr, nullptr, nullptr);
        setFont(hLblFmt, hFontUI);

        hComboExt = CreateWindowW(L"COMBOBOX", nullptr,
                                  WS_VISIBLE | WS_CHILD | CBS_DROPDOWNLIST,
                                  418, 274, 98, 120, hwnd,
                                  reinterpret_cast<HMENU>(ID_COMBO_EXT), nullptr, nullptr);
        setFont(hComboExt, hFontUI);
        for (const auto& f : kFormats) {
            std::wstring label = std::wstring(L".") + f.ext;
            SendMessageW(hComboExt, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label.c_str()));
        }
        SendMessageW(hComboExt, CB_SETCURSEL, 0, 0);

        hBtnPick = CreateWindowW(L"BUTTON", L"Добавить файлы...",
                                 WS_VISIBLE | WS_CHILD, 24, 318, 152, 38, hwnd,
                                 reinterpret_cast<HMENU>(ID_BTN_PICK), nullptr, nullptr);
        setFont(hBtnPick, hFontUI);

        hBtnClear = CreateWindowW(L"BUTTON", L"Очистить",
                                  WS_VISIBLE | WS_CHILD, 186, 318, 118, 38, hwnd,
                                  reinterpret_cast<HMENU>(ID_BTN_CLEAR), nullptr, nullptr);
        setFont(hBtnClear, hFontUI);

        hBtnCreate = CreateWindowW(L"BUTTON", L"Создать файл",
                                   WS_VISIBLE | WS_CHILD | BS_DEFPUSHBUTTON, 314, 318, 202, 38, hwnd,
                                   reinterpret_cast<HMENU>(ID_BTN_CREATE), nullptr, nullptr);
        setFont(hBtnCreate, hFontUI);

        hProgress = CreateWindowW(PROGRESS_CLASSW, nullptr,
                                  WS_VISIBLE | WS_CHILD | PBS_SMOOTH,
                                  24, 370, 492, 10, hwnd, nullptr, nullptr, nullptr);
        SendMessageW(hProgress, PBM_SETRANGE, 0, MAKELPARAM(0, 100));

        hStatusLabel = CreateWindowW(L"STATIC", L"Ожидание файлов...",
                                     WS_VISIBLE | WS_CHILD, 24, 388, 492, 22,
                                     hwnd, nullptr, nullptr, nullptr);
        setFont(hStatusLabel, hFontSmall);
        break;
    }
    case WM_CTLCOLORSTATIC: {
        HDC hdc = reinterpret_cast<HDC>(wParam);
        HWND ctrl = reinterpret_cast<HWND>(lParam);
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, (ctrl == hStatusLabel) ? COL_MUTED : COL_TEXT);
        return reinterpret_cast<LRESULT>(hBrushBg);
    }
    case WM_CTLCOLORLISTBOX:
    case WM_CTLCOLOREDIT: {
        HDC hdc = reinterpret_cast<HDC>(wParam);
        SetBkColor(hdc, COL_CARD);
        SetTextColor(hdc, COL_TEXT);
        return reinterpret_cast<LRESULT>(hBrushCard);
    }
    case WM_ERASEBKGND: {
        HDC hdc = reinterpret_cast<HDC>(wParam);
        RECT rc{};
        GetClientRect(hwnd, &rc);
        FillRect(hdc, &rc, hBrushBg);
        return 1;
    }
    case WM_DROPFILES: {
        HDROP hDrop = reinterpret_cast<HDROP>(wParam);
        const UINT count = DragQueryFileW(hDrop, 0xFFFFFFFF, nullptr, 0);
        if (!isConverting) {
            for (UINT i = 0; i < count; ++i) {
                const UINT length = DragQueryFileW(hDrop, i, nullptr, 0);
                std::vector<wchar_t> filePath(static_cast<size_t>(length) + 1, L'\0');
                DragQueryFileW(hDrop, i, filePath.data(), length + 1);
                addFileToList(fs::path(filePath.data()));
            }
            updateStatus(L"Готово к сборке. Файлов: " + std::to_wstring(droppedFiles.size()));
        }
        DragFinish(hDrop);
        break;
    }
    case WM_COMMAND: {
        switch (LOWORD(wParam)) {
        case ID_BTN_CREATE:
            runConversion(hwnd);
            break;
        case ID_BTN_CLEAR:
            if (isConverting) break;
            droppedFiles.clear();
            knownFiles.clear();
            SendMessageW(hListBox, LB_RESETCONTENT, 0, 0);
            SendMessageW(hProgress, PBM_SETPOS, 0, 0);
            updateStatus(L"Список очищен.");
            break;
        case ID_BTN_PICK:
            openFileDialog(hwnd);
            break;
        }
        break;
    }
    case WM_DESTROY:
        if (hConversionThread) {
            WaitForSingleObject(hConversionThread, INFINITE);
            CloseHandle(hConversionThread);
            hConversionThread = nullptr;
        }
        if (hFontTitle) DeleteObject(hFontTitle);
        if (hFontUI)    DeleteObject(hFontUI);
        if (hFontSmall) DeleteObject(hFontSmall);
        if (hBrushBg)   DeleteObject(hBrushBg);
        if (hBrushCard) DeleteObject(hBrushCard);
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, uMsg, wParam, lParam);
}

int WINAPI wWinMain(HINSTANCE hInstance, HINSTANCE, PWSTR, int nCmdShow) {
    SetProcessDPIAware();
    INITCOMMONCONTROLSEX icc{ sizeof(icc), ICC_PROGRESS_CLASS | ICC_STANDARD_CLASSES };
    InitCommonControlsEx(&icc);

    const wchar_t* CLASS_NAME = L"HtmlToPptxMinGWWindow";
    WNDCLASSW wc{};
    wc.lpfnWndProc = WindowProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    wc.hbrBackground = nullptr;
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    if (!RegisterClassW(&wc)) {
        MessageBoxW(nullptr, L"Не удалось зарегистрировать класс окна.",
                    L"Ошибка", MB_ICONERROR);
        return 1;
    }

    HWND hwnd = CreateWindowExW(0, CLASS_NAME, L"HTML в презентацию",
                                WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX,
                                CW_USEDEFAULT, CW_USEDEFAULT, 556, 462,
                                nullptr, nullptr, hInstance, nullptr);
    if (!hwnd) {
        MessageBoxW(nullptr, L"Не удалось создать главное окно.",
                    L"Ошибка", MB_ICONERROR);
        return 1;
    }

    ShowWindow(hwnd, nCmdShow);
    UpdateWindow(hwnd);

    MSG msg{};
    int messageResult = 0;
    while ((messageResult = GetMessageW(&msg, nullptr, 0, 0)) > 0) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    return messageResult == -1 ? 1 : static_cast<int>(msg.wParam);
}
