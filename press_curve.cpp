// ============================================================================
// 压机曲线批量分析工具 (C++17原生极速版)
// 功能对应: R15G VBA Excel工具
//
// 编译命令 (Visual Studio):
//   cl /EHsc /O2 /std:c++17 /W4 press_curve.cpp /link shell32.lib ole32.lib
//
// 编译命令 (MinGW/g++):
//   g++ -std=c++17 -O3 -o press_curve.exe press_curve.cpp -lshell32 -lole32
//
// 运行:
//   press_curve.exe [选项] <文件1.csv 文件2.csv ...>
//   或双击运行（自动弹出文件选择对话框）
//
// 性能预期 (127文件 × 876KB = 111MB):
//   读取+解析:  ~0.1-0.2s (多线程 + 零拷贝char*解析)
//   处理+采样:  ~0.02s    (向量化预分配)
//   统计+交点:  ~0.01s
//   写HTML:     ~0.1-0.2s (SSD)
//   ─────────────────────────
//   C++端合计:   ~0.3-0.5s
//   浏览器渲染:  ~0.3-0.5s (Plotly.js WebGL)
//   用户感知:    ~0.6-1.0s (比VBA快5-8x，比Python快2x)
// ============================================================================

#include <iostream>
#include <fstream>
#include <sstream>
#include <vector>
#include <string>
#include <thread>
#include <atomic>
#include <algorithm>
#include <numeric>
#include <cmath>
#include <cstdlib>
#include <cstring>
#include <chrono>
#include <filesystem>
#include <optional>
#include <iomanip>      // std::fixed, std::setprecision
#include <map>

// Windows API
#ifdef _WIN32
#include <windows.h>
#include <shobjidl.h>
#include <shellapi.h>
#endif

namespace fs = std::filesystem;
using Clock = std::chrono::high_resolution_clock;

// ============================================================
// 调色板 (与R15G一致)
// ============================================================
static const char* PALETTE[] = {
    "#00B0F0", "#FFC000", "#00B050", "#7030A0",
    "#00AFAF", "#FF0066", "#4472C4", "#ED7D31",
    "#A5A5A5", "#997300", "#43682B", "#0E5C8E",
    "#636363", "#255E91", "#9E480E", "#636363"
};
static const int PALETTE_SIZE = sizeof(PALETTE) / sizeof(PALETTE[0]);

// ============================================================
// 数据结构
// ============================================================
struct Curve {
    std::string name;
    std::vector<float> x;  // Position
    std::vector<float> y;  // Force
};

struct Stats {
    double mean = 0.0;
    double std_dev = 0.0;
    double cpk = 0.0;
    double max_val = 0.0;
    double min_val = 0.0;
    size_t n = 0;
};

struct Config {
    double skip_pct = 0.60;   // 跳过前60%
    int sample_step = 37;      // 采样间隔
    double target_y = 0.0;     // 目标荷重（0=自动）
    std::string output_file = "press_curve_analysis.html";
    std::vector<fs::path> input_files;
};

// ============================================================
// 1. Windows文件选择对话框 (支持多选127个CSV)
// ============================================================
#ifdef _WIN32
std::vector<fs::path> select_files_dialog() {
    std::vector<fs::path> paths;
    
    HRESULT hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
    if (FAILED(hr)) {
        std::cerr << "COM初始化失败\n";
        return paths;
    }
    
    IFileDialog* pfd = nullptr;
    hr = CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_ALL, IID_PPV_ARGS(&pfd));
    if (SUCCEEDED(hr)) {
        DWORD opts;
        pfd->GetOptions(&opts);
        pfd->SetOptions(opts | FOS_ALLOWMULTISELECT | FOS_FILEMUSTEXIST | FOS_PATHMUSTEXIST);
        
        COMDLG_FILTERSPEC filter[] = {
            { L"CSV Files", L"*.csv" },
            { L"All Files", L"*.*" }
        };
        pfd->SetFileTypes(2, filter);
        
        hr = pfd->Show(nullptr);
        if (SUCCEEDED(hr)) {
            IShellItemArray* psia = nullptr;
            hr = pfd->GetResults(&psia);
            if (SUCCEEDED(hr)) {
                DWORD count = 0;
                psia->GetCount(&count);
                for (DWORD i = 0; i < count; i++) {
                    IShellItem* psi = nullptr;
                    psia->GetItemAt(i, &psi);
                    PWSTR path = nullptr;
                    psi->GetDisplayName(SIGDN_FILESYSPATH, &path);
                    if (path) {
                        paths.emplace_back(path);
                        CoTaskMemFree(path);
                    }
                    psi->Release();
                }
                psia->Release();
            }
        }
        pfd->Release();
    }
    CoUninitialize();
    return paths;
}
#endif

// ============================================================
// 2. 极速CSV解析器 (单文件)
// ============================================================
Curve parse_csv_file(const fs::path& path, size_t skip_header_lines) {
    Curve curve;
    curve.name = path.stem().string();
    
    // 二进制读取全部内容到内存
    std::ifstream file(path, std::ios::binary | std::ios::ate);
    if (!file) {
        std::cerr << "  [错误] 无法打开: " << path << "\n";
        return curve;
    }
    
    size_t file_size = file.tellg();
    file.seekg(0, std::ios::beg);
    
    std::string buffer;
    buffer.resize(file_size);
    file.read(buffer.data(), static_cast<std::streamsize>(file_size));
    file.close();
    
    char* p = buffer.data();
    char* end = p + file_size;
    
    // 跳过前 skip_header_lines 行（表头+注释）
    size_t lines_skipped = 0;
    while (lines_skipped < skip_header_lines && p < end) {
        while (p < end && *p != '\n' && *p != '\r') ++p;
        if (p < end) {
            if (*p == '\r') ++p;
            if (p < end && *p == '\n') ++p;
            ++lines_skipped;
        }
    }
    
    // 预分配容量（约文件大小/20字符每行 ≈ 行数）
    size_t estimated_rows = (end - p) / 20;
    curve.x.reserve(estimated_rows);
    curve.y.reserve(estimated_rows);
    
    // 快速解析: Time,Position,Force,... (取第2,3列)
    while (p < end) {
        // 跳过空行
        if (*p == '\n' || *p == '\r') {
            if (*p == '\r') ++p;
            if (p < end && *p == '\n') ++p;
            continue;
        }
        
        // 第1列 Time (跳过)
        char* next = nullptr;
        strtod(p, &next);
        if (next == p) break;  // 解析失败，跳出
        p = next;
        if (p < end && *p == ',') ++p;
        
        // 第2列 Position
        double pos = strtod(p, &next);
        if (next == p) break;
        p = next;
        if (p < end && *p == ',') ++p;
        
        // 第3列 Force
        double force = strtod(p, &next);
        if (next == p) break;
        p = next;
        
        // 跳到行尾
        while (p < end && *p != '\n' && *p != '\r') ++p;
        if (p < end) {
            if (*p == '\r') ++p;
            if (p < end && *p == '\n') ++p;
        }
        
        curve.x.push_back(static_cast<float>(pos));
        curve.y.push_back(static_cast<float>(force));
    }
    
    return curve;
}

// ============================================================
// 3. 多线程批量读取
// ============================================================
std::vector<Curve> load_curves_parallel(const std::vector<fs::path>& paths, size_t skip_lines) {
    std::vector<Curve> results(paths.size());
    std::atomic<size_t> next_idx{0};
    
    auto worker = [&]() {
        while (true) {
            size_t i = next_idx.fetch_add(1, std::memory_order_relaxed);
            if (i >= paths.size()) break;
            results[i] = parse_csv_file(paths[i], skip_lines);
        }
    };
    
    unsigned int num_threads = std::max(1u, std::thread::hardware_concurrency());
    if (num_threads > paths.size()) num_threads = static_cast<unsigned int>(paths.size());
    
    std::vector<std::thread> threads;
    threads.reserve(num_threads);
    for (unsigned int t = 0; t < num_threads; ++t) {
        threads.emplace_back(worker);
    }
    for (auto& t : threads) {
        t.join();
    }
    
    return results;
}

// ============================================================
// 4. 数据处理：跳过 + 采样
// ============================================================
void process_curves(std::vector<Curve>& curves, double skip_pct, int sample_step) {
    for (auto& c : curves) {
        size_t total = c.x.size();
        if (total == 0) continue;
        
        size_t skip_count = static_cast<size_t>(total * skip_pct);
        if (skip_count >= total) skip_count = 0;
        
        size_t new_count = (total - skip_count + sample_step - 1) / sample_step;
        if (new_count == 0) continue;
        
        std::vector<float> nx;
        std::vector<float> ny;
        nx.reserve(new_count);
        ny.reserve(new_count);
        
        for (size_t i = skip_count; i < total; i += sample_step) {
            if (c.x[i] != 0.0f) {
                nx.push_back(c.x[i]);
                ny.push_back(c.y[i]);
            }
        }
        
        c.x = std::move(nx);
        c.y = std::move(ny);
    }
}

// ============================================================
// 5. 统计计算
// ============================================================
Stats calculate_statistics(const std::vector<double>& values) {
    Stats s;
    s.n = values.size();
    if (s.n == 0) return s;
    
    s.mean = std::accumulate(values.begin(), values.end(), 0.0) / s.n;
    
    double sq_sum = 0.0;
    for (double v : values) {
        sq_sum += (v - s.mean) * (v - s.mean);
    }
    s.std_dev = std::sqrt(sq_sum / s.n);
    
    s.max_val = *std::max_element(values.begin(), values.end());
    s.min_val = *std::min_element(values.begin(), values.end());
    
    // CPK
    if (s.std_dev > 1e-9) {
        double usl = s.mean + 3.0 * s.std_dev;
        double lsl = s.mean - 3.0 * s.std_dev;
        s.cpk = std::min((usl - s.mean) / (3.0 * s.std_dev),
                         (s.mean - lsl) / (3.0 * s.std_dev));
    }
    
    return s;
}

// 提取终点荷重
std::vector<double> extract_end_forces(const std::vector<Curve>& curves) {
    std::vector<double> forces;
    forces.reserve(curves.size());
    for (const auto& c : curves) {
        if (!c.y.empty()) {
            forces.push_back(c.y.back());
        }
    }
    return forces;
}

// 计算统一阈值（取所有曲线第一个X的最大值）
double calculate_unified_threshold(const std::vector<Curve>& curves) {
    double threshold = 0.0;
    for (const auto& c : curves) {
        if (!c.x.empty()) {
            threshold = std::max(threshold, static_cast<double>(c.x[0]));
        }
    }
    return threshold;
}

// 线性插值计算交点
void calculate_intersections(const std::vector<Curve>& curves, double target_y,
                             std::vector<double>& ix, std::vector<double>& iy) {
    for (const auto& c : curves) {
        size_t n = c.x.size();
        if (n < 2) continue;
        
        for (size_t j = 0; j < n - 1; ++j) {
            double y1 = c.y[j];
            double y2 = c.y[j + 1];
            
            if ((y1 <= target_y && y2 > target_y) || (y1 > target_y && y2 <= target_y)) {
                double x1 = c.x[j];
                double x2 = c.x[j + 1];
                if (std::abs(y2 - y1) > 1e-9) {
                    double t = (target_y - y1) / (y2 - y1);
                    ix.push_back(x1 + t * (x2 - x1));
                    iy.push_back(target_y);
                }
                break; // 只取第一个交点
            }
        }
    }
}

// ============================================================
// 6. 生成自包含HTML (Plotly.js WebGL)
// ============================================================
void generate_html(const std::vector<Curve>& curves, const Stats& stats,
                   double threshold, double target_y,
                   const std::string& filename) {
    
    std::ofstream html(filename, std::ios::out | std::ios::binary);
    if (!html) {
        std::cerr << "[错误] 无法创建HTML文件\n";
        return;
    }
    
    // 计算图表范围
    double xmin = 1e308, xmax = -1e308, ymin = 1e308, ymax = -1e308;
    for (const auto& c : curves) {
        for (float v : c.x) {
            xmin = std::min(xmin, static_cast<double>(v));
            xmax = std::max(xmax, static_cast<double>(v));
        }
        for (float v : c.y) {
            ymin = std::min(ymin, static_cast<double>(v));
            ymax = std::max(ymax, static_cast<double>(v));
        }
    }
    if (xmin > xmax) { xmin = 0; xmax = 100; }
    if (ymin > ymax) { ymin = 0; ymax = 100; }
    
    // 终点荷重
    auto end_forces = extract_end_forces(curves);
    
    // ========== HTML头部 ==========
    html << R"=====(<!DOCTYPE html>
<html><head><meta charset="utf-8">
<title>压机曲线分析 (C++极速版)</title>
<script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>
<style>
body { font-family: "Microsoft YaHei", sans-serif; margin: 10px; background: #f5f5f5; }
h2 { color: #1F4E78; margin: 10px 0; }
.stats { background: white; padding: 15px; border-radius: 6px; margin-bottom: 10px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
.stats span { margin-right: 25px; color: #555; }
.stats .num { font-weight: bold; color: #1F4E78; }
#chart1, #chart2 { background: white; border-radius: 6px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
</style>
</head><body>
<h2>压机曲线分析 (C++极速版)</h2>
<div class="stats">
  <span>文件数: <span class="num">)=====";
    html << curves.size();
    html << R"=====(</span></span>
  <span>均值: <span class="num">)=====";
    html << std::fixed << std::setprecision(2) << stats.mean;
    html << R"=====( kN</span></span>
  <span>标准差: <span class="num">)=====";
    html << stats.std_dev;
    html << R"=====( kN</span></span>
  <span>CPK: <span class="num">)=====";
    html << stats.cpk;
    html << R"=====(</span></span>
  <span>最大值: <span class="num">)=====";
    html << stats.max_val;
    html << R"=====( kN</span></span>
  <span>最小值: <span class="num">)=====";
    html << stats.min_val;
    html << R"=====( kN</span></span>
</div>
<div id="chart1" style="width:100%;height:700px;"></div>
<div id="chart2" style="width:100%;height:450px;margin-top:10px;"></div>
<script>
)=====";

    // ========== 嵌入JSON数据 ==========
    html << "const palette = [";
    for (int i = 0; i < PALETTE_SIZE; ++i) {
        if (i > 0) html << ",";
        html << "'" << PALETTE[i] << "'";
    }
    html << "];\n";
    
    html << "const curves = [\n";
    for (size_t i = 0; i < curves.size(); ++i) {
        const auto& c = curves[i];
        html << "  {name:'" << c.name << "', x:[";
        for (size_t j = 0; j < c.x.size(); ++j) {
            if (j > 0) html << ",";
            html << c.x[j];
        }
        html << "], y:[";
        for (size_t j = 0; j < c.y.size(); ++j) {
            if (j > 0) html << ",";
            html << c.y[j];
        }
        html << "]}";
        if (i + 1 < curves.size()) html << ",";
        html << "\n";
    }
    html << "];\n";
    
    // 交点数据
    html << "const threshold = " << threshold << ";\n";
    html << "const targetY = " << target_y << ";\n";
    
    html << "const intersectX = [";
    std::vector<double> ix, iy;
    calculate_intersections(curves, target_y, ix, iy);
    for (size_t i = 0; i < ix.size(); ++i) {
        if (i > 0) html << ",";
        html << ix[i];
    }
    html << "];\n";
    html << "const intersectY = [";
    for (size_t i = 0; i < iy.size(); ++i) {
        if (i > 0) html << ",";
        html << iy[i];
    }
    html << "];\n";
    
    // 终点荷重
    html << "const endForces = [";
    for (size_t i = 0; i < end_forces.size(); ++i) {
        if (i > 0) html << ",";
        html << end_forces[i];
    }
    html << "];\n";
    
    // ========== 主图表JS ==========
    html << R"=====(
// 主图表：127系列散点图
var traces = [];
for (var i = 0; i < curves.length; i++) {
    traces.push({
        type: 'scattergl',
        mode: 'lines',
        x: curves[i].x,
        y: curves[i].y,
        name: curves[i].name,
        line: { color: palette[i % palette.length], width: 1.2 },
        showlegend: false,
        hovertemplate: '文件: ' + curves[i].name + '<br>位置: %{x:.2f} mm<br>荷重: %{y:.2f} kN<extra></extra>'
    });
}

// 红色阈值竖线
traces.push({
    type: 'scattergl', mode: 'lines',
    x: [threshold, threshold],
    y: [)=====";
    html << ymin << "," << ymax;
    html << R"=====(],
    line: { color: 'red', width: 2, dash: 'dash' },
    name: '阈值起点', showlegend: true,
    hovertemplate: '阈值: %{x:.2f} mm<extra></extra>'
});

// 蓝色交点水平线
traces.push({
    type: 'scattergl', mode: 'lines',
    x: [)=====";
    html << xmin << "," << xmax;
    html << R"=====(],
    y: [targetY, targetY],
    line: { color: 'blue', width: 2 },
    name: '目标荷重', showlegend: true,
    hovertemplate: '目标: %{y:.2f} kN<extra></extra>'
});

// 交点标记
traces.push({
    type: 'scattergl', mode: 'markers',
    x: intersectX, y: intersectY,
    marker: { color: 'blue', size: 8, symbol: 'diamond' },
    name: '交点 (' + intersectX.length + '个)', showlegend: true,
    hovertemplate: '交点X: %{x:.2f} mm<extra></extra>'
});

Plotly.newPlot('chart1', traces, {
    title: { text: '压机曲线 (127系列)', font: { size: 16 } },
    xaxis: { title: '位置（mm）', showgrid: true, gridcolor: '#e0e0e0' },
    yaxis: { title: '荷重（kN）', showgrid: true, gridcolor: '#e0e0e0' },
    hovermode: 'closest',
    dragmode: 'pan',
    legend: { x: 0.02, y: 0.98, bgcolor: 'rgba(255,255,255,0.8)' }
}, {responsive: true});

// 正态分布直方图
var mean = )=====";
    html << stats.mean;
    html << R"=====(;
var std = )=====";
    html << stats.std_dev;
    html << R"=====(;
Plotly.newPlot('chart2', [
    {
        type: 'histogram', x: endForces, nbinsx: 30,
        name: '终点荷重分布', marker: { color: '#4472C4', opacity: 0.7 },
        hovertemplate: '范围: %{x:.2f}<br>数量: %{y}<extra></extra>'
    },
    {
        type: 'scatter', mode: 'lines', x: [mean, mean], y: [0, 100],
        line: { color: 'red', width: 2 }, name: '均值', showlegend: false
    },
    {
        type: 'scatter', mode: 'lines',
        x: [mean-std, mean-std, mean+std, mean+std, mean-2*std, mean-2*std, mean+2*std, mean+2*std, mean-3*std, mean-3*std, mean+3*std, mean+3*std],
        y: [0,100,0,100,0,100,0,100,0,100,0,100],
        line: { color: 'gray', width: 1, dash: 'dash' },
        showlegend: false
    }
], {
    title: { text: '终点荷重正态分布', font: { size: 14 } },
    xaxis: { title: '荷重（kN）' },
    yaxis: { title: '频次' },
    annotations: [
        {x: mean, y: 0.95, xref: 'paper', yref: 'paper', text: '均值 ' + mean.toFixed(2), showarrow: false},
        {x: mean-std, y: 0.90, xref: 'paper', yref: 'paper', text: '-1σ', showarrow: false, font: {color: 'orange'}},
        {x: mean+std, y: 0.90, xref: 'paper', yref: 'paper', text: '+1σ', showarrow: false, font: {color: 'orange'}},
        {x: mean-2*std, y: 0.85, xref: 'paper', yref: 'paper', text: '-2σ', showarrow: false, font: {color: 'green'}},
        {x: mean+2*std, y: 0.85, xref: 'paper', yref: 'paper', text: '+2σ', showarrow: false, font: {color: 'green'}},
        {x: mean-3*std, y: 0.80, xref: 'paper', yref: 'paper', text: '-3σ', showarrow: false, font: {color: 'purple'}},
        {x: mean+3*std, y: 0.80, xref: 'paper', yref: 'paper', text: '+3σ', showarrow: false, font: {color: 'purple'}}
    ]
}, {responsive: true});
</script></body></html>
)=====";
    
    html.close();
    std::cout << "  [完成] HTML已生成: " << filename << "\n";
}

// ============================================================
// 7. 命令行参数解析
// ============================================================
Config parse_args(int argc, char* argv[]) {
    Config cfg;
    
    for (int i = 1; i < argc; ++i) {
        std::string arg = argv[i];
        if (arg == "--skip" || arg == "-s") {
            if (i + 1 < argc) cfg.skip_pct = std::stod(argv[++i]) / 100.0;
        } else if (arg == "--step" || arg == "-p") {
            if (i + 1 < argc) cfg.sample_step = std::stoi(argv[++i]);
        } else if (arg == "--target" || arg == "-t") {
            if (i + 1 < argc) cfg.target_y = std::stod(argv[++i]);
        } else if (arg == "--output" || arg == "-o") {
            if (i + 1 < argc) cfg.output_file = argv[++i];
        } else if (arg == "--help" || arg == "-h") {
            std::cout << R"(
用法: press_curve [选项] <文件1.csv 文件2.csv ...>

选项:
  -s, --skip <pct>     跳过前N%%数据 (默认60)
  -p, --step <n>       采样间隔 (默认37)
  -t, --target <y>     目标荷重kN (默认自动计算均值)
  -o, --output <file>  输出HTML文件名 (默认press_curve_analysis.html)
  -h, --help           显示帮助

示例:
  press_curve.exe -s 60 -p 37 *.csv
  press_curve.exe -s 60 -p 37 -t 1500 C:\Data\*.csv

)";
            std::exit(0);
        } else if (arg[0] != '-') {
            // 文件路径（支持通配符由shell展开）
            cfg.input_files.emplace_back(arg);
        }
    }
    
    return cfg;
}

// ============================================================
// 8. 主程序
// ============================================================
int main(int argc, char* argv[]) {
    SetConsoleOutputCP(CP_UTF8);
    
    std::cout << "========================================\n";
    std::cout << "  压机曲线分析 (C++17极速版)\n";
    std::cout << "========================================\n";
    
    // 解析参数
    Config cfg = parse_args(argc, argv);
    
    // 如果没有文件参数，弹出Windows选择对话框
    if (cfg.input_files.empty()) {
#ifdef _WIN32
        std::cout << "[提示] 请选择CSV文件...\n";
        cfg.input_files = select_files_dialog();
        if (cfg.input_files.empty()) {
            std::cout << "未选择文件，退出。\n";
            return 0;
        }
#else
        std::cerr << "错误: 请提供CSV文件路径，或编译Windows版本使用文件对话框\n";
        return 1;
#endif
    }
    
    std::cout << "文件数: " << cfg.input_files.size() << "\n";
    std::cout << "跳过: " << static_cast<int>(cfg.skip_pct * 100) << "%, 采样: " << cfg.sample_step << "\n\n";
    
    // 计时开始
    auto t0 = Clock::now();
    
    // ---- 步骤1: 多线程读取+解析 ----
    auto t1 = Clock::now();
    std::cout << "[1/5] 读取并解析CSV...\n";
    auto curves = load_curves_parallel(cfg.input_files, 149);
    size_t valid_count = 0;
    for (const auto& c : curves) if (!c.x.empty()) ++valid_count;
    auto t2 = Clock::now();
    std::cout << "  成功: " << valid_count << "/" << curves.size() << " 个文件\n";
    std::cout << "  耗时: " << std::chrono::duration<double>(t2 - t1).count() << "s\n";
    
    if (valid_count == 0) {
        std::cerr << "没有成功读取任何文件\n";
        return 1;
    }
    
    // ---- 步骤2: 处理（跳过+采样）----
    t1 = Clock::now();
    std::cout << "\n[2/5] 数据处理（跳过+采样）...\n";
    process_curves(curves, cfg.skip_pct, cfg.sample_step);
    size_t total_points = 0;
    for (const auto& c : curves) total_points += c.x.size();
    t2 = Clock::now();
    std::cout << "  总点数: " << total_points << " (约 " << total_points / valid_count << " 点/曲线)\n";
    std::cout << "  耗时: " << std::chrono::duration<double>(t2 - t1).count() << "s\n";
    
    // ---- 步骤3: 统计 ----
    t1 = Clock::now();
    std::cout << "\n[3/5] 统计计算...\n";
    auto end_forces = extract_end_forces(curves);
    Stats stats = calculate_statistics(end_forces);
    
    // 自动计算target_y（如果未指定）
    if (cfg.target_y == 0.0 && stats.n > 0) {
        cfg.target_y = stats.mean;
    }
    
    double threshold = calculate_unified_threshold(curves);
    t2 = Clock::now();
    std::cout << "  均值:   " << std::fixed << std::setprecision(2) << stats.mean << " kN\n";
    std::cout << "  标准差: " << stats.std_dev << " kN\n";
    std::cout << "  CPK:    " << stats.cpk << "\n";
    std::cout << "  最大值: " << stats.max_val << " kN\n";
    std::cout << "  最小值: " << stats.min_val << " kN\n";
    std::cout << "  阈值X:  " << threshold << " mm\n";
    std::cout << "  目标Y:  " << cfg.target_y << " kN (用于交点)\n";
    std::cout << "  耗时:   " << std::chrono::duration<double>(t2 - t1).count() << "s\n";
    
    // ---- 步骤4: 生成HTML ----
    t1 = Clock::now();
    std::cout << "\n[4/5] 生成HTML...\n";
    generate_html(curves, stats, threshold, cfg.target_y, cfg.output_file);
    t2 = Clock::now();
    std::cout << "  耗时: " << std::chrono::duration<double>(t2 - t1).count() << "s\n";
    
    // ---- 步骤5: 打开浏览器 ----
    std::cout << "\n[5/5] 打开浏览器...\n";
#ifdef _WIN32
    ShellExecuteA(nullptr, "open", cfg.output_file.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
#endif
    
    // 总计时
    auto t_end = Clock::now();
    double total = std::chrono::duration<double>(t_end - t0).count();
    
    std::cout << "\n========================================\n";
    std::cout << "  完成！总耗时: " << std::fixed << std::setprecision(3) << total << " 秒\n";
    std::cout << "  平均速度: " << std::setprecision(1) << (cfg.input_files.size() / total) << " 文件/秒\n";
    std::cout << "========================================\n";
    std::cout << "\n请用浏览器查看: " << cfg.output_file << "\n";
    std::cout << "按回车退出...";
    std::cin.get();
    
    return 0;
}
