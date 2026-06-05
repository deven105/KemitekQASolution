/**
 * QualityData.js - 品質數據確認系統前端 JavaScript
 * 
 * 這個檔案包含所有前端操作相關的 JavaScript 程式碼
 * 包括頁面初始化、事件處理、UI 更新、數據驗證等功能
 */
let selectedDcMap = {}; // e.g. { "1": 3.34, "2": 3.33, ... }

$(document).ready(function() {
    // 初始化 jQuery UI 選項卡
    $("#tabs").tabs();
    
    // 設置 Toastr 配置
    toastr.options = {
        "closeButton": true,
        "positionClass": "toast-top-right",
        "showDuration": "300",
        "hideDuration": "1000",
        "timeOut": "5000",
        "extendedTimeOut": "1000",
        "showEasing": "swing",
        "hideEasing": "linear",
        "showMethod": "fadeIn",
        "hideMethod": "fadeOut",
        "newestOnTop": false,
        "preventDuplicates": true,
    };

    // ── UpdatePanel Postback loading 統一管理 ──
    var prm = Sys.WebForms.PageRequestManager.getInstance();
    var _loadingTimer = null;

    prm.add_beginRequest(function(sender, args) {
        // 超過 500ms 才顯示 loading（避免快速 postback 的閃爍）
        _loadingTimer = setTimeout(function() {
            showLoading();
        }, 500);
    });

    prm.add_endRequest(function(sender, args) {
        clearTimeout(_loadingTimer);
        hideLoading();

        if (args.get_error()) {
            var errMsg = args.get_error().message;
            // 若是 30 秒逾時，給予明確提示
            if (errMsg && (errMsg.indexOf('Sys.WebForms.PageRequestManagerTimeoutException') >= 0
                        || errMsg.indexOf('timeout') >= 0)) {
                toastr.error('伺服器回應逾時，請稍後再試或重新整理頁面。');
            } else {
                toastr.error('發生錯誤：' + errMsg);
            }
            args.set_errorHandled(true);
        }
    });
    // ────────────────────────────────────────────
    
    // 初始化 DataTables
    var dcDataTable = $("#gvDcData");
    if (dcDataTable.length > 0) {
        // 先轉換表頭
        convertHeaderToTH();
            
        // 然後初始化 DataTable
        if (dcDataTable.find('tbody tr').length > 2) {
            initializeTables();
        } else {
            console.log("表格尚無資料，跳過 DataTable 初始化");
        }
    }
    
    // 調整表格高度
    resizeGrids();
    $(window).resize(function() {
        resizeGrids();
    });
    
    // 檢查當前頁面狀態
    checkPageState();
    
    // 設置按鈕事件處理程序
    setupEventHandlers();
    
    // 添加導出按鈕（如果需要）
    addExportButtons();
});
function showToast(type, message) {
    toastr.clear();
    toastr[type](message);
}

function clearSelected() {
    selectedDcMap = {};
}
/**
 * 初始化資料表格
 */
// 修改 initializeTables 函數
function initializeTables() {
    try {
        var dcDataTable = $('#gvDcData');

        if ($.fn.DataTable.isDataTable(dcDataTable[0])) {
         
            dcDataTable.DataTable().destroy(); // ❌ 不要 clear()
        }

        dcDataTable.DataTable({
            paging: true,
            searching: true,
            ordering: true,
            order: [], // 不預設排序
            scrollX: true, // 支援水平捲動
            fixedHeader: true,
            responsive: true, // 啟用響應式
            lengthMenu: [[5, 10, 25, 50, 100, -1], [5, 10, 25, 50, 100, "全部"]], // 增加顯示筆數選項，默認一頁 5 筆
            pageLength: 10, // 默認顯示筆數
            dom: '<"d-flex justify-content-between align-items-center mb-3"<"d-flex align-items-center"l><"d-flex align-items-center"f>>t<"d-flex justify-content-between align-items-center mt-3"<"d-flex align-items-center"i><"d-flex align-items-center"p>>',
            columnDefs: [
                { targets: 0, orderable: false }, // 禁用第一欄（checkbox）排序
                { targets: -1, orderable: false } // 禁用最後一欄（結果）排序
            ],
            language: {
                processing: "處理中...",
                loadingRecords: "載入中...",
                lengthMenu: "顯示 _MENU_ 筆資料",
                zeroRecords: "沒有符合的資料",
                info: "顯示第 _START_ 到第 _END_ 筆資料，共 _TOTAL_ 筆",
                infoEmpty: "顯示第 0 到第 0 筆資料，共 0 筆",
                infoFiltered: "(從 _MAX_ 筆資料中篩選)",
                search: "搜尋：",
                paginate: {
                    first: "第一頁",
                    previous: "上一頁",
                    next: "下一頁",
                    last: "最後一頁"
                }
            },
            drawCallback: function () {
                restoreSelectedCheckboxes(); // ✅ 恢復已勾選的項目
            }
        });

        // 同步下拉選單與DataTable的顯示筆數
        $('#dcPageSize').on('change', function() {
            var value = $(this).val();
            dcDataTable.DataTable().page.len(value).draw();
        });

        // 同步搜尋框與DataTable的搜尋功能
        $('#dcSearch').on('keyup', function() {
            dcDataTable.DataTable().search(this.value).draw();
        });

        console.info("✅ gvDcData DataTable 已初始化完成");
    } catch (e) {
        console.error("DataTables 初始化錯誤:", e);
        $('#gvDcData').addClass('table table-striped table-hover');
    }
}

function restoreSelectedCheckboxes() {
    $("span.dc-checkbox").each(function () {
        const $checkbox = $(this).find("input[type='checkbox']");
        const dcId = $(this).closest("tr").find("input[type='hidden'][id$='hdnDcId']").val();
        if (selectedDcMap.hasOwnProperty(dcId)) {
            $checkbox.prop("checked", true);
        }
    });
}
// 在 DataTables 初始化前檢查和修復表格結構
// 在初始化前檢查表格結構
function checkTableStructure() {
    var table = $("[id$='gvDcData']");
    console.log("找到表格:", table.length > 0);

    if (table.length > 0) {
        const headerCount = table.find("thead th").length;
        console.log("表格 HTML:", table[0].outerHTML);
        console.log("thead 元素:", table.find("thead").length);
        console.log("tbody 元素:", table.find("tbody").length);
        console.log("表頭列數:", table.find("thead th").length);
        console.log("數據行數:", table.find("tbody tr").length);

        table.find("tbody tr").each(function(index) {
            const tdCount = $(this).find("td").length;
            if (tdCount !== headerCount) {
                console.warn(`🚨 第 ${index + 1} 行欄位數不一致：預期 ${headerCount} 個欄位，但實際是 ${tdCount}`);
            } else {
                console.log(`第 ${index + 1} 行的欄位數正確: ${tdCount}`);
            }
        });
    } else {
        console.warn("⚠️ 未找到 gvDcData 表格，請確認是否有渲染出來！");
    }
}


// 將表頭單元格轉換為 TH 標籤
function convertHeaderToTH() {
    var table = $('#gvDcData');
    if (table.length > 0) {
        // 確保表格有 thead 元素
        if (table.find('thead').length === 0) {
            var headerRow = table.find('tr:first');
            var thead = $('<thead></thead>').append(headerRow);
            table.prepend(thead);
            
            // 將第一行的 TD 轉換為 TH
            headerRow.find('td').each(function() {
                var content = $(this).html();
                var width = $(this).attr('width') || $(this).css('width');
                var th = $('<th></th>').html(content);
                if (width) {
                    th.css('width', width);
                }
                $(this).replaceWith(th);
            });
        }
        
        // 確保表格有 tbody
        if (table.find('tbody').length === 0) {
            table.find('tr:not(:first)').wrapAll('<tbody></tbody>');
        }
    }
}

/**
 * 添加導出按鈕
 */
function addExportButtons() {
    // 如果尚未添加導出按鈕，則添加
    if ($("#exportButtons").length === 0) {
        var exportButtons = '<div id="exportButtons" class="export-buttons">' +
                            '<button type="button" class="btn btn-sm btn-outline-secondary" onclick="exportTableToExcel(\'gvDcData\', \'DC資料\')"><i class="fas fa-file-excel me-1"></i>導出 Excel</button>' +
                            '<button type="button" class="btn btn-sm btn-outline-secondary" onclick="exportTableToCSV(\'gvDcData\', \'DC資料\')"><i class="fas fa-file-csv me-1"></i>導出 CSV</button>' +
                            '</div>';
        
        $("#dcDataInfo").after(exportButtons);
    }
}

/**
 * 設置事件處理程序
 */
function setupEventHandlers() {
    // 機台輸入框已經使用 TextChanged 事件處理，移除 keypress 事件處理
    
    // 批號輸入框按鍵處理
    $("#txtBatchNumber").keypress(function(event) {
        if (event.keyCode === 13) {
            event.preventDefault();
            $("#btnCheckBatch").click();
        }
    });
    
    // 目標系統下拉選單變更事件
    $("#ddlTargetSpcFile").change(function() {
        if ($(this).val() !== "") {
            $("#btnTransferSPC").prop("disabled", false);
        } else {
            $("#btnTransferSPC").prop("disabled", true);
        }
    });
    
    // 檢驗項目下拉選單變更事件 (客戶端處理)
    $("#ddlInspectionItem").on("change.clientSide", function() {
        updateRequiredSampleInfo();
    });
    
    // DC 資料核取框點擊事件代理
    $(document).on("click", ".dc-checkbox", function() {
        updateSelectedCount();
    });
    
    // 全選 DC 資料核取框點擊事件
    $(document).on("click", "#chkSelectAll", function() {
        toggleAllCheckboxes(this);
    });
    // 全選 SPC 資料核取框點擊事件
    $(document).on("click", "#chkSelectSpcAll", function() {
        toggleAllSpcCheckboxes(this);
    });
 
}

/**
 * 更新所需取樣資訊
 */
function updateRequiredSampleInfo() {
    var selectedItem = $("#ddlInspectionItem").val();
    if (selectedItem) {
        // 模擬獲取所需取樣數量
        var sampleCount = getSampleCountForItem(selectedItem);
        $("#hdnRequiredSampleCount").val(sampleCount);
        $("#requiredCount").text(sampleCount);
    } else {
        $("#hdnRequiredSampleCount").val(0);
        $("#requiredCount").text(0);
    }
    updateSelectedCount();
}

/**
 * 模擬獲取檢驗項目所需取樣數量
 */
function getSampleCountForItem(itemId) {
    // 這是前端臨時模擬，實際應該由後端提供
    var sampleCounts = {
        "ST-1": 3,
        "TH-1": 5,
        "GL-1": 2,
        "ST-2": 3,
        "TH-2": 4,
        "ST-3": 3,
        "TH-3": 4
    };
    return sampleCounts[itemId] || 0;
}

/**
 * 調整表格高度
 */
function resizeGrids() {
    var windowHeight = $(window).height();
    var tableContainers = $(".table-responsive");
    tableContainers.each(function() {
        var container = $(this);
        var offset = container.offset().top;
        var newHeight = windowHeight - offset - 150; // 底部留白空間
        if (newHeight < 300) newHeight = 300; // 最小高度
        container.css("max-height", newHeight + "px");
    });
}

/**
 * 顯示載入覆蓋層
 */
function showLoading() {
    $("#loadingOverlay").show();
    return true;
}

/**
 * 隱藏載入覆蓋層
 */
function hideLoading() {
    $("#loadingOverlay").hide();
}

/**
 * 檢查頁面狀態，根據伺服器控制項的狀態更新客戶端 UI
 */
function checkPageState() {
    const user = getCookie("SSO_User");

    if (!user) {
        toastr.warning("尚未登入，將導向登入頁...");
        setTimeout(redirectToLogin, 1000);
        return;
    }

    console.log("✅ 使用者登入帳號：", user);

    // 延遲執行確保所有 ASP.NET 控制項已經渲染
    setTimeout(function() {
        // 設定頁面載入時的焦點
        setPageLoadFocus();

        // 如果機台輸入框有值，更新機台狀態
        if ($("#txtMachine").val().trim() !== "") {
            updateMachineStatus();
        }
        
        // 更新所選 DC 數量
        updateSelectedCount();
        
        // 根據表單可見性更新選項卡狀態
        if ($("#pnlProductInfoSection").is(":visible")) {
            enableTabs();
        } else {
            disableTabs();
        }
        
        // 初始化 DataTables
        //initializeTables();
        
        // 隱藏載入覆蓋層（如果存在）
        hideLoading();
    }, 500);
}


/**
 * 設定頁面載入時的焦點邏輯
 * 優先級：機台欄位 > 批號欄位（當機台已填入但批號為空時）
 */
function setPageLoadFocus() {
    const machineValue = $("#txtMachine").val().trim();
    const batchValue = $("#txtBatchNumber").val().trim();
    
    if (machineValue === "") {
        // 機台欄位為空，設定焦點到機台欄位
        setFocusToMachine();
    } else if (batchValue === "") {
        // 機台欄位已填入但批號欄位為空，設定焦點到批號欄位
        setFocusToBatch();
    }
}

/**
 * 設定焦點到機台欄位
 */
function setFocusToMachine() {
    try {
        const $machineField = $("#txtMachine");
        if ($machineField.length > 0) {
            $machineField.focus();
            console.log("? 焦點已設定到機台欄位");
        }
    } catch (error) {
        console.warn("設定機台欄位焦點時發生錯誤:", error);
    }
}

/**
 * 設定焦點到批號欄位
 */
function setFocusToBatch() {
    try {
        const $batchField = $("#txtBatchNumber");
        if ($batchField.length > 0) {
            $batchField.focus();
            console.log("? 焦點已設定到批號欄位");
        }
    } catch (error) {
        console.warn("設定批號欄位焦點時發生錯誤:", error);
    }
}

function redirectToLogin() {
    const origin = window.location.origin; // http://localhost
    const pathParts = window.location.pathname.split('/');
    const appRoot = '/' + pathParts[1]; // e.g., "/KICQC"

    const loginUrl = origin + appRoot + '/login.aspx';
    window.location.href = loginUrl;
}
/**
 * 更新機台狀態 UI
 */
function updateMachineStatus() {
    var status = $("#lblMachineStatus").text();
    
    // 根據狀態更新樣式
    if (status.includes("已綁定")) {
        $("#lblMachineStatus").removeClass("status-waiting status-error").addClass("status-complete");
        $("#btnUnbind").prop("disabled", false);
        $("#btnSaveSPC").prop("disabled", $("#ddlInspectionItem").val() === "");
        enableTabs();
    } else if (status.includes("未綁定")) {
        $("#lblMachineStatus").removeClass("status-complete status-error").addClass("status-waiting");
        $("#btnUnbind").prop("disabled", true);
        $("#btnSaveSPC").prop("disabled", true);
        disableTabs();
    } else if (status.includes("錯誤")) {
        $("#lblMachineStatus").removeClass("status-complete status-waiting").addClass("status-error");
        $("#btnUnbind").prop("disabled", true);
        $("#btnSaveSPC").prop("disabled", true);
        disableTabs();
    }
}

/**
 * 啟用選項卡
 */
function enableTabs() {
    // 啟用所有選項卡
    $("#tabs").tabs("enable");
}

/**
 * 禁用選項卡
 */
function disableTabs() {
    // 保持第一個選項卡可用，禁用其他選項卡
    var tabCount = $("#tabs ul li").length;
    var disabledTabs = [];
    for (var i = 1; i < tabCount; i++) {
        disabledTabs.push(i);
    }
    $("#tabs").tabs("option", "disabled", disabledTabs);
    // 選擇第一個選項卡
    $("#tabs").tabs("option", "active", 0);
}

/**
 * 切換所有 DC 資料選擇框
 */
function toggleAllCheckboxes(headerCheckbox) {
    var isChecked = $(headerCheckbox).prop("checked");

    $("span.dc-checkbox").each(function () {
        var $wrapper = $(this);
        var $checkbox = $wrapper.find("input[type='checkbox']");
        var $row = $checkbox.closest("tr");
        var result = $row.find("td:last-child span").text().trim();

        if (result === "OK") {
            $checkbox.prop("checked", isChecked);
        } else {
            $checkbox.prop("checked", false);
        }
    });

    updateSelectedCount();
}

/**
 * 切換所有 SPC 資料選擇框
 */
function toggleAllSpcCheckboxes(headerCheckbox) {
    var isChecked = $(headerCheckbox).prop("checked");

    $("span.spc-checkbox").each(function () {
        var result = $(this).data("result"); // 直接取得 data-result 的值

        var $checkbox = $(this).find("input[type='checkbox']");
        if (result === "COMPLETE") {
            $checkbox.prop("checked", isChecked);
        } else {
            $checkbox.prop("checked", false);
        }
    });

 
}




// 機台驗證規則配置
const machineValidationRules = {
    "Q24-1": {
        temperature: { min: 24.9, max: 25.1 },
        slope: { min: 99, max: 101 },
        voltage: { min: -22.0 , max: 38.0 }
    },
    "Q24-3-HM-30R-1": {
        temperature: { min: 24.9, max: 25.1 },
        slope: { min: 99, max: 999 }
    },
    "Q24-3-HM-30R-2": {
        temperature: { min: 24.6, max: 25.4 },
        slope: { min: 100.5, max: 101.4 }
    },
    "Q24-6": {
        temperature: { min: 24.9, max: 25.1 },
        slope: { min: 98.5, max: 101.4 },
        voltage: { min: -22.0 , max: 38.0 }
    },
    "Q24-8": {
        temperature: { min: 24.9, max: 25.1 },
        slope: { min: 98, max: 999 }
    },
    "Q24-9": {
        temperature: { min: 24.9, max: 25.1 },
        slope: { min: 95, max: 999 }
    },
    "Q32-2": {
        temperature: { min: 24.9, max: 25.1 }
    },
    "Q32-6": {
        temperature: { min: 24.9, max: 25.1 }
    }
};

/**
 * 驗證機台數據
 */
function validateCheck(machineCode, fieldValues) {
    const rules = machineValidationRules[machineCode];
    if (!rules) {
        console.warn(`未找到機台 ${machineCode} 的驗證規則`);
        return { isValid: true, errors: [] };
    }

    const errors = [];
    
    // 驗證溫度
    if (rules.temperature && fieldValues.溫度) {
        const temp = parseFloat(fieldValues.溫度);
        if (!isNaN(temp)) {
            if (temp < rules.temperature.min || temp > rules.temperature.max) {
                errors.push(`溫度 ${temp}℃ 超出範圍 ${rules.temperature.min}-${rules.temperature.max}℃`);
            }
        }
    }
    
    // 驗證斜率（檢查所有斜率欄位）
    if (rules.slope) {
        const slopeFields = ['斜率一', '斜率二', '斜率三'];
        slopeFields.forEach(field => {
            if (fieldValues[field]) {
                const slopeText = fieldValues[field].replace('%', '');
                const slope = parseFloat(slopeText);
                if (!isNaN(slope)) {
                    if (slope < rules.slope.min || slope > rules.slope.max) {
                        errors.push(`${field} ${slope}% 超出範圍 ${rules.slope.min}-${rules.slope.max}%`);
                    }
                }
            }
        });
    }
    // 驗證電壓
    if (rules.voltage && fieldValues.電壓) {
        const voltage = parseFloat(fieldValues.電壓);
        if (!isNaN(voltage)) {
            if (voltage < rules.voltage.min || voltage > rules.voltage.max) {
                errors.push(`電壓 ${voltage}mV 超出範圍 ${rules.voltage.min}-${rules.voltage.max}mV`);
            }
        }
    }
    return {
        isValid: errors.length === 0,
        errors: errors
    };
}

/**
 * 生成驗證詳細資訊
 * @param {string} machineCode - 機台編碼
 * @param {Object} fieldValues - 欄位值物件
 * @param {string} dcId - DC ID (可選)
 * @returns {string} 格式化的驗證詳細資訊
 */
function generateValidationDetails(machineCode, fieldValues, dcId = null) {
    const itemDetails = [];
    const rules = machineValidationRules[machineCode];
    
    if (rules) {
        // 溫度驗證結果
        if (rules.temperature && fieldValues.溫度) {
            const temp = parseFloat(fieldValues.溫度);
            if (!isNaN(temp)) {
                itemDetails.push(`溫度: ${temp}℃ (範圍: ${rules.temperature.min}-${rules.temperature.max}℃) ✓`);
            }
        }
        
        // 斜率驗證結果
        if (rules.slope) {
            const slopeFields = ['斜率一', '斜率二', '斜率三'];
            slopeFields.forEach(field => {
                if (fieldValues[field]) {
                    const slopeText = fieldValues[field].replace('%', '');
                    const slope = parseFloat(slopeText);
                    if (!isNaN(slope)) {
                        itemDetails.push(`${field}: ${slope}% (範圍: ${rules.slope.min}-${rules.slope.max}%) ✓`);
                    }
                }
            });
        }
        
        // 電壓驗證結果
        if (rules.voltage && fieldValues.電壓) {
            const voltage = parseFloat(fieldValues.電壓);
            if (!isNaN(voltage)) {
                itemDetails.push(`電壓: ${voltage}mV (範圍: ${rules.voltage.min}-${rules.voltage.max}mV) ✓`);
            }
        }
    }
    
    if (itemDetails.length > 0) {
        const prefix = dcId ? `DC ID ${dcId}: ` : '';
        return `${prefix}${itemDetails.join(', ')}`;
    }
    
    return '';
}

function handleCheckboxClick(clickedCheckbox) {
    const $clicked = $(clickedCheckbox);
    const isChecked = $clicked.prop("checked");

    const $row = $clicked.closest("tr");
    const dcId = $row.find("input[type='hidden'][id$='hdnDcId']").val();
    const valueText = $row.find("td").eq(6).text().trim();
    const processName = $row.find("td").eq(10).text().trim();
    const value = parseFloat(valueText);
    
    // 取得 data-field-values 並解析
    const $checkboxWrapper = $clicked.closest(".dc-checkbox");
    const dataFieldValues = $checkboxWrapper.attr("data-field-values");
    let fieldValues = {};
    
    if (dataFieldValues) {
        try {
            fieldValues = JSON.parse(dataFieldValues);
            console.log("解析的欄位值:", fieldValues);
        } catch (e) {
            console.error("解析 data-field-values 失敗:", e);
        }
    }
    
    
    
    // 取得機台編碼進行驗證
    const machineCode = $("#txtMachine").val().trim(); // 假設機台編碼在此欄位
    var validateCode = machineCode; // 假設機台名稱在此欄位
    if (machineCode=='Q24-3')
        validateCode += `-${processName}`;
    const validation = validateCheck(validateCode, fieldValues);
    
    if (isChecked) {
        // 檢查驗證結果
        if (!validation.isValid) {
            // 驗證失敗，取消勾選並顯示錯誤訊息
            $clicked.prop("checked", false);
            const errorMessage = `機台 ${machineCode} 數據驗證失敗：\n${validation.errors.join('\n')}`;
            toastr.error(errorMessage);
            return; // 停止後續處理
        } else {
            // 驗證成功，顯示驗證詳細內容到 lblParaDescr
            const validationDetail = generateValidationDetails(validateCode, fieldValues, dcId);
            
            if (validationDetail) {
                const successMessage = `機台 ${machineCode} 驗證成功：<br/>${validationDetail}`;
                $("#lblParaDescr").html(successMessage);
            }
        }
        
        // 記錄勾選值
        if (dcId && !isNaN(value)) {
            selectedDcMap[dcId] = {
                value: value,
                fieldValues: fieldValues,
                machineCode: machineCode
            };
        }

        // 若是第一筆選取，自動勾選連續 requiredCount 筆（當頁）
        const requiredCount = parseInt($("#hdnRequiredSampleCount").val()) || 0;
        const $allCheckboxes = $("span.dc-checkbox input[type='checkbox']");
        const currentSelectedCount = Object.keys(selectedDcMap).length;

        if (currentSelectedCount === 1) {
            const startIndex = $allCheckboxes.index($clicked);
            for (let i = 0; i < requiredCount; i++) {
                const $target = $allCheckboxes.eq(startIndex + i);
                if ($target.length) {
                    const $targetRow = $target.closest("tr");
                    const targetId = $targetRow.find("input[type='hidden'][id$='hdnDcId']").val();
                    const targetValText = $targetRow.find("td").eq(6).text().trim();
                    const targetProcessName = $targetRow.find("td").eq(10).text().trim();
                    const targetVal = parseFloat(targetValText);
                    
                    // 取得目標行的 data-field-values
                    const $targetWrapper = $target.closest(".dc-checkbox");
                    const targetDataFieldValues = $targetWrapper.attr("data-field-values");
                    let targetFieldValues = {};
                    
                    if (targetDataFieldValues) {
                        try {
                            targetFieldValues = JSON.parse(targetDataFieldValues);
                        } catch (e) {
                            console.error("解析目標行 data-field-values 失敗:", e);
                        }
                    }
                    if (machineCode=='Q24-3')
                        validateCode += `-${targetProcessName}`;
                    // 驗證目標行數據
                    const targetValidation = validateCheck(validateCode, targetFieldValues);
                    
                    if (targetId && !isNaN(targetVal) && targetValidation.isValid) {
                        $target.prop("checked", true);
                        selectedDcMap[targetId] = {
                            value: targetVal,
                            fieldValues: targetFieldValues,
                            machineCode: machineCode
                        };
                    } else if (!targetValidation.isValid) {
                        console.warn(`跳過第 ${i + 1} 筆數據，驗證失敗:`, targetValidation.errors);
                    }
                }
            }
        }

    } else {
        // 取消勾選時清除記憶
        if (dcId) {
            delete selectedDcMap[dcId];
        }
    }

    updateSelectedCount();
}

/**
 * 對所有已勾選的 checkbox 進行 validateCheck 檢查
 * @returns {Object} 驗證結果物件，包含成功和失敗的項目資訊
 */
function validateSelectedCheckboxes() {
     // 取得機台編碼進行驗證
    const machineCode = $("#txtMachine").val().trim(); // 假設機台編碼在此欄位
    var validateCode = machineCode; // 假設機台名稱在此欄位
    
    const validItems = [];
    const invalidItems = [];
    const validationDetails = [];
    
    // 遍歷所有已勾選的 checkbox
    $("span.dc-checkbox input[type='checkbox']:checked").each(function() {
        const $checkbox = $(this);
        const $row = $checkbox.closest("tr");
        const dcId = $row.find("input[type='hidden'][id$='hdnDcId']").val();
        const valueText = $row.find("td").eq(6).text().trim();
        const processName = $row.find("td").eq(10).text().trim();
        const value = parseFloat(valueText);
        if (machineCode=='Q24-3')
            validateCode += `-${processName}`;

        // 取得 data-field-values
        const $checkboxWrapper = $checkbox.closest(".dc-checkbox");
        const dataFieldValues = $checkboxWrapper.attr("data-field-values");
        let fieldValues = {};
        
        if (dataFieldValues) {
            try {
                fieldValues = JSON.parse(dataFieldValues);
            } catch (e) {
                console.error(`解析 DC ID ${dcId} 的 data-field-values 失敗:`, e);
                fieldValues = {};
            }
        }
        
        // 執行驗證
        const validation = validateCheck(validateCode, fieldValues);
        
        if (validation.isValid) {
            // 驗證成功
            validItems.push({
                dcId: dcId,
                value: value,
                fieldValues: fieldValues,
                machineCode: machineCode
            });
            // 記錄勾選值
            if (dcId && !isNaN(value)) {
                selectedDcMap[dcId] = {
                    value: value,
                    fieldValues: fieldValues,
                    machineCode: machineCode
                };
            }
            // 使用共用函數產生驗證詳細資訊
            const validationDetail = generateValidationDetails(validateCode, fieldValues, dcId);
            
            if (validationDetail) {
                validationDetails.push(validationDetail);
            }
            
        } else {
            // 驗證失敗，取消勾選
            $checkbox.prop("checked", false);
            
            // 從 selectedDcMap 中移除
            if (dcId && selectedDcMap[dcId]) {
                delete selectedDcMap[dcId];
            }
            
            invalidItems.push({
                dcId: dcId,
                value: value,
                errors: validation.errors
            });
        }
    });
    
    // 顯示驗證結果
    if (invalidItems.length > 0) {
        const errorMessages = invalidItems.map(item => 
            `DC ID ${item.dcId}: ${item.errors.join(', ')}`
        );
        
        const errorMessage = `發現 ${invalidItems.length} 筆數據驗證失敗，已自動取消勾選：\n${errorMessages.join('\n')}`;
        toastr.error(errorMessage);
        
        console.warn("驗證失敗的項目:", invalidItems);
    }
    
    if (validItems.length > 0) {
        // 顯示驗證成功的詳細資訊
        if (validationDetails.length > 0) {
            const successMessage = `機台 ${machineCode} 驗證通過項目：<br/>${validationDetails.join('<br/>')}`;
            $("#lblParaDescr").html(successMessage);
        }
        
        const successMsg = `${validItems.length} 筆數據驗證成功`;
        if (invalidItems.length === 0) {
            toastr.success(successMsg);
        } else {
            toastr.info(successMsg);
        }
        
        console.info("驗證成功的項目:", validItems);
    }
    
    // 更新選擇計數
    updateSelectedCount();
    
    // 返回驗證結果
    return {
        isSuccess: invalidItems.length === 0,
        validCount: validItems.length,
        invalidCount: invalidItems.length,
        validItems: validItems,
        invalidItems: invalidItems,
        machineCode: machineCode
    };
}
function updateSelectedCount() {
    const requiredCount = parseInt($("#hdnRequiredSampleCount").val()) || 0;

    // 使用 selectedDcMap 的所有值來統計
    const selectedIds = Object.keys(selectedDcMap);
    const values = selectedIds.map(id => parseFloat(selectedDcMap[id].value));
    const selectedCount = values.length;

    // 是否等於指定筆數
    const canSaveCount = selectedCount === requiredCount;

    // 判斷是否為連續勾選（根據 DC ID 整數排序）
    let isContinuous = true;
   
   

    const sortedIds = selectedIds.map(id => parseInt(id)).sort((a, b) => a - b);
    for (let i = 1; i < sortedIds.length; i++) {
        if (sortedIds[i] !== sortedIds[i - 1] + 1) {
            if (!inspectionItem.includes("NH4OH 6% 1回目投入後pH測定"))
            {
                isContinuous = false;
                break;
            }
        }
    }
     const machineName = $("#txtMachine").val().trim();
    // 如果是 Q02-7 機台，額外檢查時間間隔
    let timeIntervalValid = true;
    let timeInValidMessage = '';
    if ((machineName === "Q02-8" || machineName === "Q02-7") && selectedCount > 1) {
        // 獲取所有選中項目的時間戳記
        const timeStamps = [];
        $("span.dc-checkbox input[type='checkbox']:checked").each(function() {
            const $row = $(this).closest("tr");
            const dcId = $row.find("input[type='hidden'][id$='hdnDcId']").val();
            // 假設時間戳記在第 3 欄（索引為 2），請根據實際欄位位置調整
            const timeText = $row.find("td").eq(2).text().trim();
            
            if (timeText) {
                // 解析時間字串，假設格式為 "yyyy/MM/dd HH:mm:ss"
                const timeStamp = new Date(timeText.replace(/-/g, '/'));
                timeStamps.push({
                    dcId: dcId,
                    time: timeStamp
                });
            }
        });
        
        // 按時間排序
        timeStamps.sort((a, b) => a.time - b.time);
        
        // 檢查相鄰項目之間的時間間隔
        for (let i = 1; i < timeStamps.length; i++) {
            const timeDiff = Math.abs(timeStamps[i].time - timeStamps[i - 1].time) / 1000; // 轉換為秒
            if (timeDiff > 100) {
                timeIntervalValid = false;
                timeInValidMessage =`Q02-7 機台時間間隔驗證失敗: DC ID ${timeStamps[i-1].dcId} 與 ${timeStamps[i].dcId} 間隔 ${timeDiff.toFixed(1)} 秒，超過 100 秒限制`;
                console.warn(timeInValidMessage);
                break;
            }
        }
    }
    // 機台與檢驗項目
    const inspectionItem = $("#ddlInspectionItem").val() || "";
    const machineType = $("#ttbMachineType").val().trim();

    // 若是 SMART6 且 >= 3 筆，排除極值
    let finalValues = [...values];
    if (machineType === "SMART6" && finalValues.length >= 3) {
        const sorted = finalValues.slice().sort((a, b) => a - b);
        sorted.shift(); // 去除最小
        sorted.pop();   // 去除最大
        finalValues = sorted;
    }

    let avg = 0, range = 0, rds = 0, rdsOK = true, avgInLimit = true;

    if (finalValues.length > 0) {
        const max = Math.max(...finalValues);
        const min = Math.min(...finalValues);
        const sum = finalValues.reduce((a, b) => a + b, 0);
        avg = sum / finalValues.length;
        if (machineName === "SMART5" || machineName === "SMART6") {
            avg = avg.toFixed(2);
        }
        else
            avg = avg.toFixed(3);

        range = max - min;
        rds = avg !== 0 ? (range / avg) * 100 : 0;

        // 檢查平均值是否在管制上下限內
        // 修正後：正確處理 0 值的情況
        const uclText = $("#spanUcl").text().trim();
        const lclText = $("#spanLcl").text().trim();
        const ucl = uclText === "NA" ? NaN : parseFloat(uclText);
        const lcl = lclText === "NA" ? NaN : parseFloat(lclText);
        
        // 只有在 UCL 和 LCL 都不是 NaN 的情況下才進行檢查
        if (!isNaN(ucl) && !isNaN(lcl) && !isNaN(avg)) {
            avgInLimit = avg >= lcl && avg <= ucl;
        }

        
        
        
        // RDS 檢查邏輯
        //if (inspectionItem.includes("TSC")) {
        //    if (machineName === "SMART5" && rds > 0.05) {
        //        rdsOK = false;
        //    } else if (machineName === "SMART6" && rds > 0.10) {
        //        rdsOK = false;
        //    }
        //}

        $("#spanAverage").text(avg);
        $("#spanRange").text(range.toFixed(3));
        $("#spanRds").text(rds.toFixed(2) + "%");
    } else {
        $("#spanAverage").text("0");
        $("#spanRange").text("0");
        $("#spanRds").text("0%");
    }

    // 顯示錯誤訊息
    if (!canSaveCount) {
        $("#selectionWarning").text(`※ 須「等於」所需的樣本數量 ${requiredCount}，才可儲存 SPC。`).show();
    } else if (!isContinuous) {
        $("#selectionWarning").text("※ 所選資料必須連續。").show();
    } else if (!rdsOK) {
        $("#selectionWarning").text("※ RDS 超過允許範圍，請重新選擇。").show();
    } else if (!avgInLimit) {
        $("#selectionWarning").text("※ 平均值超出管制上下限範圍，請重新選擇。").show();
    } else if (!timeIntervalValid) {
        $("#selectionWarning").text(timeInValidMessage).show();
    } else {
        $("#selectionWarning").hide();
    }

   // 更新畫面資訊與控制按鈕
    const kemitekHost = $("#lblKemitekHost").text().trim();
    let canSave;
    
    if (kemitekHost === "JSR") {
        // JSR 環境：進行完整的驗證
        canSave = canSaveCount && isContinuous && rdsOK && avgInLimit && timeIntervalValid;
    } else {
        // 非 JSR 環境：只要有選擇資料就可以儲存（或根據您的需求調整）
        canSave = selectedCount > 0; // 或者設為 true，根據實際需求
    }
    
    $("#selectedCount").text(selectedCount);
    $("#btnSaveSPC").prop("disabled", !canSave);
}

function validateSelection() {
    const selectedCount = $("span.dc-checkbox input[type='checkbox']:checked").length;
    const requiredCount = parseInt($("#hdnRequiredSampleCount").val()) || 0;

    if (selectedCount <= requiredCount) {
        toastr.error(`請選擇「多於」 ${requiredCount} 筆 DC 資料，您目前選了 ${selectedCount} 筆。`);
        return false;
    }

    showLoading();
    return true;
}


/**
 * 驗證 SPC 轉發
 */
function validateTransfer() {
    var selectedSystem = $("#ddlTargetSpcFile").val();
    var selectedItems = $(".spc-checkbox:checked").length;
    
    if (selectedSystem === "") {
        toastr.error("請選擇目標系統！");
        return false;
    }
    
    if (selectedItems === 0) {
        toastr.error("請至少選擇一筆 SPC 資料進行轉發！");
        return false;
    }
    
    showLoading();
    return true;
}

/**
 * 當頁面完成 PostBack 後執行
 */
function pageLoad() {
    // 停在第一個 tab
    if (!$("#tabs").hasClass("ui-tabs")) {
        $("#tabs").tabs();  // ← 重啟初始化
    }
    $("#tabs").tabs("option", "active", 0); // 設定第一個 tab 為啟用狀態
    // 重新綁定 UI 事件
    checkPageState();
    setupEventHandlers();
     // 延遲檢查表格是否有資料
    // 延遲執行，確保 DOM 已完全更新
    setTimeout(function() {
        var dcDataTable = $("#gvDcData");
        if (dcDataTable.length > 0) {
            // 先轉換表頭
            convertHeaderToTH();
            
            // 然後初始化 DataTable
            if (dcDataTable.find('tbody tr').length > 2) {
                initializeTables();
            } else {
                console.log("表格尚無資料，跳過 DataTable 初始化");
            }
        }
    }, 500);
}

/**
 * 當量測值輸入框發生變化時驗證數值是否在範圍內
 */
function validateMeasurement(input, lowerLimit, upperLimit) {
    var value = parseFloat(input.value);
    var $row = $(input).closest('tr');
    var $resultCell = $row.find('td:last-child span');
    
    if (isNaN(value)) {
        $resultCell.removeClass('result-ok').addClass('result-ng');
        $resultCell.text('NG');
        toastr.error("請輸入有效的數值！");
        return;
    }
    
    if (value < lowerLimit || value > upperLimit) {
        $resultCell.removeClass('result-ok').addClass('result-ng');
        $resultCell.text('NG');
    } else {
        $resultCell.removeClass('result-ng').addClass('result-ok');
        $resultCell.text('OK');
    }
    
    // 更新 checkbox 狀態
    var $checkbox = $row.find('.dc-checkbox');
    if ($resultCell.text() === 'NG') {
        $checkbox.prop('checked', false);
        $checkbox.prop('disabled', true);
    } else {
        $checkbox.prop('disabled', false);
    }
    
    updateSelectedCount();
}

/**
 * 模態框功能，若需要實現自定義對話框
 */
function showConfirmModal(title, message, callback) {
    // 創建或使用現有的模態框
    var $modal = $('#confirmModal');
    if ($modal.length === 0) {
        $('body').append(`
            <div class="modal fade" id="confirmModal" tabindex="-1" aria-hidden="true">
                <div class="modal-dialog modal-dialog-centered">
                    <div class="modal-content">
                        <div class="modal-header">
                            <h5 class="modal-title"></h5>
                            <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="Close"></button>
                        </div>
                        <div class="modal-body"></div>
                        <div class="modal-footer">
                            <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">取消</button>
                            <button type="button" class="btn btn-primary" id="btnModalConfirm">確定</button>
                        </div>
                    </div>
                </div>
            </div>
        `);
        $modal = $('#confirmModal');
    }
    
    // 設置模態框內容
    $modal.find('.modal-title').text(title);
    $modal.find('.modal-body').html(message);
    
    // 設置確認按鈕事件
    $modal.find('#btnModalConfirm').off('click').on('click', function() {
        $modal.modal('hide');
        if (typeof callback === 'function') {
            callback(true);
        }
    });
    
    // 顯示模態框
    var modalInstance = new bootstrap.Modal($modal[0]);
    modalInstance.show();
}

/**
 * 檢查連線狀態
 */
function checkConnectionStatus() {
    // 這個函數可用來檢查與伺服器的連線狀態
    var isOnline = navigator.onLine;
    if (!isOnline) {
        toastr.warning("網路連線已中斷，部分功能可能無法正常使用。");
    }
    return isOnline;
}

/**
 * 定期檢查更新
 */
function checkForUpdates() {
    // 這個函數可以用來定期檢查系統更新或資料刷新
    $.ajax({
        url: "QualityDataConfirmation.aspx/CheckForUpdates",
        type: "POST",
        contentType: "application/json; charset=utf-8",
        dataType: "json",
        success: function(response) {
            if (response.d) {
                // 如果有更新，顯示提示
                toastr.info("系統資料已更新，建議刷新頁面以獲取最新資訊。");
            }
        },
        error: function() {
            console.log("檢查更新失敗");
        }
    });
}

/**
 * 幫助函數：格式化日期
 */
function formatDate(dateString) {
    if (!dateString) return "";
    var date = new Date(dateString);
    return date.getFullYear() + '/' + 
           padZero(date.getMonth() + 1) + '/' + 
           padZero(date.getDate()) + ' ' + 
           padZero(date.getHours()) + ':' + 
           padZero(date.getMinutes());
}

/**
 * 幫助函數：補零
 */
function padZero(num) {
    return num < 10 ? '0' + num : num;
}

/**
 * 匯出表格數據到 Excel
 */
function exportTableToExcel(tableId, filename) {
    var $table = $('#' + tableId);
    if ($table.length === 0) return;
    
    // 創建一個新的 WorkBook
    var wb = XLSX.utils.table_to_book($table[0], {sheet: "Sheet 1"});
    
    // 寫入文件
    XLSX.writeFile(wb, (filename || 'data') + '.xlsx');
    
    toastr.success("已成功導出到 Excel 檔案！");
}

/**
 * 匯出表格數據到 CSV
 */
function exportTableToCSV(tableId, filename) {
    var $table = $('#' + tableId);
    if ($table.length === 0) return;
    
    var csv = [];
    var rows = $table[0].querySelectorAll("tr");
    
    for (var i = 0; i < rows.length; i++) {
        var row = [], cols = rows[i].querySelectorAll("td, th");
        
        for (var j = 0; j < cols.length; j++) {
            // 跳過複選框欄位
            if (j === 0 && cols[j].querySelector('input[type="checkbox"]')) continue;
            
            var text = cols[j].innerText.replace(/"/g, '""');
            row.push('"' + text + '"');
        }
        csv.push(row.join(","));
    }
    
    var csvContent = "data:text/csv;charset=utf-8," + csv.join("\n");
    var encodedUri = encodeURI(csvContent);
    var link = document.createElement("a");
    link.setAttribute("href", encodedUri);
    link.setAttribute("download", (filename || 'data') + '.csv');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
    toastr.success("已成功導出到 CSV 檔案！");
}

/**
 * 打印功能
 */
function printContent() {
    window.print();
}

    function validateManualInput() {
    var value = document.getElementById('<%= txtManualValue.ClientID %>').value;
    
    if (!value || value.trim() === '') {
        toastr.error('請輸入測量值！');
        return false;
    }
    
    if (isNaN(parseFloat(value))) {
        toastr.error('測量值必須是有效的數字！');
        return false;
    }
    
    return true;
}

// 更新選擇統計的函數
function updateSelectionStats() {
    var checkboxes = document.querySelectorAll('.dc-checkbox:checked');
    var selectedCount = checkboxes.length;
    
    if (selectedCount > 0) {
        var values = [];
        checkboxes.forEach(function(cb) {
            var result = cb.getAttribute('data-result');
            if (result) {
                values.push(parseFloat(result));
            }
        });
        
        if (values.length > 0) {
            var avg = values.reduce((a, b) => a + b, 0) / values.length;
            var max = Math.max(...values);
            var min = Math.min(...values);
            var range = max - min;
            
            document.getElementById('selectedCount').textContent = selectedCount;
            document.getElementById('spanAverage').textContent = avg.toFixed(2);
            document.getElementById('spanRange').textContent = range.toFixed(2);
            
            // 計算 RDS (相對標準偏差)
            if (values.length > 1) {
                var variance = values.reduce((acc, val) => acc + Math.pow(val - avg, 2), 0) / values.length;
                var stdDev = Math.sqrt(variance);
                var rds = (stdDev / avg) * 100;
                document.getElementById('spanRds').textContent = rds.toFixed(2) + '%';
            } else {
                document.getElementById('spanRds').textContent = '0.00%';
            }
        }
    } else {
        document.getElementById('selectedCount').textContent = '0';
        document.getElementById('spanAverage').textContent = '0';
        document.getElementById('spanRange').textContent = '0';
        document.getElementById('spanRds').textContent = '0';
    }
}
function getCookie(name) {
    const cookieArr = document.cookie.split(";");
    for (let i = 0; i < cookieArr.length; i++) {
        let cookiePair = cookieArr[i].trim().split("=");
        if (cookiePair[0] === name) {
            return decodeURIComponent(cookiePair[1]);
        }
    }
    return null;
}