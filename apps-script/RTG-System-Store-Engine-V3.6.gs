/**
 * ====================================================================
 * منظومة RTG-SYSTEM — كود محرك المتجر الخاص (النسخة المتطورة V3.6)
 * ====================================================================
 * الأوراق الخمس: [المنتجات] - [الفواتير] - [الديون] - [Users] - [المصروفات والإغلاق اليومي]
 * الهوية والألوان: متوافقة 100% مع ألوان وهوية منظومة RTG الرسمية (#c5834e)
 * ====================================================================
 * 
 * 🚀 طريقة التثبيت والتهيئة بنقرة واحدة:
 * 1. افتح جدول Google Sheet جديد لمتجر المشترك.
 * 2. من القائمة العلوية: الإضافات (Extensions) -> Apps Script.
 * 3. احذف أي كود موجود والصق هذا الكود كاملاً، ثم اضغط حفظ (Save 💾).
 * 4. ارجع لجدول الشيت وحدّث الصفحة (Reload) — ستجد في الشريط العلوي زراً/قائمة باسم:
 *    [ ⚙️ منظومة RTG ]
 * 5. اضغط على [ ⚙️ منظومة RTG ] ثم اختر:
 *    "🚀 تهيئة صفحات وألوان متجر RTG (نقرة واحدة)"
 *    -> سيتم فوراً إنشاء وتنسيق الأوراق الخمس بألوان وهوية المنظومة الرسمية!
 * 
 * 6. نشر التطبيق والربط:
 *    - اضغط على "نشر (Deploy)" في الزاوية العلوية -> "نشر جديد (New deployment)".
 *    - اختر "تطبيق ويب (Web app)".
 *    - الوصف: RTG Store Engine V3.6
 *    - تنفيذ كـ (Execute as): أنا (Me)
 *    - مَن يملك حق الوصول (Who has access): أي شخص (Anyone)  [ضروري جداً]
 *    - اضغط Deploy وانسخ الرابط الناتج وضعه في خانة "رابط الخادم الخاص" للمتجر.
 */

/**
 * دالة onOpen تعمل تلقائياً بمجرد فتح الشيت
 * وتضيف زر وقائمة "⚙️ منظومة RTG" في أعلى الصفحة مباشرة
 */
function onOpen() {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('⚙️ منظومة RTG')
      .addItem('🔄 تحديث جميع صفحات المتجر (نقرة واحدة)', 'setupStoreSheets')
      .addItem('🚀 تهيئة صفحات وألوان متجر RTG', 'setupStoreSheets')
      .addSeparator()
      .addItem('🎨 تطبيق ثيم وألوان RTG البرونزية', 'setupStoreSheets')
      .addItem('📊 فحص جاهزية أوراق العمل والبيانات', 'checkStoreStatus')
      .addItem('ℹ️ عن منظومة RTG SYSTEM', 'showAboutRtg')
      .addToUi();

    SpreadsheetApp.getActiveSpreadsheet().toast(
      "انقر على قائمة [⚙️ منظومة RTG] في الشريط العلوي لتهيئة الصفحات بالألوان الرسمية!",
      "منظومة RTG SYSTEM",
      7
    );
  } catch (e) {
    Logger.log("onOpen menu error: " + e);
  }
}

function doGet(e) {
  try {
    var params = e.parameter || {};
    var action = params.action || "getStoreData";
    var callback = params.callback;

    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. جلب بيانات المتجر للمنظومة مع تطبيق عزل الصلاحيات (RBAC)
    if (action === "getStoreData") {
      var reqRole = (params.role || "admin").toString().trim().toLowerCase();
      var reqUsername = (params.username || "").toString().trim().toLowerCase();
      var reqUserTitle = (params.userTitle || "").toString().trim().toLowerCase();
      var isEmployeeCaller = (reqRole === "employee");

      // أ. قراءة المنتجات (إخفاء سعر التكلفة عن الموظفين تماماً)
      var prodSheet = ss.getSheetByName("المنتجات");
      var products = {};
      if (prodSheet && prodSheet.getLastRow() > 1) {
        var prodData = prodSheet.getDataRange().getValues();
        for (var p = 1; p < prodData.length; p++) {
          var barcode = (prodData[p][0] || "").toString().trim();
          if (barcode) {
            products[barcode] = {
              name: prodData[p][1] ? prodData[p][1].toString() : "منتج",
              qty: Number(prodData[p][2]) || 0,
              cost: isEmployeeCaller ? 0 : (Number(prodData[p][3]) || 0),
              price: Number(prodData[p][4]) || 0
            };
          }
        }
      }

      // ب. قراءة الفواتير (للموظف: فواتيره فقط اليوم بدون كشف الأرباح، وللمالك: كافة الفواتير والأرباح)
      var orderSheet = ss.getSheetByName("الفواتير");
      var orders = [];
      if (orderSheet && orderSheet.getLastRow() > 1) {
        var ordData = orderSheet.getDataRange().getValues();
        for (var o = 1; o < ordData.length; o++) {
          var invId = (ordData[o][0] || "").toString().trim();
          if (invId) {
            var orderObj = {
              id: invId,
              date: ordData[o][1] ? ordData[o][1].toString() : "",
              desc: ordData[o][2] ? ordData[o][2].toString() : "",
              total: Number(ordData[o][3]) || 0,
              profit: isEmployeeCaller ? 0 : (Number(ordData[o][4]) || 0),
              method: ordData[o][5] ? ordData[o][5].toString() : "كاش",
              delivery: Number(ordData[o][6]) || 0,
              discount: Number(ordData[o][7]) || 0,
              status: ordData[o][8] ? ordData[o][8].toString() : "تم التوصيل",
              cName: ordData[o][9] ? ordData[o][9].toString() : "",
              cPhone: ordData[o][10] ? ordData[o][10].toString() : "",
              cBackup: ordData[o][11] ? ordData[o][11].toString() : "",
              cArea: ordData[o][12] ? ordData[o][12].toString() : "",
              cashierName: ordData[o][13] ? ordData[o][13].toString() : "",
              transactionId: ordData[o][14] ? ordData[o][14].toString() : "",
              deliveryType: ordData[o][15] ? ordData[o][15].toString() : "",
              deliveryDetails: String(ordData[o][15] || "") === "توصيل" ? {
                recipientName: String(ordData[o][16] || ordData[o][9] || ""),
                phone: String(ordData[o][17] || ordData[o][10] || ""),
                city: String(ordData[o][18] || ""), area: String(ordData[o][19] || ""),
                address: String(ordData[o][20] || ordData[o][12] || ""),
                serviceId: String(ordData[o][21] || ""), serviceTitle: String(ordData[o][22] || ""),
                paymentBy: String(ordData[o][23] || "receiver"), notes: String(ordData[o][24] || "")
              } : undefined
            };
            if (!isEmployeeCaller || isRecordForEmployee_(orderObj.cashierName, reqUserTitle, reqUsername)) {
              orders.push(orderObj);
            }
          }
        }
      }

      // ج. قراءة الديون
      var debtSheet = ss.getSheetByName("الديون");
      var debts = [];
      if (debtSheet && debtSheet.getLastRow() > 1) {
        var debtData = debtSheet.getDataRange().getValues();
        for (var d = 1; d < debtData.length; d++) {
          var debtId = (debtData[d][0] || "").toString().trim();
          if (debtId) {
            debts.push({
              id: debtId,
              date: debtData[d][1] ? debtData[d][1].toString() : "",
              type: debtData[d][2] ? debtData[d][2].toString() : "لي",
              name: debtData[d][3] ? debtData[d][3].toString() : "",
              phone: debtData[d][4] ? debtData[d][4].toString() : "",
              original: Number(debtData[d][5]) || 0,
              paid: Number(debtData[d][6]) || 0,
              remaining: Number(debtData[d][7]) || 0,
              dueDate: debtData[d][8] ? debtData[d][8].toString() : "",
              status: debtData[d][9] ? debtData[d][9].toString() : "مفتوح",
              note: debtData[d][10] ? debtData[d][10].toString() : "",
              updatedAt: debtData[d][11] ? debtData[d][11].toString() : ""
            });
          }
        }
      }

      // د. قراءة المستخدمين والصلاحيات (مقيدة عن الموظف لحماية كلمات المرور)
      var userSheet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      var users = [];
      if (!isEmployeeCaller && userSheet && userSheet.getLastRow() > 1) {
        var uData = userSheet.getDataRange().getValues();
        for (var u = 1; u < uData.length; u++) {
          var uTitle = (uData[u][1] || "").toString().trim();
          if (uTitle) {
            var rawPerms = uData[u][3] ? uData[u][3].toString() : "[]";
            var parsedPerms = [];
            try {
              parsedPerms = JSON.parse(rawPerms);
            } catch (e) {
              parsedPerms = rawPerms.split(",").map(function(s) { return s.trim(); });
            }
            users.push({
              id: "USR-" + u,
              username: (uData[u][0] || "").toString().trim(),
              userTitle: uTitle,
              password: (uData[u][2] || "").toString().trim(),
              permissions: Array.isArray(parsedPerms) ? parsedPerms : ["pos"],
              status: (uData[u][4] || "نشط").toString().trim(),
              createdAt: uData[u][5] ? uData[u][5].toString() : "",
              lastLogin: uData[u][6] ? uData[u][6].toString() : ""
            });
          }
        }
      }

      // هـ. قراءة ورقة [المصروفات والإغلاق اليومي] الموحدة مع التصفية الصارمة للموظف
      var expCloseData = readExpensesAndClosingsSheet_(ss);
      var finalExpenses = expCloseData.expenses;
      var finalClosings = expCloseData.dailyClosings;

      if (isEmployeeCaller) {
        finalExpenses = finalExpenses.filter(function(exp) {
          return isExpenseBelongsToEmployee_(exp, reqUserTitle, reqUsername);
        });
        finalClosings = finalClosings.filter(function(cls) {
          return isClosingBelongsToEmployee_(cls, reqUserTitle, reqUsername);
        }).map(function(cls) {
          return sanitizeClosingForEmployee_(cls);
        });
      }

      var deliveryRows = readDarbDeliveries_(ss);
      for (var deliveryIndex = 0; deliveryIndex < deliveryRows.length; deliveryIndex++) {
        var deliveryRecord = deliveryRows[deliveryIndex];
        if (!deliveryRecord.invoiceId) continue;
        for (var orderIndex = 0; orderIndex < orders.length; orderIndex++) {
          if (String(orders[orderIndex].id) !== String(deliveryRecord.invoiceId)) continue;
          orders[orderIndex].deliveryType = "توصيل";
          orders[orderIndex].status = deliveryRecord.status || orders[orderIndex].status;
          orders[orderIndex].deliveryDetails = {
            recipientName: deliveryRecord.recipientName, phone: deliveryRecord.phone,
            city: deliveryRecord.city, area: deliveryRecord.area, address: deliveryRecord.address,
            serviceId: deliveryRecord.serviceId, serviceTitle: deliveryRecord.serviceTitle,
            paymentBy: deliveryRecord.paymentBy, notes: deliveryRecord.notes
          };
          break;
        }
      }

      var result = {
        success: true,
        engineVersion: "V3.6",
        products: products,
        orders: orders,
        deliveries: deliveryRows,
        debts: debts,
        users: users,
        expenses: finalExpenses,
        dailyClosings: finalClosings,
        syncedAt: new Date().toISOString()
      };

      return respondOutput(result, callback);
    }

    // 1.أ جلب تقارير الإغلاق اليومي الموحدة مباشرة (للمالك أو للموظف وفق صلاحياته)
    if (action === "getDailyClosings") {
      var gcRole = (params.role || "admin").toString().trim().toLowerCase();
      var gcUser = (params.username || "").toString().trim().toLowerCase();
      var gcTitle = (params.userTitle || "").toString().trim().toLowerCase();
      var ecAll = readExpensesAndClosingsSheet_(ss);
      var closingsOut = ecAll.dailyClosings;
      if (gcRole === "employee") {
        closingsOut = closingsOut.filter(function(c) {
          return isClosingBelongsToEmployee_(c, gcTitle, gcUser);
        }).map(function(c) {
          return sanitizeClosingForEmployee_(c);
        });
      }
      return respondOutput({
        success: true,
        engineVersion: "V3.6",
        dailyClosings: closingsOut,
        syncedAt: new Date().toISOString()
      }, callback);
    }

    // 1.ب احتياطي آمن لحفظ الإغلاق اليومي عبر GET في حال تقييد الشبكة لطلبات POST
    if (action === "closeDay" && params.closing) {
      var closingFromGet = {};
      try {
        closingFromGet = JSON.parse(params.closing);
      } catch (errC) {
        return respondOutput({ success: false, message: "تعذر قراءة بيانات الإغلاق اليومي" }, callback);
      }
      var closeGetRes = saveDailyClosingRecord_(ss, closingFromGet, params.transactionId);
      return respondOutput(closeGetRes, callback);
    }

    // 1.ج فحص حالة الاتصال بالخادم (ping) وفحص عدم تكرار العمليات (checkTransaction)
    if (action === "ping") {
      return respondOutput({
        success: true,
        status: "online",
        system: "RTG Store Engine V3.6",
        store: ss.getName(),
        serverTime: new Date().toISOString()
      }, callback);
    }

    if (action === "checkTransaction") {
      var chkTxnId = (params.transactionId || "").toString().trim();
      var chkInvId = (params.invoiceId || "").toString().trim();
      var exists = isTransactionRecorded_(ss, chkTxnId, chkInvId);
      return respondOutput({ success: true, exists: exists }, callback);
    }

    // 2. التحقق من تسجيل الدخول (المالك والموظفون)
    if (action === "login" || action === "login_user" || action === "verifyEmployee") {
      var inUser = (params.username || params.email || params.key || "").toString().trim().toLowerCase();
      var inTitle = (params.userTitle || params.title || "").toString().trim().toLowerCase();
      var inPass = (params.password || "").toString().trim();
      var inUserNorm = inUser.replace(/\s+/g, "");

      var uSheet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");

      if (uSheet && uSheet.getLastRow() > 1) {
        var uRows = uSheet.getDataRange().getValues();
        for (var ui = 1; ui < uRows.length; ui++) {
          var rowUser = (uRows[ui][0] || "").toString().trim();
          var rowTitle = (uRows[ui][1] || "").toString().trim();
          var rowPass = (uRows[ui][2] || "").toString().trim();
          var rowStatus = (uRows[ui][4] || "نشط").toString().trim();

          var rowUserNorm = rowUser.toLowerCase().replace(/\s+/g, "");
          var rowTitleNorm = rowTitle.toLowerCase();

          // التحقق من تطابق كلمة المرور أولاً
          var passMatches = (inPass && rowPass === inPass);

          // التحقق من تطابق المعرف:
          // 1. اسم المتجر / المستخدم الموحد
          // 2. أو اسم الموظف المباشر / صفته (مثل: كاشير 1، أحمد، مسؤولة المبيعات)
          // 3. أو إذا تم إرسال كلمة المرور مباشرة مع عنوان الموظف
          var userMatches = !inUser ||
            rowUser.toLowerCase() === inUser ||
            rowUserNorm === inUserNorm ||
            rowTitleNorm === inUser ||
            (inTitle && rowTitleNorm === inTitle) ||
            (inUser.length >= 3 && rowUser.toLowerCase().indexOf(inUser) === 0) ||
            (rowUser.length >= 3 && inUser.indexOf(rowUser.toLowerCase()) === 0) ||
            rowTitleNorm.indexOf(inUser) !== -1 ||
            inUser.indexOf(rowTitleNorm) !== -1;

          if (passMatches && userMatches) {
            // التحقق من حالة الحساب: إذا كان معلقاً يتم الرفض
            if (rowStatus === "معلق" || rowStatus.indexOf("معلق") !== -1) {
              return respondOutput({
                success: false,
                valid: false,
                message: "تم تعليق حساب هذا الموظف مؤقتاً، يرجى مراجعة إدارة المتجر للتفعيل"
              }, callback);
            }

            var pStr = uRows[ui][3] ? uRows[ui][3].toString() : "[]";
            var permArr = [];
            try {
              permArr = JSON.parse(pStr);
            } catch (ex) {
              permArr = pStr.split(",").map(function(s) { return s.trim(); });
            }

            // تحديث تاريخ آخر تسجيل دخول في العمود 7
            var nowStr = new Date().toLocaleString("ar-LY");
            try {
              uSheet.getRange(ui + 1, 7).setValue(nowStr);
            } catch (err) {}

            return respondOutput({
              success: true,
              valid: true,
              role: "employee",
              isOwner: false,
              user: {
                id: "USR-" + ui,
                username: rowUser,
                userTitle: rowTitle,
                permissions: Array.isArray(permArr) && permArr.length > 0 ? permArr : ["pos"],
                status: rowStatus,
                lastLogin: nowStr
              },
              permissions: Array.isArray(permArr) && permArr.length > 0 ? permArr : ["pos"],
              userTitle: rowTitle,
              message: "✓ تم تسجيل دخول الموظف بنجاح"
            }, callback);
          }
        }
      }

      return respondOutput({
        success: false,
        valid: false,
        message: "بيانات الدخول غير صحيحة (تأكد من اسم المستخدم أو اسم الموظف وكلمة المرور)"
      }, callback);
    }

    // 3. جلب كافة الموظفين والصلاحيات (getUsers و get_users)
    if (action === "getUsers" || action === "get_users") {
      var uSheetList = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      var usersList = [];
      if (uSheetList && uSheetList.getLastRow() > 1) {
        var uld = uSheetList.getDataRange().getValues();
        for (var uli = 1; uli < uld.length; uli++) {
          var ut = (uld[uli][1] || "").toString().trim();
          if (ut) {
            var rawP = uld[uli][3] ? uld[uli][3].toString() : "[]";
            var parsedP = [];
            try {
              parsedP = JSON.parse(rawP);
            } catch (e) {
              parsedP = rawP.split(",").map(function(s) { return s.trim(); });
            }
            usersList.push({
              id: "USR-" + uli,
              username: (uld[uli][0] || "").toString().trim(),
              userTitle: ut,
              password: (uld[uli][2] || "").toString().trim(),
              permissions: Array.isArray(parsedP) && parsedP.length > 0 ? parsedP : ["pos"],
              status: (uld[uli][4] || "نشط").toString().trim(),
              createdAt: uld[uli][5] ? uld[uli][5].toString() : "",
              lastLogin: uld[uli][6] ? uld[uli][6].toString() : ""
            });
          }
        }
      }
      return respondOutput({ success: true, users: usersList }, callback);
    }

    // 4. إضافة أو تحديث موظف عبر GET (توافق كامل مع متصفحات الويب)
    if (action === "addUser" || action === "updateUser" || action === "save_user_permissions" || action === "saveUser") {
      var uSheetSaveGet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      if (!uSheetSaveGet) {
        uSheetSaveGet = ss.insertSheet("Users");
        var uhGet = [
          "اسم المستخدم الموحد",
          "اسم الموظف / الصفة",
          "كلمة المرور",
          "الصلاحيات الممنوحة",
          "الحالة",
          "تاريخ الإنشاء",
          "آخر تسجيل دخول"
        ];
        uSheetSaveGet.getRange(1, 1, 1, uhGet.length).setValues([uhGet]);
        styleRtgHeader(uSheetSaveGet, uhGet.length, "#c5834e");
      }

      var uTitleSearchGet = (params.userTitle || "").toString().trim();
      var uRowsDataGet = uSheetSaveGet.getDataRange().getValues();
      var targetRowGet = -1;

      for (var urg = 1; urg < uRowsDataGet.length; urg++) {
        var rTitleG = (uRowsDataGet[urg][1] || "").toString().trim();
        if (rTitleG.toLowerCase() === uTitleSearchGet.toLowerCase()) {
          targetRowGet = urg + 1;
          break;
        }
      }

      var permsValGet = params.permissions || '["pos"]';
      var nowStrGet = new Date().toLocaleString("ar-LY");
      var uRowValsGet = [
        params.username || "",
        params.userTitle || "",
        params.password || "",
        permsValGet,
        params.status || "نشط",
        params.createdAt || nowStrGet,
        params.lastLogin || ""
      ];

      if (targetRowGet > 0) {
        var origCreatedG = uSheetSaveGet.getRange(targetRowGet, 6).getValue();
        if (origCreatedG) uRowValsGet[5] = origCreatedG;
        uSheetSaveGet.getRange(targetRowGet, 1, 1, uRowValsGet.length).setValues([uRowValsGet]);
      } else {
        uSheetSaveGet.appendRow(uRowValsGet);
      }

      return respondOutput({ success: true, message: "تم حفظ بيانات الموظف وصلاحياته بنجاح" }, callback);
    }

    // 5. حذف موظف عبر GET
    if (action === "deleteUser" || action === "delete_user") {
      var uSheetDelGet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      if (uSheetDelGet && uSheetDelGet.getLastRow() > 1) {
        var uDelDataGet = uSheetDelGet.getDataRange().getValues();
        var delTitleGet = (params.userTitle || "").toString().trim().toLowerCase();
        var delUserGet = (params.username || "").toString().trim().toLowerCase();
        var delIdGet = (params.id || "").toString().trim();

        for (var udiG = 1; udiG < uDelDataGet.length; udiG++) {
          var rowTitG = (uDelDataGet[udiG][1] || "").toString().trim().toLowerCase();
          var rowUsrG = (uDelDataGet[udiG][0] || "").toString().trim().toLowerCase();
          var rowIdG = "USR-" + udiG;

          if ((delTitleGet && rowTitG === delTitleGet) || (delIdGet && rowIdG === delIdGet)) {
            uSheetDelGet.deleteRow(udiG + 1);
            return respondOutput({ success: true, message: "تم حذف الموظف بنجاح" }, callback);
          }
        }
      }
      return respondOutput({ success: false, message: "لم يتم العثور على الموظف المطلوب حذفه" }, callback);
    }

    // 6. حذف منتج عبر GET
    if (action === "deleteProduct") {
      var bCode = (params.barcode || "").toString().trim();
      var pSheet = ss.getSheetByName("المنتجات");
      if (pSheet && bCode) {
        var pData = pSheet.getDataRange().getValues();
        for (var pi = 1; pi < pData.length; pi++) {
          if (pData[pi][0] && pData[pi][0].toString().trim() === bCode) {
            pSheet.deleteRow(pi + 1);
            return respondOutput({ success: true, message: "تم حذف المنتج بنجاح" }, callback);
          }
        }
      }
      return respondOutput({ success: false, message: "لم يتم العثور على المنتج" }, callback);
    }

    return respondOutput({ status: "online", store: ss.getName() }, callback);

  } catch (err) {
    return respondOutput({ error: err.toString() }, e.parameter ? e.parameter.callback : null);
  }
}

function doPost(e) {
  try {
    var payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch (errJson) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    var action = payload.action || (e && e.parameter ? e.parameter.action : "");

    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. إضافة فاتورة وخصم المخزون تلقائياً (مع حماية منع التكرار عبر invoiceId و transactionId)
    if (action === "addOrder") {
      var ordSheet = ss.getSheetByName("الفواتير");
      if (!ordSheet) ordSheet = ss.insertSheet("الفواتير");

      var newInvId = (payload.invoiceId || ("INV-" + Date.now().toString().slice(-6))).toString().trim();
      var newTxnId = (payload.transactionId || "").toString().trim();

      // فحص منع التكرار قبل الإضافة أو خصم المخزون
      if (ordSheet.getLastRow() > 1) {
        var existingOrds = ordSheet.getDataRange().getValues();
        for (var chk = 1; chk < existingOrds.length; chk++) {
          var rowInv = (existingOrds[chk][0] || "").toString().trim();
          var rowTxn = (existingOrds[chk][14] || "").toString().trim();
          if (rowInv === newInvId || (newTxnId && rowTxn && rowTxn === newTxnId)) {
            return ContentService.createTextOutput(JSON.stringify({
              success: true,
              duplicate: true,
              message: "تم تسجيل الفاتورة مسبقاً (حماية منع التكرار)"
            })).setMimeType(ContentService.MimeType.JSON);
          }
        }
      }

      var calculatedProfit = Number(payload.netProfit || payload.profit) || 0;
      var discountVal = Number(payload.discount) || 0;

      // خصم الكميات المباعة وحساب صافي الربح بدقة من ورقة المنتجات (يمنع تسريب التكلفة لحساب الموظف)
      var prodSheet = ss.getSheetByName("المنتجات");
      var prodRows = (prodSheet && prodSheet.getLastRow() > 1) ? prodSheet.getDataRange().getValues() : [];

      if (payload.cartItems && Array.isArray(payload.cartItems) && prodRows.length > 1) {
        var serverItemsProfit = 0;
        var resolvedAllItems = true;
        for (var itemIdx = 0; itemIdx < payload.cartItems.length; itemIdx++) {
          var item = payload.cartItems[itemIdx];
          var matchedCost = null;
          var itemQty = Number(item.qty || 1);
          var itemPrice = Number(item.price || 0);
          for (var r = 1; r < prodRows.length; r++) {
            if (prodRows[r][0] && prodRows[r][0].toString().trim() === item.code.toString().trim()) {
              matchedCost = Number(prodRows[r][3]) || 0;
              var currentQty = Number(prodRows[r][2]) || 0;
              var updatedQty = Math.max(0, currentQty - itemQty);
              prodSheet.getRange(r + 1, 3).setValue(updatedQty);
              prodSheet.getRange(r + 1, 6).setValue(new Date().toLocaleString("ar-LY"));
              prodRows[r][2] = updatedQty;
              break;
            }
          }
          if (matchedCost !== null) {
            serverItemsProfit += (itemPrice - matchedCost) * itemQty;
          } else {
            resolvedAllItems = false;
            serverItemsProfit += (itemPrice - (Number(item.cost) || 0)) * itemQty;
          }
        }
        if (payload.recalculateProfit || calculatedProfit === 0 || resolvedAllItems) {
          calculatedProfit = serverItemsProfit - discountVal;
        }
      }

      var row = [
        newInvId,
        payload.date || new Date().toLocaleString("ar-LY"),
        payload.productsList || payload.desc || "",
        Number(payload.totalSales || payload.total) || 0,
        calculatedProfit,
        payload.method || "كاش",
        Number(payload.deliveryFee || payload.delivery) || 0,
        discountVal,
        payload.orderStatus || payload.status || "تم التوصيل",
        payload.customerName || payload.cName || "",
        payload.customerPhone || payload.cPhone || "",
        payload.customerBackupPhone || payload.cBackup || "",
        payload.customerArea || payload.cArea || "",
        payload.cashierName || "",
        newTxnId
      ];

      var deliveryDetails = payload.deliveryDetails || {};
      row.push(
        String(payload.deliveryType || ""),
        String(deliveryDetails.recipientName || payload.customerName || payload.cName || ""),
        String(deliveryDetails.phone || payload.customerPhone || payload.cPhone || ""),
        String(deliveryDetails.city || ""),
        String(deliveryDetails.area || ""),
        String(deliveryDetails.address || payload.customerArea || payload.cArea || ""),
        String(deliveryDetails.serviceId || ""),
        String(deliveryDetails.serviceTitle || ""),
        String(deliveryDetails.paymentBy || "receiver"),
        String(deliveryDetails.notes || "")
      );
      var deliveryHeaders = ["نوع البيع", "مستلم التوصيل", "هاتف التوصيل", "مدينة التوصيل", "منطقة التوصيل", "عنوان التوصيل", "معرّف باقة الخدمة", "باقة الخدمة", "من يدفع التوصيل", "ملاحظات التوصيل"];
      ordSheet.getRange(1, 16, 1, deliveryHeaders.length).setValues([deliveryHeaders]);

      ordSheet.appendRow(row);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({ success: true, verified: true, invoiceId: newInvId, message: "تم تسجيل الفاتورة وتحديث المخزون بنجاح" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. إرجاع فاتورة وإعادة الكميات للمخزون
    if (action === "refundOrder") {
      var ordSheetRefund = ss.getSheetByName("الفواتير");
      if (ordSheetRefund && ordSheetRefund.getLastRow() > 1) {
        var oRows = ordSheetRefund.getDataRange().getValues();
        for (var oi = 1; oi < oRows.length; oi++) {
          if (oRows[oi][0] && oRows[oi][0].toString().trim() === payload.invoiceId.toString().trim()) {
            ordSheetRefund.getRange(oi + 1, 9).setValue("مرتجع");
            break;
          }
        }
      }

      // إعادة الكميات إلى صفحة المنتجات إن وجدت
      if (payload.items && Array.isArray(payload.items)) {
        var pSheetRef = ss.getSheetByName("المنتجات");
        if (pSheetRef && pSheetRef.getLastRow() > 1) {
          var pRowsRef = pSheetRef.getDataRange().getValues();
          for (var it = 0; it < payload.items.length; it++) {
            var itm = payload.items[it];
            for (var pr = 1; pr < pRowsRef.length; pr++) {
              if (pRowsRef[pr][0] && pRowsRef[pr][0].toString().trim() === itm.code.toString().trim()) {
                var curQ = Number(pRowsRef[pr][2]) || 0;
                pSheetRef.getRange(pr + 1, 3).setValue(curQ + Number(itm.qty || 1));
                break;
              }
            }
          }
        }
      }

      return ContentService.createTextOutput(JSON.stringify({ success: true, message: "تم إرجاع الفاتورة وإعادة المخزون" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 3. تحديث حالة الفاتورة
    if (action === "updateStatus") {
      var ordSheet2 = ss.getSheetByName("الفواتير");
      if (ordSheet2 && ordSheet2.getLastRow() > 1) {
        var oData = ordSheet2.getDataRange().getValues();
        for (var i = 1; i < oData.length; i++) {
          if (oData[i][0] && oData[i][0].toString().trim() === payload.invoiceId.toString().trim()) {
            ordSheet2.getRange(i + 1, 9).setValue(payload.status);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 4. حذف فاتورة
    if (action === "deleteOrder") {
      var ordSheetDel = ss.getSheetByName("الفواتير");
      if (ordSheetDel && ordSheetDel.getLastRow() > 1) {
        var odRows = ordSheetDel.getDataRange().getValues();
        for (var od = 1; od < odRows.length; od++) {
          if (odRows[od][0] && odRows[od][0].toString().trim() === payload.invoiceId.toString().trim()) {
            ordSheetDel.deleteRow(od + 1);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5. إضافة أو تحديث منتج بالمخزن
    if (action === "addProduct" || action === "updateProduct") {
      var pSheet = ss.getSheetByName("المنتجات");
      if (!pSheet) pSheet = ss.insertSheet("المنتجات");

      // البحث عن المنتج بالكود القديم إن كان تحديثاً، لمنع تكرار السلعة عند تعديل الباركود
      var searchBarcode = (action === "updateProduct" && payload.oldBarcode)
        ? payload.oldBarcode
        : (payload.oldBarcode || payload.barcode);

      var pRows = pSheet.getDataRange().getValues();
      var foundRow = -1;

      // أولاً: البحث بالباركود القديم أو الحالي
      for (var pr = 1; pr < pRows.length; pr++) {
        if (pRows[pr][0] && pRows[pr][0].toString().trim() === searchBarcode.toString().trim()) {
          foundRow = pr + 1;
          break;
        }
      }

      // ثانياً: إن لم يُعثر عليه وكان هناك اسم، نبحث بالاسم لتحديث الباركود لنفس المنتج بدلاً من تكراره
      if (foundRow === -1 && payload.name) {
        for (var pr2 = 1; pr2 < pRows.length; pr2++) {
          if (pRows[pr2][1] && pRows[pr2][1].toString().trim().toLowerCase() === payload.name.toString().trim().toLowerCase()) {
            foundRow = pr2 + 1;
            break;
          }
        }
      }

      var pRowVals = [
        payload.barcode || searchBarcode,
        payload.name || "",
        Number(payload.qty) || 0,
        Number(payload.cost) || 0,
        Number(payload.price) || 0,
        new Date().toLocaleString("ar-LY")
      ];

      if (foundRow > 0) {
        pSheet.getRange(foundRow, 1, 1, pRowVals.length).setValues([pRowVals]);
      } else {
        pSheet.appendRow(pRowVals);
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6. حذف منتج من المخزن
    if (action === "deleteProduct") {
      var pSheetDel = ss.getSheetByName("المنتجات");
      if (pSheetDel && pSheetDel.getLastRow() > 1) {
        var pDataDel = pSheetDel.getDataRange().getValues();
        for (var pdi = 1; pdi < pDataDel.length; pdi++) {
          if (pDataDel[pdi][0] && pDataDel[pdi][0].toString().trim() === payload.barcode.toString().trim()) {
            pSheetDel.deleteRow(pdi + 1);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 7. تحديث سعر منتج
    if (action === "updatePrice") {
      var pSheet2 = ss.getSheetByName("المنتجات");
      if (pSheet2 && pSheet2.getLastRow() > 1) {
        var pData2 = pSheet2.getDataRange().getValues();
        for (var pr2 = 1; pr2 < pData2.length; pr2++) {
          if (pData2[pr2][0] && pData2[pr2][0].toString().trim() === payload.barcode.toString().trim()) {
            pSheet2.getRange(pr2 + 1, 5).setValue(Number(payload.newPrice));
            pSheet2.getRange(pr2 + 1, 6).setValue(new Date().toLocaleString("ar-LY"));
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 8. توريد وتزويد كمية منتج
    if (action === "restockProduct") {
      var pSheet3 = ss.getSheetByName("المنتجات");
      if (pSheet3 && pSheet3.getLastRow() > 1) {
        var pData3 = pSheet3.getDataRange().getValues();
        for (var pr3 = 1; pr3 < pData3.length; pr3++) {
          if (pData3[pr3][0] && pData3[pr3][0].toString().trim() === payload.barcode.toString().trim()) {
            var curr = Number(pData3[pr3][2]) || 0;
            pSheet3.getRange(pr3 + 1, 3).setValue(curr + Number(payload.addedQty || 0));
            pSheet3.getRange(pr3 + 1, 6).setValue(new Date().toLocaleString("ar-LY"));
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 9. إضافة أو تحديث دين
    if (action === "addOrUpdateDebt") {
      var dSheet = ss.getSheetByName("الديون");
      if (!dSheet) dSheet = ss.insertSheet("الديون");

      var dRows = dSheet.getDataRange().getValues();
      var debtRowIdx = -1;
      var debtId = payload.id;

      for (var dr = 1; dr < dRows.length; dr++) {
        if (dRows[dr][0] && dRows[dr][0].toString().trim() === debtId.toString().trim()) {
          debtRowIdx = dr + 1;
          break;
        }
      }

      var dRowVals = [
        payload.id || ("DEBT-" + Date.now().toString().slice(-5)),
        payload.date || new Date().toLocaleDateString("ar-LY"),
        payload.type || "لي",
        payload.name || "",
        payload.phone || "",
        Number(payload.original) || 0,
        Number(payload.paid) || 0,
        Number(payload.remaining) || 0,
        payload.dueDate || "",
        payload.status || "مفتوح",
        payload.note || "",
        payload.updatedAt || new Date().toLocaleString("ar-LY")
      ];

      if (debtRowIdx > 0) {
        dSheet.getRange(debtRowIdx, 1, 1, dRowVals.length).setValues([dRowVals]);
      } else {
        dSheet.appendRow(dRowVals);
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 10. حذف دين
    if (action === "deleteDebt") {
      var dSheetDel = ss.getSheetByName("الديون");
      if (dSheetDel && dSheetDel.getLastRow() > 1) {
        var dRowsDel = dSheetDel.getDataRange().getValues();
        for (var dri = 1; dri < dRowsDel.length; dri++) {
          if (dRowsDel[dri][0] && dRowsDel[dri][0].toString().trim() === payload.id.toString().trim()) {
            dSheetDel.deleteRow(dri + 1);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }

    // 11. إضافة أو تعديل مستخدم / موظف وتحديد صلاحياته (addUser, updateUser, save_user_permissions)
    if (action === "addUser" || action === "updateUser" || action === "save_user_permissions" || action === "saveUser") {
      var uSheetSave = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      if (!uSheetSave) {
        uSheetSave = ss.insertSheet("Users");
        var uh = [
          "اسم المستخدم الموحد",
          "اسم الموظف / الصفة",
          "كلمة المرور",
          "الصلاحيات الممنوحة",
          "الحالة",
          "تاريخ الإنشاء",
          "آخر تسجيل دخول"
        ];
        uSheetSave.getRange(1, 1, 1, uh.length).setValues([uh]);
        styleRtgHeader(uSheetSave, uh.length, "#c5834e");
      }

      var uTitleSearch = (payload.userTitle || "").toString().trim().toLowerCase();
      var uIdSearch = (payload.id || "").toString().trim();
      var uRowsData = uSheetSave.getDataRange().getValues();
      var targetRow = -1;

      for (var ur = 1; ur < uRowsData.length; ur++) {
        var rTitle = (uRowsData[ur][1] || "").toString().trim().toLowerCase();
        var rowId = "USR-" + ur;
        if ((uTitleSearch && rTitle === uTitleSearch) || (uIdSearch && rowId === uIdSearch)) {
          targetRow = ur + 1;
          break;
        }
      }

      var permsVal = typeof payload.permissions === "string" ? payload.permissions : JSON.stringify(payload.permissions || ["pos"]);
      var nowStr = new Date().toLocaleString("ar-LY");
      var uRowVals = [
        payload.username || "",
        payload.userTitle || "",
        payload.password || "",
        permsVal,
        payload.status || "نشط",
        payload.createdAt || nowStr,
        payload.lastLogin || ""
      ];

      if (targetRow > 0) {
        var origCreated = uSheetSave.getRange(targetRow, 6).getValue();
        if (origCreated) uRowVals[5] = origCreated;
        uSheetSave.getRange(targetRow, 1, 1, uRowVals.length).setValues([uRowVals]);
      } else {
        uSheetSave.appendRow(uRowVals);
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        message: targetRow > 0 ? "تم تحديث بيانات وصلاحيات الموظف بنجاح" : "تمت إضافة الموظف الجديد وتثبيت صلاحياته بنجاح"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 12. حذف موظف نهائياً (deleteUser, delete_user)
    if (action === "deleteUser" || action === "delete_user") {
      var uSheetDel = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      var deleted = false;
      if (uSheetDel && uSheetDel.getLastRow() > 1) {
        var uDelData = uSheetDel.getDataRange().getValues();
        var delTitle = (payload.userTitle || "").toString().trim().toLowerCase();
        var delId = (payload.id || "").toString().trim();
        var delUser = (payload.username || "").toString().trim().toLowerCase();

        for (var udi = 1; udi < uDelData.length; udi++) {
          var rowTit = (uDelData[udi][1] || "").toString().trim().toLowerCase();
          var rowUsr = (uDelData[udi][0] || "").toString().trim().toLowerCase();
          var rId = "USR-" + udi;

          if ((delTitle && rowTit === delTitle) || (delId && rId === delId) || (delUser && delTitle && rowUsr === delUser && rowTit === delTitle)) {
            uSheetDel.deleteRow(udi + 1);
            deleted = true;
            break;
          }
        }
      }

      if (deleted) {
        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "تم حذف الموظف بنجاح" }))
          .setMimeType(ContentService.MimeType.JSON);
      } else {
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: "لم يتم العثور على الموظف المطلوب حذفه في ورقة Users" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    // 13. تسجيل الدخول عبر POST
    if (action === "login" || action === "login_user" || action === "verifyEmployee") {
      var pUser = (payload.username || payload.email || payload.key || "").toString().trim().toLowerCase();
      var pTitle = (payload.userTitle || "").toString().trim().toLowerCase();
      var pPass = (payload.password || "").toString().trim();
      var pUserNorm = pUser.replace(/\s+/g, "");

      var uSheetLogin = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      if (uSheetLogin && uSheetLogin.getLastRow() > 1) {
        var uLRows = uSheetLogin.getDataRange().getValues();
        for (var uli2 = 1; uli2 < uLRows.length; uli2++) {
          var rUser = (uLRows[uli2][0] || "").toString().trim();
          var rTitle2 = (uLRows[uli2][1] || "").toString().trim();
          var rPass = (uLRows[uli2][2] || "").toString().trim();
          var rStatus = (uLRows[uli2][4] || "نشط").toString().trim();

          var rUserNorm = rUser.toLowerCase().replace(/\s+/g, "");
          var rTitleNorm2 = rTitle2.toLowerCase();

          var passOk = (pPass && rPass === pPass);
          var userOk = !pUser ||
            rUser.toLowerCase() === pUser ||
            rUserNorm === pUserNorm ||
            rTitleNorm2 === pUser ||
            (pTitle && rTitleNorm2 === pTitle) ||
            rTitleNorm2.indexOf(pUser) !== -1 ||
            pUser.indexOf(rTitleNorm2) !== -1;

          if (passOk && userOk) {
            if (rStatus === "معلق" || rStatus.indexOf("معلق") !== -1) {
              return ContentService.createTextOutput(JSON.stringify({
                success: false,
                valid: false,
                message: "تم تعليق حساب هذا الموظف مؤقتاً، يرجى مراجعة إدارة المتجر"
              })).setMimeType(ContentService.MimeType.JSON);
            }

            var permRaw = uLRows[uli2][3] ? uLRows[uli2][3].toString() : "[]";
            var parsedPermList = [];
            try {
              parsedPermList = JSON.parse(permRaw);
            } catch (errP) {
              parsedPermList = permRaw.split(",").map(function(s) { return s.trim(); });
            }

            var nowLoginStr = new Date().toLocaleString("ar-LY");
            try { uSheetLogin.getRange(uli2 + 1, 7).setValue(nowLoginStr); } catch (eLog) {}

            return ContentService.createTextOutput(JSON.stringify({
              success: true,
              valid: true,
              role: "employee",
              user: {
                id: "USR-" + uli2,
                username: rUser,
                userTitle: rTitle2,
                permissions: Array.isArray(parsedPermList) && parsedPermList.length > 0 ? parsedPermList : ["pos"],
                status: rStatus,
                lastLogin: nowLoginStr
              },
              permissions: Array.isArray(parsedPermList) && parsedPermList.length > 0 ? parsedPermList : ["pos"],
              userTitle: rTitle2
            })).setMimeType(ContentService.MimeType.JSON);
          }
        }
      }

      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        valid: false,
        message: "بيانات الدخول غير صحيحة"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 14. جلب الموظفين عبر POST
    if (action === "getUsers" || action === "get_users") {
      var uSheetPost = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
      var uPostList = [];
      if (uSheetPost && uSheetPost.getLastRow() > 1) {
        var uPostData = uSheetPost.getDataRange().getValues();
        for (var upi = 1; upi < uPostData.length; upi++) {
          var uPostTitle = (uPostData[upi][1] || "").toString().trim();
          if (uPostTitle) {
            var prP = uPostData[upi][3] ? uPostData[upi][3].toString() : "[]";
            var parsedListP = [];
            try { parsedListP = JSON.parse(prP); } catch (ep) { parsedListP = prP.split(",").map(function(s) { return s.trim(); }); }
            uPostList.push({
              id: "USR-" + upi,
              username: (uPostData[upi][0] || "").toString().trim(),
              userTitle: uPostTitle,
              password: (uPostData[upi][2] || "").toString().trim(),
              permissions: Array.isArray(parsedListP) && parsedListP.length > 0 ? parsedListP : ["pos"],
              status: (uPostData[upi][4] || "نشط").toString().trim(),
              createdAt: uPostData[upi][5] ? uPostData[upi][5].toString() : "",
              lastLogin: uPostData[upi][6] ? uPostData[upi][6].toString() : ""
            });
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true, users: uPostList }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 15. إضافة مصروف جديد في ورقة [المصروفات والإغلاق اليومي] مع منع التكرار
    if (action === "addExpense") {
      var expObj = payload.expense || payload;
      var ecSheet = ensureExpensesClosingSheet_(ss);
      var expId = (expObj.id || ("EXP-" + Date.now())).toString().trim();
      var expTxn = (expObj.transactionId || payload.transactionId || expId).toString().trim();

      var ecRows = ecSheet.getDataRange().getValues();
      for (var ei = 1; ei < ecRows.length; ei++) {
        var rType = (ecRows[ei][0] || "").toString().trim();
        var rId = (ecRows[ei][1] || "").toString().trim();
        var rTxn = (ecRows[ei][2] || "").toString().trim();
        if ((rType === "مصروف" && rId === expId) || (expTxn && rTxn === expTxn)) {
          return ContentService.createTextOutput(JSON.stringify({
            success: true,
            duplicate: true,
            message: "المصروف مسجل مسبقاً"
          })).setMimeType(ContentService.MimeType.JSON);
        }
      }

      var expRow = buildExpenseSheetRow_(expObj, expTxn);
      ecSheet.appendRow(expRow);
      var appendedExpRow = ecSheet.getLastRow();
      try {
        ecSheet.getRange(appendedExpRow, 2, 1, 3).setNumberFormat("@");
      } catch (fmtErr) {}
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        verified: true,
        expenseId: expId,
        message: "تم حفظ المصروف في الورقة السحابية بنجاح"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 16. تعديل مصروف موجود في نفس السجل (تحديث في نفس الصف + حفظ سجل التعديل دون تكرار)
    if (action === "updateExpense") {
      var updExp = payload.expense || payload;
      var ecSheetUpd = ensureExpensesClosingSheet_(ss);
      var updId = (updExp.id || "").toString().trim();
      var updRows = ecSheetUpd.getDataRange().getValues();
      var foundExpRow = -1;

      for (var uiIdx = 1; uiIdx < updRows.length; uiIdx++) {
        if ((updRows[uiIdx][0] || "").toString().trim() === "مصروف" && (updRows[uiIdx][1] || "").toString().trim() === updId) {
          foundExpRow = uiIdx + 1;
          break;
        }
      }

      var updTxn = (updExp.transactionId || payload.transactionId || updId).toString().trim();
      var updRowVals = buildExpenseSheetRow_(updExp, updTxn);

      var writtenExpRow = -1;
      if (foundExpRow > 0) {
        ecSheetUpd.getRange(foundExpRow, 2, 1, 3).setNumberFormat("@");
        ecSheetUpd.getRange(foundExpRow, 1, 1, updRowVals.length).setValues([updRowVals]);
        writtenExpRow = foundExpRow;
      } else {
        ecSheetUpd.appendRow(updRowVals);
        writtenExpRow = ecSheetUpd.getLastRow();
        try {
          ecSheetUpd.getRange(writtenExpRow, 2, 1, 3).setNumberFormat("@");
        } catch (fmtErr2) {}
      }
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        verified: true,
        expenseId: updId,
        message: "تم تحديث المصروف وسجل التعديل بنجاح"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 17. إغلاق اليوم وحفظ التقرير اليومي المستقل لكل حساب في ورقة [المصروفات والإغلاق اليومي]
    if (action === "closeDay") {
      var closingObj = payload.closing || payload;
      var closeRes = saveDailyClosingRecord_(ss, closingObj, payload.transactionId);
      return ContentService.createTextOutput(JSON.stringify(closeRes))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 18. إعادة فتح يوم مغلق (صلاحية المالك فقط مع تسجيل السبب - مستقل لكل حساب)
    if (action === "reopenDay") {
      var targetDate = normalizeSheetDateYMD_(payload.date || "");
      var targetClosingId = (payload.closingId || payload.id || "").toString().trim();
      var targetAccount = (payload.targetAccount || "").toString().trim().toLowerCase();
      var targetName = (payload.targetName || "").toString().trim().toLowerCase();
      var ecSheetReopen = ensureExpensesClosingSheet_(ss);
      var rRows = ecSheetReopen.getDataRange().getValues();
      var reopenLogEntry = {
        at: new Date().toLocaleString("ar-LY"),
        byName: payload.byName || "المالك",
        byAccount: payload.byAccount || "",
        action: "إعادة فتح اليوم",
        reason: payload.reason || "طلب المالك"
      };
      var reopenedCount = 0;

      for (var ri = 1; ri < rRows.length; ri++) {
        var rTypeChk = (rRows[ri][0] || "").toString().trim();
        if (rTypeChk !== "إغلاق يوم") continue;

        var rIdChk = (rRows[ri][1] || "").toString().trim();
        var rDateNorm = normalizeSheetDateYMD_(rRows[ri][3]);
        var rNameChk = (rRows[ri][5] || "").toString().trim().toLowerCase();
        var rAccChk = (rRows[ri][6] || "").toString().trim().toLowerCase();

        var matchesClosing = targetClosingId
          ? (rIdChk === targetClosingId)
          : (rDateNorm === targetDate &&
             (!targetAccount || rAccChk === targetAccount) &&
             (!targetName || rNameChk === targetName));

        if (matchesClosing) {
          var existingJsonStr = (rRows[ri][20] || "").toString().trim();
          var parsedClosing = null;
          try { parsedClosing = existingJsonStr ? JSON.parse(existingJsonStr) : null; } catch (eJson) {}
          if (parsedClosing) {
            parsedClosing.status = "مفتوح";
            parsedClosing.overrideLogs = Array.isArray(parsedClosing.overrideLogs) ? parsedClosing.overrideLogs : [];
            parsedClosing.overrideLogs.push(reopenLogEntry);
            var updatedRow = buildClosingSheetRow_(parsedClosing, payload.transactionId || parsedClosing.transactionId || ("REOPEN-" + rDateNorm));
            ecSheetReopen.getRange(ri + 1, 2, 1, 3).setNumberFormat("@");
            ecSheetReopen.getRange(ri + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
          } else {
            ecSheetReopen.getRange(ri + 1, 20).setValue("مفتوح");
            var prevAudit = (rRows[ri][11] || "").toString();
            ecSheetReopen.getRange(ri + 1, 12).setValue((prevAudit ? prevAudit + " | " : "") + "إعادة فتح: " + reopenLogEntry.reason);
          }
          reopenedCount++;
          if (targetClosingId) break;
        }
      }
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        verified: true,
        reopenedCount: reopenedCount,
        message: "تم إعادة فتح اليوم وتوثيق السبب بنجاح"
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ success: true, info: "Unhandled action" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function respondOutput(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + "(" + json + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * دالة مساعدة لتطبيق ثيم وألوان وهوية منظومة RTG على صف العناوين
 * اللون الأساسي: #c5834e (البرونزي النحاسي الفاخر لمنظومة RTG)
 */
function styleRtgHeader(sheet, colCount, bgColor) {
  var bg = bgColor || "#c5834e";
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange
    .setBackground(bg)
    .setFontColor("#ffffff")
    .setFontSize(11)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  
  sheet.setRowHeight(1, 38);
  sheet.setFrozenRows(1);
  sheet.setRightToLeft(true);

  try {
    headerRange.setBorder(true, true, true, true, true, true, "#8a4f21", SpreadsheetApp.BorderStyle.SOLID);
  } catch (e) {}

  try {
    if (!sheet.getFilter()) {
      headerRange.createFilter();
    }
  } catch (e) {}
}

/**
 * ====================================================================
 * دالة التهيئة التلقائية للمتجر (setupStoreSheets)
 * تنشئ الأوراق الأربعة وتطبق ألوان وهوية منظومة RTG بنقرة واحدة:
 * 1. [المنتجات]
 * 2. [الفواتير]
 * 3. [الديون]
 * 4. [Users] (المستخدمين والصلاحيات)
 * ====================================================================
 */
function setupStoreSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. ورقة المنتجات (Products) — ثيم نحاسي برونزي #c5834e
  var prodSheet = ss.getSheetByName("المنتجات");
  if (!prodSheet) prodSheet = ss.insertSheet("المنتجات");
  prodSheet.setTabColor("#c5834e");
  var prodHeaders = [
    "الباركود",
    "اسم المنتج",
    "الكمية",
    "سعر التكلفة",
    "سعر البيع",
    "تاريخ التحديث"
  ];
  prodSheet.getRange(1, 1, 1, prodHeaders.length).setValues([prodHeaders]);
  styleRtgHeader(prodSheet, prodHeaders.length, "#c5834e");
  prodSheet.setColumnWidth(1, 150);
  prodSheet.setColumnWidth(2, 240);
  prodSheet.setColumnWidth(3, 100);
  prodSheet.setColumnWidth(4, 120);
  prodSheet.setColumnWidth(5, 120);
  prodSheet.setColumnWidth(6, 170);

  // 2. ورقة الفواتير (Orders) — ثيم كحلي داكن فاخر #1e293b
  var ordSheet = ss.getSheetByName("الفواتير");
  if (!ordSheet) ordSheet = ss.insertSheet("الفواتير");
  ordSheet.setTabColor("#1e293b");
  var ordHeaders = [
    "رقم الفاتورة",
    "التاريخ والوقت",
    "تفاصيل المنتجات",
    "إجمالي المبيعات",
    "صافي الأرباح",
    "طريقة الدفع",
    "التوصيل",
    "الخصم",
    "الحالة",
    "اسم الزبون",
    "رقم الهاتف",
    "هاتف احتياطي",
    "المنطقة / العنوان",
    "اسم الكاشير/الموظف"
  ];
  ordSheet.getRange(1, 1, 1, ordHeaders.length).setValues([ordHeaders]);
  styleRtgHeader(ordSheet, ordHeaders.length, "#1e293b");
  ordSheet.setColumnWidth(1, 140);
  ordSheet.setColumnWidth(2, 170);
  ordSheet.setColumnWidth(3, 280);
  ordSheet.setColumnWidth(4, 130);
  ordSheet.setColumnWidth(5, 130);
  ordSheet.setColumnWidth(6, 110);
  ordSheet.setColumnWidth(7, 90);
  ordSheet.setColumnWidth(8, 90);
  ordSheet.setColumnWidth(9, 120);
  ordSheet.setColumnWidth(10, 160);
  ordSheet.setColumnWidth(11, 140);
  ordSheet.setColumnWidth(12, 140);
  ordSheet.setColumnWidth(13, 190);
  ordSheet.setColumnWidth(14, 160);

  // 3. ورقة الديون (Debts) — ثيم نحاسي داكن #a6632f
  var debtSheet = ss.getSheetByName("الديون");
  if (!debtSheet) debtSheet = ss.insertSheet("الديون");
  debtSheet.setTabColor("#a6632f");
  var debtHeaders = [
    "رقم الدين",
    "التاريخ",
    "النوع",
    "الاسم",
    "الهاتف",
    "المبلغ الأصلي",
    "المدفوع",
    "المتبقي",
    "تاريخ الاستحقاق",
    "الحالة",
    "ملاحظات",
    "آخر تحديث"
  ];
  debtSheet.getRange(1, 1, 1, debtHeaders.length).setValues([debtHeaders]);
  styleRtgHeader(debtSheet, debtHeaders.length, "#a6632f");
  debtSheet.setColumnWidth(1, 130);
  debtSheet.setColumnWidth(2, 130);
  debtSheet.setColumnWidth(3, 90);
  debtSheet.setColumnWidth(4, 170);
  debtSheet.setColumnWidth(5, 140);
  debtSheet.setColumnWidth(6, 120);
  debtSheet.setColumnWidth(7, 120);
  debtSheet.setColumnWidth(8, 120);
  debtSheet.setColumnWidth(9, 140);
  debtSheet.setColumnWidth(10, 110);
  debtSheet.setColumnWidth(11, 220);
  debtSheet.setColumnWidth(12, 170);

  // 4. ورقة المستخدمين والصلاحيات (Users) — ثيم برونزي ملكي #c5834e
  var usersSheet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
  if (!usersSheet) usersSheet = ss.insertSheet("Users");
  usersSheet.setTabColor("#c5834e");
  var userHeaders = [
    "اسم المستخدم الموحد",
    "اسم الموظف / الصفة",
    "كلمة المرور",
    "الصلاحيات الممنوحة",
    "الحالة",
    "تاريخ الإنشاء",
    "آخر تسجيل دخول"
  ];
  usersSheet.getRange(1, 1, 1, userHeaders.length).setValues([userHeaders]);
  styleRtgHeader(usersSheet, userHeaders.length, "#c5834e");
  usersSheet.setColumnWidth(1, 170);
  usersSheet.setColumnWidth(2, 190);
  usersSheet.setColumnWidth(3, 140);
  usersSheet.setColumnWidth(4, 260);
  usersSheet.setColumnWidth(5, 110);
  usersSheet.setColumnWidth(6, 160);
  usersSheet.setColumnWidth(7, 160);

  // 5. ورقة [المصروفات والإغلاق اليومي] الموحدة — ثيم برونزي كحلي #8c491e
  ensureExpensesClosingSheet_(ss);

  // حذف الورقة الفارغة الافتراضية "ورقة 1" أو "Sheet1" لتنظيم الملف
  var defaultNames = ["ورقة 1", "ورقة1", "Sheet1", "Sheet 1"];
  for (var i = 0; i < defaultNames.length; i++) {
    var defSh = ss.getSheetByName(defaultNames[i]);
    if (defSh && ss.getSheets().length > 5 && defSh.getLastRow() <= 1 && defSh.getLastColumn() <= 1) {
      try { ss.deleteSheet(defSh); } catch (e) {}
    }
  }

  // حفظ كافة التغييرات وإظهار إشعار التأكيد
  SpreadsheetApp.flush();

  try {
    var ui = SpreadsheetApp.getUi();
    var alertLines = [
      "✓ تم إنشاء وتنسيق الأوراق الخمس بألوان وهوية منظومة RTG الرسمية (#c5834e):",
      "",
      "1. [المنتجات] — الباركود، الأسعار، المخزن والكميات (لون برونزي)",
      "2. [الفواتير] — سجل المبيعات والزبائن وحساب الأرباح (لون كحلي داكن)",
      "3. [الديون] — سجل الديون والمعاملات والمدفوعات (لون نحاسي داكن)",
      "4. [Users] — حسابات الموظفين وكلمات المرور والصلاحيات (لون برونزي)",
      "5. [المصروفات والإغلاق اليومي] — سجل المصروفات اليومية، سجل التعديلات، وتقارير الإغلاق اليومي (لون برونزي داكن)",
      "",
      "📌 الخطوة الأخيرة للنشر والربط بالمنظومة:",
      "1. اضغط على زر [نشر (Deploy)] في أعلى الشاشة -> [نشر جديد (New deployment)].",
      "2. اختر نوع [تطبيق ويب (Web app)].",
      "3. اضغط على (Who has access / من يملك الوصول) واختر: [أي شخص (Anyone)].",
      "4. اضغط Deploy وانسخ الرابط الناتج وضعه في خانة رابط الخادم في لوحة تحكم RTG."
    ];
    ui.alert(
      "🌟 تم إعداد متجر RTG وتطبيق الهوية بنجاح 🌟",
      alertLines.join("\n"),
      ui.ButtonSet.OK
    );
  } catch (e) {
    ss.toast("✓ تم تهيئة صفحات وتنسيق متجر RTG بنجاح!", "منظومة RTG", 6);
  }
}

/**
 * دوال مساعدة لورقة [المصروفات والإغلاق اليومي] الموحدة ومنع تكرار العمليات
 */
function ensureExpensesClosingSheet_(ss) {
  var sheet = ss.getSheetByName("المصروفات والإغلاق اليومي");
  var headers = [
    "نوع السجل",
    "معرف السجل",
    "معرف العملية",
    "التاريخ",
    "الوقت الكامل",
    "اسم المستخدم",
    "الحساب",
    "الدور",
    "التصنيف",
    "قيمة المصروف",
    "ملاحظة / سبب الصرف",
    "سجل التعديلات والسبب",
    "إجمالي المبيعات",
    "صافي المبيعات",
    "صافي أرباح المبيعات",
    "عدد الفواتير",
    "المرتجعات",
    "إجمالي المصروفات",
    "صافي النتيجة النهائية",
    "حالة اليوم",
    "البيانات المرجعية"
  ];
  if (!sheet) {
    sheet = ss.insertSheet("المصروفات والإغلاق اليومي");
    sheet.setTabColor("#8c491e");
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleRtgHeader(sheet, headers.length, "#8c491e");
    sheet.setColumnWidth(1, 100);
    sheet.setColumnWidth(2, 160);
    sheet.setColumnWidth(3, 170);
    sheet.setColumnWidth(4, 115);
    sheet.setColumnWidth(5, 160);
    sheet.setColumnWidth(6, 140);
    sheet.setColumnWidth(7, 130);
    sheet.setColumnWidth(8, 90);
    sheet.setColumnWidth(9, 130);
    sheet.setColumnWidth(10, 120);
    sheet.setColumnWidth(11, 280);
    sheet.setColumnWidth(12, 260);
    sheet.setColumnWidth(20, 100);
    sheet.setColumnWidth(21, 160);
  } else {
    if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleRtgHeader(sheet, headers.length, "#8c491e");
    }
  }
  try {
    sheet.getRange(2, 2, Math.max(1, sheet.getMaxRows() - 1), 3).setNumberFormat("@");
  } catch (eFmt) {}
  return sheet;
}

function normalizeSheetDateYMD_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    try {
      return Utilities.formatDate(val, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || "GMT+2", "yyyy-MM-dd");
    } catch (eD) {
      var yy = val.getFullYear();
      var mm = ("0" + (val.getMonth() + 1)).slice(-2);
      var dd = ("0" + val.getDate()).slice(-2);
      return yy + "-" + mm + "-" + dd;
    }
  }
  var s = val.toString()
    .replace(/[\u0660-\u0669]/g, function(d) { return String(d.charCodeAt(0) - 1632); })
    .replace(/[\u06f0-\u06f9]/g, function(d) { return String(d.charCodeAt(0) - 1776); })
    .replace(/[\u200E\u200F\u061C\uFEFF]/g, "")
    .trim();
  var mYMD = s.match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  if (mYMD) {
    return mYMD[1] + "-" + ("0" + mYMD[2]).slice(-2) + "-" + ("0" + mYMD[3]).slice(-2);
  }
  var mDMY = s.match(/(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/);
  if (mDMY) {
    return mDMY[3] + "-" + ("0" + mDMY[2]).slice(-2) + "-" + ("0" + mDMY[1]).slice(-2);
  }
  var dParsed = new Date(s);
  if (!isNaN(dParsed.getTime())) {
    try {
      return Utilities.formatDate(dParsed, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || "GMT+2", "yyyy-MM-dd");
    } catch (eD2) {}
  }
  return s;
}

function buildClosingUserKey_(obj) {
  var role = (obj && obj.closedByRole ? obj.closedByRole : "admin").toString().trim().toLowerCase();
  var acc = (obj && obj.closedByAccount ? obj.closedByAccount : "").toString().trim().toLowerCase();
  var name = (obj && obj.closedByName ? obj.closedByName : "").toString().trim().toLowerCase();
  return role + "::" + acc + "::" + name;
}

function saveDailyClosingRecord_(ss, closingObj, fallbackTxnId) {
  var ecSheetClose = ensureExpensesClosingSheet_(ss);
  var closeDate = normalizeSheetDateYMD_(closingObj.date || "");
  if (!closeDate) {
    var nowD = new Date();
    closeDate = normalizeSheetDateYMD_(nowD);
  }
  closingObj.date = closeDate;

  var closeRole = (closingObj.closedByRole || "admin").toString().trim().toLowerCase();
  var closeAcc = (closingObj.closedByAccount || "").toString().trim().toLowerCase();
  var closeName = (closingObj.closedByName || "").toString().trim().toLowerCase();
  var safeSlug = (closeAcc || closeName || "user").replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, "_");
  var closeId = (closingObj.id || ("CLOSE-" + closeDate + "__" + closeRole + "__" + safeSlug)).toString().trim();
  closingObj.id = closeId;

  // عندما يغلق الموظف يومه تُرسل الأرباح كصفر لحماية الخصوصية، لذا يحسب الخادم صافي الربح الحقيقي من ورقة الفواتير للمالك
  if (closeRole === "employee" && (Number(closingObj.salesNetProfit) || 0) === 0) {
    try {
      var ordSheetCalc = ss.getSheetByName("الفواتير");
      if (ordSheetCalc && ordSheetCalc.getLastRow() > 1) {
        var oRowsCalc = ordSheetCalc.getDataRange().getValues();
        var empProfitSum = 0;
        for (var oi = 1; oi < oRowsCalc.length; oi++) {
          var oDateYMD = normalizeSheetDateYMD_(oRowsCalc[oi][1]);
          if (oDateYMD !== closeDate) continue;
          var oStatus = (oRowsCalc[oi][8] || "").toString().trim();
          if (oStatus === "راجع" || oStatus === "مرتجع" || oStatus.indexOf("رجع") !== -1) continue;
          var oCashier = (oRowsCalc[oi][13] || "").toString().trim();
          if (isRecordForEmployee_(oCashier, closeName, closeAcc)) {
            empProfitSum += Number(oRowsCalc[oi][4]) || 0;
          }
        }
        closingObj.salesNetProfit = empProfitSum;
        closingObj.netFinancialResult = empProfitSum - (Number(closingObj.totalExpenses) || 0);
      }
    } catch (calcErr) {}
  }

  var closeTxn = (closingObj.transactionId || fallbackTxnId || ("CLS-" + closeDate + "-" + safeSlug)).toString().trim();
  closingObj.transactionId = closeTxn;

  var closeRows = ecSheetClose.getDataRange().getValues();
  var foundCloseRow = -1;
  var targetUserKey = buildClosingUserKey_(closingObj);

  for (var ci = 1; ci < closeRows.length; ci++) {
    var cType = (closeRows[ci][0] || "").toString().trim();
    if (cType !== "إغلاق يوم") continue;

    var cId = (closeRows[ci][1] || "").toString().trim();
    var cTxn = (closeRows[ci][2] || "").toString().trim();
    var cDate = normalizeSheetDateYMD_(closeRows[ci][3]);
    var rowRole = (closeRows[ci][7] || "").toString().trim() === "مالك" ? "admin" : "employee";
    var rowAcc = (closeRows[ci][6] || "").toString().trim().toLowerCase();
    var rowName = (closeRows[ci][5] || "").toString().trim().toLowerCase();
    var rowUserKey = rowRole + "::" + rowAcc + "::" + rowName;

    if (
      (closeId && cId === closeId) ||
      (closeTxn && cTxn && cTxn === closeTxn) ||
      (closeDate && cDate === closeDate && rowUserKey === targetUserKey)
    ) {
      foundCloseRow = ci + 1;
      break;
    }
  }

  var closeRowVals = buildClosingSheetRow_(closingObj, closeTxn);
  var writtenRow = -1;
  if (foundCloseRow > 0) {
    ecSheetClose.getRange(foundCloseRow, 2, 1, 3).setNumberFormat("@");
    ecSheetClose.getRange(foundCloseRow, 1, 1, closeRowVals.length).setValues([closeRowVals]);
    writtenRow = foundCloseRow;
  } else {
    ecSheetClose.appendRow(closeRowVals);
    writtenRow = ecSheetClose.getLastRow();
    try {
      ecSheetClose.getRange(writtenRow, 2, 1, 3).setNumberFormat("@");
    } catch (fmtErrC) {}
  }

  SpreadsheetApp.flush();

  return {
    success: true,
    verified: true,
    closingId: closeId,
    transactionId: closeTxn,
    date: closeDate,
    row: writtenRow,
    message: "تم إغلاق اليوم وحفظ التقرير في السحابة بنجاح"
  };
}

function isRecordForEmployee_(cashierName, reqUserTitle, reqUsername) {
  var c = (cashierName || "").toString().trim().toLowerCase();
  if (!c) return false;
  if (c.indexOf("المالك") !== -1 || c.indexOf("المدير العام") !== -1 || c.indexOf("مدير المتجر") !== -1) {
    return false;
  }
  if (reqUserTitle && (c === reqUserTitle || c.indexOf(reqUserTitle) !== -1 || reqUserTitle.indexOf(c) !== -1)) {
    return true;
  }
  if (reqUsername && (c === reqUsername || c.indexOf(reqUsername) !== -1)) {
    return true;
  }
  return false;
}

function isExpenseBelongsToEmployee_(exp, reqUserTitle, reqUsername) {
  if (!exp) return false;
  if (exp.recordedByRole === "admin") return false;
  var eAcc = (exp.recordedByAccount || "").toString().trim().toLowerCase();
  var eName = (exp.recordedByName || "").toString().trim().toLowerCase();
  if (reqUserTitle && (eName === reqUserTitle || eName.indexOf(reqUserTitle) !== -1 || reqUserTitle.indexOf(eName) !== -1)) {
    return true;
  }
  if (reqUsername && eAcc === reqUsername) {
    return true;
  }
  return false;
}

function isClosingBelongsToEmployee_(cls, reqUserTitle, reqUsername) {
  if (!cls) return false;
  if (cls.closedByRole === "admin") return false;
  var cAcc = (cls.closedByAccount || "").toString().trim().toLowerCase();
  var cName = (cls.closedByName || "").toString().trim().toLowerCase();
  if (reqUserTitle && (cName === reqUserTitle || cName.indexOf(reqUserTitle) !== -1 || reqUserTitle.indexOf(cName) !== -1)) {
    return true;
  }
  if (reqUsername && cAcc === reqUsername) {
    return true;
  }
  return false;
}

function sanitizeClosingForEmployee_(cls) {
  return {
    id: cls.id,
    transactionId: cls.transactionId,
    date: cls.date,
    closedAt: cls.closedAt,
    closedByName: cls.closedByName,
    closedByAccount: cls.closedByAccount,
    closedByRole: cls.closedByRole,
    status: cls.status,
    grossSales: Number(cls.grossSales) || 0,
    netSales: Number(cls.netSales) || 0,
    salesNetProfit: 0,
    invoicesCount: Number(cls.invoicesCount) || 0,
    returnsCount: Number(cls.returnsCount) || 0,
    returnsTotal: Number(cls.returnsTotal) || 0,
    totalExpenses: Number(cls.totalExpenses) || 0,
    netFinancialResult: 0,
    expensesSnapshot: Array.isArray(cls.expensesSnapshot) ? cls.expensesSnapshot : [],
    overrideLogs: Array.isArray(cls.overrideLogs) ? cls.overrideLogs : []
  };
}

function buildExpenseSheetRow_(exp, txnId) {
  var edits = Array.isArray(exp.editHistory) ? exp.editHistory : [];
  var auditText = edits.map(function(ed) {
    return "[" + (ed.editedAt || "") + " - " + (ed.editedByName || "") + ": من " + ed.previousAmount + " إلى " + ed.newAmount + (ed.overrideReason ? " | سبب: " + ed.overrideReason : "") + "]";
  }).join(" ، ");

  return [
    "مصروف",
    exp.id || ("EXP-" + Date.now()),
    txnId || exp.transactionId || exp.id || "",
    normalizeSheetDateYMD_(exp.date || ""),
    exp.timestamp || new Date().toLocaleString("ar-LY"),
    exp.recordedByName || "",
    exp.recordedByAccount || "",
    exp.recordedByRole === "admin" ? "مالك" : "موظف",
    exp.category || "أخرى",
    Number(exp.amount) || 0,
    exp.note || "",
    auditText || "لا توجد تعديلات",
    "",
    "",
    "",
    "",
    "",
    Number(exp.amount) || 0,
    "",
    exp.recordedDuringClose ? "مسجل أثناء الإغلاق" : "مسجل يومياً",
    JSON.stringify(exp)
  ];
}

function buildClosingSheetRow_(closing, txnId) {
  var overrides = Array.isArray(closing.overrideLogs) ? closing.overrideLogs : [];
  var overrideText = overrides.map(function(ov) {
    return "[" + (ov.at || "") + " - " + (ov.byName || "") + ": " + (ov.action || "") + " (" + (ov.reason || "") + ")]";
  }).join(" ، ");

  var snap = Array.isArray(closing.expensesSnapshot) ? closing.expensesSnapshot : [];
  var snapSummary = snap.length > 0
    ? " | تفاصيل المصروفات: " + snap.map(function(s) {
        return (s.category || "مصروف") + " (" + (Number(s.amount) || 0).toFixed(2) + " د.ل" + (s.note ? " - " + s.note : "") + ")";
      }).join(" ؛ ")
    : " | لا توجد مصروفات";

  var cleanDate = normalizeSheetDateYMD_(closing.date || "");

  return [
    "إغلاق يوم",
    closing.id || ("CLOSE-" + (cleanDate || Date.now())),
    txnId || closing.transactionId || closing.id || "",
    cleanDate,
    closing.closedAt || new Date().toLocaleString("ar-LY"),
    closing.closedByName || "",
    closing.closedByAccount || "",
    closing.closedByRole === "admin" ? "مالك" : "موظف",
    "إغلاق نهاية اليوم",
    Number(closing.totalExpenses) || 0,
    "تقرير إغلاق اليوم المعتمد (" + (closing.closedByRole === "admin" ? "المالك" : "موظف") + ")" + snapSummary,
    overrideText || "إغلاق اعتيادي",
    Number(closing.grossSales) || 0,
    Number(closing.netSales) || 0,
    Number(closing.salesNetProfit) || 0,
    Number(closing.invoicesCount) || 0,
    Number(closing.returnsTotal) || 0,
    Number(closing.totalExpenses) || 0,
    Number(closing.netFinancialResult) || 0,
    closing.status || "مغلق",
    JSON.stringify(closing)
  ];
}

function readExpensesAndClosingsSheet_(ss) {
  var expenses = [];
  var dailyClosings = [];
  var sheet = ss.getSheetByName("المصروفات والإغلاق اليومي");
  if (!sheet || sheet.getLastRow() <= 1) {
    return { expenses: expenses, dailyClosings: dailyClosings };
  }

  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var rType = (rows[i][0] || "").toString().trim();
    var jsonRaw = (rows[i][20] || "").toString().trim();
    var normDate = normalizeSheetDateYMD_(rows[i][3]);
    if (rType === "مصروف") {
      if (jsonRaw) {
        try {
          var parsedExp = JSON.parse(jsonRaw);
          if (normDate && !parsedExp.date) parsedExp.date = normDate;
          expenses.push(parsedExp);
          continue;
        } catch (e1) {}
      }
      expenses.push({
        id: (rows[i][1] || ("EXP-" + i)).toString(),
        transactionId: (rows[i][2] || "").toString(),
        date: normDate,
        timestamp: (rows[i][4] || "").toString(),
        recordedByName: (rows[i][5] || "").toString(),
        recordedByAccount: (rows[i][6] || "").toString(),
        recordedByRole: (rows[i][7] || "").toString() === "مالك" ? "admin" : "employee",
        category: (rows[i][8] || "أخرى").toString(),
        amount: Number(rows[i][9]) || 0,
        note: (rows[i][10] || "").toString(),
        editHistory: []
      });
    } else if (rType === "إغلاق يوم") {
      if (jsonRaw) {
        try {
          var parsedCls = JSON.parse(jsonRaw);
          if (normDate) parsedCls.date = normDate;
          dailyClosings.push(parsedCls);
          continue;
        } catch (e2) {}
      }
      dailyClosings.push({
        id: (rows[i][1] || ("CLOSE-" + i)).toString(),
        transactionId: (rows[i][2] || "").toString(),
        date: normDate,
        closedAt: (rows[i][4] || "").toString(),
        closedByName: (rows[i][5] || "").toString(),
        closedByAccount: (rows[i][6] || "").toString(),
        closedByRole: (rows[i][7] || "").toString() === "مالك" ? "admin" : "employee",
        grossSales: Number(rows[i][12]) || 0,
        netSales: Number(rows[i][13]) || 0,
        salesNetProfit: Number(rows[i][14]) || 0,
        invoicesCount: Number(rows[i][15]) || 0,
        returnsCount: 0,
        returnsTotal: Number(rows[i][16]) || 0,
        totalExpenses: Number(rows[i][17]) || 0,
        netFinancialResult: Number(rows[i][18]) || 0,
        status: (rows[i][19] || "مغلق").toString(),
        expensesSnapshot: [],
        overrideLogs: []
      });
    }
  }
  return { expenses: expenses, dailyClosings: dailyClosings };
}

function isTransactionRecorded_(ss, txnId, invId) {
  if (!txnId && !invId) return false;
  var ordSheet = ss.getSheetByName("الفواتير");
  if (ordSheet && ordSheet.getLastRow() > 1) {
    var oData = ordSheet.getDataRange().getValues();
    for (var i = 1; i < oData.length; i++) {
      var rInv = (oData[i][0] || "").toString().trim();
      var rTxn = (oData[i][14] || "").toString().trim();
      if ((invId && rInv === invId) || (txnId && rTxn === txnId)) {
        return true;
      }
    }
  }
  var ecSheet = ss.getSheetByName("المصروفات والإغلاق اليومي");
  if (ecSheet && ecSheet.getLastRow() > 1) {
    var ecData = ecSheet.getDataRange().getValues();
    for (var j = 1; j < ecData.length; j++) {
      var rId = (ecData[j][1] || "").toString().trim();
      var eTxn = (ecData[j][2] || "").toString().trim();
      if ((txnId && eTxn === txnId) || (invId && (rId === invId || rId.indexOf(invId) !== -1))) {
        return true;
      }
    }
  }
  return false;
}

/**
 * فحص حالة وتوفر أوراق العمل وإحصائيات المتجر
 */
function checkStoreStatus() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var prodSheet = ss.getSheetByName("المنتجات");
  var ordSheet = ss.getSheetByName("الفواتير");
  var debtSheet = ss.getSheetByName("الديون");
  var userSheet = ss.getSheetByName("Users") || ss.getSheetByName("المستخدمين والصلاحيات");
  var expCloseSheet = ss.getSheetByName("المصروفات والإغلاق اليومي");

  var pCount = prodSheet ? Math.max(0, prodSheet.getLastRow() - 1) : "ورقة غير موجودة";
  var oCount = ordSheet ? Math.max(0, ordSheet.getLastRow() - 1) : "ورقة غير موجودة";
  var dCount = debtSheet ? Math.max(0, debtSheet.getLastRow() - 1) : "ورقة غير موجودة";
  var uCount = userSheet ? Math.max(0, userSheet.getLastRow() - 1) : "ورقة غير موجودة";
  var ecCount = expCloseSheet ? Math.max(0, expCloseSheet.getLastRow() - 1) : "ورقة غير مهيأة بعد";

  var msgLines = [
    "📊 إحصائيات وجاهزية بيانات المتجر:",
    "",
    "• عدد المنتجات: " + pCount,
    "• عدد الفواتير: " + oCount,
    "• قيود الديون: " + dCount,
    "• حسابات الموظفين: " + uCount,
    "• المصروفات والإغلاق اليومي: " + ecCount,
    "",
    "الهوية البصرية وألوان RTG: مطبقة بنجاح ✓",
    "حماية منع تكرار الفواتير: مفعلة ✓",
    "استقلال الإغلاق اليومي وعزل الصلاحيات (V3.6): مفعل ✓"
  ];
  var msg = msgLines.join("\n");

  try {
    SpreadsheetApp.getUi().alert("📊 فحص جاهزية المتجر", msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    ss.toast(msg, "منظومة RTG", 6);
  }
}

/**
 * معلومات النظام والمطور
 */
function showAboutRtg() {
  var infoLines = [
    "✨ منظومة RTG-SYSTEM المتطورة ✨",
    "",
    "محرك المتجر السحابي V3.6 (Google Sheets Cloud Engine)",
    "إدارة المبيعات، المخزون، الفواتير، الديون، المصروفات والإغلاق اليومي المستقل، وعزل الصلاحيات (RBAC)",
    "الهوية البصرية: ثيم RTG البرونزي الرسمي (#c5834e)",
    "",
    "جميع الحقوق محفوظة لمنظومة RTG SYSTEM"
  ];
  var info = infoLines.join("\n");
  try {
    SpreadsheetApp.getUi().alert("ℹ️ عن منظومة RTG", info, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    SpreadsheetApp.getActiveSpreadsheet().toast(info, "منظومة RTG", 6);
  }
}
