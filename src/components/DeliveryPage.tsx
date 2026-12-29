import React, { useEffect, useRef, useState } from "react";
import { Order, DarbDeliveryRecord, DarbPaymentBy, DarbServicePackage, DarbShipmentInput } from "../types";
import {
  cloudCreateDarbShipment,
  cloudGetDarbDeliveries,
  cloudGetDarbServices,
  cloudLinkDarbReference,
  cloudTrackDarbShipment,
} from "../services/cloudService";

interface DeliveryPageProps {
  apiUrl: string;
  orders: Order[];
  onRefreshOrders: () => Promise<void> | void;
  showToast: (message: string, type?: "success" | "error" | "info") => void;
}

const inputClass = "w-full min-h-10 px-3 py-2 text-sm bg-white dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-slate-900 dark:text-white rounded-xl outline-none focus:border-[#c5834e]";
const paymentLabels: Record<DarbPaymentBy, string> = {
  receiver: "المستلم",
  sender: "المرسل",
  sales: "المبيعات",
};

export const DeliveryPage: React.FC<DeliveryPageProps> = ({ apiUrl, orders, onRefreshOrders, showToast }) => {
  const [deliveries, setDeliveries] = useState<DarbDeliveryRecord[]>([]);
  const [services, setServices] = useState<DarbServicePackage[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [serviceError, setServiceError] = useState("");
  const [invoiceId, setInvoiceId] = useState("");
  const [recipientName, setRecipientName] = useState("");
  const [phone, setPhone] = useState("");
  const [city, setCity] = useState("");
  const [area, setArea] = useState("");
  const [address, setAddress] = useState("");
  const [serviceId, setServiceId] = useState("");
  const [paymentBy, setPaymentBy] = useState<DarbPaymentBy>("receiver");
  const [notes, setNotes] = useState("");
  const [directProduct, setDirectProduct] = useState("");
  const [directQuantity, setDirectQuantity] = useState("1");
  const [directAmount, setDirectAmount] = useState("");
  const [referenceInputs, setReferenceInputs] = useState<Record<string, string>>({});
  const [timelineById, setTimelineById] = useState<Record<string, Array<Record<string, unknown>>>>({});

  const refresh = async () => {
    if (!apiUrl) return;
    setIsLoading(true);
    try {
      const result = await cloudGetDarbDeliveries(apiUrl);
      if (result?.success) setDeliveries(result.deliveries || []);
      else showToast(result?.message || "تعذر تحميل طلبيات التوصيل", "error");
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    let active = true;
    if (!apiUrl) return;
    cloudGetDarbServices(apiUrl).then((result) => {
      if (!active) return;
      const available = (result?.services || []).filter((service) => !service.isDisabled);
      setServices(available);
      setServiceError(result?.success ? "" : result?.message || "تعذر جلب باقات درب السبيل");
      if (!serviceId) setServiceId((available.find((service) => service.isPrimary) || available[0])?._id || "");
    }).catch(() => active && setServiceError("تعذر الاتصال بخادم درب السبيل"));
    void refresh();
    return () => { active = false; };
  }, [apiUrl]);

  useEffect(() => {
    const order = orders.find((item) => item.id === invoiceId);
    if (!order) return;
    setRecipientName(order.deliveryDetails?.recipientName || order.cName || "");
    setPhone(order.deliveryDetails?.phone || (order.cPhone === "غير محدد" ? "" : order.cPhone) || "");
    setCity(order.deliveryDetails?.city || "");
    setArea(order.deliveryDetails?.area || "");
    setAddress(order.deliveryDetails?.address || order.cArea || "");
    setServiceId(order.deliveryDetails?.serviceId || serviceId);
    setPaymentBy(order.deliveryDetails?.paymentBy || "receiver");
    setNotes(order.deliveryDetails?.notes || "");
  }, [invoiceId, orders, serviceId]);

  const submitShipment = async (event: React.FormEvent) => {
    event.preventDefault();
    if (!apiUrl) {
      showToast("رابط الخادم المركزي غير مضبوط بعد", "error");
      return;
    }
    if (!recipientName.trim() || !phone.trim() || !city.trim() || !area.trim() || !address.trim() || !serviceId) {
      showToast("أكمل بيانات المستلم والعنوان واختر باقة الخدمة", "error");
      return;
    }
    const order = orders.find((item) => item.id === invoiceId);
    const products = order?.cartItems?.map((item) => ({ title: item.name, quantity: item.qty, amount: item.price })) || [];
    if (!products.length && directProduct.trim()) {
      products.push({ title: directProduct.trim(), quantity: Math.max(1, Number(directQuantity) || 1), amount: Math.max(0, Number(directAmount) || 0) });
    }
    if (!products.length) {
      showToast("اختر فاتورة موجودة أو أضف وصف منتج وكمّيته وسعره", "error");
      return;
    }
    const chosen = services.find((item) => item._id === serviceId);
    const input: DarbShipmentInput = {
      invoiceId: order?.id,
      recipientName: recipientName.trim(), phone: phone.trim(), city: city.trim(), area: area.trim(), address: address.trim(),
      serviceId, serviceTitle: chosen?.title || "", paymentBy, notes: notes.trim(), products,
    };
    setIsSaving(true);
    try {
      const result = await cloudCreateDarbShipment(apiUrl, input);
      if (!result?.success || !result.shipment) {
        showToast(result?.message || "تعذر إنشاء طلبية درب السبيل", "error");
        return;
      }
      setDeliveries((current) => [result.shipment!, ...current.filter((item) => item.shipmentId !== result.shipment!.shipmentId)]);
      setInvoiceId("");
      setRecipientName(""); setPhone(""); setCity(""); setArea(""); setAddress(""); setNotes("");
      setDirectProduct(""); setDirectQuantity("1"); setDirectAmount("");
      showToast(`تم إنشاء طلبية التوصيل ${result.shipment.reference} بنجاح`, "success");
      if (order) await onRefreshOrders();
    } finally {
      setIsSaving(false);
    }
  };

  const linkReference = async (delivery: DarbDeliveryRecord) => {
    const reference = (referenceInputs[delivery.shipmentId] || "").trim();
    if (!reference) {
      showToast("امسح رقم الملصق أو اكتبه أولاً", "error");
      return;
    }
    const result = await cloudLinkDarbReference(apiUrl, delivery.shipmentId, reference);
    if (!result?.success) {
      showToast(result?.message || "تعذر ربط ملصق QR", "error");
      return;
    }
    setDeliveries((current) => current.map((item) => item.shipmentId === delivery.shipmentId ? (result.shipment || { ...item, reference }) : item));
    setReferenceInputs((current) => ({ ...current, [delivery.shipmentId]: "" }));
    showToast("تم ربط رقم الملصق بالطلبية", "success");
  };

  const trackShipment = async (delivery: DarbDeliveryRecord) => {
    const result = await cloudTrackDarbShipment(apiUrl, delivery.reference);
    if (!result?.success) {
      showToast(result?.message || "تعذر تحديث التتبع", "error");
      return;
    }
    if (result.shipment) setDeliveries((current) => current.map((item) => item.shipmentId === delivery.shipmentId ? result.shipment! : item));
    setTimelineById((current) => ({ ...current, [delivery.shipmentId]: result.timeline || [] }));
  };

  const pendingInvoices = orders.filter((order) => !deliveries.some((delivery) => delivery.invoiceId === order.id));

  return (
    <div className="space-y-5" dir="rtl">
      <header className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-xl font-black text-slate-900 dark:text-white">التوصيل / شركة التوصيل</h2>
          <p className="mt-1 text-sm text-slate-500 dark:text-slate-400">إنشاء الشحنات، ربط ملصق QR، ومتابعة تحديثات درب السبيل.</p>
        </div>
        <button type="button" onClick={() => void refresh()} className="rounded-xl border border-slate-200 dark:border-slate-700 px-4 py-2 text-sm font-bold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800">
          <i className={`fa-solid fa-rotate-left ml-2 ${isLoading ? "animate-spin" : ""}`}></i>تحديث الطلبيات
        </button>
      </header>

      {!apiUrl && <div className="rounded-xl border border-amber-300/50 bg-amber-50 dark:bg-amber-500/10 px-4 py-3 text-sm text-amber-800 dark:text-amber-300">
        رابط الخادم المركزي لازم يكون رابط Web App من Apps Script وينتهي بـ <span dir="ltr">/exec</span>. رابط الموقع أو رابط Google Sheet ما يربطش خدمة التوصيل.
      </div>}

      <form onSubmit={submitShipment} className="space-y-4 rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-4 sm:p-5 shadow-sm">
        <div className="flex items-center gap-2 text-[#c5834e]"><i className="fa-solid fa-truck-fast"></i><h3 className="font-black">طلب توصيل جديد</h3></div>
        <label className="block text-xs font-bold text-slate-600 dark:text-slate-300">ربط بفاتورة موجودة (اختياري)
          <select value={invoiceId} onChange={(e) => setInvoiceId(e.target.value)} className={`${inputClass} mt-1`}>
            <option value="">طلبية توصيل مباشرة</option>
            {pendingInvoices.map((order) => <option key={order.id} value={order.id}>{order.id} — {order.cName}</option>)}
          </select>
        </label>
        <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-3">
          <input className={inputClass} value={recipientName} onChange={(e) => setRecipientName(e.target.value)} placeholder="اسم المستلم" />
          <input className={inputClass} value={phone} onChange={(e) => setPhone(e.target.value)} placeholder="الهاتف الليبي" inputMode="tel" />
          <input className={inputClass} value={city} onChange={(e) => setCity(e.target.value)} placeholder="المدينة" />
          <input className={inputClass} value={area} onChange={(e) => setArea(e.target.value)} placeholder="المنطقة" />
          <input className={`${inputClass} sm:col-span-2`} value={address} onChange={(e) => setAddress(e.target.value)} placeholder="العنوان بالتفصيل" />
          <select className={inputClass} value={serviceId} onChange={(e) => setServiceId(e.target.value)}>
            <option value="">اختر باقة الخدمة</option>
            {services.map((service) => <option key={service._id} value={service._id}>{service.title}{service.amount !== undefined ? ` — ${Number(service.amount).toFixed(2)} د.ل` : ""}</option>)}
          </select>
          <select className={inputClass} value={paymentBy} onChange={(e) => setPaymentBy(e.target.value as DarbPaymentBy)}>
            <option value="receiver">المستلم يدفع</option><option value="sender">المرسل يدفع</option><option value="sales">المبيعات تدفع</option>
          </select>
        </div>
        {!invoiceId && <div className="grid gap-3 sm:grid-cols-[1fr_130px_150px]">
          <input className={inputClass} value={directProduct} onChange={(e) => setDirectProduct(e.target.value)} placeholder="اسم المنتج في الطلبية" />
          <input className={inputClass} type="number" min="1" value={directQuantity} onChange={(e) => setDirectQuantity(e.target.value)} aria-label="الكمية" placeholder="الكمية" />
          <input className={inputClass} type="number" min="0" step="0.01" value={directAmount} onChange={(e) => setDirectAmount(e.target.value)} aria-label="سعر المنتج" placeholder="سعر المنتج د.ل" />
        </div>}
        <textarea className={inputClass} rows={2} value={notes} onChange={(e) => setNotes(e.target.value)} placeholder="ملاحظات لشركة التوصيل" />
        {serviceError && <p className="text-xs text-amber-600 dark:text-amber-400">{serviceError}</p>}
        <button type="submit" disabled={isSaving} className="rounded-xl bg-[#c5834e] px-5 py-2.5 text-sm font-black text-white disabled:opacity-50">
          {isSaving ? "جاري إرسال الطلبية..." : "إنشاء طلبية التوصيل"}
        </button>
      </form>

      <section className="space-y-3">
        <h3 className="font-black text-slate-900 dark:text-white">الطلبيات المسجلة ({deliveries.length})</h3>
        {!deliveries.length && <div className="rounded-2xl border border-dashed border-slate-300 dark:border-slate-700 p-8 text-center text-sm text-slate-500">ما فيش طلبيات توصيل مسجلة حتى الآن.</div>}
        {deliveries.map((delivery) => (
          <article key={delivery.shipmentId} className="space-y-3 rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-4 shadow-sm">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div>
                <div className="flex flex-wrap items-center gap-2 font-black text-slate-900 dark:text-white">
                  <span>{delivery.reference || delivery.id}</span>
                  {delivery.invoiceId && <span className="text-xs font-semibold text-slate-500">فاتورة {delivery.invoiceId}</span>}
                  <span className="rounded-full bg-slate-100 dark:bg-slate-800 px-2 py-1 text-xs">{delivery.status || "في الانتظار"}</span>
                </div>
                <p className="mt-1 text-sm text-slate-600 dark:text-slate-300">{delivery.recipientName} • {delivery.phone} • {delivery.city} / {delivery.area}</p>
                <p className="text-xs text-slate-500">{delivery.address} • {paymentLabels[delivery.paymentBy]} يدفع</p>
              </div>
              <div className="flex items-center gap-2 rounded-xl border border-slate-200 dark:border-slate-700 px-3 py-2 text-xs font-bold">
                <span className="h-5 w-5 rounded-full border border-slate-300" style={{ backgroundColor: delivery.destinationColor || "#94a3b8" }} />
                <span>لون فرع الوجهة</span>
              </div>
            </div>
            {delivery.reference?.startsWith("SH") && delivery.status === "في الانتظار" && <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 dark:border-slate-800 pt-3">
              <input className={`${inputClass} min-w-[180px] flex-1`} value={referenceInputs[delivery.shipmentId] || ""} onChange={(e) => setReferenceInputs((current) => ({ ...current, [delivery.shipmentId]: e.target.value }))} placeholder="امسح أو اكتب رقم ملصق QR المطابق للون" />
              <QrScanButton onDetected={(value) => setReferenceInputs((current) => ({ ...current, [delivery.shipmentId]: value }))} />
              <button type="button" onClick={() => void linkReference(delivery)} className="rounded-xl bg-emerald-600 px-4 py-2.5 text-xs font-black text-white">ربط الملصق</button>
            </div>}
            <div className="flex items-center gap-2">
              <button type="button" onClick={() => void trackShipment(delivery)} className="rounded-xl border border-slate-200 dark:border-slate-700 px-3 py-2 text-xs font-bold text-slate-700 dark:text-slate-200">تحديث التتبع</button>
              {delivery.location && <span className="text-xs text-slate-500">الموقع: {delivery.location}</span>}
              {delivery.updatedAt && <span className="mr-auto text-[10px] text-slate-400">آخر تحديث: {delivery.updatedAt}</span>}
            </div>
            {!!timelineById[delivery.shipmentId]?.length && <ol className="space-y-1 border-r-2 border-[#c5834e]/40 pr-3 text-xs text-slate-500">
              {timelineById[delivery.shipmentId].map((item, index) => <li key={index}>{String(item.status || item.title || item.message || "تحديث")}{item.location ? ` — ${String(item.location)}` : ""}{item.createdAt || item.date ? ` — ${String(item.createdAt || item.date)}` : ""}</li>)}
            </ol>}
          </article>
        ))}
      </section>
    </div>
  );
};

interface QrScanButtonProps { onDetected: (value: string) => void; }

const QrScanButton: React.FC<QrScanButtonProps> = ({ onDetected }) => {
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const intervalRef = useRef<number | null>(null);
  const [scanning, setScanning] = useState(false);
  const [message, setMessage] = useState("");

  useEffect(() => () => {
    if (intervalRef.current !== null) window.clearInterval(intervalRef.current);
    streamRef.current?.getTracks().forEach((track) => track.stop());
  }, []);

  const stop = () => {
    if (intervalRef.current !== null) window.clearInterval(intervalRef.current);
    intervalRef.current = null;
    streamRef.current?.getTracks().forEach((track) => track.stop());
    streamRef.current = null;
    setScanning(false);
  };

  const start = async () => {
    const Detector = (window as unknown as { BarcodeDetector?: new (options?: { formats: string[] }) => { detect: (source: HTMLVideoElement) => Promise<Array<{ rawValue: string }>> } }).BarcodeDetector;
    if (!Detector || !navigator.mediaDevices?.getUserMedia) {
      setMessage("المسح بالكاميرا غير متاح هنا؛ اكتب رقم الملصق في الخانة.");
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: "environment" } }, audio: false });
      streamRef.current = stream;
      setScanning(true);
      setMessage("");
      const video = videoRef.current;
      if (!video) return;
      video.srcObject = stream;
      await video.play();
      const detector = new Detector({ formats: ["qr_code", "code_128", "ean_13", "ean_8", "code_39"] });
      const scan = async () => {
        if (!streamRef.current || !videoRef.current || videoRef.current.readyState < 2) return;
        try {
          const found = await detector.detect(videoRef.current);
          const value = found[0]?.rawValue?.trim();
          if (value) { onDetected(value); stop(); }
        } catch { setMessage("تعذر قراءة الملصق؛ جرّب تثبيت الكاميرا أو اكتب الرقم يدوياً."); }
      };
      intervalRef.current = window.setInterval(() => void scan(), 500);
      const current = stream;
      const cleanup = () => { if (intervalRef.current !== null) window.clearInterval(intervalRef.current); current.getTracks().forEach((track) => track.stop()); };
      current.getTracks().forEach((track) => track.addEventListener("ended", cleanup, { once: true }));
    } catch {
      setMessage("لم يتم السماح بالكاميرا؛ اكتب رقم الملصق يدوياً.");
      stop();
    }
  };

  return <>
    <button type="button" onClick={() => scanning ? stop() : void start()} className="rounded-xl border border-slate-200 dark:border-slate-700 px-3 py-2.5 text-xs font-bold text-slate-700 dark:text-slate-200">{scanning ? "إيقاف المسح" : "مسح QR بالكاميرا"}</button>
    {scanning && <video ref={videoRef} className="h-20 w-28 rounded-lg object-cover" muted playsInline />}
    {message && <span className="text-[10px] text-amber-600">{message}</span>}
  </>;
};
