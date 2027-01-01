//! What the desktop application needs from macOS: the menu bar, Quit, the file dialogs, printing and
//! the system language.

use std::cell::{Cell, RefCell};
use std::ffi::c_void;
use std::path::{Path, PathBuf};
use std::sync::OnceLock;

use muda::accelerator::{Accelerator, CMD_OR_CTRL, Code, Modifiers};
use muda::{Menu, MenuEvent, MenuItem, PredefinedMenuItem, Submenu};
use objc2::rc::Retained;
use objc2::runtime::{AnyObject, Bool, Imp, ProtocolObject, Sel};
use objc2::{AnyThread, DefinedClass, MainThreadMarker, define_class, msg_send, sel};
use objc2_app_kit::{
    NSApplication, NSPaperOrientation, NSPrintInfo, NSPrintJobSavingURL, NSPrintOperation,
    NSPrintSaveJob,
};
use objc2_foundation::{NSLocale, NSObject, NSPoint, NSRect, NSSize, NSString, NSURL};
use rfd::{FileDialog, MessageDialog, MessageLevel};
use rspreadsheet_locale::LocaleId;
use wry::{WebView, WebViewExtMacOS};

use crate::print_bridge::{DesktopPrintOrientation, DesktopPrintSetup};
use crate::win_webview2::dialog_strings_for_locale;

const OPEN_EXTENSIONS: [&str; 5] = ["xlsx", "xls", "csv", "tsv", "txt"];
const POINTS_PER_MM: f64 = 72.0 / 25.4;

/// The names of the menus and their items, in the order of [`install_menu`].
#[rustfmt::skip]
const fn menu_labels(locale: LocaleId) -> [&'static str; 19] {
    match locale {
        LocaleId::EnUs => ["File", "New Workbook", "Open File…", "Save", "Save As…", "Print Preview & PDF", "Close Tab", "Undo", "Redo", "Hide RSpreadsheet", "Hide Others", "Quit RSpreadsheet", "Edit", "Cut", "Copy", "Paste", "Select All", "Window", "Minimize"],
        LocaleId::ViVn => ["Tệp", "Tạo bảng tính mới", "Mở tệp…", "Lưu", "Lưu thành…", "Xem trước và in / PDF", "Đóng thẻ", "Hoàn tác", "Thực hiện lại", "Ẩn RSpreadsheet", "Ẩn mục khác", "Thoát RSpreadsheet", "Sửa", "Cắt", "Sao chép", "Dán", "Chọn tất cả", "Cửa sổ", "Thu nhỏ"],
        LocaleId::ZhCn => ["文件", "新建工作簿", "打开文件…", "保存", "另存为…", "打印预览与导出 PDF", "关闭标签页", "撤销", "重做", "隐藏 RSpreadsheet", "隐藏其他", "退出 RSpreadsheet", "编辑", "剪切", "拷贝", "粘贴", "全选", "窗口", "最小化"],
        LocaleId::ZhTw => ["檔案", "新增活頁簿", "開啟檔案…", "儲存", "另存新檔…", "預覽列印與 PDF", "關閉分頁", "復原", "重做", "隱藏 RSpreadsheet", "隱藏其他", "結束 RSpreadsheet", "編輯", "剪下", "拷貝", "貼上", "全選", "視窗", "縮到最小"],
        LocaleId::JaJp => ["ファイル", "新規ブック", "ファイルを開く…", "保存", "名前を付けて保存…", "印刷プレビューと PDF", "タブを閉じる", "元に戻す", "やり直し", "RSpreadsheetを非表示", "ほかを非表示", "RSpreadsheetを終了", "編集", "カット", "コピー", "ペースト", "すべてを選択", "ウインドウ", "しまう"],
        LocaleId::KoKr => ["파일", "새 통합 문서", "파일 열기…", "저장", "다른 이름으로 저장…", "인쇄 미리 보기 및 PDF", "탭 닫기", "실행 취소", "다시 실행", "RSpreadsheet 가리기", "기타 가리기", "RSpreadsheet 종료", "편집", "오려두기", "복사하기", "붙여넣기", "전체 선택", "윈도우", "최소화"],
        LocaleId::EsEs => ["Archivo", "Nuevo libro", "Abrir archivo…", "Guardar", "Guardar como…", "Vista previa de impresión y PDF", "Cerrar pestaña", "Deshacer", "Rehacer", "Ocultar RSpreadsheet", "Ocultar otros", "Salir de RSpreadsheet", "Edición", "Cortar", "Copiar", "Pegar", "Seleccionar todo", "Ventana", "Minimizar"],
        LocaleId::FrFr => ["Fichier", "Nouveau classeur", "Ouvrir un fichier…", "Enregistrer", "Enregistrer sous…", "Aperçu avant impression et PDF", "Fermer l'onglet", "Annuler", "Rétablir", "Masquer RSpreadsheet", "Masquer les autres", "Quitter RSpreadsheet", "Édition", "Couper", "Copier", "Coller", "Tout sélectionner", "Fenêtre", "Placer dans le Dock"],
        LocaleId::DeDe => ["Datei", "Neue Arbeitsmappe", "Datei öffnen…", "Speichern", "Speichern unter…", "Druckvorschau & PDF", "Tab schließen", "Rückgängig", "Wiederholen", "RSpreadsheet ausblenden", "Andere ausblenden", "RSpreadsheet beenden", "Bearbeiten", "Ausschneiden", "Kopieren", "Einsetzen", "Alles auswählen", "Fenster", "Im Dock ablegen"],
        LocaleId::PtBr => ["Arquivo", "Nova pasta de trabalho", "Abrir arquivo…", "Salvar", "Salvar como…", "Visualização de impressão e PDF", "Fechar guia", "Desfazer", "Refazer", "Ocultar RSpreadsheet", "Ocultar Outros", "Encerrar RSpreadsheet", "Editar", "Recortar", "Copiar", "Colar", "Selecionar Tudo", "Janela", "Minimizar"],
        LocaleId::RuRu => ["Файл", "Новая книга", "Открыть файл…", "Сохранить", "Сохранить как…", "Печать и PDF", "Закрыть вкладку", "Отменить", "Повторить", "Скрыть RSpreadsheet", "Скрыть остальные", "Завершить RSpreadsheet", "Правка", "Вырезать", "Скопировать", "Вставить", "Выбрать все", "Окно", "Убрать в Dock"],
        LocaleId::ItIt => ["File", "Nuova cartella di lavoro", "Apri file…", "Salva", "Salva con nome…", "Anteprima di stampa e PDF", "Chiudi scheda", "Annulla", "Ripeti", "Nascondi RSpreadsheet", "Nascondi altre", "Esci da RSpreadsheet", "Modifica", "Taglia", "Copia", "Incolla", "Seleziona tutto", "Finestra", "Contrai"],
        LocaleId::ArSa => ["ملف", "مصنف جديد", "فتح ملف…", "حفظ", "حفظ باسم…", "معاينة الطباعة وPDF", "إغلاق علامة التبويب", "تراجع", "إعادة", "إخفاء RSpreadsheet", "إخفاء الآخرين", "إنهاء RSpreadsheet", "تحرير", "قص", "نسخ", "لصق", "تحديد الكل", "نافذة", "تصغير"],
        LocaleId::HiIn => ["फ़ाइल", "नई कार्यपुस्तिका", "फ़ाइल खोलें…", "सहेजें", "इस रूप में सहेजें…", "प्रिंट पूर्वावलोकन और PDF", "टैब बंद करें", "पूर्ववत करें", "फिर से करें", "RSpreadsheet छिपाएँ", "अन्य छिपाएँ", "RSpreadsheet से बाहर निकलें", "संपादन", "कट करें", "कॉपी करें", "पेस्ट करें", "सभी चुनें", "विंडो", "छोटा करें"],
        LocaleId::IdId => ["File", "Buku Kerja Baru", "Buka File…", "Simpan", "Simpan Sebagai…", "Pratinjau Cetak & PDF", "Tutup Tab", "Urungkan", "Ulangi", "Sembunyikan RSpreadsheet", "Sembunyikan Lainnya", "Keluar dari RSpreadsheet", "Edit", "Potong", "Salin", "Tempel", "Pilih Semua", "Jendela", "Minimalkan"],
        LocaleId::TrTr => ["Dosya", "Yeni Çalışma Kitabı", "Dosya Aç…", "Kaydet", "Farklı Kaydet…", "Baskı Önizleme ve PDF", "Sekmeyi Kapat", "Geri Al", "Yinele", "RSpreadsheet Uygulamasını Gizle", "Diğerlerini Gizle", "RSpreadsheet Uygulamasından Çık", "Düzen", "Kes", "Kopyala", "Yapıştır", "Tümünü Seç", "Pencere", "Küçült"],
        LocaleId::ThTh => ["ไฟล์", "เวิร์กบุ๊กใหม่", "เปิดไฟล์…", "บันทึก", "บันทึกเป็น…", "ตัวอย่างก่อนพิมพ์และ PDF", "ปิดแท็บ", "เลิกทำ", "ทำซ้ำ", "ซ่อน RSpreadsheet", "ซ่อนรายการอื่น", "ออกจาก RSpreadsheet", "แก้ไข", "ตัด", "คัดลอก", "วาง", "เลือกทั้งหมด", "หน้าต่าง", "ย่อ"],
        LocaleId::PlPl => ["Plik", "Nowy skoroszyt", "Otwórz plik…", "Zapisz", "Zapisz jako…", "Podgląd wydruku i PDF", "Zamknij kartę", "Cofnij", "Ponów", "Ukryj RSpreadsheet", "Ukryj pozostałe", "Zakończ RSpreadsheet", "Edycja", "Wytnij", "Kopiuj", "Wklej", "Zaznacz wszystko", "Okno", "Minimalizuj"],
        LocaleId::UkUa => ["Файл", "Нова книга", "Відкрити файл…", "Зберегти", "Зберегти як…", "Друк і PDF", "Закрити вкладку", "Скасувати", "Повторити", "Сховати RSpreadsheet", "Сховати інші", "Завершити RSpreadsheet", "Редагування", "Вирізати", "Скопіювати", "Вставити", "Вибрати все", "Вікно", "Мінімізувати"],
        LocaleId::NlNl => ["Bestand", "Nieuwe werkmap", "Bestand openen…", "Opslaan", "Opslaan als…", "Afdrukvoorbeeld & PDF", "Tabblad sluiten", "Ongedaan maken", "Opnieuw uitvoeren", "Verberg RSpreadsheet", "Verberg andere", "Stop RSpreadsheet", "Wijzig", "Knip", "Kopieer", "Plak", "Selecteer alles", "Venster", "Minimaliseer"],
        LocaleId::BnBd => ["ফাইল", "নতুন ওয়ার্কবুক", "ফাইল খুলুন…", "সংরক্ষণ করুন", "নতুন নামে সংরক্ষণ…", "মুদ্রণ পূর্বরূপ ও PDF", "ট্যাব বন্ধ করুন", "পূর্বাবস্থায় ফেরান", "পুনরায় করুন", "RSpreadsheet লুকান", "অন্যগুলি লুকান", "RSpreadsheet থেকে প্রস্থান করুন", "সম্পাদনা", "কাট করুন", "কপি করুন", "পেস্ট করুন", "সব নির্বাচন করুন", "উইন্ডো", "ছোট করুন"],
        LocaleId::UrPk => ["فائل", "نئی ورک بک", "فائل کھولیں…", "محفوظ کریں", "بطور محفوظ کریں…", "پرنٹ پیش نظارہ اور PDF", "ٹیب بند کریں", "کالعدم کریں", "دوبارہ کریں", "RSpreadsheet چھپائیں", "دیگر چھپائیں", "RSpreadsheet سے باہر نکلیں", "ترمیم", "کٹ کریں", "کاپی کریں", "پیسٹ کریں", "سب منتخب کریں", "ونڈو", "چھوٹا کریں"],
        LocaleId::FaIr => ["فایل", "کارپوشه جدید", "باز کردن فایل…", "ذخیره", "ذخیره با نام…", "پیش\u{200c}نمایش چاپ و PDF", "بستن زبانه", "واگرد", "ازنو", "پنهان کردن RSpreadsheet", "پنهان کردن بقیه", "خروج از RSpreadsheet", "ویرایش", "برش", "کپی", "چسباندن", "انتخاب همه", "پنجره", "کوچک کردن"],
        LocaleId::MsMy => ["Fail", "Buku Kerja Baharu", "Buka Fail…", "Simpan", "Simpan Sebagai…", "Pratonton Cetak & PDF", "Tutup Tab", "Buat Asal", "Buat Semula", "Sembunyikan RSpreadsheet", "Sembunyikan Yang Lain", "Keluar daripada RSpreadsheet", "Edit", "Potong", "Salin", "Tampal", "Pilih Semua", "Tetingkap", "Minimumkan"],
        LocaleId::FilPh => ["File", "Bagong Workbook", "Buksan ang File…", "I-save", "I-save Bilang…", "Print Preview at PDF", "Isara ang Tab", "I-undo", "I-redo", "Itago ang RSpreadsheet", "Itago ang Iba", "Isara ang RSpreadsheet", "I-edit", "I-cut", "Kopyahin", "I-paste", "Piliin Lahat", "Window", "I-minimize"],
        LocaleId::RoRo => ["Fișier", "Registru de lucru nou", "Deschidere fișier…", "Salvare", "Salvare ca…", "Examinare înaintea imprimării și PDF", "Închidere filă", "Anulare", "Refacere", "Ascunde RSpreadsheet", "Ascunde celelalte", "Închide RSpreadsheet", "Editare", "Decupează", "Copiază", "Lipește", "Selectează tot", "Fereastră", "Minimizează"],
        LocaleId::CsCz => ["Soubor", "Nový sešit", "Otevřít soubor…", "Uložit", "Uložit jako…", "Náhled tisku a PDF", "Zavřít kartu", "Zpět", "Znovu", "Skrýt RSpreadsheet", "Skrýt ostatní", "Ukončit RSpreadsheet", "Úpravy", "Vyjmout", "Kopírovat", "Vložit", "Vybrat vše", "Okno", "Minimalizovat"],
        LocaleId::ElGr => ["Αρχείο", "Νέο βιβλίο εργασίας", "Άνοιγμα αρχείου…", "Αποθήκευση", "Αποθήκευση ως…", "Προεπισκόπηση εκτύπωσης & PDF", "Κλείσιμο καρτέλας", "Αναίρεση", "Επανάληψη", "Απόκρυψη RSpreadsheet", "Απόκρυψη άλλων", "Τερματισμός RSpreadsheet", "Επεξεργασία", "Αποκοπή", "Αντιγραφή", "Επικόλληση", "Επιλογή όλων", "Παράθυρο", "Ελαχιστοποίηση"],
        LocaleId::SvSe => ["Arkiv", "Ny arbetsbok", "Öppna fil…", "Spara", "Spara som…", "Förhandsgranskning & PDF", "Stäng flik", "Ångra", "Gör om", "Göm RSpreadsheet", "Göm övriga", "Avsluta RSpreadsheet", "Redigera", "Klipp ut", "Kopiera", "Klistra in", "Markera allt", "Fönster", "Minimera"],
        LocaleId::HuHu => ["Fájl", "Új munkafüzet", "Fájl megnyitása…", "Mentés", "Mentés másként…", "Nyomtatási kép & PDF", "Lap bezárása", "Visszavonás", "Mégis", "RSpreadsheet elrejtése", "Többi elrejtése", "Kilépés az RSpreadsheet alkalmazásból", "Szerkesztés", "Kivágás", "Másolás", "Beillesztés", "Összes kijelölése", "Ablak", "Kis méret"],
        LocaleId::HeIl => ["קובץ", "חוברת עבודה חדשה", "פתח קובץ…", "שמור", "שמירה בשם…", "תצוגה מקדימה להדפסה ו-PDF", "סגור לשונית", "בטל", "בצע שוב", "הסתר את RSpreadsheet", "הסתר אחרים", "צא מ-RSpreadsheet", "עריכה", "גזור", "העתק", "הדבק", "בחר הכל", "חלון", "מזער"],
        LocaleId::DaDk => ["Filer", "Ny projektmappe", "Åbn fil…", "Gem", "Gem som…", "Udskriftsvisning & PDF", "Luk fane", "Fortryd", "Gentag", "Skjul RSpreadsheet", "Skjul andre", "Slut RSpreadsheet", "Rediger", "Klip", "Kopier", "Sæt ind", "Vælg alt", "Vindue", "Minimer"],
    }
}

/// The label of the list of file types in the save dialog.
#[rustfmt::skip]
const fn file_type_label(locale: LocaleId) -> &'static str {
    match locale {
        LocaleId::EnUs => "File Format:",
        LocaleId::ViVn => "Định dạng tệp:",
        LocaleId::ZhCn => "文件格式：",
        LocaleId::ZhTw => "檔案格式：",
        LocaleId::JaJp => "ファイル形式：",
        LocaleId::KoKr => "파일 형식:",
        LocaleId::EsEs => "Formato de archivo:",
        LocaleId::FrFr => "Format de fichier :",
        LocaleId::DeDe => "Dateiformat:",
        LocaleId::PtBr => "Formato do arquivo:",
        LocaleId::RuRu => "Формат файла:",
        LocaleId::ItIt => "Formato file:",
        LocaleId::ArSa => "تنسيق الملف:",
        LocaleId::HiIn => "फ़ाइल प्रारूप:",
        LocaleId::IdId => "Format File:",
        LocaleId::TrTr => "Dosya Biçimi:",
        LocaleId::ThTh => "รูปแบบไฟล์:",
        LocaleId::PlPl => "Format pliku:",
        LocaleId::UkUa => "Формат файлу:",
        LocaleId::NlNl => "Bestandsindeling:",
        LocaleId::BnBd => "ফাইল ফরম্যাট:",
        LocaleId::UrPk => "فائل فارمیٹ:",
        LocaleId::FaIr => "قالب فایل:",
        LocaleId::MsMy => "Format Fail:",
        LocaleId::FilPh => "Format ng File:",
        LocaleId::RoRo => "Format fișier:",
        LocaleId::CsCz => "Formát souboru:",
        LocaleId::ElGr => "Μορφή αρχείου:",
        LocaleId::SvSe => "Filformat:",
        LocaleId::HuHu => "Fájlformátum:",
        LocaleId::HeIl => "תבנית קובץ:",
        LocaleId::DaDk => "Filformat:",
    }
}

thread_local! {
    /// The items stop working when the menu is dropped.
    static MENU: RefCell<Option<Menu>> = const { RefCell::new(None) };
}

/// Installs the menu bar in the language `locale`, in place of the one before.
///
/// The page handles the keys of the File menu itself; the menu only gets those that the page leaves.
/// The Edit menu must hold the system's own items: without them, Cmd+C, Cmd+V and Cmd+Z do not reach a
/// text field.
pub fn install_menu(locale: &str) -> Result<(), muda::Error> {
    let [
        file, new, open, save, save_as, print, close_tab, undo, redo, hide, hide_others, quit, edit, cut,
        copy, paste, select_all, window, minimize,
    ] = menu_labels(LocaleId::from_locale_tag(locale).unwrap_or(LocaleId::EnUs));

    let command = |key: &str, label: &str, modifiers: Modifiers, code: Code| {
        MenuItem::with_id(key, label, true, Some(Accelerator::new(Some(modifiers), code)))
    };
    let app_menu = Submenu::with_items(
        "RSpreadsheet",
        true,
        &[
            &PredefinedMenuItem::hide(Some(hide)),
            &PredefinedMenuItem::hide_others(Some(hide_others)),
            &PredefinedMenuItem::separator(),
            &PredefinedMenuItem::quit(Some(quit)),
        ],
    )?;
    let file_menu = Submenu::with_items(
        file,
        true,
        &[
            &command("n", new, CMD_OR_CTRL, Code::KeyN),
            &command("o", open, CMD_OR_CTRL, Code::KeyO),
            &PredefinedMenuItem::separator(),
            &command("s", save, CMD_OR_CTRL, Code::KeyS),
            &command("S", save_as, CMD_OR_CTRL | Modifiers::SHIFT, Code::KeyS),
            &PredefinedMenuItem::separator(),
            &command("p", print, CMD_OR_CTRL, Code::KeyP),
            &PredefinedMenuItem::separator(),
            &command("w", close_tab, CMD_OR_CTRL, Code::KeyW),
        ],
    )?;
    let edit_menu = Submenu::with_items(
        edit,
        true,
        &[
            &PredefinedMenuItem::undo(Some(undo)),
            &PredefinedMenuItem::redo(Some(redo)),
            &PredefinedMenuItem::separator(),
            &PredefinedMenuItem::cut(Some(cut)),
            &PredefinedMenuItem::copy(Some(copy)),
            &PredefinedMenuItem::paste(Some(paste)),
            &PredefinedMenuItem::select_all(Some(select_all)),
        ],
    )?;
    let window_menu = Submenu::with_items(window, true, &[&PredefinedMenuItem::minimize(Some(minimize))])?;

    let menu = Menu::with_items(&[&app_menu, &file_menu, &edit_menu, &window_menu])?;
    menu.init_for_nsapp();
    MENU.set(Some(menu));
    Ok(())
}

/// Runs `on_key` with the key of a chosen item of the File menu; an upper-case key stands for Shift.
pub fn on_menu_key(on_key: impl Fn(String) + Send + Sync + 'static) {
    MenuEvent::set_event_handler(Some(move |event: MenuEvent| on_key(event.id.0)));
}

static ON_QUIT: OnceLock<Box<dyn Fn() + Send + Sync>> = OnceLock::new();

extern "C-unwind" fn should_terminate(_: &AnyObject, _: Sel, _: &AnyObject) -> usize {
    const NS_TERMINATE_LATER: usize = 2;
    if let Some(on_quit) = ON_QUIT.get() {
        on_quit();
    }
    NS_TERMINATE_LATER
}

/// Tells macOS whether the application ends, after `on_quit` of [`intercept_quit`] ran. Logging out and
/// shutting down wait for it, and stop when the answer is no.
pub fn answer_quit(quit: bool) {
    // AppKit may end the process inside the call, which runs the event handler this is called from.
    dispatch2::DispatchQueue::main().exec_async(move || {
        if let Some(mtm) = MainThreadMarker::new() {
            NSApplication::sharedApplication(mtm).replyToApplicationShouldTerminate(quit);
        }
    });
}

/// Runs `on_quit` in place of ending the process when the user quits from the menu bar, the Dock or by
/// logging out, so that unsaved changes are asked about. `tao` has no event for it. [`answer_quit`] must
/// follow.
///
/// Call it once the event loop exists, which installs the application delegate.
pub fn intercept_quit(on_quit: impl Fn() + Send + Sync + 'static) {
    let Some(mtm) = MainThreadMarker::new() else {
        return;
    };
    let app = NSApplication::sharedApplication(mtm);
    let Some(delegate) = app.delegate() else {
        return;
    };
    if ON_QUIT.set(Box::new(on_quit)).is_err() {
        return;
    }
    let object: &AnyObject = delegate.as_ref();
    // SAFETY: the function has the signature of `applicationShouldTerminate:`, which "Q@:@" describes, and
    // the class lives as long as the process.
    unsafe {
        let imp = std::mem::transmute::<
            extern "C-unwind" fn(&AnyObject, Sel, &AnyObject) -> usize,
            Imp,
        >(should_terminate);
        objc2::ffi::class_addMethod(
            std::ptr::from_ref(object.class()).cast_mut(),
            sel!(applicationShouldTerminate:),
            imp,
            c"Q@:@".as_ptr(),
        );
    }
    // AppKit looks at what a delegate implements when it is set.
    app.setDelegate(None);
    app.setDelegate(Some(&delegate));
}

type PrintDone = Box<dyn FnOnce(bool)>;

define_class!(
    /// Hears from AppKit that a print operation ended.
    #[unsafe(super(NSObject))]
    #[ivars = Cell<Option<PrintDone>>]
    struct PrintObserver;

    impl PrintObserver {
        #[unsafe(method(printOperationDidRun:success:contextInfo:))]
        fn did_run(&self, _operation: &NSPrintOperation, success: Bool, _context: *mut c_void) {
            if let Some(done) = self.ivars().take() {
                done(success.as_bool());
            }
            // SAFETY: balances the `into_raw` of `print_webview`; AppKit calls this once per operation.
            drop(unsafe { Retained::from_raw(std::ptr::from_ref(self).cast_mut()) });
        }
    }
);

/// Prints the page: into `pdf_path`, or with the print dialog of the system when there is none.
/// `on_done` hears whether it was printed; it was not when the user cancelled.
pub fn print_webview(
    webview: &WebView,
    setup: &DesktopPrintSetup,
    job_title: &str,
    pdf_path: Option<&Path>,
    on_done: impl FnOnce(bool) + 'static,
) -> Result<(), String> {
    let info = NSPrintInfo::new();
    let (width_mm, height_mm) = setup.base_paper_mm();
    let mut paper = NSSize::new(width_mm * POINTS_PER_MM, height_mm * POINTS_PER_MM);
    if setup.orientation == DesktopPrintOrientation::Landscape {
        paper = NSSize::new(paper.height, paper.width);
        info.setOrientation(NSPaperOrientation::Landscape);
    }
    info.setPaperSize(paper);
    // The pages carry their own margins.
    info.setTopMargin(0.0);
    info.setBottomMargin(0.0);
    info.setLeftMargin(0.0);
    info.setRightMargin(0.0);
    if let Some(path) = pdf_path {
        let url = NSURL::from_file_path(path).ok_or("Đường dẫn tệp PDF không hợp lệ.")?;
        // SAFETY: `NSPrintJobSavingURL` takes an `NSURL`.
        unsafe {
            info.setJobDisposition(NSPrintSaveJob);
            info.dictionary()
                .setObject_forKey(&url, ProtocolObject::from_ref(NSPrintJobSavingURL));
        }
    }

    let view = webview.webview();
    // SAFETY: `WKWebView` has `printOperationWithPrintInfo:` since macOS 11.
    let operation: Retained<NSPrintOperation> =
        unsafe { msg_send![&*view, printOperationWithPrintInfo: &*info] };
    operation.setJobTitle(Some(&NSString::from_str(job_title)));
    operation.setShowsPrintPanel(pdf_path.is_none());
    operation.setShowsProgressPanel(pdf_path.is_none());
    // The page answers on this thread while it is being printed.
    operation.setCanSpawnSeparateThread(true);
    if let Some(print_view) = operation.view() {
        // WebKit creates the view without a size and prints nothing into it.
        print_view.setFrame(NSRect::new(NSPoint::new(0.0, 0.0), paper));
    }

    let observer = PrintObserver::alloc().set_ivars(Cell::new(Some(Box::new(on_done) as PrintDone)));
    // SAFETY: initializes a plain `NSObject`.
    let observer: Retained<PrintObserver> = unsafe { msg_send![super(observer), init] };
    // AppKit does not retain the observer; `did_run` releases it.
    let observer = Retained::into_raw(observer);
    // SAFETY: the selector is implemented by `PrintObserver` with the signature AppKit asks for.
    unsafe {
        operation.runOperationModalForWindow_delegate_didRunSelector_contextInfo(
            &webview.ns_window(),
            Some((*observer).as_ref()),
            Some(sel!(printOperationDidRun:success:contextInfo:)),
            std::ptr::null_mut(),
        );
    }
    Ok(())
}

/// Asks for the workbooks to open. Called off the main thread, on which the dialog itself runs.
pub(crate) fn open_files_dialog(locale: &str) -> Vec<PathBuf> {
    let strings = dialog_strings_for_locale(locale);
    FileDialog::new()
        .set_title(strings.open_title)
        .add_filter(strings.filter_spreadsheets, &OPEN_EXTENSIONS)
        .pick_files()
        .unwrap_or_default()
}

/// Asks where to save. The kind of the file follows from the extension of `suggested_file_name`.
pub(crate) fn save_file_dialog(suggested_file_name: &str, pdf_mode: bool, locale: &str) -> Option<PathBuf> {
    let strings = dialog_strings_for_locale(locale);
    let (title, mut filters) = if pdf_mode {
        (strings.export_pdf_title, vec![(strings.filter_pdf, "pdf")])
    } else {
        let filters = vec![
            (strings.filter_xlsx, "xlsx"),
            (strings.filter_csv, "csv"),
            (strings.filter_tsv, "tsv"),
            (strings.filter_txt, "txt"),
        ];
        (strings.save_title, filters)
    };
    // The dialog starts with its first filter.
    let suggested = suggested_file_name.rsplit('.').next().unwrap_or_default().to_ascii_lowercase();
    filters.sort_by_key(|(_, extension)| *extension != suggested);
    filters
        .into_iter()
        .fold(FileDialog::new(), |dialog, (name, extension)| dialog.add_filter(name, &[extension]))
        .set_title(title)
        .set_format_label(file_type_label(LocaleId::from_locale_tag(locale).unwrap_or(LocaleId::EnUs)))
        .set_file_name(suggested_file_name)
        .save_file()
}

/// Tells the user why the window did not open. Started from Finder, the application has no console.
pub fn show_startup_error(detail: &str) {
    MessageDialog::new()
        .set_level(MessageLevel::Error)
        .set_title("RSpreadsheet")
        .set_description(detail)
        .show();
}

/// The languages of the user, the preferred one first. Applications started from Finder have no `LANG`.
pub(crate) fn preferred_languages() -> Vec<String> {
    NSLocale::preferredLanguages().iter().map(|tag| tag.to_string()).collect()
}
