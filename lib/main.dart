import 'package:flutter/material.dart';
import 'package:sqflite/sqflite.dart';
import 'package:path/path.dart' as p;
import 'package:intl/intl.dart';
import 'package:intl/date_symbol_data_local.dart';
import 'package:image_picker/image_picker.dart';
import 'package:google_mlkit_text_recognition/google_mlkit_text_recognition.dart';
import 'package:tesseract_ocr/tesseract_ocr.dart';
import 'package:tesseract_ocr/ocr_engine_config.dart';
import 'package:speech_to_text/speech_to_text.dart';
import 'package:excel/excel.dart';
import 'package:path_provider/path_provider.dart';
import 'package:share_plus/share_plus.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/services.dart';
import 'dart:io';
import 'dart:convert';

void main() async { WidgetsFlutterBinding.ensureInitialized(); await initializeDateFormatting('ru_RU'); await DB.init(); await Prefs.load(); runApp(const App()); }

class DB {
  static Database? _db;
  static Future<Database> get db async {
    if (_db != null) return _db!;
    _db = await openDatabase(p.join(await getDatabasesPath(), 'fintracker.db'), version: 1,
      onCreate: (db, v) async {
        await db.execute("CREATE TABLE tx(id INTEGER PRIMARY KEY AUTOINCREMENT,type TEXT NOT NULL, amount REAL NOT NULL,category TEXT NOT NULL, description TEXT DEFAULT '',date TEXT NOT NULL, source TEXT DEFAULT 'manual',created_at TEXT NOT NULL)");
        await db.execute('CREATE INDEX idx_date ON tx(date)');
      });
    return _db!;
  }
  static Future<void> init() async => await db;
  static Future<int> add(String type, double amount, String category, String description, DateTime date, String source) async {
    final d = await db;
    return d.insert('tx', {'type': type, 'amount': amount, 'category': category, 'description': description, 'date': date.toIso8601String().substring(0, 10), 'source': source, 'created_at': DateTime.now().toIso8601String()});
  }
  static Future<List<Map>> getAll({String? type, String? startDate, String? endDate}) async {
    final d = await db; final where = <String>[]; final args = <dynamic>[];
    if (type != null) { where.add('type=?'); args.add(type); }
    if (startDate != null) { where.add('date>=?'); args.add(startDate); }
    if (endDate != null) { where.add('date<=?'); args.add(endDate); }
    return d.query('tx', where: where.isEmpty ? null : where.join(' AND '), whereArgs: args.isEmpty ? null : args, orderBy: 'date DESC');
  }
  static Future<void> delete(int id) async { final d = await db; await d.delete('tx', where: 'id=?', whereArgs: [id]); }
  static Future<void> close() async { final d = _db; _db = null; if (d != null) await d.close(); }
  static Future<void> update(int id, {String? type, double? amount, String? category, String? description, DateTime? date}) async {
    final d = await db; final m = <String, Object?>{};
    if (type != null) m['type'] = type;
    if (amount != null) m['amount'] = amount;
    if (category != null) m['category'] = category;
    if (description != null) m['description'] = description;
    if (date != null) m['date'] = date.toIso8601String().substring(0, 10);
    if (m.isEmpty) return;
    await d.update('tx', m, where: 'id=?', whereArgs: [id]);
  }
}

class ExcelExport {
  static Future<void> exportAndShare({required DateTime start, required DateTime end, required Rect shareOrigin, Set<String>? categories}) async {
    final all = await DB.getAll(startDate: start.toIso8601String().substring(0, 10), endDate: end.toIso8601String().substring(0, 10));
    final picked = categories == null ? <String>{} : categories;
    final filtered = picked.isNotEmpty;
    final txs = filtered ? all.where((t) => t['type'] == 'expense' && picked.contains((t['category'] as String?) ?? 'Прочее')).toList() : all;
    final excel = Excel.createExcel(); const sheet = 'Отчёт'; excel.rename('Sheet1', sheet);
    final headers = ['Дата', 'Тип', 'Категория', 'Описание', 'Сумма, руб'];
    for (int i = 0; i < headers.length; i++) excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: i, rowIndex: 0), TextCellValue(headers[i]), cellStyle: CellStyle(bold: true));
    double income = 0, expense = 0;
    for (int r = 0; r < txs.length; r++) { final tx = txs[r]; final row = r + 1; final amt = (tx['amount'] as num).toDouble(); final isIncome = tx['type'] == 'income'; if (isIncome) income += amt; else expense += amt; excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: row), TextCellValue(tx['date'] as String)); excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: row), TextCellValue(isIncome ? 'Доход' : 'Расход')); excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: row), TextCellValue((tx['category'] as String?) ?? '')); excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: row), TextCellValue((tx['description'] as String?) ?? '')); excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: row), DoubleCellValue(amt)); }
    int tr = txs.length + 2;
    if (filtered) { excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: tr), TextCellValue('Фильтр: ${picked.join(', ')}'), cellStyle: CellStyle(bold: true)); tr += 2; }
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: tr), TextCellValue('ИТОГО РАСХОДЫ'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: tr), DoubleCellValue(expense), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: tr + 1), TextCellValue('ИТОГО ДОХОДЫ'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: tr + 1), DoubleCellValue(income), cellStyle: CellStyle(bold: true));
    const sheet2 = 'По категориям'; excel[sheet2];
    final byCat = <String, double>{}; final cntCat = <String, int>{};
    for (final tx in txs) { if (tx['type'] == 'income') continue; final c = (tx['category'] as String?) ?? 'Прочее'; byCat[c] = (byCat[c] ?? 0) + (tx['amount'] as num).toDouble(); cntCat[c] = (cntCat[c] ?? 0) + 1; }
    final cats = byCat.keys.toList()..sort((a, b) => byCat[b]!.compareTo(byCat[a]!));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: 0), TextCellValue('Категория'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: 0), TextCellValue('Покупок'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: 0), TextCellValue('Сумма, руб'), cellStyle: CellStyle(bold: true));
    for (int i = 0; i < cats.length; i++) { excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: i + 1), TextCellValue(cats[i])); excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: i + 1), IntCellValue(cntCat[cats[i]]!)); excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: i + 1), DoubleCellValue(byCat[cats[i]]!)); }
    excel[sheet]..setColumnWidth(0, 12.0)..setColumnWidth(1, 10.0)..setColumnWidth(2, 16.0)..setColumnWidth(3, 42.0)..setColumnWidth(4, 14.0);
    excel[sheet2]..setColumnWidth(0, 20.0)..setColumnWidth(1, 12.0)..setColumnWidth(2, 14.0);
    final bytes = excel.save(); if (bytes == null) throw Exception('Не удалось создать файл Excel');
    final dir = await getTemporaryDirectory(); final df = DateFormat('yyyy-MM-dd'); final name = 'fintracker_${df.format(start)}_${df.format(end)}.xlsx'; final file = File(p.join(dir.path, name)); await file.writeAsBytes(bytes, flush: true);
    await SharePlus.instance.share(ShareParams(files: [XFile(file.path, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')], text: 'Отчёт: ${df.format(start)} — ${df.format(end)}', subject: 'Финтрекер', sharePositionOrigin: shareOrigin));
  }
}
class Cats {
  static const expense = ['Продукты','Кафе','Транспорт','Здоровье','Одежда','ЖКХ','Связь','Развлечения','Красота','Спорт','Образование','Подарки','Питомцы','Хозтовары','Прочее'];
  static const income = ['Зарплата','Аванс','Фриланс','Подработка','Возврат долга','Подарок','Кэшбэк','Проценты','Продажа вещей','Прочий доход'];
  static const icons = {'Продукты':'🛒','Кафе':'☕','Транспорт':'🚗','Здоровье':'💊','Одежда':'👕','ЖКХ':'🏠','Связь':'📱','Развлечения':'🎬','Красота':'💅','Спорт':'🏋','Образование':'📚','Подарки':'🎁','Питомцы':'🐾','Хозтовары':'🧹','Прочее':'❓','Зарплата':'💰','Аванс':'💵','Фриланс':'💻','Подработка':'🔧','Возврат долга':'🤝','Кэшбэк':'💳','Проценты':'📈','Продажа вещей':'🏷','Прочий доход':'➕'};
  static const colors = {'Продукты':Color(0xFF22C55E),'Кафе':Color(0xFFF59E0B),'Транспорт':Color(0xFF3B82F6),'Здоровье':Color(0xFFEF4444),'Одежда':Color(0xFFEC4899),'ЖКХ':Color(0xFF14B8A6),'Связь':Color(0xFF8B5CF6),'Развлечения':Color(0xFFF97316),'Красота':Color(0xFFE879F9),'Спорт':Color(0xFF06B6D4),'Образование':Color(0xFF84CC16),'Подарки':Color(0xFFFBBF24),'Питомцы':Color(0xFFA3E635),'Хозтовары':Color(0xFF64748B),'Прочее':Color(0xFF94A3B8)};
  static String classify(String text) { final t = text.toLowerCase(); const map = {'Продукты':['молок','хлеб','сыр','мясо','курин','куриц','рыба','яйц','масло','рис','гречк','творог','кефир','йогурт','овощ','фрукт','картоф','помидор','огурец','мука','макарон','колбас','сосиск','ветчин','сок','вода','чай','кофе','сахар','продукт','кетчуп','соус'],'Здоровье':['аптек','лекарств','витамин','таблетк','врач','клиник','анализ','стоматолог','тироксин','бад'],'Транспорт':['бензин','азс','такси','метро','автобус','парковк','билет'],'Кафе':['кафе','ресторан','пицц','бургер','суши','латте','капучино','шаурм'],'Красота':['косметик','шампун','крем','маникюр','педикюр','салон','духи'],'Спорт':['спортзал','фитнес','тренаж','тренер','протеин','йога','бассейн'],'Хозтовары':['моющ','порошок','губк','салфетк','туалетн','пакет','мыло'],'Связь':['мтс','билайн','мегафон','теле2','интернет','подписк'],'ЖКХ':['жкх','коммунал','квартплат','аренд','ипотек','ремонт'],'Одежда':['одежд','обувь','кроссовк','ботинк','куртк','джинс','платье'],'Развлечения':['кино','театр','концерт','игр','квест'],'Образование':['курс','обучен','книг','канцтовар','репетитор'],'Подарки':['подарок','цветы','букет','игрушк'],'Питомцы':['корм','ветеринар','наполнител']}; for (final e in map.entries) for (final kw in e.value) if (t.contains(kw)) return e.key; return 'Прочее'; }
  static String icon(String cat) => icons[cat] ?? '❓';
  static Color color(String cat) => colors[cat] ?? const Color(0xFF94A3B8);
}

class Th {
  static bool _dark = true;
  static bool get isDark => _dark;
  static void useDark(bool v) => _dark = v;
  static const _dBg = Color(0xFF0B0F19), _dCard = Color(0xFF151A2D), _dCardL = Color(0xFF1C2340), _dText = Color(0xFFF8FAFC), _dMuted = Color(0xFF94A3B8), _dGreen = Color(0xFF22C55E), _dRed = Color(0xFFEF4444), _dYellow = Color(0xFFFACC15);
  static const _lBg = Color(0xFFF3F5FA), _lCard = Color(0xFFFFFFFF), _lCardL = Color(0xFFE8ECF4), _lText = Color(0xFF0F172A), _lMuted = Color(0xFF64748B), _lGreen = Color(0xFF15803D), _lRed = Color(0xFFDC2626), _lYellow = Color(0xFFB45309);
  static const accent = Color(0xFF8B5CF6);
  static Color get bg => _dark ? _dBg : _lBg;
  static Color get card => _dark ? _dCard : _lCard;
  static Color get cardL => _dark ? _dCardL : _lCardL;
  static Color get text => _dark ? _dText : _lText;
  static Color get muted => _dark ? _dMuted : _lMuted;
  static Color get green => _dark ? _dGreen : _lGreen;
  static Color get red => _dark ? _dRed : _lRed;
  static Color get yellow => _dark ? _dYellow : _lYellow;
  static Color get line => _dark ? const Color(0xFF232A44) : const Color(0xFFDCE2EC);
  static ThemeData theme(bool dark) {
    final bgc = dark ? _dBg : _lBg;
    final cardc = dark ? _dCard : _lCard;
    final cardLc = dark ? _dCardL : _lCardL;
    final txt = dark ? _dText : _lText;
    final mut = dark ? _dMuted : _lMuted;
    return ThemeData(
      useMaterial3: true,
      brightness: dark ? Brightness.dark : Brightness.light,
      scaffoldBackgroundColor: bgc,
      colorScheme: dark ? ColorScheme.dark(primary: accent, secondary: _dGreen, surface: cardc, error: _dRed) : ColorScheme.light(primary: accent, secondary: _lGreen, surface: cardc, error: _lRed),
      cardTheme: CardThemeData(color: cardc, elevation: 0, shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(20))),
      appBarTheme: AppBarThemeData(backgroundColor: bgc, elevation: 0, titleTextStyle: TextStyle(color: txt, fontSize: 22, fontWeight: FontWeight.w800)),
      navigationBarTheme: NavigationBarThemeData(backgroundColor: cardc, indicatorColor: const Color(0x388B5CF6), labelTextStyle: WidgetStateProperty.all(TextStyle(fontSize: 11, fontWeight: FontWeight.w600))),
      elevatedButtonTheme: ElevatedButtonThemeData(style: ElevatedButton.styleFrom(backgroundColor: accent, foregroundColor: Colors.white, minimumSize: const Size(double.infinity, 52), shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)))),
      inputDecorationTheme: InputDecorationThemeData(filled: true, fillColor: cardLc, hintStyle: TextStyle(color: mut), labelStyle: TextStyle(color: mut), border: OutlineInputBorder(borderRadius: BorderRadius.circular(16), borderSide: BorderSide.none), contentPadding: const EdgeInsets.symmetric(horizontal: 16, vertical: 14)),
      snackBarTheme: SnackBarThemeData(backgroundColor: dark ? _dCardL : const Color(0xFF0F172A), contentTextStyle: const TextStyle(color: Colors.white), behavior: SnackBarBehavior.floating),
      dividerColor: dark ? const Color(0xFF232A44) : const Color(0xFFDCE2EC),
      bottomSheetTheme: BottomSheetThemeData(backgroundColor: cardc, surfaceTintColor: Colors.transparent),
    );
  }
}

final ValueNotifier<ThemeMode> themeModeVN = ValueNotifier<ThemeMode>(ThemeMode.system);

class Prefs {
  static ThemeMode mode = ThemeMode.system;
  static File? _cached;
  static Future<File> _file() async {
    if (_cached != null) return _cached!;
    final d = await getApplicationSupportDirectory();
    final f = File(p.join(d.path, 'settings.json'));
    if (!await f.exists()) await f.create(recursive: true);
    return _cached = f;
  }
  static Future<void> load() async {
    try {
      final raw = (await (await _file()).readAsString()).trim();
      if (raw.isNotEmpty) {
        final t = (jsonDecode(raw) as Map)['theme']?.toString() ?? 'system';
        mode = t == 'dark' ? ThemeMode.dark : (t == 'light' ? ThemeMode.light : ThemeMode.system);
      }
    } catch (_) {}
    themeModeVN.value = mode;
  }
  static Future<void> setTheme(ThemeMode m) async {
    mode = m;
    themeModeVN.value = m;
    try {
      final name = m == ThemeMode.dark ? 'dark' : (m == ThemeMode.light ? 'light' : 'system');
      await (await _file()).writeAsString(jsonEncode({'theme': name}));
    } catch (_) {}
  }
}

class Backup {
  static Future<String> dbPath() async => p.join(await getDatabasesPath(), 'fintracker.db');
  static Future<File> exportFile() async {
    final name = 'fintracker_backup_${DateFormat('yyyy-MM-dd_HH-mm').format(DateTime.now())}.db';
    final tmp = await getTemporaryDirectory();
    final dest = File(p.join(tmp.path, name));
    await DB.close();
    try {
      final src = File(await dbPath());
      if (!await src.exists()) throw Exception('Файл базы не найден');
      await src.copy(dest.path);
    } finally {
      await DB.init();
    }
    return dest;
  }
  static Future<void> restoreFrom(List<int> bytes) async {
    final path = await dbPath();
    await DB.close();
    for (final suf in ['', '-wal', '-shm']) {
      final f = File('$path$suf');
      if (await f.exists()) await f.delete();
    }
    await File(path).writeAsBytes(bytes, flush: true);
    await DB.init();
  }
}

String errText(Object e) {
  if (e is PlatformException) {
    switch (e.code) {
      case 'camera_access_denied':
        return 'Нет доступа к камере. Разрешите его в настройках приложения.';
      case 'photo_access_denied':
        return 'Нет доступа к галерее. Разрешите его в настройках приложения.';
      case 'permission_denied':
      case 'permissionDenied':
      case 'not_allowed':
        return 'Нет разрешения. Разрешите его в настройках приложения.';
      case 'no_available_camera':
        return 'Камера недоступна на этом устройстве.';
    }
    return 'Ошибка: ${e.message ?? e.code}';
  }
  final s = e.toString();
  if (s.contains('permission')) return 'Нет разрешения. Разрешите его в настройках приложения.';
  if (s.contains('LocaleData')) return 'Не инициализирована локаль. Сообщите об ошибке.';
  return 'Не получилось выполнить действие. Попробуйте ещё раз.';
}

class SettingsSheet extends StatefulWidget {
  const SettingsSheet({super.key, this.onDataChanged});
  final VoidCallback? onDataChanged;
  @override
  State<SettingsSheet> createState() => _SettingsSheetState();
}

class _SettingsSheetState extends State<SettingsSheet> {
  bool busy = false;
  void msg(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  Future<void> doBackup() async {
    setState(() => busy = true);
    try {
      final f = await Backup.exportFile();
      await SharePlus.instance.share(ShareParams(files: [XFile(f.path, mimeType: 'application/octet-stream')], subject: 'Финтрекер: копия данных', text: 'Резервная копия базы Финтрекера'));
    } catch (e) {
      msg(errText(e));
    } finally {
      if (mounted) setState(() => busy = false);
    }
  }
  Future<void> doRestore() async {
    try {
      final picked = await FilePicker.pickFile(dialogTitle: 'Выберите файл копии (.db)');
      if (picked == null || !mounted) return;
      final ok = await showDialog<bool>(context: context, builder: (c) => AlertDialog(backgroundColor: Th.card, title: Text('Восстановить данные?', style: TextStyle(color: Th.text)), content: Text('Текущие записи будут заменены содержимым файла.', style: TextStyle(color: Th.muted)), actions: [TextButton(onPressed: () => Navigator.pop(c, false), child: Text('Отмена')), TextButton(onPressed: () => Navigator.pop(c, true), child: Text('Восстановить', style: TextStyle(color: Th.red)))]));
      if (ok != true || !mounted) return;
      setState(() => busy = true);
      final bytes = await picked.readAsBytes();
      await Backup.restoreFrom(bytes);
      widget.onDataChanged?.call();
      msg('Данные восстановлены ✓');
    } catch (e) {
      msg(errText(e));
    } finally {
      if (mounted) setState(() => busy = false);
    }
  }
  @override
  Widget build(BuildContext context) {
    return Padding(padding: EdgeInsets.fromLTRB(18, 18, 18, MediaQuery.of(context).viewInsets.bottom + 24), child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.start, children: [
      Text('Настройки', style: TextStyle(fontSize: 20, fontWeight: FontWeight.w900, color: Th.text)),
      SizedBox(height: 16),
      Text('Тема', style: TextStyle(color: Th.muted, fontSize: 13)),
      SizedBox(height: 8),
      ValueListenableBuilder<ThemeMode>(valueListenable: themeModeVN, builder: (c, m, _) => SegmentedButton<ThemeMode>(showSelectedIcon: false, segments: [ButtonSegment(value: ThemeMode.system, label: Text('Система')), ButtonSegment(value: ThemeMode.light, label: Text('Светлая')), ButtonSegment(value: ThemeMode.dark, label: Text('Тёмная'))], selected: {m}, onSelectionChanged: (v) => Prefs.setTheme(v.first))),
      SizedBox(height: 20),
      Text('Данные', style: TextStyle(color: Th.muted, fontSize: 13)),
      SizedBox(height: 8),
      Card(child: Column(children: [
        ListTile(leading: Icon(Icons.save_alt, color: Th.accent), title: Text('Сохранить копию базы', style: TextStyle(color: Th.text)), subtitle: Text('Файл .db через «Поделиться»', style: TextStyle(color: Th.muted, fontSize: 12)), onTap: busy ? null : doBackup),
        Divider(height: 1, color: Th.line),
        ListTile(leading: Icon(Icons.restore, color: Th.accent), title: Text('Восстановить из файла', style: TextStyle(color: Th.text)), subtitle: Text('Заменит текущие данные', style: TextStyle(color: Th.muted, fontSize: 12)), onTap: busy ? null : doRestore),
      ])),
      if (busy) Padding(padding: EdgeInsets.only(top: 14), child: Center(child: CircularProgressIndicator(color: Th.accent))),
      SizedBox(height: 12),
      Text('Данные хранятся только на этом телефоне. Копию лучше хранить в облаке или на компьютере.', style: TextStyle(color: Th.muted, fontSize: 11)),
    ]));
  }
}

class App extends StatefulWidget {
  const App({super.key});
  @override
  State<App> createState() => _AppState();
}

class _AppState extends State<App> with WidgetsBindingObserver {
  int tab = 0;
  int tick = 0;
  ThemeMode mode = Prefs.mode;
  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addObserver(this);
    themeModeVN.addListener(_onModeChanged);
  }
  @override
  void dispose() {
    themeModeVN.removeListener(_onModeChanged);
    WidgetsBinding.instance.removeObserver(this);
    super.dispose();
  }
  void _onModeChanged() {
    if (mounted) setState(() => mode = themeModeVN.value);
  }
  @override
  void didChangePlatformBrightness() {
    if (mounted) setState(() {});
  }
  void refresh() => setState(() => tick++);
  bool get isDark => mode == ThemeMode.dark || (mode == ThemeMode.system && WidgetsBinding.instance.platformDispatcher.platformBrightness == Brightness.dark);
  @override
  Widget build(BuildContext context) {
    Th.useDark(isDark);
    return MaterialApp(
      title: 'Финтрекер',
      debugShowCheckedModeBanner: false,
      theme: Th.theme(false),
      darkTheme: Th.theme(true),
      themeMode: mode,
      home: Scaffold(
        body: IndexedStack(index: tab, children: [DiaryScreen(tick: tick, onChanged: refresh), AddScreen(onSaved: refresh), ReceiptScreen(onSaved: refresh), ForecastScreen(tick: tick), SearchScreen(tick: tick)]),
        bottomNavigationBar: NavigationBar(selectedIndex: tab, onDestinationSelected: (i) => setState(() => tab = i), destinations: [NavigationDestination(icon: Icon(Icons.receipt_long_outlined), selectedIcon: Icon(Icons.receipt_long), label: 'Лента'), NavigationDestination(icon: Icon(Icons.add_circle_outline), selectedIcon: Icon(Icons.add_circle), label: 'Добавить'), NavigationDestination(icon: Icon(Icons.photo_camera_outlined), selectedIcon: Icon(Icons.photo_camera), label: 'Чек'), NavigationDestination(icon: Icon(Icons.event_repeat_outlined), selectedIcon: Icon(Icons.event_repeat), label: 'Покупки'), NavigationDestination(icon: Icon(Icons.search_outlined), selectedIcon: Icon(Icons.search), label: 'Поиск')]),
      ),
    );
  }
}
class DiaryScreen extends StatefulWidget { final int tick; final VoidCallback onChanged; const DiaryScreen({super.key, required this.tick, required this.onChanged}); @override State<DiaryScreen> createState() => _DiaryScreenState(); }
class _DiaryScreenState extends State<DiaryScreen> {
  late Future<List<Map>> data; bool exporting = false;
  @override void initState() { super.initState(); load(); }
  @override void didUpdateWidget(covariant DiaryScreen o) { super.didUpdateWidget(o); if (o.tick != widget.tick) load(); }
  void load() => data = DB.getAll();
  void snack(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  void openSettings() {
    showModalBottomSheet(context: context, isScrollControlled: true, backgroundColor: Th.card, shape: RoundedRectangleBorder(borderRadius: BorderRadius.vertical(top: Radius.circular(24))), builder: (ctx) => SettingsSheet(onDataChanged: () { if (mounted) setState(load); widget.onChanged(); }));
  }
  Future<void> editTx(Map tx) async {
    final id = tx['id'] as int;
    String type = (tx['type'] as String?) ?? 'expense';
    String cat = (tx['category'] as String?) ?? Cats.expense.last;
    DateTime date = DateTime.parse(tx['date'] as String);
    final amtC = TextEditingController(text: (tx['amount'] as num).toStringAsFixed(2));
    final descC = TextEditingController(text: (tx['description'] as String?) ?? '');
    final ok = await showModalBottomSheet<bool>(context: context, isScrollControlled: true, backgroundColor: Th.card, shape: RoundedRectangleBorder(borderRadius: BorderRadius.vertical(top: Radius.circular(24))), builder: (ctx) => Padding(padding: EdgeInsets.fromLTRB(18, 18, 18, MediaQuery.of(ctx).viewInsets.bottom + 18), child: StatefulBuilder(builder: (ctx, set) {
      final cats = type == 'expense' ? Cats.expense : Cats.income;
      if (!cats.contains(cat)) cat = cats.first;
      return Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.start, children: [
        Text('Изменить запись', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800, color: Th.text)),
        SizedBox(height: 14),
        SegmentedButton<String>(segments: [ButtonSegment(value: 'expense', label: Text('Расход')), ButtonSegment(value: 'income', label: Text('Доход'))], selected: {type}, onSelectionChanged: (v) => set(() { type = v.first; cat = v.first == 'expense' ? Cats.expense.first : Cats.income.first; })),
        SizedBox(height: 14),
        TextField(controller: amtC, keyboardType: TextInputType.numberWithOptions(decimal: true), decoration: InputDecoration(labelText: 'Сумма')),
        if (type == 'expense') ...[
          SizedBox(height: 12),
          TextField(controller: descC, decoration: InputDecoration(labelText: 'Что купили')),
        ],
        SizedBox(height: 12),
        DropdownButtonFormField<String>(value: cats.contains(cat) ? cat : cats.first, isExpanded: true, items: cats.map((c) => DropdownMenuItem(value: c, child: Text(c))).toList(), onChanged: (v) => set(() => cat = v!), decoration: InputDecoration(labelText: 'Категория')),
        SizedBox(height: 12),
        Card(child: ListTile(leading: Icon(Icons.calendar_month, color: Th.text), title: Text('Дата', style: TextStyle(color: Th.text)), subtitle: Text('${date.day}.${date.month}.${date.year}', style: TextStyle(color: Th.muted)), onTap: () async { final pd = await showDatePicker(context: ctx, initialDate: date, firstDate: DateTime(2020), lastDate: DateTime(2100)); if (pd != null) set(() => date = pd); })),
        SizedBox(height: 14),
        ElevatedButton(onPressed: () => Navigator.pop(ctx, true), child: Text('Сохранить')),
      ]);
    })));
    if (ok == true) {
      final a = double.tryParse(amtC.text.replaceAll(' ', '').replaceAll(',', '.').trim());
      if (a == null || a <= 0) {
        snack('Сумма должна быть больше нуля');
      } else {
        await DB.update(id, type: type, amount: a, category: cat, description: type == 'expense' ? descC.text.trim() : '', date: date);
        setState(load);
        widget.onChanged();
        snack('Изменено ✓');
      }
    }
    amtC.dispose();
    descC.dispose();
  }
  Future<void> exportDialog() async {
    final now = DateTime.now(); DateTime start = DateTime(now.year, now.month, 1), end = DateTime(now.year, now.month + 1, 0); String mode = 'month';
    final picked = <String>{};
    final ok = await showDialog<bool>(context: context, builder: (ctx) => StatefulBuilder(builder: (ctx, set) => AlertDialog(backgroundColor: Th.card, title: Text('Отчёт в Excel', style: TextStyle(color: Th.text)), content: SizedBox(width: 330, child: SingleChildScrollView(child: Column(mainAxisSize: MainAxisSize.min, crossAxisAlignment: CrossAxisAlignment.start, children: [
      Text('Период:', style: TextStyle(color: Th.muted, fontSize: 13)),
      SizedBox(height: 8),
      SegmentedButton<String>(segments: [ButtonSegment(value: 'month', label: Text('Месяц')), ButtonSegment(value: 'year', label: Text('Год')), ButtonSegment(value: 'all', label: Text('Всё'))], selected: {mode}, onSelectionChanged: (v) => set(() { mode = v.first; if (mode == 'month') { start = DateTime(now.year, now.month, 1); end = DateTime(now.year, now.month + 1, 0); } else if (mode == 'year') { start = DateTime(now.year, 1, 1); end = DateTime(now.year, 12, 31); } else { start = DateTime(2020, 1, 1); end = DateTime(2100, 12, 31); } })),
      SizedBox(height: 12),
      InkWell(onTap: () async { final range = await showDateRangePicker(context: ctx, firstDate: DateTime(2020), lastDate: DateTime(2100), initialDateRange: DateTimeRange(start: start, end: end)); if (range != null) set(() { start = range.start; end = range.end; mode = 'custom'; }); }, child: Container(padding: EdgeInsets.all(12), decoration: BoxDecoration(color: Th.cardL, borderRadius: BorderRadius.circular(12)), child: Row(children: [Icon(Icons.date_range, color: Th.muted, size: 18), SizedBox(width: 8), Expanded(child: Text('${start.day}.${start.month}.${start.year} — ${end.day}.${end.month}.${end.year}', style: TextStyle(color: Th.text, fontSize: 13))), Text('✎', style: TextStyle(color: Th.muted))]))),
      SizedBox(height: 14),
      Text('Категории расходов:', style: TextStyle(color: Th.muted, fontSize: 13)),
      SizedBox(height: 8),
      Wrap(spacing: 6, runSpacing: 6, children: [
        FilterChip(label: Text('Все', style: TextStyle(fontSize: 12)), selected: picked.isEmpty, onSelected: (_) => set(picked.clear)),
        ...Cats.expense.map((c) => FilterChip(label: Text(c, style: TextStyle(fontSize: 12)), selected: picked.contains(c), onSelected: (v) => set(() { if (v) { picked.add(c); } else { picked.remove(c); } }))),
      ]),
      SizedBox(height: 8),
      Text(picked.isEmpty ? 'В отчёт попадут все записи за период' : 'В отчёт попадут только расходы: ${picked.join(', ')}', style: TextStyle(color: Th.muted, fontSize: 11)),
    ]))), actions: [TextButton(onPressed: () => Navigator.pop(ctx, false), child: Text('Отмена')), ElevatedButton(onPressed: () => Navigator.pop(ctx, true), child: Text('Создать'))])));
    if (ok != true || !mounted) return; setState(() => exporting = true);
    try { final box = context.findRenderObject() as RenderBox?; await ExcelExport.exportAndShare(start: start, end: end, categories: picked.isEmpty ? null : picked, shareOrigin: box != null ? box.localToGlobal(Offset.zero) & box.size : const Rect.fromLTWH(0, 0, 100, 100)); } catch (e) { snack(errText(e)); } finally { if (mounted) setState(() => exporting = false); }
  }
  Widget _money(double v) {
    final fmt = NumberFormat.currency(locale: 'ru_RU', symbol: '₽', decimalDigits: 0);
    return Text(fmt.format(v), style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: v >= 0 ? Th.green : Th.red));
  }
  Widget _pill(String label, double v, Color c) => Expanded(child: Container(padding: EdgeInsets.symmetric(horizontal: 12, vertical: 9), decoration: BoxDecoration(color: c.withValues(alpha: 0.14), borderRadius: BorderRadius.circular(12)), child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Text(label, style: TextStyle(color: Th.muted, fontSize: 11)), SizedBox(height: 2), Text(NumberFormat.currency(locale: 'ru_RU', symbol: '₽', decimalDigits: 0).format(v), style: TextStyle(color: c, fontWeight: FontWeight.w800, fontSize: 14))])));
  Widget _balanceCard(double balance, double inc, double exp) => Card(child: Padding(padding: EdgeInsets.all(16), child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
    Text('Текущий баланс', style: TextStyle(color: Th.muted, fontSize: 13)),
    SizedBox(height: 2),
    _money(balance),
    SizedBox(height: 12),
    Row(children: [_pill('Доходы', inc, Th.green), SizedBox(width: 10), _pill('Расходы', exp, Th.red)]),
  ])));
  @override Widget build(BuildContext context) => SafeArea(child: RefreshIndicator(color: Th.accent, onRefresh: () async => setState(load), child: FutureBuilder<List<Map>>(future: data, builder: (c, s) { final items = s.data ?? []; double inc = 0, exp = 0; for (final t in items) { final a = (t['amount'] as num).toDouble(); if (t['type'] == 'income') { inc += a; } else { exp += a; } } return ListView(padding: EdgeInsets.fromLTRB(16,12,16,100), children: [Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Text('Лента', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 4), Text('Доходы, расходы и баланс', style: TextStyle(color: Th.muted))]), IconButton(style: IconButton.styleFrom(backgroundColor: Th.cardL), onPressed: openSettings, icon: Icon(Icons.settings_outlined, color: Th.text), tooltip: 'Настройки'), SizedBox(width: 8), IconButton.filled(style: IconButton.styleFrom(backgroundColor: Th.accent), onPressed: exporting ? null : exportDialog, icon: exporting ? SizedBox(width: 18, height: 18, child: CircularProgressIndicator(strokeWidth: 2, color: Colors.white)) : Icon(Icons.table_chart_outlined), tooltip: 'Отчёт в Excel')]), SizedBox(height: 16), _balanceCard(inc - exp, inc, exp), SizedBox(height: 4), if (items.isEmpty) ...[SizedBox(height: 40), Icon(Icons.receipt_long_outlined, size: 48, color: Th.muted), SizedBox(height: 16), Text('Пока пусто', textAlign: TextAlign.center, style: TextStyle(fontSize: 18, fontWeight: FontWeight.w700, color: Th.text)), SizedBox(height: 8), Text('Добавьте первую запись\nили сфотографируйте чек', textAlign: TextAlign.center, style: TextStyle(color: Th.muted))], ..._buildDays(items), if (items.isNotEmpty) Padding(padding: EdgeInsets.only(top: 12), child: Text('Нажатие — изменить • долгое — удалить', textAlign: TextAlign.center, style: TextStyle(color: Th.muted, fontSize: 12)))]); })));
  List<Widget> _buildDays(List<Map> items) {
    final byDay = <String, List<Map>>{}; for (final tx in items) byDay.putIfAbsent(tx['date'] as String, () => []).add(tx);
    final days = byDay.keys.toList()..sort((a,b) => b.compareTo(a)); final fmt = NumberFormat.currency(locale: 'ru_RU', symbol: '₽', decimalDigits: 0);
    return days.map((day) { final list = byDay[day]!; final dt = DateTime.parse(day); final now = DateTime.now(); final today = DateTime(now.year, now.month, now.day); String title = dt == today ? 'Сегодня' : dt == today.subtract(Duration(days: 1)) ? 'Вчера' : DateFormat('d MMMM, EEEE', 'ru_RU').format(dt); double dInc = 0, dExp = 0; for (final t in list) { final a = (t['amount'] as num).toDouble(); if (t['type'] == 'income') { dInc += a; } else { dExp += a; } } return Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Padding(padding: EdgeInsets.only(top: 12, bottom: 8), child: Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [Text(title, style: TextStyle(fontSize: 15, fontWeight: FontWeight.w800, color: Th.accent)), Row(children: [if (dInc > 0) Text('+${fmt.format(dInc)}', style: TextStyle(color: Th.green, fontSize: 13, fontWeight: FontWeight.w700)), if (dInc > 0 && dExp > 0) SizedBox(width: 8), if (dExp > 0) Text('−${fmt.format(dExp)}', style: TextStyle(color: Th.muted, fontSize: 13))])])), ...list.map((tx) { final cat = tx['category'] as String; final desc = (tx['description'] as String?) ?? ''; final amt = (tx['amount'] as num).toDouble(); final id = tx['id'] as int; final isInc = tx['type'] == 'income'; final tint = isInc ? Th.green : Cats.color(cat); return Card(margin: EdgeInsets.only(bottom: 8), child: ListTile(dense: true, onTap: () => editTx(tx), onLongPress: () async { final ok = await showDialog<bool>(context: context, builder: (c) => AlertDialog(backgroundColor: Th.card, title: Text('Удалить?', style: TextStyle(color: Th.text)), content: Text('${desc.isEmpty ? cat : desc} — ${amt.toStringAsFixed(0)} ₽', style: TextStyle(color: Th.muted)), actions: [TextButton(onPressed: () => Navigator.pop(c, false), child: Text('Отмена')), TextButton(onPressed: () => Navigator.pop(c, true), child: Text('Удалить', style: TextStyle(color: Th.red)))])); if (ok == true) { await DB.delete(id); setState(load); if (mounted) widget.onChanged(); } }, leading: Container(width: 36, height: 36, decoration: BoxDecoration(color: tint.withValues(alpha: 0.16), borderRadius: BorderRadius.circular(10)), alignment: Alignment.center, child: Text(isInc ? '💰' : Cats.icon(cat), style: TextStyle(fontSize: 18))), title: Text(desc.isEmpty ? cat : desc, maxLines: 2, overflow: TextOverflow.ellipsis, style: TextStyle(fontWeight: FontWeight.w600, fontSize: 14, color: Th.text)), subtitle: Text(cat, style: TextStyle(color: Th.muted, fontSize: 12)), trailing: Text('${isInc ? '+' : '−'}${amt.toStringAsFixed(2)} ₽', style: TextStyle(fontWeight: FontWeight.w800, fontSize: 14, color: isInc ? Th.green : Th.text)))); }), ]); }).toList();
  }
}
class AddScreen extends StatefulWidget { final VoidCallback onSaved; const AddScreen({super.key, required this.onSaved}); @override State<AddScreen> createState() => _AddScreenState(); }
class _AddScreenState extends State<AddScreen> {
  final amtC = TextEditingController(); final descC = TextEditingController(); String type = 'expense'; String cat = 'Продукты'; DateTime date = DateTime.now(); final speech = SpeechToText(); bool listening = false;
  @override void dispose() { amtC.dispose(); descC.dispose(); speech.stop(); super.dispose(); }
  Future<void> save() async {
    final a = double.tryParse(amtC.text.replaceAll(' ', '').replaceAll(',', '.').trim());
    if (a == null || a <= 0) { snack('Введите сумму'); return; }
    final desc = type == 'expense' ? descC.text.trim() : '';
    if (type == 'expense' && desc.isEmpty) { snack('Напишите, что купили'); return; }
    await DB.add(type, a, cat, desc, date, 'manual');
    amtC.clear(); descC.clear(); widget.onSaved(); snack('Сохранено ✓');
  }
  void snack(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  void applyVoice(String words) {
    final low = words.toLowerCase().replaceAll('ё', 'е');
    final amount = Money.parse(words);
    final rest = Money.strip(words);
    const incomeWords = ['доход', 'зарплат', 'получила', 'получил', 'аванс', 'фриланс', 'кэшбэк', 'кешбэк', 'перевод', 'продала', 'продал', 'заработала', 'заработал', 'премия', 'подарили', 'вернули'];
    final isIncome = incomeWords.any(low.contains);
    setState(() {
      type = isIncome ? 'income' : 'expense';
      if (amount != null && amount > 0) amtC.text = Money.format(amount);
      if (isIncome) {
        descC.clear();
        if (low.contains('аванс')) { cat = 'Аванс'; }
        else if (low.contains('фриланс') || low.contains('подработ')) { cat = 'Фриланс'; }
        else if (low.contains('кэшбэк') || low.contains('кешбэк')) { cat = 'Кэшбэк'; }
        else if (low.contains('подар') || low.contains('подарили')) { cat = 'Подарок'; }
        else if (low.contains('возврат') || low.contains('вернули')) { cat = 'Возврат долга'; }
        else if (low.contains('процент')) { cat = 'Проценты'; }
        else if (low.contains('прода')) { cat = 'Продажа вещей'; }
        else { cat = 'Зарплата'; }
      } else {
        if (rest.isNotEmpty) descC.text = rest;
        final c = Cats.classify(rest.isEmpty ? low : rest);
        if (c != 'Прочее') cat = c;
      }
    });
  }
  Future<void> voice() async {
    if (listening) { await speech.stop(); setState(() => listening = false); return; }
    final ok = await speech.initialize(onError: (e) { snack('Проблема с распознаванием. Проверьте доступ к микрофону.'); setState(() => listening = false); });
    if (!ok) { snack('Распознавание недоступно'); return; }
    setState(() => listening = true);
    await speech.listen(localeId: 'ru_RU', listenFor: const Duration(seconds: 15), pauseFor: const Duration(seconds: 3), onResult: (r) {
      applyVoice(r.recognizedWords);
      if (r.finalResult && mounted) setState(() => listening = false);
    });
  }
  @override Widget build(BuildContext context) { final cats = type == 'expense' ? Cats.expense : Cats.income; if (!cats.contains(cat)) cat = cats.first; return SafeArea(child: ListView(padding: EdgeInsets.fromLTRB(16,12,16,100), children: [Text('Добавить запись', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 6), Text('Вручную или голосом', style: TextStyle(color: Th.muted)), SizedBox(height: 16), SegmentedButton<String>(segments: [ButtonSegment(value: 'expense', label: Text('Расход'), icon: Icon(Icons.arrow_upward, size: 18)), ButtonSegment(value: 'income', label: Text('Доход'), icon: Icon(Icons.arrow_downward, size: 18))], selected: {type}, onSelectionChanged: (v) => setState(() { type = v.first; cat = type == 'expense' ? 'Продукты' : 'Зарплата'; })), SizedBox(height: 16), TextField(controller: amtC, keyboardType: TextInputType.numberWithOptions(decimal: true), style: TextStyle(fontSize: 22, fontWeight: FontWeight.w800, color: Th.text), decoration: InputDecoration(labelText: 'Сумма', hintText: '350', prefixIcon: Icon(Icons.currency_ruble))), SizedBox(height: 14), if (type == 'expense') ...[TextField(controller: descC, decoration: InputDecoration(labelText: 'Что купили', hintText: 'творог, такси'), onChanged: (t) { if (t.length >= 3) { final s = Cats.classify(t); if (s != 'Прочее' && s != cat) setState(() => cat = s); } }), SizedBox(height: 14)], DropdownButtonFormField<String>(value: cat, isExpanded: true, items: cats.map((c) => DropdownMenuItem(value: c, child: Text(c))).toList(), onChanged: (v) => setState(() => cat = v!), decoration: InputDecoration(labelText: 'Категория')), SizedBox(height: 14), Card(child: ListTile(leading: Icon(Icons.calendar_month, color: Th.text), title: Text('Дата', style: TextStyle(color: Th.text)), subtitle: Text('${date.day}.${date.month}.${date.year}', style: TextStyle(color: Th.muted)), onTap: () async { final pd = await showDatePicker(context: context, initialDate: date, firstDate: DateTime(2020), lastDate: DateTime(2100)); if (pd != null) setState(() => date = pd); })), SizedBox(height: 18), ElevatedButton.icon(onPressed: save, icon: Icon(Icons.save), label: Text('Сохранить')), SizedBox(height: 12), OutlinedButton.icon(onPressed: voice, style: OutlinedButton.styleFrom(side: BorderSide(color: listening ? Th.red : Th.cardL, width: 1.5)), icon: Icon(listening ? Icons.stop_circle : Icons.mic, color: listening ? Th.red : null), label: Text(listening ? 'Говорите… нажмите для остановки' : '🎤 Продиктовать')), SizedBox(height: 8), Text(type == 'expense' ? 'Пример: «Такси 1050» или «Потратила 68,99 на творог»' : 'Пример: «Доход зарплата 45000»', textAlign: TextAlign.center, style: TextStyle(color: Th.muted, fontSize: 12))])); }
}
class ReceiptScreen extends StatefulWidget { final VoidCallback onSaved; const ReceiptScreen({super.key, required this.onSaved}); @override State<ReceiptScreen> createState() => _ReceiptScreenState(); }
class _ReceiptScreenState extends State<ReceiptScreen> {
  bool loading = false; String? status; List<_Item> items = []; List<String> itemCats = []; double total = 0; DateTime rDate = DateTime.now(); String store = '';
  Future<void> scan(ImageSource src) async {
    final img = await ImagePicker().pickImage(source: src, imageQuality: 95, maxWidth: 2400);
    if (img == null) return;
    setState(() { loading = true; status = null; });
    try {
      final text = await Ocr.read(img.path, onStatus: (s) { if (mounted) setState(() => status = s); });
      final r = ReceiptParser.parse(text);
      setState(() { items = r.items; itemCats = r.items.map((i) => Cats.classify(i.name)).toList(); total = r.total; store = r.store; rDate = r.date ?? DateTime.now(); status = null; });
      if (r.items.isEmpty && mounted) snack('Позиции не найдены. Сфотографируйте чек ровнее и целиком.');
    } catch (e) { snack(errText(e)); } finally { if (mounted) setState(() => loading = false); }
  }
  double get itemsSum => items.fold(0, (s, i) => s + i.amount);
  Future<void> edit(int i) async { final it = items[i]; final nc = TextEditingController(text: it.name); final ac = TextEditingController(text: it.amount.toStringAsFixed(2)); String c = itemCats[i]; final ok = await showModalBottomSheet<bool>(context: context, isScrollControlled: true, backgroundColor: Th.card, shape: RoundedRectangleBorder(borderRadius: BorderRadius.vertical(top: Radius.circular(24))), builder: (ctx) => Padding(padding: EdgeInsets.fromLTRB(18, 18, 18, MediaQuery.of(ctx).viewInsets.bottom + 18), child: StatefulBuilder(builder: (ctx, set) => Column(mainAxisSize: MainAxisSize.min, children: [Text('Позиция чека', style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800, color: Th.text)), SizedBox(height: 16), TextField(controller: nc, decoration: InputDecoration(labelText: 'Название')), SizedBox(height: 12), TextField(controller: ac, keyboardType: TextInputType.numberWithOptions(decimal: true), decoration: InputDecoration(labelText: 'Сумма')), SizedBox(height: 12), DropdownButtonFormField<String>(value: c, isExpanded: true, items: Cats.expense.map((c) => DropdownMenuItem(value: c, child: Text(c))).toList(), onChanged: (v) => set(() => c = v!), decoration: InputDecoration(labelText: 'Категория')), SizedBox(height: 16), ElevatedButton(onPressed: () => Navigator.pop(ctx, true), child: Text('Сохранить'))])))); if (ok == true) { final a = double.tryParse(ac.text.replaceAll(',', '.')) ?? it.amount; setState(() { it.name = nc.text.trim(); it.amount = a; itemCats[i] = c; }); } nc.dispose(); ac.dispose(); }
  Future<void> saveAll() async { final valid = <MapEntry<_Item, String>>[]; for (int i = 0; i < items.length; i++) if (items[i].amount > 0 && items[i].name.trim().isNotEmpty) valid.add(MapEntry(items[i], itemCats[i])); if (valid.isEmpty) { snack('Нет позиций'); return; } for (final e in valid) await DB.add('expense', e.key.amount, e.value, e.key.name, rDate, 'receipt_photo'); setState(() { items = []; itemCats = []; total = 0; store = ''; }); widget.onSaved(); snack('Сохранено: ${valid.length} позиций ✓'); }
  void snack(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  @override Widget build(BuildContext context) => SafeArea(child: ListView(padding: EdgeInsets.fromLTRB(16,12,16,100), children: [Text('Чек по фото', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 6), Text('Распознаёт русский текст. Первый раз скачает словарь ~4 МБ, потом офлайн.', style: TextStyle(color: Th.muted, fontSize: 13)), SizedBox(height: 16), Row(children: [Expanded(child: ElevatedButton.icon(onPressed: loading ? null : () => scan(ImageSource.camera), icon: Icon(Icons.photo_camera), label: Text('Снять'))), SizedBox(width: 12), Expanded(child: ElevatedButton.icon(onPressed: loading ? null : () => scan(ImageSource.gallery), style: ElevatedButton.styleFrom(backgroundColor: Color(0xFF2563EB)), icon: Icon(Icons.photo_library_outlined), label: Text('Галерея')))]), if (loading) ...[SizedBox(height: 28), Center(child: CircularProgressIndicator(color: Th.accent)), SizedBox(height: 8), Center(child: Text(status ?? 'Читаю чек…', textAlign: TextAlign.center, style: TextStyle(color: Th.muted)))], if (items.isNotEmpty) ...[SizedBox(height: 16), Card(child: Padding(padding: EdgeInsets.all(16), child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Text(store.isEmpty ? 'Чек' : store, style: TextStyle(fontSize: 18, fontWeight: FontWeight.w800, color: Th.text)), SizedBox(height: 4), InkWell(onTap: () async { final pd = await showDatePicker(context: context, initialDate: rDate, firstDate: DateTime(2020), lastDate: DateTime(2100)); if (pd != null) setState(() => rDate = pd); }, child: Text('${rDate.day}.${rDate.month}.${rDate.year} ✎', style: TextStyle(color: Th.muted))), SizedBox(height: 8), Text('Позиций: ${items.length} • сумма: ${itemsSum.toStringAsFixed(2)} ₽', style: TextStyle(fontWeight: FontWeight.w700, color: Th.text)), if (total > 0 && (itemsSum - total).abs() > 1) Padding(padding: EdgeInsets.only(top: 6), child: Text('⚠ Сумма позиций отличается от итога чека на ${(itemsSum - total).abs().toStringAsFixed(2)} ₽', style: TextStyle(color: Th.yellow, fontSize: 13)))]))), SizedBox(height: 12), ...List.generate(items.length, (i) { final it = items[i]; return Card(margin: EdgeInsets.only(bottom: 8), child: ListTile(onTap: () => edit(i), onLongPress: () => setState(() { items.removeAt(i); itemCats.removeAt(i); }), title: Text(it.name, maxLines: 2, overflow: TextOverflow.ellipsis, style: TextStyle(fontWeight: FontWeight.w600, color: Th.text)), subtitle: Text('${itemCats[i]} • ${Money.format(it.qty)} ${it.unit} × ${it.price.toStringAsFixed(2)} ₽', style: TextStyle(color: Th.muted, fontSize: 12)), trailing: Row(mainAxisSize: MainAxisSize.min, children: [Text('${it.amount.toStringAsFixed(2)} ₽', style: TextStyle(fontWeight: FontWeight.w800, color: Th.text)), SizedBox(width: 4), Icon(Icons.edit, size: 16, color: Th.muted)]))); }), SizedBox(height: 12), ElevatedButton.icon(onPressed: saveAll, icon: Icon(Icons.save), label: Text('Сохранить все позиции')), SizedBox(height: 8), Text('Нажатие — исправить • долгое — удалить', textAlign: TextAlign.center, style: TextStyle(color: Th.muted, fontSize: 12))]])); }
class _Item { String name; double qty, price, amount; String unit; _Item({required this.name, this.qty = 1, required this.price, required this.amount, this.unit = 'шт'}); }

class Money {
  static const _words = <String, int>{'ноль':0,'один':1,'одна':1,'два':2,'две':2,'три':3,'четыре':4,'пять':5,'шесть':6,'семь':7,'восемь':8,'девять':9,'десять':10,'одиннадцать':11,'двенадцать':12,'тринадцать':13,'четырнадцать':14,'пятнадцать':15,'шестнадцать':16,'семнадцать':17,'восемнадцать':18,'девятнадцать':19,'двадцать':20,'тридцать':30,'сорок':40,'пятьдесят':50,'шестьдесят':60,'семьдесят':70,'восемьдесят':80,'девяносто':90,'сто':100,'двести':200,'триста':300,'четыреста':400,'пятьсот':500,'шестьсот':600,'семьсот':700,'восемьсот':800,'девятьсот':900};
  static bool _isThousands(String w) => w == 'тысяча' || w == 'тысячи' || w == 'тысяч';
  static const _currency = {'руб','рубль','рубля','рублей','р','коп','копейка','копейки','копеек','₽'};
  static const _fillers = {'потратила','потратил','купила','купил','заплатила','заплатил','истратила','истратил','стоит','цена','на','за','и','в','с','по','мне','мной','было','это'};
  static double? parse(String raw) {
    final t = raw.toLowerCase().replaceAll('ё', 'е').replaceAll('\u00a0', ' ');
    final kop = RegExp(r'(\d[\d ]*)\s*(?:руб[\u0430-\u044f]*|р\.?|₽)?\s*(?:и\s*)?(\d{1,2})\s*коп').firstMatch(t);
    if (kop != null) {
      final main = toNum(kop.group(1)!);
      final k = int.tryParse(kop.group(2)!);
      if (main != null && k != null) return main + k / 100;
    }
    final re = RegExp(r'\d{1,3}(?:[ ]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,3})?');
    final matches = re.allMatches(t).toList();
    if (matches.isNotEmpty) {
      for (final m in matches) {
        final tail = t.substring(m.end, m.end + 14 > t.length ? t.length : m.end + 14);
        if (RegExp(r'^\s*(₽|р\b|руб|рубл)').hasMatch(tail)) {
          final v = toNum(m.group(0)!);
          if (v != null && v > 0) return v;
        }
      }
      final values = matches.map((m) => toNum(m.group(0)!)).whereType<double>().toList();
      if (values.isNotEmpty) { values.sort(); return values.last; }
    }
    return _byWords(t);
  }
  static double? _byWords(String t) {
    final tokens = t.replaceAll(RegExp(r'[^\u0430-\u044f\s]'), ' ').split(RegExp(r'\s+')).where((w) => w.isNotEmpty).toList();
    if (tokens.isEmpty) return null;
    int total = 0, cur = 0; bool any = false;
    for (final w in tokens) {
      if (_isThousands(w)) { if (cur == 0) cur = 1; total += cur * 1000; cur = 0; any = true; continue; }
      final v = _words[w];
      if (v != null) { cur += v; any = true; }
    }
    if (!any) return null;
    return (total + cur).toDouble();
  }
  static double? toNum(String s) {
    var x = s.replaceAll(' ', '').replaceAll('\u00a0', '').replaceAll(',', '.');
    final parts = x.split('.');
    if (parts.length == 2) {
      final frac = parts[1];
      if (frac.length == 3 && parts[0].length <= 3) return double.tryParse(parts[0] + frac);
      return double.tryParse('${parts[0]}.$frac');
    }
    return double.tryParse(x);
  }
  static String strip(String raw) {
    final tokens = raw.toLowerCase().replaceAll('ё', 'е').replaceAll('\u00a0', ' ').split(RegExp(r'\s+'));
    final out = <String>[];
    for (final rawToken in tokens) {
      final tok = rawToken.replaceAll(RegExp(r'[^а-яa-z0-9.,-]'), '');
      if (tok.isEmpty) continue;
      if (RegExp(r'^\d').hasMatch(tok)) continue;
      if (_words.containsKey(tok) || _isThousands(tok) || _currency.contains(tok) || _fillers.contains(tok)) continue;
      out.add(tok);
    }
    final s = out.join(' ').trim();
    return s.length > 80 ? s.substring(0, 80) : s;
  }
  static String format(double v) => v == v.roundToDouble() ? v.toStringAsFixed(0) : v.toStringAsFixed(2);
}

class Ocr {
  static const _modelUrl = 'https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/master/rus.traineddata';
  static String? _ready;
  static Future<String> read(String imagePath, {void Function(String)? onStatus}) async {
    try {
      final dir = await _ensureModel(onStatus);
      final text = await TesseractOcr.extractText(imagePath, config: OCRConfig(language: 'rus', engine: OCREngine.tesseract, tessDataPath: dir, options: {TesseractConfig.pageSegMode: PageSegmentationMode.auto, TesseractConfig.preserveInterwordSpaces: '1'}));
      if (text.trim().isNotEmpty) return text;
    } catch (_) {}
    return _mlKit(imagePath);
  }
  static Future<String> _mlKit(String path) async {
    final rec = TextRecognizer(script: TextRecognitionScript.latin);
    try { final r = await rec.processImage(InputImage.fromFilePath(path)); return r.text; } finally { await rec.close(); }
  }
  static Future<String> _ensureModel(void Function(String)? onStatus) async {
    if (_ready != null) return _ready!;
    final base = await getApplicationSupportDirectory();
    final root = Directory(p.join(base.path, 'ocr'));
    final td = Directory(p.join(root.path, 'tessdata'));
    final f = File(p.join(td.path, 'rus.traineddata'));
    if (await f.exists() && await f.length() > 500000) return _ready = root.path;
    onStatus?.call('Загружаю русский словарь для распознавания (~4 МБ, только один раз)…');
    await td.create(recursive: true);
    final client = HttpClient();
    try {
      final req = await client.getUrl(Uri.parse(_modelUrl));
      final res = await req.close();
      if (res.statusCode != 200) throw Exception('Не удалось скачать словарь');
      final tmp = File('${f.path}.part');
      final sink = tmp.openWrite();
      await res.pipe(sink);
      if (await tmp.length() < 500000) throw Exception('Словарь скачался не полностью');
      await tmp.rename(f.path);
    } finally { client.close(force: true); }
    return _ready = root.path;
  }
}

class ReceiptData { final List<_Item> items; final double total; final String store; final DateTime? date; const ReceiptData({required this.items, required this.total, required this.store, this.date}); }

class ReceiptParser {
  static const _skip = ['итог','итого','скидк','начисл','баланс','карт','сумма','цена','кол-во','колво','количест','ндс','сдача','эквайр','оплат','наличн','безнал','кассир','смена','инн','ккт','приход','сайт','www','тел','адрес','магазин','словарь','артикул','состояни','когда','позици','заказ','спасибо','покупку','терминал','чек №','qr','штрих','серийн'];
  static const _stores = ['магнит','пятерочка','пятёрочка','лента','ашан','перекресток','перекрёсток','дикси','вкусвилл','метро','окей','светофор','самокат','магнолия','верный','табрис','бахетле','fix price','продмаг'];
  static bool _isSkip(String low) => _skip.any(low.contains);
  static ReceiptData parse(String raw) {
    final lines = raw.split('\n').map((e) => e.replaceAll('\u00a0', ' ').replaceAll(RegExp(r'\s+'), ' ').trim()).where((e) => e.isNotEmpty).toList();
    final items = <_Item>[]; double total = 0; DateTime? date; String pending = '';
    final money = RegExp(r'\d{1,3}(?:[ ]\d{3})*[.,]\d{2}');
    final qty = RegExp(r'(\d+(?:[.,]\d+)?)\s*(шт|кг|г|л)\.?', caseSensitive: false);
    for (final line in lines) {
      final low = line.toLowerCase().replaceAll('ё', 'е');
      if (low.length < 2) continue;
      final mt = RegExp(r'(?:итог|итого|к оплате|всего)[^\d]{0,12}([\d ]+[.,]\d{2})').firstMatch(low);
      if (mt != null) { final v = Money.toNum(mt.group(1)!); if (v != null) total = v; pending = ''; continue; }
      if (date == null) { final md = RegExp(r'(\d{2})[./](\d{2})[./](\d{2,4})').firstMatch(line); if (md != null) { var y = int.parse(md.group(3)!); if (y < 100) y += 2000; final d = DateTime(y, int.parse(md.group(2)!), int.parse(md.group(1)!)); if (d.year >= 2015 && d.year <= 2100) date = d; } }
      if (_isSkip(low)) { pending = ''; continue; }
      final ms = money.allMatches(line).toList();
      if (ms.isEmpty) {
        final n = _clean(line);
        if (n.isNotEmpty) pending = pending.isEmpty ? n : '$pending $n';
        continue;
      }
      final amount = Money.toNum(ms.last.group(0)!) ?? 0;
      var name = line;
      for (final m in ms.reversed) { name = name.replaceRange(m.start, m.end, ' '); }
      name = name.replaceAll(qty, ' ');
      name = _clean(name);
      if (name.length < 3 && pending.isNotEmpty) name = pending;
      pending = '';
      if (amount <= 0) continue;
      if (name.replaceAll(RegExp(r'[^а-яa-z]', caseSensitive: false), '').length < 3) continue;
      double q = 1; String unit = 'шт';
      final mq = qty.firstMatch(line);
      if (mq != null) { final v = Money.toNum(mq.group(1)!); if (v != null && v > 0) q = v; unit = mq.group(2)!.toLowerCase(); }
      items.add(_Item(name: _tidy(name), qty: q, price: amount, amount: amount, unit: unit));
    }
    if (total == 0 && items.isNotEmpty) total = items.fold<double>(0, (s, i) => s + i.amount);
    return ReceiptData(items: items, total: total, store: _findStore(raw), date: date);
  }
  static String _findStore(String raw) {
    final low = raw.toLowerCase().replaceAll('ё', 'е');
    for (final s in _stores) { if (low.contains(s)) return _cap(s); }
    for (final line in raw.split('\n')) {
      final t = line.trim();
      if (t.length < 3 || RegExp(r'\d').hasMatch(t)) continue;
      if (_isSkip(t.toLowerCase())) continue;
      return _cap(t);
    }
    return '';
  }
  static String _clean(String s) {
    final parts = s.replaceAll(RegExp(r'[^\u0430-\u044fa-zA-Z0-9.,%]+'), ' ').split(RegExp(r'\s+'));
    final out = <String>[];
    for (final w in parts) {
      if (w.isEmpty) continue;
      final core = w.replaceAll(RegExp(r'^[.,%]+|[.,%]+$'), '');
      if (core.isEmpty) continue;
      if (RegExp(r'^\d{3,}$').hasMatch(core)) continue;
      if (RegExp(r'^\d+[.,]\d+$').hasMatch(core)) continue;
      out.add(w);
    }
    var t = out.join(' ').replaceAll(RegExp(r'\s{2,}'), ' ').trim();
    t = t.replaceAll(RegExp(r'^[^\u0430-\u044fa-zA-Z0-9]+|[^\u0430-\u044fa-zA-Z0-9)]+$'), '').trim();
    return t;
  }
  static String _tidy(String s) {
    final t = _clean(s);
    if (t.isEmpty) return t;
    return t[0].toUpperCase() + t.substring(1).toLowerCase();
  }
  static String _cap(String s) => s.isEmpty ? s : s[0].toUpperCase() + s.substring(1);
}
class ForecastScreen extends StatefulWidget { final int tick; const ForecastScreen({super.key, required this.tick}); @override State<ForecastScreen> createState() => _ForecastScreenState(); }
class _ForecastScreenState extends State<ForecastScreen> {
  late Future<List<_Fc>> data;
  @override void initState() { super.initState(); load(); }
  @override void didUpdateWidget(covariant ForecastScreen o) { super.didUpdateWidget(o); if (o.tick != widget.tick) load(); }
  void load() => data = _build();
  static String norm(String raw) { var t = raw.toLowerCase(); t = t.replaceAll(RegExp(r'\d+[.,]?\d*\s*(мкг|мг|кг|гр|г|мл|л|шт|%)'), ' '); t = t.replaceAll(RegExp(r'[^а-яёa-z\s]'), ' '); t = t.replaceAll(RegExp(r'\b(шт|уп|пак|бут)\b'), ' '); return t.replaceAll(RegExp(r'\s+'), ' ').trim(); }
  static double med(List<double> v) { if (v.isEmpty) return 0; final s = [...v]..sort(); final n = s.length; return n.isOdd ? s[n ~/ 2] : (s[n ~/ 2 - 1] + s[n ~/ 2]) / 2; }
  static Future<List<_Fc>> _build() async {
    final all = await DB.getAll(type: 'expense'); if (all.isEmpty) return [];
    final now = DateTime.now(); final today = DateTime(now.year, now.month, now.day);
    final groups = <String, List<DateTime>>{}; final names = <String, String>{}; final cats = <String, String>{}; final prices = <String, List<double>>{};
    for (final tx in all) { final desc = (tx['description'] as String?) ?? ''; if (desc.length < 3) continue; final k = norm(desc); if (k.length < 3) continue; final d = DateTime.parse(tx['date'] as String); groups.putIfAbsent(k, () => []).add(d); names[k] = desc; cats[k] = (tx['category'] as String?) ?? 'Прочее'; prices.putIfAbsent(k, () => []).add((tx['amount'] as num).toDouble()); }
    final result = <_Fc>[];
    for (final e in groups.entries) {
      final dates = e.value.toSet().toList()..sort(); if (dates.length < 3) continue;
      final gaps = <double>[]; for (int i = 1; i < dates.length; i++) { final g = dates[i].difference(dates[i - 1]).inDays.toDouble(); if (g > 0) gaps.add(g); }
      if (gaps.length < 2) continue;
      final recent = gaps.length > 6 ? gaps.sublist(gaps.length - 6) : gaps;
      final m = med(recent); if (m < 1 || m > 120) continue;
      final gMin = recent.reduce((a, b) => a < b ? a : b); final gMax = recent.reduce((a, b) => a > b ? a : b);
      if (gMax > gMin * 3 + 2) continue;
      final errs = <double>[];
      for (int i = 3; i < dates.length; i++) { final pg = <double>[]; for (int j = 1; j < i; j++) pg.add(dates[j].difference(dates[j - 1]).inDays.toDouble()); final w = pg.length > 6 ? pg.sublist(pg.length - 6) : pg; final pred = dates[i - 1].add(Duration(days: med(w).round())); errs.add((dates[i].difference(pred).inDays).abs().toDouble()); }
      final mae = errs.isEmpty ? m : errs.reduce((a, b) => a + b) / errs.length;
      String conf; if (dates.length >= 4 && mae <= m * 0.25) conf = 'high'; else if (mae <= m * 0.5) conf = 'medium'; else continue;
      final last = dates.last; final from = last.add(Duration(days: gMin.round())); final to = last.add(Duration(days: gMax.round()));
      String status; if (today.isAfter(to)) status = 'overdue'; else if (!today.isBefore(from)) status = 'soon'; else status = 'stock';
      if (status == 'stock' && from.difference(today).inDays > 14) continue; if (status == 'overdue' && today.difference(to).inDays > m * 2) continue;
      final ps = prices[e.key] ?? [];
      result.add(_Fc(name: names[e.key] ?? '', cat: cats[e.key] ?? 'Прочее', dates: dates, med: m, gMin: gMin, gMax: gMax, from: from, to: to, lastPrice: ps.isNotEmpty ? ps.last : 0, priceMin: ps.isNotEmpty ? ps.reduce((a, b) => a < b ? a : b) : null, priceMax: ps.isNotEmpty ? ps.reduce((a, b) => a > b ? a : b) : null, conf: conf, status: status, count: dates.length));
    }
    const ord = {'overdue': 0, 'soon': 1, 'stock': 2};
    result.sort((a, b) { final o = ord[a.status]!.compareTo(ord[b.status]!); return o != 0 ? o : a.from.compareTo(b.from); });
    return result;
  }
  @override Widget build(BuildContext context) {
    final fmt = NumberFormat.currency(locale: 'ru_RU', symbol: '₽', decimalDigits: 0);
    return SafeArea(child: RefreshIndicator(color: Th.accent, onRefresh: () async => setState(load), child: FutureBuilder<List<_Fc>>(future: data, builder: (c, s) {
      final items = s.data ?? [];
      if (items.isEmpty) return ListView(padding: EdgeInsets.all(24), children: [SizedBox(height: 60), Icon(Icons.hourglass_empty, size: 48, color: Th.muted), SizedBox(height: 16), Text('Пока мало данных', textAlign: TextAlign.center, style: TextStyle(fontSize: 18, fontWeight: FontWeight.w700, color: Th.text)), SizedBox(height: 8), Text('Заносите чеки 2–3 недели —\nпрогноз появится автоматически', textAlign: TextAlign.center, style: TextStyle(color: Th.muted))]);
      final soon = items.where((f) => f.status == 'soon').toList(); final overdue = items.where((f) => f.status == 'overdue').toList(); final stock = items.where((f) => f.status == 'stock').toList();
      final ds = DateFormat('d.MM'); final df = DateFormat('d MMMM', 'ru_RU');
      Widget sec(String t, Color col) => Padding(padding: const EdgeInsets.only(top: 16, bottom: 8), child: Text(t, style: TextStyle(fontSize: 15, fontWeight: FontWeight.w800, color: col)));
      Widget card(_Fc f) {
        final cc = f.conf == 'high' ? Th.green : Th.yellow; final ct = f.conf == 'high' ? 'стабильно' : 'примерно';
        final sc = f.status == 'overdue' ? Th.yellow : f.status == 'soon' ? Th.green : Th.muted;
        return Card(margin: const EdgeInsets.only(bottom: 8), child: InkWell(borderRadius: BorderRadius.circular(20), onTap: () async {
          final hist = await DB.getAll(type: 'expense');
          final matched = hist.where((t) => norm((t['description'] as String?) ?? '') == norm(f.name)).toList()..sort((a, b) => (b['date'] as String).compareTo(a['date'] as String));
          if (!mounted) return;
          showModalBottomSheet(context: context, isScrollControlled: true, backgroundColor: Th.card, shape: RoundedRectangleBorder(borderRadius: BorderRadius.vertical(top: Radius.circular(24))), builder: (ctx) => DraggableScrollableSheet(expand: false, initialChildSize: 0.7, maxChildSize: 0.95, builder: (ctx, scroll) => ListView(controller: scroll, padding: EdgeInsets.all(18), children: [Text(f.name, style: TextStyle(fontSize: 20, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 4), Text('${f.count} покупок • каждые ~${f.med.round()} дн • цена ${fmt.format(f.priceMin ?? f.lastPrice)}${f.priceMax != null && f.priceMax != f.priceMin ? ' — ${fmt.format(f.priceMax!)}' : ''}', style: TextStyle(color: Th.muted, fontSize: 13)), SizedBox(height: 16), ...matched.map((tx) => Padding(padding: EdgeInsets.only(bottom: 8), child: Row(children: [SizedBox(width: 80, child: Text(df.format(DateTime.parse(tx['date'] as String)), style: TextStyle(color: Th.muted, fontSize: 13))), Expanded(child: Text((tx['description'] as String?) ?? '', maxLines: 1, overflow: TextOverflow.ellipsis, style: TextStyle(fontSize: 14, color: Th.text))), Text(fmt.format((tx['amount'] as num).toDouble()), style: TextStyle(fontWeight: FontWeight.w800, color: Th.text))])))])));
        }, child: Padding(padding: EdgeInsets.all(14), child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Row(children: [Container(width: 10, height: 10, decoration: BoxDecoration(color: cc, shape: BoxShape.circle)), SizedBox(width: 8), Expanded(child: Text(f.name, maxLines: 1, overflow: TextOverflow.ellipsis, style: TextStyle(fontSize: 15, fontWeight: FontWeight.w800, color: Th.text))), Text(ct, style: TextStyle(color: cc, fontSize: 12, fontWeight: FontWeight.w600))]), SizedBox(height: 6), Text(f.status == 'overdue' ? 'ожидалось ${ds.format(f.from)} — ${df.format(f.to)} — возможно, запас есть' : 'ожидается ${ds.format(f.from)} — ${df.format(f.to)}', style: TextStyle(color: sc, fontSize: 13, fontWeight: FontWeight.w700)), SizedBox(height: 4), Text('каждые ~${f.med.round()} дн • последний раз ${ds.format(f.lastDate)}, ${fmt.format(f.lastPrice)}', style: TextStyle(color: Th.muted, fontSize: 12))]))));
      }
      return ListView(padding: EdgeInsets.fromLTRB(16,12,16,100), children: [Text('Скоро купите', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 6), Text('Прогноз по повторным покупкам.\nПоявляется после 3+ покупок товара.', style: TextStyle(color: Th.muted, fontSize: 13)), if (soon.isNotEmpty) ...[sec('🔁 Пора покупать', Th.green), ...soon.map(card)], if (overdue.isNotEmpty) ...[sec('⏰ Ожидались раньше', Th.yellow), ...overdue.map(card)], if (stock.isNotEmpty) ...[sec('📦 Запас заканчивается', Th.muted), ...stock.map(card)]]);
    })));
  }
}
class _Fc { final String name, cat, conf, status; final List<DateTime> dates; final double med, gMin, gMax, lastPrice; final double? priceMin, priceMax; final DateTime from, to, lastDate; final int count; _Fc({required this.name, required this.cat, required this.dates, required this.med, required this.gMin, required this.gMax, required this.from, required this.to, required this.lastPrice, this.priceMin, this.priceMax, required this.conf, required this.status, required this.count}) : lastDate = dates.last; }

class SearchScreen extends StatefulWidget { final int tick; const SearchScreen({super.key, required this.tick}); @override State<SearchScreen> createState() => _SearchScreenState(); }
class _SearchScreenState extends State<SearchScreen> {
  final qC = TextEditingController(); List<Map> results = []; bool searched = false;
  @override void dispose() { qC.dispose(); super.dispose(); }
  Future<void> search() async { final q = qC.text.trim().toLowerCase(); if (q.isEmpty) return; final all = await DB.getAll(type: 'expense'); final m = all.where((t) { final d = ((t['description'] as String?) ?? '').toLowerCase(); return d.contains(q) || _ForecastScreenState.norm(d).contains(q); }).toList(); setState(() { results = m; searched = true; }); }
  @override Widget build(BuildContext context) {
    final fmt = NumberFormat.currency(locale: 'ru_RU', symbol: '₽'); final df = DateFormat('d MMMM yyyy', 'ru_RU');
    double sum = 0; double? mn, mx; for (final t in results) { final a = (t['amount'] as num).toDouble(); sum += a; mn = mn == null || a < mn ? a : mn; mx = mx == null || a > mx ? a : mx; }
    return SafeArea(child: ListView(padding: EdgeInsets.fromLTRB(16,12,16,100), children: [Text('Поиск покупок', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 6), Text('Когда и почём вы покупали товар', style: TextStyle(color: Th.muted, fontSize: 13)), SizedBox(height: 16), TextField(controller: qC, textInputAction: TextInputAction.search, onSubmitted: (_) => search(), decoration: InputDecoration(hintText: 'Например: творог, тироксин', prefixIcon: Icon(Icons.search), suffixIcon: IconButton(icon: Icon(Icons.arrow_forward), onPressed: search))), SizedBox(height: 16), if (searched && results.isEmpty) Card(child: Padding(padding: EdgeInsets.all(20), child: Text('Ничего не найдено', style: TextStyle(color: Th.muted)))), if (results.isNotEmpty) ...[Card(child: Padding(padding: EdgeInsets.all(14), child: Text('Найдено ${results.length} на ${fmt.format(sum)}${mn != null && mx != null && mn != mx ? ' • от ${fmt.format(mn)} до ${fmt.format(mx)}' : ''}', style: TextStyle(fontWeight: FontWeight.w700, fontSize: 14, color: Th.text)))), SizedBox(height: 12), ...results.map((tx) => Card(margin: EdgeInsets.only(bottom: 8), child: ListTile(dense: true, title: Text((tx['description'] as String?) ?? '', maxLines: 2, overflow: TextOverflow.ellipsis, style: TextStyle(color: Th.text)), subtitle: Text('${df.format(DateTime.parse(tx['date'] as String))} • ${tx['category']}', style: TextStyle(color: Th.muted, fontSize: 12)), trailing: Text(fmt.format((tx['amount'] as num).toDouble()), style: TextStyle(fontWeight: FontWeight.w800, color: Th.text)))))] ]));
  }
}
