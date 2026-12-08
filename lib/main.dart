import 'package:flutter/material.dart';
import 'package:sqflite/sqflite.dart';
import 'package:path/path.dart' as p;
import 'package:intl/intl.dart';
import 'package:image_picker/image_picker.dart';
import 'package:google_mlkit_text_recognition/google_mlkit_text_recognition.dart';
import 'package:speech_to_text/speech_to_text.dart';
import 'package:excel/excel.dart';
import 'package:path_provider/path_provider.dart';
import 'package:share_plus/share_plus.dart';
import 'dart:io';

void main() async {
  WidgetsFlutterBinding.ensureInitialized();
  await DB.init();
  runApp(const App());
}

class DB {
  static Database? _db;
  static Future<Database> get db async {
    if (_db != null) return _db!;
    _db = await openDatabase(
      p.join(await getDatabasesPath(), 'fintracker.db'),
      version: 1,
      onCreate: (db, v) async {
        await db.execute("CREATE TABLE tx("
            "id INTEGER PRIMARY KEY AUTOINCREMENT,"
            "type TEXT NOT NULL, amount REAL NOT NULL,"
            "category TEXT NOT NULL, description TEXT DEFAULT '',"
            "date TEXT NOT NULL, source TEXT DEFAULT 'manual',"
            "created_at TEXT NOT NULL)");
        await db.execute('CREATE INDEX idx_date ON tx(date)');
      },
    );
    return _db!;
  }
  static Future<void> init() async => await db;
  static Future<int> add(String type, double amount, String category,
      String description, DateTime date, String source) async {
    final d = await db;
    return d.insert('tx', {
      'type': type, 'amount': amount, 'category': category,
      'description': description,
      'date': date.toIso8601String().substring(0, 10),
      'source': source,
      'created_at': DateTime.now().toIso8601String(),
    });
  }
  static Future<List<Map>> getAll({String? type, String? startDate, String? endDate}) async {
    final d = await db;
    final where = <String>[];
    final args = <dynamic>[];
    if (type != null) { where.add('type=?'); args.add(type); }
    if (startDate != null) { where.add('date>=?'); args.add(startDate); }
    if (endDate != null) { where.add('date<=?'); args.add(endDate); }
    return d.query('tx',
      where: where.isEmpty ? null : where.join(' AND '),
      whereArgs: args.isEmpty ? null : args,
      orderBy: 'date DESC');
  }
  static Future<void> delete(int id) async {
    final d = await db;
    await d.delete('tx', where: 'id=?', whereArgs: [id]);
  }
}

class ExcelExport {
  static Future<void> exportAndShare({
    required DateTime start, required DateTime end, required Rect shareOrigin,
  }) async {
    final txs = await DB.getAll(
      startDate: start.toIso8601String().substring(0, 10),
      endDate: end.toIso8601String().substring(0, 10));
    final excel = Excel.createExcel();
    const sheet = 'Отчёт';
    excel.rename('Sheet1', sheet);
    final headers = ['Дата', 'Тип', 'Категория', 'Описание', 'Сумма, руб'];
    for (int i = 0; i < headers.length; i++) {
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: i, rowIndex: 0),
        TextCellValue(headers[i]), cellStyle: CellStyle(bold: true));
    }
    double income = 0, expense = 0;
    for (int r = 0; r < txs.length; r++) {
      final tx = txs[r]; final row = r + 1;
      final amt = (tx['amount'] as num).toDouble();
      final isIncome = tx['type'] == 'income';
      if (isIncome) income += amt; else expense += amt;
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: row), TextCellValue(tx['date'] as String));
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: row), TextCellValue(isIncome ? 'Доход' : 'Расход'));
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: row), TextCellValue((tx['category'] as String?) ?? ''));
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: row), TextCellValue((tx['description'] as String?) ?? ''));
      excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: row), DoubleCellValue(amt));
    }
    final tr = txs.length + 2;
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: tr), TextCellValue('ИТОГО РАСХОДЫ'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: tr), DoubleCellValue(expense), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 3, rowIndex: tr + 1), TextCellValue('ИТОГО ДОХОДЫ'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet, CellIndex.indexByColumnRow(columnIndex: 4, rowIndex: tr + 1), DoubleCellValue(income), cellStyle: CellStyle(bold: true));
    const sheet2 = 'По категориям';
    excel[sheet2];
    final byCat = <String, double>{}; final cntCat = <String, int>{};
    for (final tx in txs) {
      if (tx['type'] == 'income') continue;
      final c = (tx['category'] as String?) ?? 'Прочее';
      byCat[c] = (byCat[c] ?? 0) + (tx['amount'] as num).toDouble();
      cntCat[c] = (cntCat[c] ?? 0) + 1;
    }
    final cats = byCat.keys.toList()..sort((a, b) => byCat[b]!.compareTo(byCat[a]!));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: 0), TextCellValue('Категория'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: 0), TextCellValue('Покупок'), cellStyle: CellStyle(bold: true));
    excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: 0), TextCellValue('Сумма, руб'), cellStyle: CellStyle(bold: true));
    for (int i = 0; i < cats.length; i++) {
      excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 0, rowIndex: i + 1), TextCellValue(cats[i]));
      excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 1, rowIndex: i + 1), IntCellValue(cntCat[cats[i]]!));
      excel.updateCell(sheet2, CellIndex.indexByColumnRow(columnIndex: 2, rowIndex: i + 1), DoubleCellValue(byCat[cats[i]]!));
    }
    final bytes = excel.save();
    if (bytes == null) throw Exception('Не удалось создать файл Excel');
    final dir = await getTemporaryDirectory();
    final df = DateFormat('yyyy-MM-dd');
    final name = 'fintracker_${df.format(start)}_${df.format(end)}.xlsx';
    final file = File(p.join(dir.path, name));
    await file.writeAsBytes(bytes, flush: true);
    await SharePlus.instance.share(ShareParams(
      files: [XFile(file.path, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')],
      text: 'Отчёт Финтрекер: ${df.format(start)} — ${df.format(end)}',
      subject: 'Отчёт о покупках', sharePositionOrigin: shareOrigin));
  }
}

class Cats {
  static const expense = ['Продукты','Кафе','Транспорт','Здоровье','Одежда','ЖКХ','Связь','Развлечения','Красота','Спорт','Образование','Подарки','Питомцы','Хозтовары','Прочее'];
  static const income = ['Зарплата','Аванс','Фриланс','Подработка','Возврат долга','Подарок','Кэшбэк','Проценты','Продажа вещей','Прочий доход'];
  static const icons = {'Продукты':'🛒','Кафе':'☕','Транспорт':'🚗','Здоровье':'💊','Одежда':'👕','ЖКХ':'🏠','Связь':'📱','Развлечения':'🎬','Красота':'💅','Спорт':'🏋','Образование':'📚','Подарки':'🎁','Питомцы':'🐾','Хозтовары':'🧹','Прочее':'❓','Зарплата':'💰','Аванс':'💵','Фриланс':'💻','Подработка':'🔧','Возврат долга':'🤝','Кэшбэк':'💳','Проценты':'📈','Продажа вещей':'🏷','Прочий доход':'➕'};
  static const colors = {'Продукты':Color(0xFF22C55E),'Кафе':Color(0xFFF59E0B),'Транспорт':Color(0xFF3B82F6),'Здоровье':Color(0xFFEF4444),'Одежда':Color(0xFFEC4899),'ЖКХ':Color(0xFF14B8A6),'Связь':Color(0xFF8B5CF6),'Развлечения':Color(0xFFF97316),'Красота':Color(0xFFE879F9),'Спорт':Color(0xFF06B6D4),'Образование':Color(0xFF84CC16),'Подарки':Color(0xFFFBBF24),'Питомцы':Color(0xFFA3E635),'Хозтовары':Color(0xFF64748B),'Прочее':Color(0xFF94A3B8)};
  static String classify(String text) {
    final t = text.toLowerCase();
    const map = {'Продукты':['молок','хлеб','сыр','мясо','курин','куриц','рыба','яйц','масло','рис','гречк','творог','кефир','йогурт','овощ','фрукт','картоф','помидор','огурец','мука','макарон','колбас','сосиск','ветчин','сок','вода','чай','кофе','сахар','продукт','кетчуп','соус'],'Здоровье':['аптек','лекарств','витамин','таблетк','врач','клиник','анализ','стоматолог','тироксин','бад'],'Транспорт':['бензин','азс','такси','метро','автобус','парковк','билет'],'Кафе':['кафе','ресторан','пицц','бургер','суши','латте','капучино','шаурм'],'Красота':['косметик','шампун','крем','маникюр','педикюр','салон','духи'],'Спорт':['спортзал','фитнес','тренаж','тренер','протеин','йога','бассейн'],'Хозтовары':['моющ','порошок','губк','салфетк','туалетн','пакет','мыло'],'Связь':['мтс','билайн','мегафон','теле2','интернет','подписк'],'ЖКХ':['жкх','коммунал','квартплат','аренд','ипотек','ремонт'],'Одежда':['одежд','обувь','кроссовк','ботинк','куртк','джинс','платье'],'Развлечения':['кино','театр','концерт','игр','квест'],'Образование':['курс','обучен','книг','канцтовар','репетитор'],'Подарки':['подарок','цветы','букет','игрушк'],'Питомцы':['корм','ветеринар','наполнител']};
    for (final e in map.entries) for (final kw in e.value) if (t.contains(kw)) return e.key;
    return 'Прочее';
  }
  static String icon(String cat) => icons[cat] ?? '❓';
  static Color color(String cat) => colors[cat] ?? const Color(0xFF94A3B8);
}

class Th {
  static const bg = Color(0xFF0B0F19); static const card = Color(0xFF151A2D);
  static const cardL = Color(0xFF1C2340); static const accent = Color(0xFF8B5CF6);
  static const green = Color(0xFF22C55E); static const red = Color(0xFFEF4444);
  static const yellow = Color(0xFFFACC15); static const text = Color(0xFFF8FAFC);
  static const muted = Color(0xFF94A3B8);
  static ThemeData dark() => ThemeData(useMaterial3: true, brightness: Brightness.dark,
    scaffoldBackgroundColor: bg,
    colorScheme: const ColorScheme.dark(primary: accent, secondary: green, surface: card, error: red),
    cardTheme: CardThemeData(color: card, elevation: 0, shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(20))),
    appBarTheme: const AppBarTheme(backgroundColor: bg, elevation: 0, titleTextStyle: TextStyle(color: text, fontSize: 22, fontWeight: FontWeight.w800)),
    navigationBarTheme: NavigationBarThemeData(backgroundColor: card, indicatorColor: Color(0x388B5CF6), labelTextStyle: WidgetStateProperty.all(const TextStyle(fontSize: 11, fontWeight: FontWeight.w600))),
    elevatedButtonTheme: ElevatedButtonThemeData(style: ElevatedButton.styleFrom(backgroundColor: accent, foregroundColor: Colors.white, minimumSize: const Size(double.infinity, 52), shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(16)))),
    inputDecorationTheme: InputDecorationTheme(filled: true, fillColor: cardL, hintStyle: const TextStyle(color: muted), border: OutlineInputBorder(borderRadius: BorderRadius.circular(16), borderSide: BorderSide.none), contentPadding: const EdgeInsets.symmetric(horizontal: 16, vertical: 14)),
    snackBarTheme: const SnackBarThemeData(backgroundColor: cardL, contentTextStyle: TextStyle(color: text), behavior: SnackBarBehavior.floating));
}

class App extends StatefulWidget {
  const App({super.key});
  @override State<App> createState() => _AppState();
}
class _AppState extends State<App> {
  int tab = 0; int tick = 0;
  void refresh() => setState(() => tick++);
  @override Widget build(BuildContext context) {
    return MaterialApp(title: 'Финтрекер', debugShowCheckedModeBanner: false, theme: Th.dark(),
      home: Scaffold(body: IndexedStack(index: tab, children: [
        DiaryScreen(tick: tick), AddScreen(onSaved: refresh), ReceiptScreen(onSaved: refresh),
        ForecastScreen(tick: tick), SearchScreen(tick: tick)]),
      bottomNavigationBar: NavigationBar(selectedIndex: tab,
        onDestinationSelected: (i) => setState(() => tab = i),
        destinations: const [
          NavigationDestination(icon: Icon(Icons.receipt_long_outlined), selectedIcon: Icon(Icons.receipt_long), label: 'Лента'),
          NavigationDestination(icon: Icon(Icons.add_circle_outline), selectedIcon: Icon(Icons.add_circle), label: 'Добавить'),
          NavigationDestination(icon: Icon(Icons.photo_camera_outlined), selectedIcon: Icon(Icons.photo_camera), label: 'Чек'),
          NavigationDestination(icon: Icon(Icons.event_repeat_outlined), selectedIcon: Icon(Icons.event_repeat), label: 'Покупки'),
          NavigationDestination(icon: Icon(Icons.search_outlined), selectedIcon: Icon(Icons.search), label: 'Поиск')])));
  }
}

class DiaryScreen extends StatefulWidget {
  final int tick;
  const DiaryScreen({super.key, required this.tick});
  @override State<DiaryScreen> createState() => _DiaryScreenState();
}
class _DiaryScreenState extends State<DiaryScreen> {
  late Future<List<Map>> data; bool exporting = false;
  @override void initState() { super.initState(); load(); }
  @override void didUpdateWidget(covariant DiaryScreen o) { if (o.tick != widget.tick) load(); }
  void load() => data = DB.getAll(type: 'expense');
  void snack(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  Future<void> exportDialog() async {
    final now = DateTime.now();
    DateTime start = DateTime(now.year, now.month, 1), end = DateTime(now.year, now.month + 1, 0);
    String mode = 'month';
    final ok = await showDialog<bool>(context: context, builder: (ctx) => StatefulBuilder(builder: (ctx, set) => AlertDialog(backgroundColor: Th.card, title: const Text('Отчёт в Excel', style: TextStyle(color: Th.text)), content: Column(mainAxisSize: MainAxisSize.min, children: [const Text('Выберите период:', style: TextStyle(color: Th.muted, fontSize: 13)), const SizedBox(height: 12), SegmentedButton<String>(segments: const [ButtonSegment(value: 'month', label: Text('Месяц')), ButtonSegment(value: 'year', label: Text('Год')), ButtonSegment(value: 'all', label: Text('Всё'))], selected: {mode}, onSelectionChanged: (v) => set(() { mode = v.first; if (mode == 'month') { start = DateTime(now.year, now.month, 1); end = DateTime(now.year, now.month + 1, 0); } else if (mode == 'year') { start = DateTime(now.year, 1, 1); end = DateTime(now.year, 12, 31); } else { start = DateTime(2020, 1, 1); end = DateTime(2100, 12, 31); } })), const SizedBox(height: 14), InkWell(onTap: () async { final range = await showDateRangePicker(context: ctx, firstDate: DateTime(2020), lastDate: DateTime(2100), initialDateRange: DateTimeRange(start: start, end: end)); if (range != null) set(() { start = range.start; end = range.end; mode = 'custom'; }); }, child: Container(padding: const EdgeInsets.all(12), decoration: BoxDecoration(color: Th.cardL, borderRadius: BorderRadius.circular(12)), child: Row(children: [const Icon(Icons.date_range, color: Th.muted, size: 18), const SizedBox(width: 8), Expanded(child: Text('${start.day}.${start.month}.${start.year} — ${end.day}.${end.month}.${end.year}', style: const TextStyle(color: Th.text, fontSize: 13))), const Text('✎', style: TextStyle(color: Th.muted))]))), const SizedBox(height: 8), const Text('Нажмите на даты для любого периода', style: TextStyle(color: Th.muted, fontSize: 11))])), actions: [TextButton(onPressed: () => Navigator.pop(ctx, false), child: const Text('Отмена')), ElevatedButton(onPressed: () => Navigator.pop(ctx, true), child: const Text('Создать'))]))));
    if (ok != true || !mounted) return;
    setState(() => exporting = true);
    try { final box = context.findRenderObject() as RenderBox?; await ExcelExport.exportAndShare(start: start, end: end, shareOrigin: box != null ? box.localToGlobal(Offset.zero) & box.size : const Rect.fromLTWH(0, 0, 100, 100)); } catch (e) { snack('Ошибка: $e'); } finally { if (mounted) setState(() => exporting = false); }
  }
  @override Widget build(BuildContext context) => SafeArea(child: RefreshIndicator(color: Th.accent, onRefresh: () async => setState(load), child: FutureBuilder<List<Map>>(future: data, builder: (c, s) { final items = s.data ?? []; return ListView(padding: const EdgeInsets.fromLTRB(16,12,16,100), children: [Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [const Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Text('Лента покупок', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), SizedBox(height: 4), Text('Когда • что • сколько', style: TextStyle(color: Th.muted))]), IconButton.filled(style: IconButton.styleFrom(backgroundColor: Th.accent), onPressed: exporting ? null : exportDialog, icon: exporting ? const SizedBox(width: 18, height: 18, child: CircularProgressIndicator(strokeWidth: 2, color: Colors.white)) : const Icon(Icons.table_chart_outlined), tooltip: 'Отчёт в Excel')]), const SizedBox(height: 16), if (items.isEmpty) ...[const SizedBox(height: 40), const Icon(Icons.receipt_long_outlined, size: 48, color: Th.muted), const SizedBox(height: 16), const Text('Пока пусто', textAlign: TextAlign.center, style: TextStyle(fontSize: 18, fontWeight: FontWeight.w700, color: Th.text)), const SizedBox(height: 8), const Text('Сфотографируйте первый чек\nво вкладке «Чек»', textAlign: TextAlign.center, style: TextStyle(color: Th.muted))], ..._buildDays(items), if (items.isNotEmpty) const Padding(padding: EdgeInsets.only(top: 12), child: Text('Долгое нажатие — удалить', textAlign: TextAlign.center, style: TextStyle(color: Th.muted, fontSize: 12)))]); })));
  List<Widget> _buildDays(List<Map> items) {
    final byDay = <String, List<Map>>{}; for (final tx in items) byDay.putIfAbsent(tx['date'] as String, () => []).add(tx);
    final days = byDay.keys.toList()..sort((a,b) => b.compareTo(a));
    final fmt = NumberFormat.currency(locale: 'ru_RU', symbol: '₽', decimalDigits: 0);
    return days.map((day) { final list = byDay[day]!; final dt = DateTime.parse(day); final now = DateTime.now(); final today = DateTime(now.year, now.month, now.day); String title = dt == today ? 'Сегодня' : dt == today.subtract(const Duration(days: 1)) ? 'Вчера' : DateFormat('d MMMM, EEEE', 'ru_RU').format(dt); final sum = list.fold<double>(0, (s, t) => s + (t['amount'] as num).toDouble()); return Column(crossAxisAlignment: CrossAxisAlignment.start, children: [Padding(padding: const EdgeInsets.only(top: 12, bottom: 8), child: Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [Text(title, style: const TextStyle(fontSize: 15, fontWeight: FontWeight.w800, color: Th.accent)), Text(fmt.format(sum), style: const TextStyle(color: Th.muted, fontSize: 13))])), ...list.map((tx) { final cat = tx['category'] as String; final desc = (tx['description'] as String?) ?? ''; final amt = (tx['amount'] as num).toDouble(); final id = tx['id'] as int; return Card(margin: const EdgeInsets.only(bottom: 8), child: ListTile(dense: true, onLongPress: () async { final ok = await showDialog<bool>(context: context, builder: (c) => AlertDialog(backgroundColor: Th.card, title: const Text('Удалить?', style: TextStyle(color: Th.text)), content: Text('$desc — ${amt.toStringAsFixed(0)} ₽', style: const TextStyle(color: Th.muted)), actions: [TextButton(onPressed: () => Navigator.pop(c, false), child: const Text('Отмена')), TextButton(onPressed: () => Navigator.pop(c, true), child: const Text('Удалить', style: TextStyle(color: Th.red)))])); if (ok == true) { await DB.delete(id); setState(load); } }, leading: Container(width: 36, height: 36, decoration: BoxDecoration(color: Cats.color(cat).withOpacity(0.15), borderRadius: BorderRadius.circular(10)), alignment: Alignment.center, child: Text(Cats.icon(cat), style: const TextStyle(fontSize: 18))), title: Text(desc.isEmpty ? cat : desc, maxLines: 2, overflow: TextOverflow.ellipsis, style: const TextStyle(fontWeight: FontWeight.w600, fontSize: 14, color: Th.text)), subtitle: Text(cat, style: const TextStyle(color: Th.muted, fontSize: 12)), trailing: Text('${amt.toStringAsFixed(2)} ₽', style: const TextStyle(fontWeight: FontWeight.w800, fontSize: 14, color: Th.text)))); }), ]); }).toList();
  }
}

class AddScreen extends StatefulWidget {
  final VoidCallback onSaved;
  const AddScreen({super.key, required this.onSaved});
  @override State<AddScreen> createState() => _AddScreenState();
}
class _AddScreenState extends State<AddScreen> {
  final amtC = TextEditingController(); final descC = TextEditingController();
  String type = 'expense'; String cat = 'Продукты'; DateTime date = DateTime.now();
  final speech = SpeechToText(); bool listening = false;
  @override void dispose() { amtC.dispose(); descC.dispose(); speech.stop(); super.dispose(); }
  Future<void> save() async { final a = double.tryParse(amtC.text.replaceAll(',', '.').trim()); if (a == null || a <= 0) { snack('Введите сумму'); return; } if (descC.text.trim().isEmpty) { snack('Напишите название'); return; } await DB.add(type, a, cat, descC.text.trim(), date, 'manual'); amtC.clear(); descC.clear(); widget.onSaved(); snack('Сохранено ✓'); }
  void snack(String t) { if (!mounted) return; ScaffoldMessenger.of(context).showSnackBar(SnackBar(content: Text(t))); }
  Future<void> voice() async { if (listening) { await speech.stop(); setState(() => listening = false); return; } final ok = await speech.initialize(onError: (e) { snack('Ошибка: ${e.errorMsg}'); setState(() => listening = false); }); if (!ok) { snack('Распознавание недоступно'); return; } setState(() => listening = true); await speech.listen(localeId: 'ru_RU', listenFor: const Duration(seconds: 15), pauseFor: const Duration(seconds: 3), onResult: (r) { final t = r.recognizedWords.toLowerCase(); final m = RegExp(r'(\d[\d\s]*(?:[.,]\d{1,2})?)').firstMatch(t); if (m != null) amtC.text = m.group(1)!.replaceAll(' ', '').replaceAll(',', '.'); var d = t.replaceAll(RegExp(r'\d[\d\s]*(?:[.,]\d{1,2})?'), ' ').replaceAll(RegExp(r'\b(рублей|рубля|руб|потратила|потратил|купила|купил|за|на|доход)\b'), ' ').replaceAll(RegExp(r'\s+'), ' ').trim(); descC.text = d.isEmpty ? r.recognizedWords : d; const inc = ['доход', 'зарплат', 'получила', 'аванс']; if (inc.any(t.contains)) { type = 'income'; cat = 'Зарплата'; } else { type = 'expense'; cat = Cats.classify(descC.text); } setState(() {}); if (r.finalResult && mounted) setState(() => listening = false); }); }
  @override Widget build(BuildContext context) { final cats = type == 'expense' ? Cats.expense : Cats.income; if (!cats.contains(cat)) cat = cats.first; return SafeArea(child: ListView(padding: const EdgeInsets.fromLTRB(16,12,16,100), children: [const Text('Добавить запись', style: TextStyle(fontSize: 28, fontWeight: FontWeight.w900, color: Th.text)), const SizedBox(height: 6), const Text('Вручную или голосом', style: TextStyle(color: Th.muted)), const SizedBox(height: 16), SegmentedButton<String>(segments: const [ButtonSegment(value: 'expense', label: Text('Расход'), icon: Icon(Icons.arrow_upward, size: 18)), ButtonSegment(value: 'income', label: Text('Доход'), icon: Icon(Icons.arrow_downward, size: 18))], selected: {type}, onSelectionChanged: (v) => setState(() { type = v.first; cat = type == 'expense' ? 'Продукты' : 'Зарплата'; })), const SizedBox(height: 16), TextField(controller: amtC, keyboardType: const TextInputType.numberWithOptions(decimal: true), style: const TextStyle(fontSize: 22, fontWeight: FontWeight.w800, color: Th.text), decoration: const InputDecoration(labelText: 'Сумма', hintText: '350', prefixIcon: Icon(Icons.currency_ruble))), const SizedBox(height: 14), TextField(controller: descC, decoration: const InputDecoration(labelText: 'Что купили', hintText: 'творог, такси'), onChanged: (t) { if (type == 'expense' && t.length >= 3) { final s = Cats.classify(t); if (s != 'Прочее' && s != cat) setState(() => cat = s); } }), const SizedBox(height: 14), DropdownButtonFormField<String>(value: cat, isExpanded: true, items: cats.map((c) => DropdownMenuItem(value: c, child: Text(c))).toList(), onChanged: (v) => setState(() => cat = v!), decoration: const InputDecoration(labelText: 'Категория')), const SizedBox(height: 14), Card(child: ListTile(leading: const Icon(Icons.calendar_month, color: Th.text), title: const Text('Дата', style: TextStyle(color: Th.text)), subtitle: Text('${date.day}.${date.month}.${date.year}', style: const TextStyle(color: Th.muted)), onTap: () async { final pd = await showDatePicker(context: context, initialDate: date, firstDate: DateTime(2020), lastDate: DateTime(2100)); if (pd != null) setState(() => date = pd); })), const SizedBox(height: 18), ElevatedButton.icon(onPressed: save, icon: const Icon(Icons.save), label: const Text('Сохранить')), const SizedBox(height: 12), OutlinedButton.icon(onPressed: voice, style: OutlinedButton.styleFrom(side: BorderSide(color: listening ? Th.red : Th.cardL, width: 1.5)), icon: Icon(listening ? Icons.stop_circle : Icons.mic, color: listening ? Th.red : null), label: Text(listening ? 'Говорите… нажмите для остановки' : '🎤 Продиктовать')), const SizedBox(height: 8), const Text('Пример: «Творог 125» или «Потратила 350 рублей на такси»', textAlign: TextAlign.center, style: TextStyle(color: Th.muted, fontSize: 12))]); }
}

class ReceiptScreen extends StatefulWidget {
  final
