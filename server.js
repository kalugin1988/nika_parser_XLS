const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const cors = require('cors');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(cors());
app.use(express.json());
app.use(express.static('public'));

// Настройка multer для загрузки файлов
const storage = multer.memoryStorage();
const upload = multer({
  storage: storage,
  fileFilter: (req, file, cb) => {
    const allowedTypes = [
      'application/vnd.ms-excel',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/octet-stream'
    ];
    
    if (allowedTypes.includes(file.mimetype) || 
        file.originalname.match(/\.(xls|xlsx)$/)) {
      cb(null, true);
    } else {
      cb(new Error('Разрешены только файлы Excel (.xls, .xlsx)'));
    }
  },
  limits: {
    fileSize: 10 * 1024 * 1024 // 10MB
  }
});

// Функция для вычисления дат недели на основе выбранного понедельника
function calculateWeekDates(startMonday) {
  const startDate = new Date(startMonday);
  const weekDates = {};
  
  const daysOfWeek = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница'];
  
  daysOfWeek.forEach((day, index) => {
    const date = new Date(startDate);
    date.setDate(startDate.getDate() + index);
    weekDates[day] = date.toISOString().split('T')[0]; // Формат YYYY-MM-DD
  });
  
  return weekDates;
}

// Функция для очистки и обработки данных
function processCellData(cellValue) {
  if (cellValue === '' || cellValue === null || cellValue === undefined) {
    return null;
  }
  
  // Преобразуем в строку для обработки
  const strValue = String(cellValue).trim();
  
  if (strValue === '') {
    return null;
  }
  
  // Обрабатываем формат "4\n11:00-11:40"
  if (strValue.includes('\n') && strValue.match(/\d+\n\d{1,2}:\d{2}-\d{1,2}:\d{2}/)) {
    const parts = strValue.split('\n');
    if (parts.length === 2) {
      return {
        type: 'lessonTime',
        lessonNumber: parts[0].trim(),
        lessonTime: parts[1].trim()
      };
    }
  }
  
  // Обрабатываем формат "9Д\nАнглийский\nязык" - разделяем на класс и предмет
  if (strValue.includes('\n') && strValue.match(/^\d+[А-Яа-яA-Za-z]\n/)) {
    const parts = strValue.split('\n').filter(part => part.trim() !== '');
    if (parts.length >= 2) {
      // Первая часть - класс (например "9Д")
      const className = parts[0].trim();
      // Остальные части объединяем в предмет, убирая переносы
      const subject = parts.slice(1).map(part => part.trim()).join(' ');
      
      // Разбираем класс на номер и букву
      const classMatch = className.match(/^(\d+)([А-Яа-яA-Za-z])$/);
      const classData = {
        full: className
      };
      
      if (classMatch) {
        classData.number = classMatch[1];
        classData.letter = classMatch[2];
      }
      
      return {
        type: 'classSubject',
        class: classData,
        subject: subject
      };
    }
  }
  
  // Обрабатываем объединение "Расписание для учителя:" и имени учителя
  if (strValue === 'Расписание для учителя:' || strValue.includes('Расписание для учителя:')) {
    return {
      type: 'teacherHeader',
      value: strValue
    };
  }
  
  // Обрабатываем формат "Английский\nязык" - просто убираем перенос
  if (strValue.includes('\n')) {
    // Объединяем все части, убирая переносы
    return strValue.split('\n').map(part => part.trim()).join(' ');
  }
  
  return strValue;
}

// Функция для конвертации XLS в JSON
function convertXlsToJson(buffer) {
  try {
    // Читаем workbook из buffer
    const workbook = XLSX.read(buffer, { type: 'buffer' });
    
    const result = {
      fileName: 'uploaded-file.xlsx',
      sheets: [],
      totalSheets: workbook.SheetNames.length
    };

    // Обрабатываем каждый лист
    workbook.SheetNames.forEach(sheetName => {
      const worksheet = workbook.Sheets[sheetName];
      
      // Конвертируем в JSON
      const jsonData = XLSX.utils.sheet_to_json(worksheet, {
        header: 1, // Используем массивы вместо объектов
        defval: '', // Значение по умолчанию для пустых ячеек
        raw: false // Получаем форматированные значения
      });

      // Фильтруем и обрабатываем данные
      const processedData = jsonData
        .map(row => {
          // Обрабатываем каждую ячейку в строке
          const processedRow = row.map(processCellData);
          
          // Фильтруем пустые ячейки (null значения)
          const filteredRow = processedRow.filter(cell => cell !== null);
          
          // Возвращаем строку только если в ней есть данные
          return filteredRow.length > 0 ? filteredRow : null;
        })
        .filter(row => row !== null); // Удаляем полностью пустые строки

      result.sheets.push({
        sheetName: sheetName,
        data: processedData,
        rows: processedData.length,
        columns: processedData.length > 0 ? Math.max(...processedData.map(row => row.length)) : 0,
        // Дополнительная информация о структуре данных
        metadata: {
          hasLessonTimeData: processedData.some(row => 
            row.some(cell => 
              typeof cell === 'object' && cell.type === 'lessonTime'
            )
          ),
          hasClassSubjectData: processedData.some(row => 
            row.some(cell => 
              typeof cell === 'object' && cell.type === 'classSubject'
            )
          )
        }
      });
    });

    return result;
  } catch (error) {
    throw new Error(`Ошибка при обработке файла: ${error.message}`);
  }
}

// Маршрут для загрузки файла через форму
app.post('/api/upload', upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({
        success: false,
        error: 'Файл не был загружен'
      });
    }

    const jsonResult = convertXlsToJson(req.file.buffer);
    jsonResult.fileName = req.file.originalname;

    res.json({
      success: true,
      message: 'Файл успешно конвертирован',
      data: jsonResult
    });

  } catch (error) {
    console.error('Ошибка конвертации:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// Маршрут для загрузки через base64
app.post('/api/convert-base64', express.json({ limit: '15mb' }), (req, res) => {
  try {
    const { base64Data, fileName = 'converted-file.xlsx' } = req.body;

    if (!base64Data) {
      return res.status(400).json({
        success: false,
        error: 'Отсутствуют данные base64'
      });
    }

    // Убираем префикс data URL если есть
    const base64String = base64Data.replace(/^data:.*;base64,/, '');
    const buffer = Buffer.from(base64String, 'base64');

    const jsonResult = convertXlsToJson(buffer);
    jsonResult.fileName = fileName;

    res.json({
      success: true,
      message: 'Файл успешно конвертирован',
      data: jsonResult
    });

  } catch (error) {
    console.error('Ошибка конвертации:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// Новый маршрут для получения структурированных данных учителей
app.post('/api/teachers-schedule', upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({
        success: false,
        error: 'Файл не был загружен'
      });
    }

    const { weekStart } = req.body; // Получаем дату начала недели
    
    if (!weekStart) {
      return res.status(400).json({
        success: false,
        error: 'Не указана дата начала недели'
      });
    }

    const jsonResult = convertXlsToJson(req.file.buffer);
    
    // Дополнительная обработка для структурирования данных учителей
    const structuredData = structureTeachersData(jsonResult, weekStart);
    
    res.json({
      success: true,
      message: 'Данные учителей успешно структурированы',
      data: structuredData
    });

  } catch (error) {
    console.error('Ошибка обработки расписания:', error);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// Функция для структурирования данных учителей
function structureTeachersData(jsonResult, weekStart) {
  const teachers = [];
  
  // Вычисляем даты для всей недели
  const weekDates = calculateWeekDates(weekStart);
  
  jsonResult.sheets.forEach(sheet => {
    let currentTeacher = null;
    let lessonTimes = []; // Времена уроков для текущего учителя
    
    sheet.data.forEach(row => {
      // Ищем строки с началом расписания учителя
      const teacherHeaderIndex = row.findIndex(cell => 
        typeof cell === 'object' && cell.type === 'teacherHeader'
      );
      
      if (teacherHeaderIndex !== -1) {
        // Нашли заголовок учителя, ищем имя учителя в следующей ячейке
        if (teacherHeaderIndex + 1 < row.length) {
          const teacherNameCell = row[teacherHeaderIndex + 1];
          let teacherName = '';
          
          if (typeof teacherNameCell === 'string') {
            teacherName = teacherNameCell;
          } else if (typeof teacherNameCell === 'object' && teacherNameCell.value) {
            teacherName = teacherNameCell.value;
          }
          
          // Сохраняем предыдущего учителя
          if (currentTeacher) {
            teachers.push(currentTeacher);
          }
          
          // Создаем нового учителя с объединенным заголовком
          currentTeacher = {
            teacherHeader: `Расписание для учителя:${teacherName}`,
            name: teacherName,
            schedule: [],
            hours: 0,
            weekStart: weekStart,
            weekDates: weekDates
          };
          lessonTimes = []; // Сбрасываем времена уроков для нового учителя
        }
      }
      
      // Собираем времена уроков из строки с номерами уроков
      if (row.some(cell => typeof cell === 'object' && cell.type === 'lessonTime')) {
        lessonTimes = row
          .filter(cell => typeof cell === 'object' && cell.type === 'lessonTime')
          .map(lesson => ({
            lessonNumber: lesson.lessonNumber,
            time: lesson.lessonTime
          }));
      }
      
      // Если есть текущий учитель, ищем строки с расписанием
      if (currentTeacher && row.length > 0) {
        const firstCell = row[0];
        
        // Проверяем, является ли строка днем недели с расписанием
        const daysOfWeek = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница'];
        if (typeof firstCell === 'string' && daysOfWeek.includes(firstCell)) {
          const scheduleEntry = {
            day: firstCell,
            date: weekDates[firstCell] || null,
            lessons: []
          };
          
          // Обрабатываем остальные ячейки как уроки
          for (let i = 1; i < row.length; i++) {
            const cell = row[i];
            if (cell && cell !== '') {
              if (typeof cell === 'object' && cell.type === 'classSubject') {
                // Это структурированные данные класса и предмета
                const lessonTime = lessonTimes[i - 1] || {};
                scheduleEntry.lessons.push({
                  lessonNumber: lessonTime.lessonNumber,
                  time: lessonTime.time,
                  class: cell.class,
                  subject: cell.subject
                });
              } else if (typeof cell === 'string' && cell.match(/\d+[А-Яа-яA-Za-z]/)) {
                // Это может быть класс и предмет в одной строке
                const classSubjectMatch = cell.match(/(\d+[А-Яа-яA-Za-z])\s*(.+)/);
                if (classSubjectMatch) {
                  const lessonTime = lessonTimes[i - 1] || {};
                  
                  // Разбираем класс на номер и букву
                  const classStr = classSubjectMatch[1];
                  const classMatch = classStr.match(/^(\d+)([А-Яа-яA-Za-z])$/);
                  const classData = {
                    full: classStr
                  };
                  
                  if (classMatch) {
                    classData.number = classMatch[1];
                    classData.letter = classMatch[2];
                  }
                  
                  scheduleEntry.lessons.push({
                    lessonNumber: lessonTime.lessonNumber,
                    time: lessonTime.time,
                    class: classData,
                    subject: classSubjectMatch[2].trim()
                  });
                }
              }
            }
          }
          
          currentTeacher.schedule.push(scheduleEntry);
        }
        
        // Ищем строку с общим количеством часов
        const hoursMatch = row.find(cell => 
          typeof cell === 'string' && cell.includes('Итого') && cell.includes('час')
        );
        if (hoursMatch) {
          const hours = hoursMatch.match(/(\d+)\s*час/);
          if (hours) {
            currentTeacher.hours = parseInt(hours[1]);
          }
        }
      }
    });
    
    // Добавляем последнего учителя
    if (currentTeacher) {
      teachers.push(currentTeacher);
    }
  });
  
  return {
    fileName: jsonResult.fileName,
    weekStart: weekStart,
    weekDates: weekDates,
    teachers: teachers,
    totalTeachers: teachers.length
  };
}

// Статическая HTML страница для тестирования
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// Обработка ошибок multer
app.use((error, req, res, next) => {
  if (error instanceof multer.MulterError) {
    if (error.code === 'LIMIT_FILE_SIZE') {
      return res.status(400).json({
        success: false,
        error: 'Файл слишком большой. Максимальный размер: 10MB'
      });
    }
  }
  
  res.status(500).json({
    success: false,
    error: error.message
  });
});

// Запуск сервера
app.listen(PORT, () => {
  console.log(`🚀 Сервер запущен на порту ${PORT}`);
  console.log(`📊 XLS to JSON конвертер доступен по адресу: http://localhost:${PORT}`);
});