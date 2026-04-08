// =====================================================
// GAS スプレッドシート タスク管理ツール - バックエンド
// =====================================================

const SHEET_NAME = 'Tasks';
const COLUMNS = {
  ID: 1,
  TITLE: 2,
  DESCRIPTION: 3,
  ASSIGNEE: 4,
  DUE_DATE: 5,
  PRIORITY: 6,
  STATUS: 7,
  CREATED_AT: 8,
  UPDATED_AT: 9
};
const HEADER_ROW = ['ID', 'タイトル', '説明', '担当者', '期限日', '優先度', 'ステータス', '作成日時', '更新日時'];

// =====================================================
// Web App エントリーポイント
// =====================================================

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('タスク管理ツール')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =====================================================
// スプレッドシート初期化
// =====================================================

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADER_ROW);

    // ヘッダー行のスタイル設定
    const headerRange = sheet.getRange(1, 1, 1, HEADER_ROW.length);
    headerRange.setBackground('#4A90D9');
    headerRange.setFontColor('#FFFFFF');
    headerRange.setFontWeight('bold');
    headerRange.setHorizontalAlignment('center');

    // 列幅の調整
    sheet.setColumnWidth(COLUMNS.ID, 80);
    sheet.setColumnWidth(COLUMNS.TITLE, 200);
    sheet.setColumnWidth(COLUMNS.DESCRIPTION, 250);
    sheet.setColumnWidth(COLUMNS.ASSIGNEE, 120);
    sheet.setColumnWidth(COLUMNS.DUE_DATE, 120);
    sheet.setColumnWidth(COLUMNS.PRIORITY, 100);
    sheet.setColumnWidth(COLUMNS.STATUS, 120);
    sheet.setColumnWidth(COLUMNS.CREATED_AT, 150);
    sheet.setColumnWidth(COLUMNS.UPDATED_AT, 150);

    // ヘッダー行を固定
    sheet.setFrozenRows(1);
  }

  return sheet;
}

// =====================================================
// ID生成
// =====================================================

function generateId() {
  return 'TASK-' + new Date().getTime().toString(36).toUpperCase();
}

// =====================================================
// タスク CRUD 操作
// =====================================================

/**
 * 全タスク取得
 */
function getTasks(filter) {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return { success: true, tasks: [] };
    }

    const range = sheet.getRange(2, 1, lastRow - 1, HEADER_ROW.length);
    const values = range.getValues();

    let tasks = values.map(row => rowToTask(row));

    // フィルタリング
    if (filter) {
      if (filter.status && filter.status !== 'all') {
        tasks = tasks.filter(t => t.status === filter.status);
      }
      if (filter.priority && filter.priority !== 'all') {
        tasks = tasks.filter(t => t.priority === filter.priority);
      }
      if (filter.assignee) {
        tasks = tasks.filter(t => t.assignee.includes(filter.assignee));
      }
      if (filter.keyword) {
        const kw = filter.keyword.toLowerCase();
        tasks = tasks.filter(t =>
          t.title.toLowerCase().includes(kw) ||
          t.description.toLowerCase().includes(kw)
        );
      }
    }

    // 更新日時の降順でソート
    tasks.sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));

    return { success: true, tasks };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * タスク作成
 */
function createTask(data) {
  try {
    const sheet = getOrCreateSheet();
    const now = new Date().toISOString();
    const id = generateId();

    const row = [
      id,
      data.title || '',
      data.description || '',
      data.assignee || '',
      data.dueDate || '',
      data.priority || '中',
      data.status || '未着手',
      now,
      now
    ];

    sheet.appendRow(row);
    applyRowStyle(sheet, sheet.getLastRow(), data.status || '未着手');

    return { success: true, task: rowToTask(row) };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * タスク更新
 */
function updateTask(id, data) {
  try {
    const sheet = getOrCreateSheet();
    const rowIndex = findRowById(sheet, id);

    if (!rowIndex) {
      return { success: false, error: 'タスクが見つかりません: ' + id };
    }

    const now = new Date().toISOString();
    const range = sheet.getRange(rowIndex, 1, 1, HEADER_ROW.length);
    const currentValues = range.getValues()[0];

    const updated = [
      currentValues[COLUMNS.ID - 1],
      data.title !== undefined ? data.title : currentValues[COLUMNS.TITLE - 1],
      data.description !== undefined ? data.description : currentValues[COLUMNS.DESCRIPTION - 1],
      data.assignee !== undefined ? data.assignee : currentValues[COLUMNS.ASSIGNEE - 1],
      data.dueDate !== undefined ? data.dueDate : currentValues[COLUMNS.DUE_DATE - 1],
      data.priority !== undefined ? data.priority : currentValues[COLUMNS.PRIORITY - 1],
      data.status !== undefined ? data.status : currentValues[COLUMNS.STATUS - 1],
      currentValues[COLUMNS.CREATED_AT - 1],
      now
    ];

    range.setValues([updated]);
    applyRowStyle(sheet, rowIndex, updated[COLUMNS.STATUS - 1]);

    return { success: true, task: rowToTask(updated) };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * タスク削除
 */
function deleteTask(id) {
  try {
    const sheet = getOrCreateSheet();
    const rowIndex = findRowById(sheet, id);

    if (!rowIndex) {
      return { success: false, error: 'タスクが見つかりません: ' + id };
    }

    sheet.deleteRow(rowIndex);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * ステータス一括更新
 */
function updateTaskStatus(id, status) {
  return updateTask(id, { status });
}

// =====================================================
// 統計情報
// =====================================================

function getStats() {
  try {
    const result = getTasks(null);
    if (!result.success) return result;

    const tasks = result.tasks;
    const stats = {
      total: tasks.length,
      byStatus: {},
      byPriority: {},
      overdue: 0
    };

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    tasks.forEach(task => {
      // ステータス別集計
      stats.byStatus[task.status] = (stats.byStatus[task.status] || 0) + 1;

      // 優先度別集計
      stats.byPriority[task.priority] = (stats.byPriority[task.priority] || 0) + 1;

      // 期限切れ集計（完了以外）
      if (task.dueDate && task.status !== '完了') {
        const due = new Date(task.dueDate);
        if (due < today) stats.overdue++;
      }
    });

    return { success: true, stats };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// =====================================================
// ヘルパー関数
// =====================================================

function rowToTask(row) {
  return {
    id: row[COLUMNS.ID - 1],
    title: row[COLUMNS.TITLE - 1],
    description: row[COLUMNS.DESCRIPTION - 1],
    assignee: row[COLUMNS.ASSIGNEE - 1],
    dueDate: row[COLUMNS.DUE_DATE - 1],
    priority: row[COLUMNS.PRIORITY - 1],
    status: row[COLUMNS.STATUS - 1],
    createdAt: row[COLUMNS.CREATED_AT - 1],
    updatedAt: row[COLUMNS.UPDATED_AT - 1]
  };
}

function findRowById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  const ids = sheet.getRange(2, COLUMNS.ID, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) return i + 2;
  }
  return null;
}

function applyRowStyle(sheet, rowIndex, status) {
  const range = sheet.getRange(rowIndex, 1, 1, HEADER_ROW.length);

  const colors = {
    '未着手': '#FFFFFF',
    '進行中': '#E8F4FD',
    'レビュー中': '#FFF9E6',
    '完了': '#F0FFF0',
    '保留': '#FFF0F0'
  };

  range.setBackground(colors[status] || '#FFFFFF');
}
