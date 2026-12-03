// ROPE の Google Apps Script（Googleタスクの読み書き）
// 変更後は GAS エディタで「デプロイを管理 → 既存のデプロイを編集 → 新しいバージョン」で反映すること。
// 合言葉は「プロジェクトの設定 → スクリプト プロパティ」の ROPE_KEY に設定する（値はここに書かない）。

const TARGET_LISTS = ["ポモ①", "ポモ②", "ポモ③", "ポモ④", "レビュー", "休息のルーティン"];

function doGet(e) {
  const params = (e && e.parameter) || {};

  // 合言葉が合わなければ、何も読まず書かずに返す
  if (!isAuthorized_(params.key)) {
    return json_({ ok: false, error: "unauthorized" });
  }

  try {
    // --- タスク完了の報告（ID で指定） ---
    if (params.action === "complete") {
      return completeTask_(params.listId, params.taskId);
    }

    // --- 任務同期（データ読み込み） ---
    return json_(loadTargetLists_());
  } catch (err) {
    return json_({ ok: false, error: "error: " + (err && err.message) });
  }
}

// 合言葉の確認。ROPE_KEY が未設定のときも締め出す
function isAuthorized_(key) {
  const expected = PropertiesService.getScriptProperties().getProperty("ROPE_KEY");
  if (!expected) return false;
  return typeof key === "string" && key === expected;
}

function completeTask_(listId, taskId) {
  if (!listId || !taskId) {
    return json_({ ok: false, error: "missing listId or taskId" });
  }
  // 対象の6つのリスト以外は完了にしない
  const list = getAllTaskLists_().find(l => l.id === listId);
  if (!list || TARGET_LISTS.indexOf(list.title) === -1) {
    return json_({ ok: false, error: "list not allowed" });
  }
  Tasks.Tasks.patch({ status: "completed" }, listId, taskId);
  return json_({ ok: true });
}

function loadTargetLists_() {
  const allLists = getAllTaskLists_();
  const result = {};

  TARGET_LISTS.forEach(name => {
    const list = allLists.find(l => l.title === name);
    if (!list) {
      result[name] = { listId: null, tasks: [] };
      return;
    }
    // 未完了タスクを Google Tasks 上の並び順(position)で整列
    const activeTasks = getAllActiveTasks_(list.id).filter(t => t.status !== "completed");
    activeTasks.sort((a, b) => {
      if (!a.position || !b.position) return 0;
      return a.position.localeCompare(b.position);
    });
    result[name] = {
      listId: list.id,
      tasks: activeTasks.map(t => ({ id: t.id, title: t.title, notes: t.notes || "" }))
    };
  });

  return result;
}

// リスト一覧を最後まで読む（既定では20件までしか返らないため）
function getAllTaskLists_() {
  const lists = [];
  let pageToken = null;
  do {
    const options = { maxResults: 100 };
    if (pageToken) options.pageToken = pageToken;
    const res = Tasks.Tasklists.list(options);
    if (res.items) lists.push(...res.items);
    pageToken = res.nextPageToken;
  } while (pageToken);
  return lists;
}

// 1つのリストの未完了タスクを最後まで読む
function getAllActiveTasks_(listId) {
  const tasks = [];
  let pageToken = null;
  do {
    const options = { maxResults: 100, showCompleted: false };
    if (pageToken) options.pageToken = pageToken;
    const res = Tasks.Tasks.list(listId, options);
    if (res.items) tasks.push(...res.items);
    pageToken = res.nextPageToken;
  } while (pageToken);
  return tasks;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
