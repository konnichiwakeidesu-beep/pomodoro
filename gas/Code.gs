// ROPE の Google Apps Script（Googleタスクの読み書き）
// 変更後は GAS エディタで「デプロイを管理 → 既存のデプロイを編集 → 新しいバージョン」で反映すること。
// 合言葉は「プロジェクトの設定 → スクリプト プロパティ」の ROPE_KEY に設定する（値はここに書かない）。

const TARGET_LISTS = ["ポモ①", "ポモ②", "ポモ③", "ポモ④", "レビュー", "休息のルーティン"];
const INBOX_LIST = "INBOX";

// デプロイの確認用。GAS を変えたら日付を更新し、?action=version で新しい版が動いているか確かめる
const VERSION = "2026-12-07";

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

    // --- デプロイの確認 ---
    if (params.action === "version") {
      return json_({ ok: true, version: VERSION });
    }

    // --- レビューの始まり：INBOX の未完了タスクの ID だけを返す ---
    if (params.action === "inbox") {
      return inboxIds_();
    }

    // --- 周の始まり：定例を未完了へ戻す ---
    if (params.action === "reset") {
      return resetRegulars_();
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

// 定例タスク：2桁の数字＋ピリオドで始まる（例「01.〇〇をする」）
const REGULAR_TITLE = /^\d{2}\./;

// 6つのリストの完了済みの定例だけを未完了に戻し、戻した件数を返す。
// 日付で始まるタスクなど、それ以外には触らない。
function resetRegulars_() {
  const allLists = getAllTaskLists_();
  let count = 0;
  TARGET_LISTS.forEach(name => {
    const list = allLists.find(l => l.title === name);
    if (!list) return;
    getAllTasks_(list.id, { showCompleted: true, showHidden: true }).forEach(t => {
      if (t.status === "completed" && REGULAR_TITLE.test(t.title || "")) {
        Tasks.Tasks.patch({ status: "needsAction", completed: null }, list.id, t.id);
        count++;
      }
    });
  });
  return json_({ ok: true, reset: count, version: VERSION });
}

// INBOX の未完了タスクの ID だけを返す（タイトルやメモは受け取らず、返さない）。
// レビューの始まりにだけ呼ばれる（周の途中では読まない）。
function inboxIds_() {
  const list = getAllTaskLists_().find(l => l.title === INBOX_LIST);
  if (!list) return json_({ ok: false, error: "inbox not found", version: VERSION });
  const tasks = getAllTasks_(list.id, { showCompleted: false, fields: "items(id,status),nextPageToken" });
  const ids = tasks.filter(t => t.status !== "completed").map(t => t.id);
  return json_({ ok: true, version: VERSION, ids: ids });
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
    // 未完了タスクだけを返す（並べ替えは画面側でタイトル順に行う）
    const activeTasks = getAllActiveTasks_(list.id).filter(t => t.status !== "completed");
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
  return getAllTasks_(listId, { showCompleted: false });
}

// 1つのリストのタスクを、指定の条件で最後まで読む
function getAllTasks_(listId, extraOptions) {
  const tasks = [];
  let pageToken = null;
  do {
    const options = Object.assign({ maxResults: 100 }, extraOptions);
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
