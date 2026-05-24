const { useState, useEffect, useRef } = React;

// ===================== PLAN DATA =====================
// エクセル（タイエット計画.xlsm）から正確に転記
// 計算ロジック: 毎週 round(現在体重 × 1.05%, 0.1kg単位) を引く
// 設定から「スタート体重」「スタート日」「週次減少率」を変更すると動的に再計算
const EXCEL_PLAN_DATA = [
  { date: "2026-05-24", plan: 85 },
  { date: "2026-05-31", plan: 84.1 },
  { date: "2026-06-07", plan: 83.2 },
  { date: "2026-06-14", plan: 82.3 },
  { date: "2026-06-21", plan: 81.4 },
  { date: "2026-06-28", plan: 80.5 },
  { date: "2026-07-05", plan: 79.6 },
  { date: "2026-07-12", plan: 78.8 },
  { date: "2026-07-19", plan: 78 },
  { date: "2026-07-26", plan: 77.2 },
  { date: "2026-08-02", plan: 76.4 },
  { date: "2026-08-09", plan: 75.6 },
  { date: "2026-08-16", plan: 74.8 },
  { date: "2026-08-23", plan: 74 },
  { date: "2026-08-30", plan: 73.2 },
  { date: "2026-09-06", plan: 72.4 },
  { date: "2026-09-13", plan: 71.6 },
  { date: "2026-09-20", plan: 70.8 },
  { date: "2026-09-27", plan: 70 },
  { date: "2026-10-04", plan: 69.3 },
  { date: "2026-10-11", plan: 68.6 },
  { date: "2026-10-18", plan: 67.9 },
  { date: "2026-10-25", plan: 67.2 },
  { date: "2026-11-01", plan: 66.5 },
  { date: "2026-11-08", plan: 65.8 },
  { date: "2026-11-15", plan: 65.1 },
  { date: "2026-11-22", plan: 64.4 },
  { date: "2026-11-29", plan: 63.7 },
  { date: "2026-12-06", plan: 63 },
  { date: "2026-12-13", plan: 62.3 },
  { date: "2026-12-20", plan: 61.6 },
  { date: "2026-12-27", plan: 60.9 },
  { date: "2027-01-03", plan: 60.2 },
  { date: "2027-01-10", plan: 59.5 },
  { date: "2027-01-17", plan: 58.9 },
  { date: "2027-01-24", plan: 58.3 },
  { date: "2027-01-31", plan: 57.7 },
  { date: "2027-02-07", plan: 57.1 },
  { date: "2027-02-14", plan: 56.5 },
  { date: "2027-02-21", plan: 55.9 },
  { date: "2027-02-28", plan: 55.3 },
  { date: "2027-03-07", plan: 54.7 },
  { date: "2027-03-14", plan: 54.1 },
  { date: "2027-03-21", plan: 53.5 },
  { date: "2027-03-28", plan: 52.9 },
  { date: "2027-04-04", plan: 52.3 },
  { date: "2027-04-11", plan: 51.7 },
  { date: "2027-04-18", plan: 51.1 },
];

// 動的計算: スタート体重・日付・週次減少率(%)から計画データを生成
function calcPlanData(startDate, startWeight, weeklyPct) {
  const data = [];
  let w = startWeight;
  let d = new Date(startDate + "T00:00:00");
  for (let i = 0; i < 120 && w > 45; i++) {
    data.push({ date: d.toISOString().split("T")[0], plan: Math.round(w * 10) / 10 });
    const reduction = Math.round(w * (weeklyPct / 100) * 10) / 10;
    w = Math.round((w - Math.max(0.1, reduction)) * 10) / 10;
    d = new Date(d.getTime() + 7 * 24 * 60 * 60 * 1000);
  }
  return data;
}

const MILESTONES = [
  { weight: 80,   label: "80kg台突破",  emoji: "🎉" },
  { weight: 75,   label: "夏に向けて",  emoji: "🏖️" },
  { weight: 70,   label: "70kg台突破",  emoji: "🔥" },
  { weight: 68.1, label: "標準体重",    emoji: "⭐" },
  { weight: 63,   label: "63kg通過点",  emoji: "💪" },
  { weight: 58.6, label: "体重モデル",  emoji: "🏆" },
  { weight: 51.1, label: "最終目標",    emoji: "👑" },
];

const DEFAULT_SETTINGS = {
  height: 177, weight: 84, targetWeight: 68.1,
  bmr: 1837, targetCalories: 2000, targetBurn: 806,
  protein: 150, fat: 55, carbs: 220,
  // 体重計画設定
  planStartDate: "2026-05-24",
  planStartWeight: 85,
  planWeeklyPct: 1.05,  // 週次減少率(%) — エクセルの計算に合わせた値
  useExcelPlan: true,   // true=エクセル値そのまま / false=動的計算
  waterTarget: 2.0,     // 1日の水分目標(L)
};

const MEAL_TYPES = [
  { key: "breakfast", label: "朝食", emoji: "🌅" },
  { key: "lunch",     label: "昼食", emoji: "☀️" },
  { key: "dinner",    label: "夕食", emoji: "🌙" },
  { key: "snack",     label: "間食", emoji: "🍎" },
];

// 筋トレ種目マスタ


// ===================== 筋トレ消費カロリー計算 =====================
// MET値（代謝当量）ベースの推定: kcal = MET × 体重(kg) × 時間(h)
const EXERCISE_MET = {
  // 脚
  "ダンベルブルガリアンスプリットスクワット": 6.0,
  "バーベルデッドリフト": 6.0,
  "バックスクワット": 6.0,
  "レッグエクステンション": 3.5,
  // 胸
  "ベンチプレス": 5.0,
  "インクラインベンチプレス": 5.0,
  "デクラインチェストプレスマシン": 4.5,
  // 背筋
  "ラットプルダウン": 4.5,
  "シーテッドケーブルロウ": 4.5,
  "プルアップ": 5.5,
  // 肩
  "ダンベルサイドレイズ": 3.5,
  "ダンベルインクラインリアレイズ": 3.5,
  "ダンベルショルダープレス": 4.5,
  // 腕
  "EZバーカール": 3.0,
  "ケーブルプレスダウン": 3.0,
  "ダンベルハンマーカール": 3.0,
  // 腹筋
  "シットアップ": 3.8,
  "ダンベルサイドベント": 3.5,
  "デッドバグ": 3.0,
  // カーディオ
  "ランニング": 9.0,
  "トレッドミル": 8.0,
};
const DEFAULT_MET = 4.0; // 未登録種目のデフォルト

// 1セット約45秒 + インターバル60秒 = 約1.75分/セット
const SECS_PER_SET = 105;

function calcWorkoutBurn(workoutList, weightKg) {
  return workoutList.reduce((total, w) => {
    const met = EXERCISE_MET[w.exercise] || DEFAULT_MET;
    let minutes;
    if (w.isCardio) {
      minutes = w.reps; // カーディオは reps = 分数
    } else {
      minutes = (w.sets * SECS_PER_SET) / 60;
    }
    const kcal = met * weightKg * (minutes / 60);
    return total + kcal;
  }, 0);
}

// ===================== 食品データベース =====================
// 日本の一般的な食品のカロリー・PFC（100g or 一般的な1食分）
const BUILTIN_FOOD_DB = [
  { name:"白米(茶碗1杯・150g)",   calories:252, protein:3.8, fat:0.5, carbs:55.7 },
  { name:"玄米(茶碗1杯・150g)",   calories:248, protein:4.2, fat:1.5, carbs:51.8 },
  { name:"食パン(1枚・60g)",       calories:158, protein:5.6, fat:2.6, carbs:28.0 },
  { name:"うどん(1玉・200g)",      calories:210, protein:5.2, fat:0.8, carbs:43.6 },
  { name:"そば(1玉・200g)",        calories:264, protein:9.6, fat:1.8, carbs:48.0 },
  { name:"パスタ(乾100g)",         calories:378, protein:13.0, fat:1.9, carbs:71.2 },
  { name:"卵(1個・60g)",           calories:91,  protein:7.4, fat:6.2, carbs:0.2  },
  { name:"豆腐(絹・1丁300g)",      calories:168, protein:16.5, fat:9.9, carbs:3.6  },
  { name:"納豆(1パック・45g)",     calories:90,  protein:7.4, fat:4.5, carbs:5.0  },
  { name:"味噌汁(1杯)",            calories:35,  protein:2.4, fat:1.2, carbs:3.6  },
  { name:"鶏むね肉(100g)",         calories:108, protein:22.3, fat:1.5, carbs:0    },
  { name:"鶏もも肉(100g)",         calories:190, protein:17.3, fat:13.0, carbs:0   },
  { name:"豚ロース(100g)",         calories:263, protein:19.3, fat:19.2, carbs:0.2 },
  { name:"牛肩ロース(100g)",       calories:411, protein:13.8, fat:37.4, carbs:0.2 },
  { name:"サラダチキン(1袋・110g)",calories:130, protein:27.0, fat:1.5, carbs:0    },
  { name:"鮭(1切れ・80g)",         calories:133, protein:17.8, fat:7.1, carbs:0.1  },
  { name:"マグロ刺身(5切れ・80g)", calories:106, protein:21.6, fat:1.0, carbs:0.1  },
  { name:"牛乳(200ml)",            calories:134, protein:6.6, fat:7.6, carbs:9.6   },
  { name:"ヨーグルト(無糖・100g)", calories:62,  protein:3.6, fat:3.0, carbs:4.9   },
  { name:"チーズ(スライス1枚・18g)",calories:61, protein:4.1, fat:4.6, carbs:0.4   },
  { name:"バナナ(1本・100g)",      calories:86,  protein:1.1, fat:0.2, carbs:22.5  },
  { name:"りんご(1/2個・150g)",    calories:87,  protein:0.2, fat:0.2, carbs:21.9  },
  { name:"みかん(1個・80g)",       calories:38,  protein:0.5, fat:0.1, carbs:9.6   },
  { name:"ブロッコリー(100g)",     calories:37,  protein:4.3, fat:0.5, carbs:4.3   },
  { name:"ほうれん草(100g)",       calories:25,  protein:2.6, fat:0.5, carbs:3.1   },
  { name:"トマト(1個・150g)",      calories:29,  protein:1.1, fat:0.2, carbs:5.6   },
  { name:"キャベツ(100g)",         calories:23,  protein:1.3, fat:0.2, carbs:5.2   },
  { name:"サラダ(野菜のみ・100g)", calories:20,  protein:1.0, fat:0.2, carbs:3.5   },
  { name:"オムライス",             calories:520, protein:18.0, fat:18.0, carbs:68.0 },
  { name:"カレーライス",           calories:650, protein:18.0, fat:18.0, carbs:95.0 },
  { name:"チャーハン",             calories:620, protein:16.0, fat:22.0, carbs:85.0 },
  { name:"ラーメン(醤油)",         calories:450, protein:18.0, fat:10.0, carbs:70.0 },
  { name:"餃子(5個)",              calories:270, protein:12.0, fat:13.0, carbs:26.0 },
  { name:"から揚げ(3個・90g)",     calories:270, protein:20.0, fat:16.0, carbs:12.0 },
  { name:"ハンバーグ(150g)",       calories:310, protein:20.0, fat:20.0, carbs:12.0 },
  { name:"サンドイッチ",           calories:350, protein:14.0, fat:12.0, carbs:46.0 },
  { name:"おにぎり(1個・100g)",    calories:178, protein:3.0, fat:0.5, carbs:39.0  },
  { name:"おにぎり 鮭(1個)",       calories:185, protein:6.0, fat:1.5, carbs:36.0  },
  { name:"コーヒー(ブラック)",     calories:4,   protein:0.3, fat:0,   carbs:0.7   },
  { name:"緑茶",                   calories:2,   protein:0.2, fat:0,   carbs:0.3   },
  { name:"オレンジジュース(200ml)",calories:84,  protein:1.2, fat:0.2, carbs:20.4  },
  { name:"ポテトチップス(50g)",    calories:268, protein:2.5, fat:17.0, carbs:27.5  },
  { name:"チョコレート(1枚・50g)", calories:270, protein:3.5, fat:16.0, carbs:29.0  },
  { name:"プロテイン(1杯・30g)",   calories:120, protein:24.0, fat:1.5, carbs:3.0   },
];

// localStorageから過去登録食品を読み込む
function loadUserFoodDB() {
  try { return JSON.parse(localStorage.getItem("user_food_db") || "[]"); } catch { return []; }
}
function saveUserFoodDB(db) {
  try { localStorage.setItem("user_food_db", JSON.stringify(db)); } catch {}
}

// 食品を検索（組み込み + ユーザー登録）
function searchFoods(query, userDB) {
  if (!query || query.length < 1) return [];
  const q = query.toLowerCase();
  const all = [...BUILTIN_FOOD_DB, ...userDB];
  // 前方一致を優先、部分一致も含める
  const exact   = all.filter(f => f.name.toLowerCase().startsWith(q));
  const partial = all.filter(f => !f.name.toLowerCase().startsWith(q) && f.name.toLowerCase().includes(q));
  return [...exact, ...partial].slice(0, 8);
}

const WORKOUT_CATEGORIES = [
  { key: "all",      label: "すべて",     icon: "🔖" },
  { key: "legs",     label: "脚",         icon: "🦵" },
  { key: "chest",    label: "胸",         icon: "💪" },
  { key: "back",     label: "背筋",       icon: "🔙" },
  { key: "shoulder", label: "肩",         icon: "🏋️" },
  { key: "arms",     label: "腕",         icon: "💪" },
  { key: "core",     label: "腹筋",       icon: "🎯" },
  { key: "cardio",   label: "カーディオ", icon: "🏃" },
];

const PRESET_EXERCISES = {
  legs:     [
    { name: "ダンベルブルガリアンスプリットスクワット", muscle: "大腿四頭筋・大臀筋・ハムストリング", bodyweight: false },
    { name: "バーベルデッドリフト",   muscle: "脊柱起立筋・大臀筋・ハムストリング", bodyweight: false },
    { name: "バックスクワット",       muscle: "大腿四頭筋・大臀筋・ハムストリング", bodyweight: false },
    { name: "レッグエクステンション", muscle: "大腿四頭筋", bodyweight: false },
  ],
  chest:    [
    { name: "ベンチプレス",                   muscle: "大胸筋・上腕三頭筋・三角筋前部",   bodyweight: false },
    { name: "インクラインベンチプレス",       muscle: "大胸筋上部・三角筋前部・上腕三頭筋", bodyweight: false },
    { name: "デクラインチェストプレスマシン", muscle: "大胸筋下部・上腕三頭筋",           bodyweight: false },
  ],
  back:     [
    { name: "ラットプルダウン",       muscle: "広背筋・上腕二頭筋",   bodyweight: false },
    { name: "シーテッドケーブルロウ", muscle: "広背筋・僧帽筋・菱形筋", bodyweight: false },
    { name: "プルアップ",             muscle: "広背筋・上腕二頭筋",   bodyweight: true  },
  ],
  shoulder: [
    { name: "ダンベルサイドレイズ",           muscle: "三角筋中部",       bodyweight: false },
    { name: "ダンベルインクラインリアレイズ", muscle: "三角筋後部・僧帽筋", bodyweight: false },
    { name: "ダンベルショルダープレス",       muscle: "三角筋・上腕三頭筋", bodyweight: false },
  ],
  arms:     [
    { name: "EZバーカール",           muscle: "上腕二頭筋",         bodyweight: false },
    { name: "ケーブルプレスダウン",   muscle: "上腕三頭筋",         bodyweight: false },
    { name: "ダンベルハンマーカール", muscle: "上腕二頭筋・腕橈骨筋", bodyweight: false },
  ],
  core:     [
    { name: "シットアップ",         muscle: "腹直筋",       bodyweight: true  },
    { name: "ダンベルサイドベント", muscle: "腹斜筋",       bodyweight: false },
    { name: "デッドバグ",           muscle: "腹横筋・体幹", bodyweight: true  },
  ],
  cardio:   [
    { name: "ランニング",   muscle: "全身有酸素", bodyweight: true, isCardio: true },
    { name: "トレッドミル", muscle: "全身有酸素", bodyweight: true, isCardio: true },
  ],
};

const ALL_EXERCISES = Object.values(PRESET_EXERCISES).flat();

const NAV_TABS = [
  { key: "home",     label: "ホーム",   icon: "M10 20v-6h4v6h5v-8h3L12 3 2 12h3v8z" },
  { key: "meal",     label: "食事",     icon: "M18.06 22.99h1.66c.84 0 1.53-.64 1.63-1.46L23 5.05h-5V1h-1.97v4.05h-4.97l.3 2.34c1.71.47 3.31 1.32 4.27 2.26 1.44 1.42 2.43 2.89 2.43 5.29v8.05zM1 21.99V21h15.03v.99c0 .55-.45 1-1.01 1H2.01c-.56 0-1.01-.45-1.01-1zm15.03-7c0-8-15.03-8-15.03 0h15.03zM1.02 17h15v2h-15z" },
  { key: "workout",  label: "筋トレ",   icon: "M20.57 14.86L22 13.43 20.57 12 17 15.57 8.43 7 12 3.43 10.57 2 9.14 3.43 7.71 2 5.57 4.14 4.14 2.71 2.71 4.14l1.43 1.43L2 7.71l1.43 1.43L2 10.57 3.43 12 7 8.43 15.57 17 12 20.57 13.43 22l1.43-1.43L16.29 22l2.14-2.14 1.43 1.43 1.43-1.43-1.43-1.43L22 16.29z" },
  { key: "calendar", label: "カレンダー", icon: "M19 3h-1V1h-2v2H8V1H6v2H5c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V5c0-1.1-.9-2-2-2zm0 16H5V8h14v11zM7 10h5v5H7z" },
  { key: "weight",   label: "体重",     icon: "M3.5 18.5l6-6 4 4L22 6.5" },
  { key: "settings", label: "設定",     icon: "M19.14 12.94c.04-.3.06-.61.06-.94 0-.32-.02-.64-.07-.94l2.03-1.58c.18-.14.23-.41.12-.61l-1.92-3.32c-.12-.22-.37-.29-.59-.22l-2.39.96c-.5-.38-1.03-.7-1.62-.94l-.36-2.54c-.04-.24-.24-.41-.48-.41h-3.84c-.24 0-.43.17-.47.41l-.36 2.54c-.59.24-1.13.57-1.62.94l-2.39-.96c-.22-.08-.47 0-.59.22L2.74 8.87c-.12.21-.08.47.12.61l2.03 1.58c-.05.3-.09.63-.09.94s.02.64.07.94l-2.03 1.58c-.18.14-.23.41-.12.61l1.92 3.32c.12.22.37.29.59.22l2.39-.96c.5.38 1.03.7 1.62.94l.36 2.54c.05.24.24.41.48.41h3.84c.24 0 .44-.17.47-.41l.36-2.54c.59-.24 1.13-.56 1.62-.94l2.39.96c.22.08.47 0 .59-.22l1.92-3.32c.12-.22.07-.47-.12-.61l-2.01-1.58zM12 15.6c-1.98 0-3.6-1.62-3.6-3.6s1.62-3.6 3.6-3.6 3.6 1.62 3.6 3.6-1.62 3.6-3.6 3.6z" },
];

const getToday = () => new Date().toISOString().split("T")[0];
function ld(k, fb) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : fb; } catch { return fb; } }
function sd(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} }

function getPlanWeight(ds, pd) {
  const e = pd.find(d => d.date === ds); if (e) return e.plan;
  const t = new Date(ds).getTime(); let b = null, a = null;
  for (const d of pd) { const dt = new Date(d.date).getTime(); if (dt <= t) b = d; if (dt >= t && !a) a = d; }
  if (b && a && b.date !== a.date) { const r = (t - new Date(b.date).getTime()) / (new Date(a.date).getTime() - new Date(b.date).getTime()); return +(b.plan + (a.plan - b.plan) * r).toFixed(1); }
  return b?.plan || a?.plan || null;
}

// ===================== API =====================
async function analyzeFood(input, isImage, imageBase64, imageMediaType) {
  if (!imageMediaType) imageMediaType = "image/jpeg";

  const userContent = isImage
    ? [
        { type: "image", source: { type: "base64", media_type: imageMediaType, data: imageBase64 } },
        { type: "text",  text: 'この食事画像のカロリーとPFCをJSONのみで答えてください。{"name":"食事名","calories":250,"protein":10,"fat":5,"carbs":40,"note":"推定"}' }
      ]
    : ('次の食事のカロリーとPFCをJSONのみで答えてください。{"name":"食事名","calories":250,"protein":10,"fat":5,"carbs":40,"note":"推定"}\n食事: ' + input);

  let res, data;
  try {
    res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "anthropic-dangerous-direct-browser-calls": "true",
      },
      body: JSON.stringify({
        model: "claude-haiku-4-5-20251001",
        max_tokens: 512,
        messages: [{ role: "user", content: userContent }],
      }),
    });
    data = await res.json();
  } catch(fetchErr) {
    throw new Error("通信エラー: " + fetchErr.message);
  }

  if (data.error) {
    throw new Error("APIエラー " + res.status + ": " + data.error.type + " / " + data.error.message);
  }
  if (!res.ok) {
    throw new Error("HTTP " + res.status + ": " + JSON.stringify(data).slice(0, 200));
  }

  const raw = (data.content && data.content[0] && data.content[0].text) ? data.content[0].text.trim() : "";
  if (!raw) throw new Error("空レスポンス: " + JSON.stringify(data).slice(0, 200));

  const cleaned = raw.replace(/^```[a-z]*\n?/i, "").replace(/```$/, "").trim();
  const match   = cleaned.match(/\{[\s\S]*\}/);
  if (!match) throw new Error("JSON取得失敗: " + raw.slice(0, 150));

  const r = JSON.parse(match[0]);
  return {
    name:     String(r.name     || input || "食事"),
    calories: Number(r.calories || 0),
    protein:  Number(r.protein  || 0),
    fat:      Number(r.fat      || 0),
    carbs:    Number(r.carbs    || 0),
    note:     String(r.note     || ""),
  };
}
async function saveDiaryToNotion(date, content, dbId) {
  const res = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json", "anthropic-dangerous-direct-browser-calls": "true" }, body: JSON.stringify({ model: "claude-sonnet-4-5", max_tokens: 1000, mcp_servers: [{ type: "url", url: "https://mcp.notion.com/mcp", name: "notion-mcp" }], messages: [{ role: "user", content: `Notionデータベース(ID:${dbId})に日記追加。日付:${date}、内容:${content}。Name="${date}の日記", 日付=${date}, 内容=${content}` }] }) });
  const data = await res.json(); return data.content?.find(b => b.type === "text")?.text || "";
}

// ===================== COMPONENTS =====================

// Light theme colors
const G = "#22c55e"; // primary green
const BG = "#f5f5f5";
const CARD = "#ffffff";
const TEXT = "#1a1a1a";
const SUB = "#888";
const BORDER = "#e8e8e8";

function NavIcon({ path, active }) {
  return (
    <svg width={22} height={22} viewBox="0 0 24 24" fill={active ? G : "#bbb"}>
      <path d={path} />
    </svg>
  );
}

function MacroBarLight({ label, current, target, color }) {
  const pct = Math.min(100, Math.round((current / (target || 1)) * 100));
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
      <div style={{ width: 80, fontSize: 11, color: SUB, flexShrink: 0, whiteSpace: "nowrap" }}>{label}</div>
      <div style={{ flex: 1, background: "#f0f0f0", borderRadius: 4, height: 7, overflow: "hidden" }}>
        <div style={{ width: `${pct}%`, height: "100%", background: color, borderRadius: 4, transition: "width 0.4s" }} />
      </div>
      <div style={{ fontSize: 11, color: TEXT, textAlign: "right", flexShrink: 0, whiteSpace: "nowrap" }}>{Math.round(current)}/{target}g</div>
    </div>
  );
}

function CalorieRingLight({ consumed, target }) {
  const pct = Math.min(1, consumed / (target || 1));
  const r = 54, circ = 2 * Math.PI * r;
  const over = consumed > target;
  const color = over ? "#ef4444" : G;
  return (
    <div style={{ position: "relative", width: 148, height: 148, flexShrink: 0 }}>
      <svg width={148} height={148} style={{ transform: "rotate(-90deg)" }}>
        <circle cx={74} cy={74} r={r} fill="none" stroke="#e8e8e8" strokeWidth={11} />
        <circle cx={74} cy={74} r={r} fill="none" stroke={color} strokeWidth={11}
          strokeDasharray={`${pct * circ} ${circ}`} strokeLinecap="round"
          style={{ transition: "stroke-dasharray 0.5s" }} />
      </svg>
      <div style={{ position: "absolute", inset: 0, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center" }}>
        <div style={{ fontSize: 10, color: SUB, marginBottom: 1 }}>摂取</div>
        <div style={{ fontSize: 28, fontWeight: 800, color: TEXT, lineHeight: 1, fontFamily: "system-ui" }}>{consumed.toLocaleString()}</div>
        <div style={{ fontSize: 11, color: SUB, marginTop: 2 }}>/ {target.toLocaleString()} kcal</div>
      </div>
    </div>
  );
}

function WeightChart({ actual, viewRange, planData }) {
  const W = 340, H = 190, P = { t: 16, r: 12, b: 28, l: 36 };
  const cW = W - P.l - P.r, cH = H - P.t - P.b;
  const filtered = planData.filter(d => d.date >= viewRange.start && d.date <= viewRange.end);
  if (!filtered.length) return <div style={{ textAlign: "center", padding: 20, fontSize: 12, color: SUB }}>データなし</div>;
  const act = actual.filter(a => a.date >= viewRange.start && a.date <= viewRange.end);
  const allW = [...filtered.map(d => d.plan), ...act.map(a => a.weight)];
  const minW = Math.min(...allW) - 2, maxW = Math.max(...allW) + 2;
  const minT = new Date(filtered[0].date).getTime(), maxT = new Date(filtered[filtered.length - 1].date).getTime();
  const tx = t => P.l + ((t - minT) / (maxT - minT)) * cW;
  const ty = w => P.t + cH - ((w - minW) / (maxW - minW)) * cH;
  const planPath = filtered.map((d, i) => `${i === 0 ? "M" : "L"}${tx(new Date(d.date).getTime()).toFixed(1)},${ty(d.plan).toFixed(1)}`).join(" ");
  const actPath = act.map((a, i) => `${i === 0 ? "M" : "L"}${tx(new Date(a.date).getTime()).toFixed(1)},${ty(a.weight).toFixed(1)}`).join(" ");
  const todayT = new Date(getToday()).getTime();
  const todayX = todayT >= minT && todayT <= maxT ? tx(todayT) : null;
  const yL = []; for (let w = Math.ceil(minW / 5) * 5; w <= maxW; w += 5) yL.push({ w, y: ty(w) });
  const xL = []; const seen = new Set();
  for (const d of filtered) { const dt = new Date(d.date); const k = `${dt.getFullYear()}-${dt.getMonth()}`; if (!seen.has(k)) { seen.add(k); xL.push({ label: `${dt.getMonth() + 1}月`, x: tx(dt.getTime()) }); } }
  return (
    <svg width="100%" viewBox={`0 0 ${W} ${H}`} style={{ display: "block" }}>
      <defs>
        <linearGradient id="ag" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={G} stopOpacity="0.2" /><stop offset="100%" stopColor={G} stopOpacity="0" /></linearGradient>
      </defs>
      {yL.map(({ w, y }) => <line key={w} x1={P.l} y1={y} x2={W - P.r} y2={y} stroke="#f0f0f0" strokeWidth={1} />)}
      {todayX && <rect x={todayX - 1} y={P.t} width={2} height={cH} fill={`${G}40`} />}
      <path d={planPath} fill="none" stroke="#60a5fa60" strokeWidth={2} strokeDasharray="5,3" />
      {act.length > 1 && (() => { const fx = tx(new Date(act[0].date).getTime()), lx = tx(new Date(act[act.length - 1].date).getTime()); return <path d={actPath + ` L${lx.toFixed(1)},${(P.t + cH).toFixed(1)} L${fx.toFixed(1)},${(P.t + cH).toFixed(1)} Z`} fill="url(#ag)" />; })()}
      {actPath && <path d={actPath} fill="none" stroke={G} strokeWidth={2.5} strokeLinecap="round" strokeLinejoin="round" />}
      {act.map((a, i) => <circle key={i} cx={tx(new Date(a.date).getTime())} cy={ty(a.weight)} r={4} fill={G} stroke="#fff" strokeWidth={2} />)}
      {yL.map(({ w, y }) => <text key={w} x={P.l - 4} y={y + 4} textAnchor="end" fontSize={9} fill={SUB}>{w}</text>)}
      {xL.map(({ label, x }, i) => <text key={i} x={x} y={H - 2} textAnchor="middle" fontSize={9} fill={SUB}>{label}</text>)}
      {todayX && <text x={todayX} y={P.t - 3} textAnchor="middle" fontSize={8} fill={G}>今日</text>}
    </svg>
  );
}

function MilestoneCard({ milestone, currentWeight, planData }) {
  const reached = currentWeight <= milestone.weight;
  const diff = (currentWeight - milestone.weight).toFixed(1);
  const isNext = !reached && +diff <= 5;
  const planEntry = planData.find(d => d.plan <= milestone.weight);
  const planDate = planEntry ? (() => { const dt = new Date(planEntry.date); return `${dt.getMonth() + 1}月`; })() : "—";
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 14px", borderRadius: 12, marginBottom: 8, background: reached ? "#f0fdf4" : "#fff", border: `1px solid ${reached ? "#bbf7d0" : BORDER}` }}>
      <div style={{ fontSize: 22 }}>{reached ? milestone.emoji : isNext ? "🎯" : "🔒"}</div>
      <div style={{ flex: 1 }}>
        <div style={{ fontSize: 13, fontWeight: 700, color: reached ? G : isNext ? "#7c3aed" : "#aaa" }}>{milestone.label}</div>
        <div style={{ fontSize: 10, color: SUB, marginTop: 1 }}>{milestone.weight}kg · 予定 {planDate}</div>
      </div>
      {reached ? <div style={{ fontSize: 11, color: G, fontWeight: 700 }}>✅ 達成！</div>
        : <div style={{ fontSize: 14, fontWeight: 800, color: isNext ? "#f59e0b" : "#ccc" }}>あと{diff}kg</div>}
    </div>
  );
}

function WeekRow({ entry, actualWeight, isThisWeek, onSave }) {
  const [editing, setEditing] = useState(false);
  const [val, setVal] = useState(actualWeight || "");
  const diff = actualWeight != null ? (actualWeight - entry.plan).toFixed(1) : null;
  const dt = new Date(entry.date);
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "9px 12px", borderRadius: 10, marginBottom: 4, background: isThisWeek ? "#f0fdf4" : "#fff", border: `1px solid ${isThisWeek ? "#bbf7d0" : BORDER}` }}>
      <div style={{ width: 42, fontSize: 11, color: isThisWeek ? G : SUB, fontWeight: isThisWeek ? 700 : 400 }}>{`${dt.getMonth() + 1}/${dt.getDate()}`}</div>
      <div style={{ flex: 1, fontSize: 13, color: "#aaa" }}>目標 <span style={{ color: TEXT, fontWeight: 700 }}>{entry.plan}kg</span></div>
      {editing ? (
        <div style={{ display: "flex", gap: 4 }}>
          <input autoFocus type="number" inputMode="decimal" step="0.1" value={val} onChange={e => setVal(e.target.value)} onBlur={() => { const n = parseFloat(val); if (!isNaN(n)) onSave(entry.date, n); setEditing(false); }} onKeyDown={e => { if (e.key === "Enter") e.target.blur(); }} style={{ width: 68, border: `1px solid ${G}`, borderRadius: 6, padding: "4px 8px", fontSize: 13, outline: "none" }} />
          <button onClick={() => { const n = parseFloat(val); if (!isNaN(n)) onSave(entry.date, n); setEditing(false); }} style={{ background: G, border: "none", borderRadius: 6, color: "#fff", padding: "4px 10px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>保存</button>
        </div>
      ) : (
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          {actualWeight != null ? (<><span style={{ fontSize: 13, fontWeight: 700 }}>{actualWeight}kg</span><span style={{ fontSize: 11, fontWeight: 700, color: +diff > 0 ? "#ef4444" : G }}>{+diff > 0 ? "+" : ""}{diff}</span></>) : <span style={{ fontSize: 11, color: "#ccc" }}>未記録</span>}
          {entry.date <= getToday() && <button onClick={() => { setVal(actualWeight || ""); setEditing(true); }} style={{ border: `1px solid ${BORDER}`, borderRadius: 6, background: "#fff", color: SUB, padding: "3px 8px", fontSize: 11, cursor: "pointer" }}>{actualWeight != null ? "編集" : "入力"}</button>}
        </div>
      )}
    </div>
  );
}

function HomeNoteInput({ value, onChange }) {
  const [editing, setEditing] = useState(false);
  const [local, setLocal] = useState(value);

  useEffect(() => { setLocal(value); }, [value]);

  function commit() {
    onChange(local);
    setEditing(false);
  }

  if (!editing && !value) {
    return (
      <button onClick={() => setEditing(true)} style={{ display: "flex", alignItems: "center", gap: 6, background: "none", border: `1px dashed ${BORDER}`, borderRadius: 10, padding: "8px 14px", cursor: "pointer", width: "100%", color: SUB, fontSize: 12 }}>
        <span style={{ fontSize: 14 }}>📌</span> 目標・メモを追加する
      </button>
    );
  }

  if (editing) {
    return (
      <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 12, padding: 12 }}>
        <textarea
          autoFocus
          value={local}
          onChange={e => setLocal(e.target.value)}
          placeholder={"例: 今日は絶対に間食しない！\n目標体重: 84kg → 83kg"}
          style={{ width: "100%", border: "none", background: "none", fontSize: 13, color: "#1a1a1a", outline: "none", resize: "none", minHeight: 72, lineHeight: 1.7, boxSizing: "border-box", fontFamily: "inherit" }}
        />
        <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
          <button onClick={() => { setLocal(value); setEditing(false); }}
            style={{ flex: 1, padding: "8px 0", border: "1px solid #e8e8e8", borderRadius: 8, background: "#fff", color: "#888", fontSize: 12, cursor: "pointer" }}>キャンセル</button>
          <button onClick={commit}
            style={{ flex: 2, padding: "8px 0", border: "none", borderRadius: 8, background: "#22c55e", color: "#fff", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>保存</button>
        </div>
      </div>
    );
  }

  return (
    <div onClick={() => { setLocal(value); setEditing(true); }}
      style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 12, padding: "10px 14px", cursor: "pointer", position: "relative" }}>
      <div style={{ fontSize: 11, color: "#d97706", fontWeight: 700, marginBottom: 4 }}>📌 メモ・目標</div>
      <div style={{ fontSize: 13, color: "#1a1a1a", lineHeight: 1.7, whiteSpace: "pre-wrap" }}>{value}</div>
      <div style={{ position: "absolute", top: 10, right: 12, fontSize: 11, color: "#d97706" }}>編集</div>
    </div>
  );
}

function HealthInput({ fieldKey, label, icon, unit, placeholder, step, savedValue, onCommit }) {
  const [localVal, setLocalVal] = useState(savedValue !== "" ? String(savedValue) : "");

  // Sync if parent value changes (e.g. date switch)
  useEffect(() => {
    setLocalVal(savedValue !== "" ? String(savedValue) : "");
  }, [savedValue]);

  function commit() {
    const n = parseFloat(localVal);
    if (!isNaN(n) && n > 0) onCommit(fieldKey, n);
  }

  return (
    <div style={{ background: "#fafafa", borderRadius: 12, padding: "10px 12px" }}>
      <div style={{ fontSize: 10, color: SUB, marginBottom: 4 }}>{icon} {label}</div>
      <div style={{ display: "flex", alignItems: "baseline", gap: 3 }}>
        <input
          type="number"
          inputMode="decimal"
          step={step}
          value={localVal}
          placeholder={placeholder}
          onChange={e => setLocalVal(e.target.value)}
          onBlur={commit}
          onKeyDown={e => { if (e.key === "Enter") { e.target.blur(); } }}
          style={{ width: "100%", border: "none", background: "none", fontSize: 18, fontWeight: 800, color: TEXT, outline: "none" }}
        />
        <span style={{ fontSize: 11, color: SUB }}>{unit}</span>
      </div>
    </div>
  );
}


// ===================== TOP-LEVEL TAB COMPONENTS =====================
// DietAppの外に定義することで、親rerenderによる再マウントを防ぎstateを保持する

function MealTab({ todayMeals, selectedDate, onAddEntry, onDeleteEntry }) {
  const [mealType, setMealType]       = useState("breakfast");
  const [query, setQuery]             = useState("");
  const [suggestions, setSuggestions] = useState([]);
  const [selected, setSelected]       = useState(null);   // 選択された食品
  const [manualMode, setManualMode]   = useState(false);  // 手動入力モード
  const [userDB, setUserDB]           = useState(() => loadUserFoodDB());

  // 手動入力フィールド
  const [mName,     setMName]     = useState("");
  const [mCalories, setMCalories] = useState("");
  const [mProtein,  setMProtein]  = useState("");
  const [mFat,      setMFat]      = useState("");
  const [mCarbs,    setMCarbs]    = useState("");

  const card = (extra = {}) => ({ background: CARD, borderRadius: 16, padding: 16, marginBottom: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", ...extra });
  const inp  = { width: "100%", border: `1px solid ${BORDER}`, borderRadius: 10, padding: "11px 14px", fontSize: 14, outline: "none", boxSizing: "border-box", color: TEXT, background: "#fff" };
  const numInp = { flex: 1, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "9px 10px", fontSize: 14, outline: "none", textAlign: "center", color: TEXT, minWidth: 0 };
  const primaryBtn = (dis) => ({ width: "100%", padding: 14, background: dis ? "#e8e8e8" : G, border: "none", borderRadius: 12, color: dis ? "#aaa" : "#fff", fontSize: 15, fontWeight: 800, cursor: dis ? "default" : "pointer", marginTop: 10 });

  // 検索クエリが変わるたびにサジェスト更新
  useEffect(() => {
    if (query.length === 0) { setSuggestions([]); setSelected(null); return; }
    setSuggestions(searchFoods(query, userDB));
  }, [query, userDB]);

  // 食品選択
  function handleSelect(food) {
    setSelected(food);
    setQuery(food.name);
    setSuggestions([]);
    // 手動フィールドにも反映（編集用）
    setMName(food.name);
    setMCalories(String(food.calories));
    setMProtein(String(food.protein));
    setMFat(String(food.fat));
    setMCarbs(String(food.carbs));
  }

  // 記録に追加
  function handleAdd() {
    const entry = selected || (manualMode ? {
      name:     mName || "食品",
      calories: Number(mCalories) || 0,
      protein:  Number(mProtein)  || 0,
      fat:      Number(mFat)      || 0,
      carbs:    Number(mCarbs)    || 0,
      note:     "手動入力",
    } : null);
    if (!entry) return;

    // ユーザーDBに保存（組み込みにない場合 or 手動入力）
    const inBuiltin = BUILTIN_FOOD_DB.some(f => f.name === entry.name);
    const inUser    = userDB.some(f => f.name === entry.name);
    if (!inBuiltin && !inUser && entry.name) {
      const newDB = [...userDB, { name: entry.name, calories: entry.calories, protein: entry.protein, fat: entry.fat, carbs: entry.carbs }];
      setUserDB(newDB);
      saveUserFoodDB(newDB);
    }

    onAddEntry(mealType, { ...entry, id: Date.now() });
    // リセット
    setQuery(""); setSelected(null); setSuggestions([]);
    setMName(""); setMCalories(""); setMProtein(""); setMFat(""); setMCarbs("");
    setManualMode(false);
  }

  // 手動モード切替時に入力欄クリア
  function toggleManual() {
    setManualMode(m => !m);
    setSelected(null); setQuery("");
    setMName(""); setMCalories(""); setMProtein(""); setMFat(""); setMCarbs("");
  }

  const canAdd = selected || (manualMode && mName && mCalories);

  return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      <div style={{ padding: "16px 0 8px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>食事記録</div>
      </div>

      {/* 食事タイプ選択 */}
      <div style={{ display: "flex", gap: 6, marginBottom: 12, overflowX: "auto", paddingBottom: 2 }}>
        {MEAL_TYPES.map(m => (
          <button key={m.key} onClick={() => setMealType(m.key)} style={{ padding: "7px 16px", borderRadius: 20, border: `1px solid ${mealType === m.key ? G : BORDER}`, cursor: "pointer", fontSize: 12, fontWeight: 700, whiteSpace: "nowrap", background: mealType === m.key ? G : "#fff", color: mealType === m.key ? "#fff" : SUB }}>
            {m.emoji} {m.label}
          </button>
        ))}
      </div>

      {/* 食品検索 or 手動入力 */}
      <div style={card()}>
        {/* モード切替タブ */}
        <div style={{ display: "flex", gap: 6, marginBottom: 14 }}>
          <button onClick={() => setManualMode(false)} style={{ flex: 1, padding: "8px 0", borderRadius: 10, border: "none", cursor: "pointer", fontSize: 12, fontWeight: 700, background: !manualMode ? G : "#f0f0f0", color: !manualMode ? "#fff" : SUB }}>🔍 食品を検索</button>
          <button onClick={toggleManual}               style={{ flex: 1, padding: "8px 0", borderRadius: 10, border: "none", cursor: "pointer", fontSize: 12, fontWeight: 700, background:  manualMode ? G : "#f0f0f0", color:  manualMode ? "#fff" : SUB }}>✏️ 手動で入力</button>
        </div>

        {/* 検索モード */}
        {!manualMode && (
          <div>
            <div style={{ position: "relative" }}>
              <input
                style={inp}
                placeholder="食品名を入力（例: ご飯、サラダチキン）"
                value={query}
                onChange={e => setQuery(e.target.value)}
                autoComplete="off"
              />
              {query.length > 0 && (
                <button onClick={() => { setQuery(""); setSelected(null); setSuggestions([]); }}
                  style={{ position: "absolute", right: 10, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#ccc", fontSize: 18, cursor: "pointer" }}>×</button>
              )}
            </div>

            {/* サジェストリスト */}
            {suggestions.length > 0 && (
              <div style={{ border: `1px solid ${BORDER}`, borderRadius: 10, overflow: "hidden", marginTop: 6 }}>
                {suggestions.map((food, i) => (
                  <div key={i} onClick={() => handleSelect(food)}
                    style={{ padding: "11px 14px", borderBottom: i < suggestions.length - 1 ? `1px solid ${BORDER}` : "none", cursor: "pointer", background: selected?.name === food.name ? "#f0fdf4" : "#fff", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <div>
                      <div style={{ fontSize: 13, fontWeight: 600, color: TEXT }}>{food.name}</div>
                      <div style={{ fontSize: 11, color: SUB, marginTop: 1 }}>P:{food.protein}g F:{food.fat}g C:{food.carbs}g</div>
                    </div>
                    <div style={{ fontSize: 14, fontWeight: 800, color: G }}>{food.calories}<span style={{ fontSize: 10, color: SUB }}>kcal</span></div>
                  </div>
                ))}
              </div>
            )}

            {/* 検索して見つからない場合 */}
            {query.length >= 1 && suggestions.length === 0 && !selected && (
              <div style={{ padding: "12px 14px", background: "#fafafa", borderRadius: 10, marginTop: 6, fontSize: 12, color: SUB }}>
                「{query}」は見つかりませんでした。
                <span onClick={toggleManual} style={{ color: G, fontWeight: 700, cursor: "pointer", marginLeft: 4 }}>手動で追加する →</span>
              </div>
            )}

            {/* 選択済みプレビュー */}
            {selected && (
              <div style={{ background: "#f0fdf4", border: `1px solid #bbf7d0`, borderRadius: 12, padding: "12px 14px", marginTop: 10 }}>
                <div style={{ fontSize: 15, fontWeight: 700, color: TEXT }}>✅ {selected.name}</div>
                <div style={{ fontSize: 13, color: SUB, marginTop: 4 }}>🔥 {selected.calories}kcal &nbsp; P:{selected.protein}g F:{selected.fat}g C:{selected.carbs}g</div>
              </div>
            )}
          </div>
        )}

        {/* 手動入力モード */}
        {manualMode && (
          <div>
            <div style={{ marginBottom: 10 }}>
              <div style={{ fontSize: 11, color: SUB, marginBottom: 4 }}>食品名</div>
              <input style={inp} placeholder="例: 自家製スムージー" value={mName} onChange={e => setMName(e.target.value)} />
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 4 }}>
              {[
                { label: "カロリー(kcal)", val: mCalories, set: setMCalories, placeholder: "250" },
                { label: "タンパク質(g)",  val: mProtein,  set: setMProtein,  placeholder: "10"  },
                { label: "脂質(g)",        val: mFat,      set: setMFat,      placeholder: "5"   },
                { label: "炭水化物(g)",    val: mCarbs,    set: setMCarbs,    placeholder: "40"  },
              ].map(f => (
                <div key={f.label}>
                  <div style={{ fontSize: 11, color: SUB, marginBottom: 4 }}>{f.label}</div>
                  <input type="number" inputMode="decimal"
                    style={{ width: "100%", boxSizing: "border-box", border: `1px solid ${BORDER}`, borderRadius: 8, padding: "10px 12px", fontSize: 14, outline: "none", color: TEXT }}
                    placeholder={f.placeholder}
                    value={f.val} onChange={e => f.set(e.target.value)} />
                </div>
              ))}
            </div>
            <div style={{ fontSize: 11, color: SUB, marginTop: 6 }}>※ 入力した食品は次回から検索で出てきます</div>
          </div>
        )}

        <button style={primaryBtn(!canAdd)} onClick={handleAdd} disabled={!canAdd}>
          + {MEAL_TYPES.find(m => m.key === mealType)?.label}に追加
        </button>
      </div>

      {/* 今日の食事一覧 */}
      {MEAL_TYPES.map(m => {
        const entries = todayMeals[m.key] || [];
        if (!entries.length) return null;
        return (
          <div key={m.key} style={card()}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
              <div style={{ fontSize: 13, fontWeight: 800, color: TEXT }}>{m.emoji} {m.label}</div>
              <div style={{ fontSize: 13, fontWeight: 700, color: G }}>{entries.reduce((s, e) => s + (e.calories || 0), 0)} kcal</div>
            </div>
            {entries.map(e => <MealEntryCard key={e.id} entry={e} onDelete={() => onDeleteEntry(m.key, e.id)} />)}
          </div>
        );
      })}
    </div>
  );
}

function WorkoutTab({ todayWorkouts, workoutCat, setWorkoutCat, workoutModal, setWorkoutModal, getLastRecord, handleDeleteWorkout, handleSaveWorkout }) {
  const [search, setSearch] = useState("");
  const exList = workoutCat === "all"
    ? ALL_EXERCISES.filter(e => !search || e.name.includes(search))
    : (PRESET_EXERCISES[workoutCat] || []).filter(e => !search || e.name.includes(search));

  const card = (extra = {}) => ({ background: CARD, borderRadius: 16, padding: 16, marginBottom: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", ...extra });
  const lbl = (txt) => <div style={{ fontSize: 13, fontWeight: 800, color: TEXT, marginBottom: 10 }}>{txt}</div>;

  return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      <div style={{ padding: "16px 0 8px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>トレーニングを記録</div>
      </div>
      <div style={{ position: "relative", marginBottom: 12 }}>
        <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", fontSize: 15, color: "#bbb" }}>🔍</span>
        <input value={search} onChange={e => setSearch(e.target.value)} placeholder="トレーニングを検索"
          style={{ width: "100%", border: `1px solid ${BORDER}`, borderRadius: 12, padding: "11px 14px 11px 36px", fontSize: 14, outline: "none", boxSizing: "border-box", background: "#f9f9f9", color: TEXT }} />
      </div>
      <div style={{ display: "flex", gap: 8, overflowX: "auto", paddingBottom: 6, marginBottom: 12 }}>
        {WORKOUT_CATEGORIES.map(c => (
          <button key={c.key} onClick={() => setWorkoutCat(c.key)} style={{
            padding: "7px 14px", borderRadius: 20, border: `1.5px solid ${workoutCat === c.key ? G : BORDER}`,
            cursor: "pointer", fontSize: 12, fontWeight: 700, whiteSpace: "nowrap", flexShrink: 0,
            background: workoutCat === c.key ? G : "#fff", color: workoutCat === c.key ? "#fff" : SUB, transition: "all 0.15s"
          }}>{c.label}</button>
        ))}
      </div>
      <div style={card({ padding: 0, overflow: "hidden" })}>
        {exList.length === 0 && <div style={{ padding: 20, textAlign: "center", color: SUB, fontSize: 13 }}>該当なし</div>}
        {exList.map((ex, i) => {
          const last = getLastRecord(ex.name);
          const doneToday = todayWorkouts.some(w => w.exercise === ex.name);
          return (
            <div key={ex.name} onClick={() => setWorkoutModal(ex)}
              style={{ display: "flex", alignItems: "center", gap: 12, padding: "14px 16px", borderBottom: i < exList.length - 1 ? `1px solid ${BORDER}` : "none", cursor: "pointer", background: doneToday ? "#f0fdf4" : "#fff" }}>
              <div style={{ width: 52, height: 52, borderRadius: 12, background: doneToday ? "#dcfce7" : "#f5f5f5", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, flexShrink: 0 }}>
                {ex.isCardio ? "🏃" : ex.bodyweight ? "🤸" : "🏋️"}
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 14, fontWeight: 700, color: TEXT, display: "flex", alignItems: "center", gap: 6 }}>
                  {ex.name}
                  {doneToday && <span style={{ fontSize: 10, color: G, background: "#dcfce7", padding: "1px 6px", borderRadius: 4, fontWeight: 700 }}>✓完了</span>}
                </div>
                <div style={{ fontSize: 11, color: SUB, marginTop: 2 }}>{ex.muscle}</div>
                {last && (
                  <div style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 5 }}>
                    <span style={{ fontSize: 10, color: "#3b82f6", background: "#eff6ff", padding: "2px 7px", borderRadius: 4, fontWeight: 700, border: "1px solid #dbeafe" }}>前回記録</span>
                    <span style={{ fontSize: 12, color: TEXT, fontWeight: 600 }}>
                      {last.weight > 0 ? `${last.weight}kg` : "自重"}{last.isCardio ? "" : ` × ${last.reps}回 × ${last.sets}セット`}
                      {last.isCardio ? ` ${last.reps}分` : ""}
                    </span>
                  </div>
                )}
              </div>
              <svg width={16} height={16} viewBox="0 0 24 24" fill={SUB}><path d="M8.59 16.59L13.17 12 8.59 7.41 10 6l6 6-6 6z" /></svg>
            </div>
          );
        })}
      </div>
      {todayWorkouts.length > 0 && (
        <div style={{ ...card(), marginTop: 8 }}>
          {lbl(`📋 本日の記録（${todayWorkouts.length}種目）`)}
          {todayWorkouts.map(w => (
            <div key={w.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>{w.exercise}</div>
                <div style={{ fontSize: 11, color: SUB, marginTop: 1 }}>
                  {w.isCardio ? `${w.reps}分` : `${w.weight > 0 ? w.weight + "kg" : "自重"} × ${w.reps}回 × ${w.sets}セット`}
                  {w.memo ? ` · ${w.memo}` : ""}
                </div>
              </div>
              <button onClick={() => handleDeleteWorkout(w.id)} style={{ background: "none", border: "none", color: "#ccc", fontSize: 18, cursor: "pointer", padding: "4px" }}>×</button>
            </div>
          ))}
        </div>
      )}
      {workoutModal && (
        <WorkoutModal exercise={workoutModal} lastRecord={getLastRecord(workoutModal.name)} onClose={() => setWorkoutModal(null)} onSave={handleSaveWorkout} />
      )}
    </div>
  );
}

function MealEntryCard({ entry, onDelete }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
      <div style={{ width: 48, height: 48, borderRadius: 10, background: "#f0fdf4", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, flexShrink: 0 }}>🍱</div>
      <div style={{ flex: 1 }}>
        <div style={{ fontSize: 13, fontWeight: 600, color: TEXT }}>{entry.name}</div>
        <div style={{ fontSize: 11, color: SUB, marginTop: 2 }}>P {entry.protein}g　F {entry.fat}g　C {entry.carbs}g</div>
        {entry.note && <div style={{ fontSize: 10, color: "#bbb", marginTop: 1 }}>{entry.note}</div>}
      </div>
      <div style={{ textAlign: "right" }}>
        <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>{entry.calories} kcal</div>
        <button onClick={onDelete} style={{ background: "none", border: "none", color: "#ccc", fontSize: 16, cursor: "pointer", padding: "2px 4px" }}>×</button>
      </div>
    </div>
  );
}

// ── Stepperを独立コンポーネントとして定義（インライン定義だと毎回再マウントされてinputが壊れる）
function Stepper({ label, unit, initialVal, onCommit, step, min = 0 }) {
  const [localVal, setLocalVal] = useState(String(initialVal));
  useEffect(() => { setLocalVal(String(initialVal)); }, [initialVal]);
  function commit(raw) {
    const n = parseFloat(raw);
    onCommit(!isNaN(n) ? Math.max(min, n) : initialVal);
  }
  return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16 }}>
      <div style={{ fontSize: 14, fontWeight: 600, color: TEXT, width: 44 }}>{label}</div>
      <div style={{ display: "flex", alignItems: "center" }}>
        <button onClick={() => { const next = Math.max(min, +(parseFloat(localVal || 0) - step).toFixed(1)); setLocalVal(String(next)); onCommit(next); }}
          style={{ width: 42, height: 42, borderRadius: "10px 0 0 10px", border: `1px solid ${BORDER}`, background: "#f5f5f5", fontSize: 22, cursor: "pointer", color: TEXT }}>−</button>
        <input
          type="number" inputMode="decimal"
          value={localVal}
          onChange={e => setLocalVal(e.target.value)}
          onBlur={e => commit(e.target.value)}
          onKeyDown={e => { if (e.key === "Enter") e.target.blur(); }}
          style={{ width: 80, height: 42, border: `1px solid ${BORDER}`, borderLeft: "none", borderRight: "none", textAlign: "center", fontSize: 20, fontWeight: 800, outline: "none", color: TEXT }} />
        <button onClick={() => { const next = +(parseFloat(localVal || 0) + step).toFixed(1); setLocalVal(String(next)); onCommit(next); }}
          style={{ width: 42, height: 42, borderRadius: "0 10px 10px 0", border: `1px solid ${BORDER}`, background: "#f5f5f5", fontSize: 22, cursor: "pointer", color: TEXT }}>+</button>
      </div>
      <div style={{ fontSize: 13, color: SUB, width: 28, textAlign: "right" }}>{unit}</div>
    </div>
  );
}

// 筋トレセット入力モーダル
function WorkoutModal({ exercise, onClose, onSave, lastRecord }) {
  const isCardio = !!exercise.isCardio;
  const isBodyweight = exercise.bodyweight && !isCardio;
  const [weight, setWeight] = useState(lastRecord?.weight ?? (isBodyweight || isCardio ? 0 : 20));
  const [reps,   setReps]   = useState(lastRecord?.reps ?? (isCardio ? 30 : 10));
  const [sets,   setSets]   = useState(lastRecord?.sets ?? (isCardio ? 1 : 3));
  const [memo,   setMemo]   = useState("");

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", zIndex: 200, display: "flex", alignItems: "flex-end", justifyContent: "center" }}>
      <div style={{ background: "#fff", borderRadius: "22px 22px 0 0", padding: "24px 20px 44px", width: "100%", maxWidth: 430 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 6 }}>
          <div>
            <div style={{ fontSize: 17, fontWeight: 800, color: TEXT }}>{exercise.name}を記録</div>
            <div style={{ fontSize: 11, color: SUB, marginTop: 2 }}>{exercise.muscle}</div>
          </div>
          <button onClick={onClose} style={{ background: "#f5f5f5", border: "none", borderRadius: "50%", width: 30, height: 30, fontSize: 16, color: SUB, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
        </div>

        {lastRecord && (
          <div style={{ background: "#f0fdf4", border: `1px solid #bbf7d0`, borderRadius: 10, padding: "10px 14px", marginBottom: 18, display: "flex", alignItems: "center", gap: 8 }}>
            <span style={{ fontSize: 11, color: G, fontWeight: 800 }}>前回の記録</span>
            <span style={{ fontSize: 13, color: TEXT, fontWeight: 700 }}>
              {lastRecord.weight > 0 ? `${lastRecord.weight}kg` : "自重"} × {lastRecord.reps}回 × {lastRecord.sets}セット
            </span>
            {lastRecord.memo ? <span style={{ fontSize: 11, color: SUB }}>{lastRecord.memo}</span> : null}
          </div>
        )}

        {!isBodyweight && !isCardio && (
          <Stepper label="重量" unit="kg" initialVal={weight} onCommit={setWeight} step={2.5} />
        )}
        {isCardio
          ? <Stepper label="時間" unit="分" initialVal={reps} onCommit={setReps} step={5} />
          : <Stepper label="回数" unit="回" initialVal={reps} onCommit={setReps} step={1} min={1} />
        }

        {!isCardio && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontSize: 14, fontWeight: 600, color: TEXT, marginBottom: 10 }}>セット数</div>
            <div style={{ display: "flex", gap: 8 }}>
              {[1, 2, 3, 4, 5].map(n => (
                <button key={n} onClick={() => setSets(n)} style={{ flex: 1, height: 44, borderRadius: 10, border: `2px solid ${sets === n ? G : BORDER}`, background: sets === n ? G : "#fff", color: sets === n ? "#fff" : TEXT, fontSize: 16, fontWeight: 700, cursor: "pointer", transition: "all 0.15s" }}>{n}</button>
              ))}
            </div>
          </div>
        )}

        <input
          value={memo}
          onChange={e => setMemo(e.target.value)}
          placeholder="メモ（任意）調子・フォーム・感想など"
          style={{ width: "100%", border: `1px solid ${BORDER}`, borderRadius: 10, padding: "11px 14px", fontSize: 13, outline: "none", boxSizing: "border-box", marginBottom: 16, color: TEXT }}
        />

        <button onClick={() => onSave({ exercise: exercise.name, muscle: exercise.muscle, isCardio, weight: isBodyweight || isCardio ? 0 : weight, reps, sets: isCardio ? 1 : sets, memo, id: Date.now() })}
          style={{ width: "100%", padding: 16, background: G, border: "none", borderRadius: 14, color: "#fff", fontSize: 16, fontWeight: 800, cursor: "pointer" }}>
          記録を保存
        </button>
      </div>
    </div>
  );
}

// ===================== MAIN APP =====================
export default function DietApp() {
  const [tab, setTab] = useState("home");
  const [settings, setSettings] = useState(() => ld("diet_settings", DEFAULT_SETTINGS));
  const [meals, setMeals] = useState(() => ld("diet_meals", {}));
  const [healthData, setHealthData] = useState(() => ld("diet_health", {}));
  const [diary, setDiary] = useState(() => ld("diet_diary", {}));
  const [actual, setActual] = useState(() => ld("wt_actual", []));
  const [workouts, setWorkouts] = useState(() => ld("diet_workouts", {}));
  const [selectedDate, setSelectedDate] = useState(getToday());
  const [activeMealType, setActiveMealType] = useState("breakfast");
  const [inputText, setInputText] = useState("");
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [analysisResult, setAnalysisResult] = useState(null);
  const [imagePreview, setImagePreview] = useState(null);
  const [imageBase64, setImageBase64] = useState(null);
  const [diaryText, setDiaryText] = useState("");
  const [diaryStatus, setDiaryStatus] = useState("");
  const [notionDbId, setNotionDbId] = useState(() => ld("notion_db_id", ""));
  const [homeNote, setHomeNote] = useState(() => ld("home_note", ""));
  const [editSettings, setEditSettings] = useState({ ...settings });
  const [chartRange, setChartRange] = useState("3m");
  const [weightView, setWeightView] = useState("chart");
  const [workoutCat, setWorkoutCat] = useState("chest");
  const [workoutModal, setWorkoutModal] = useState(null);
  const fileRef = useRef();
  const today = getToday();

  useEffect(() => sd("diet_meals", meals), [meals]);
  useEffect(() => sd("diet_health", healthData), [healthData]);
  useEffect(() => sd("diet_diary", diary), [diary]);
  useEffect(() => sd("diet_settings", settings), [settings]);
  useEffect(() => sd("notion_db_id", notionDbId), [notionDbId]);
  useEffect(() => sd("home_note", homeNote), [homeNote]);
  useEffect(() => sd("wt_actual", actual), [actual]);
  useEffect(() => sd("diet_workouts", workouts), [workouts]);
  useEffect(() => setDiaryText(diary[selectedDate] || ""), [selectedDate, diary]);

  // ── 食事 ──
  const todayMeals = meals[selectedDate] || {};
  const allEntries = Object.values(todayMeals).flat();
  const totalCals = allEntries.reduce((s, e) => s + (e.calories || 0), 0);
  const totalP    = allEntries.reduce((s, e) => s + (e.protein || 0), 0);
  const totalF    = allEntries.reduce((s, e) => s + (e.fat || 0), 0);
  const totalC    = allEntries.reduce((s, e) => s + (e.carbs || 0), 0);

  // ── 体重・筋トレ（currentWeightとtodayWorkoutsを先に定義） ──
  const sortedActual  = [...actual].sort((a, b) => b.date.localeCompare(a.date));
  const currentWeight = sortedActual[0]?.weight ?? settings.weight;
  const todayWorkouts = workouts[selectedDate] || [];
  const todayHealth   = healthData[selectedDate] || {};

  // ── 消費カロリー計算 ──
  const manualBurn  = todayHealth.burnCalories || 0;
  const bodyWeightKg = todayHealth.weight || currentWeight || settings.weight || 80;
  const workoutBurn = Math.round(calcWorkoutBurn(todayWorkouts, bodyWeightKg));
  const burnCalories = manualBurn > 0 ? manualBurn : workoutBurn;
  const totalBurn   = settings.bmr + burnCalories;
  const todayWater  = todayHealth.water || 0;          // 今日の水分摂取量(L)
  const waterTarget = settings.waterTarget || 2.0;     // 目標水分量(L)

  // ── 体重計画データ ──
  const planData = (settings.useExcelPlan !== false)
    ? EXCEL_PLAN_DATA
    : calcPlanData(settings.planStartDate, settings.planStartWeight, settings.planWeeklyPct);
  const startWeight = planData[0]?.plan ?? settings.planStartWeight ?? 85.0;
  const finalGoal   = planData[planData.length - 1]?.plan ?? 51.1;
  const progress    = Math.max(0, Math.min(100, ((startWeight - currentWeight) / (startWeight - finalGoal)) * 100));
  const thisWeekPlan = planData.find(d => { const diff = (new Date(today) - new Date(d.date)) / 86400000; return diff >= 0 && diff < 7; });
  const rangeStart = {
    "3m": new Date(new Date(today).setMonth(new Date(today).getMonth() - 1)).toISOString().split("T")[0],
    "6m": new Date(new Date(today).setMonth(new Date(today).getMonth() - 2)).toISOString().split("T")[0],
    "all": planData[0].date,
  };
  const viewRange = { start: rangeStart[chartRange], end: planData[planData.length - 1].date };
  const months = [...new Set(planData.map(d => d.date.slice(0, 7)))];

  // Get last record for an exercise
  function getLastRecord(exerciseName) {
    const allDates = Object.keys(workouts).sort().reverse();
    for (const d of allDates) {
      const found = workouts[d]?.find(w => w.exercise === exerciseName);
      if (found) return found;
    }
    return null;
  }

  function handleImageUpload(e) {
    const file = e.target.files[0]; if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => { setImageBase64(ev.target.result.split(",")[1]); setImagePreview(ev.target.result); };
    reader.readAsDataURL(file);
  }
  async function handleAnalyze() {
    if (!inputText && !imageBase64) return;
    setIsAnalyzing(true); setAnalysisResult(null);
    try { const r = imageBase64 ? await analyzeFood(null, true, imageBase64) : await analyzeFood(inputText); if (r) setAnalysisResult(r); } catch {}
    setIsAnalyzing(false);
  }
  function handleAddEntry() {
    if (!analysisResult) return;
    setMeals(p => ({ ...p, [selectedDate]: { ...p[selectedDate], [activeMealType]: [...(p[selectedDate]?.[activeMealType] || []), { ...analysisResult, id: Date.now() }] } }));
    setAnalysisResult(null); setInputText(""); setImagePreview(null); setImageBase64(null);
  }
  function handleDeleteEntry(mealType, id) {
    setMeals(p => ({ ...p, [selectedDate]: { ...p[selectedDate], [mealType]: (p[selectedDate]?.[mealType] || []).filter(e => e.id !== id) } }));
  }
  async function handleSaveDiary() {
    setDiary(p => ({ ...p, [selectedDate]: diaryText }));
    if (notionDbId) {
      setDiaryStatus("Notionに保存中...");
      try { await saveDiaryToNotion(selectedDate, diaryText, notionDbId); setDiaryStatus("✅ Notionに保存しました"); }
      catch { setDiaryStatus("⚠️ ローカル保存済"); }
    } else setDiaryStatus("✅ 保存しました");
    setTimeout(() => setDiaryStatus(""), 3000);
  }
  function handleSaveActual(date, weight) {
    setActual(p => [...p.filter(a => a.date !== date), { date, weight }].sort((a, b) => a.date.localeCompare(b.date)));
    setHealthData(p => ({ ...p, [date]: { ...p[date], weight } }));
  }
  function handleSaveWorkout(record) {
    setWorkouts(p => ({ ...p, [selectedDate]: [...(p[selectedDate] || []), record] }));
    setWorkoutModal(null);
  }
  function handleDeleteWorkout(id) {
    setWorkouts(p => ({ ...p, [selectedDate]: (p[selectedDate] || []).filter(w => w.id !== id) }));
  }

  // style helpers
  const card = (extra = {}) => ({ background: CARD, borderRadius: 16, padding: 16, marginBottom: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", ...extra });
  const lbl = (txt) => <div style={{ fontSize: 13, fontWeight: 800, color: TEXT, marginBottom: 10 }}>{txt}</div>;
  const inp = { width: "100%", border: `1px solid ${BORDER}`, borderRadius: 10, padding: "12px 14px", fontSize: 14, outline: "none", boxSizing: "border-box", color: TEXT, background: "#fff" };
  const primaryBtn = (disabled = false) => ({ width: "100%", padding: 14, background: disabled ? "#e8e8e8" : G, border: "none", borderRadius: 12, color: disabled ? "#aaa" : "#fff", fontSize: 15, fontWeight: 800, cursor: disabled ? "default" : "pointer", marginTop: 10 });
  const ghostBtn = { width: "100%", padding: 13, background: "#f0fdf4", border: `1px solid #bbf7d0`, borderRadius: 12, color: G, fontSize: 14, fontWeight: 700, cursor: "pointer", marginTop: 8 };
  const miniTab = (active) => ({ padding: "7px 14px", borderRadius: 20, border: "none", cursor: "pointer", fontSize: 12, fontWeight: 700, background: active ? G : "#f0f0f0", color: active ? "#fff" : SUB, transition: "all 0.2s" });

  const greet = () => {
    const h = new Date().getHours();
    if (h < 12) return "おはようございます！☀️";
    if (h < 17) return "今日もいい調子です！💪";
    return "今日もお疲れ様！🌙";
  };

  // ====== HOME ======
  function HomeTab() { return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      {/* Greeting */}
      <div style={{ padding: "16px 0 10px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>{greet()}</div>
        <div style={{ fontSize: 12, color: SUB, marginTop: 2, marginBottom: 10 }}>目標に向かって一緒に頑張りましょう！</div>
        <HomeNoteInput value={homeNote} onChange={setHomeNote} />
      </div>

      {/* Calorie card */}
      {(() => {
        const net = totalCals - totalBurn;
        const netColor = net > 200 ? "#ef4444" : net < -200 ? "#3b82f6" : G;
        const netLabel = net > 200 ? "オーバー" : net < -200 ? "不足気味" : "良好";
        return (
          <div style={card()}>
            <div style={{ fontSize: 13, fontWeight: 800, color: TEXT, marginBottom: 12 }}>今日のカロリー収支</div>

            {/* 摂取・消費・収支の3列 */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr auto 1fr", gap: 8, marginBottom: 14, alignItems: "center" }}>
              {/* 摂取 */}
              <div style={{ background: "#f0fdf4", borderRadius: 12, padding: "10px 8px", textAlign: "center" }}>
                <div style={{ fontSize: 10, color: SUB, marginBottom: 3 }}>🍽️ 摂取</div>
                <div style={{ fontSize: 22, fontWeight: 900, color: G, lineHeight: 1 }}>{totalCals}</div>
                <div style={{ fontSize: 10, color: SUB }}>/ {settings.targetCalories} kcal</div>
              </div>
              {/* 矢印 */}
              <div style={{ textAlign: "center", fontSize: 18, color: "#ccc" }}>−</div>
              {/* 消費 */}
              <div style={{ background: "#eff6ff", borderRadius: 12, padding: "10px 8px", textAlign: "center" }}>
                <div style={{ fontSize: 10, color: SUB, marginBottom: 3 }}>🔥 消費</div>
                <div style={{ fontSize: 22, fontWeight: 900, color: "#3b82f6", lineHeight: 1 }}>{totalBurn}</div>
                <div style={{ fontSize: 10, color: SUB }}>kcal</div>
              </div>
            </div>

            {/* 収支バー */}
            <div style={{ background: "#f5f5f5", borderRadius: 10, padding: "10px 14px", marginBottom: 14, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ fontSize: 11, color: SUB }}>収支</div>
                <div style={{ fontSize: 22, fontWeight: 900, color: netColor }}>
                  {net > 0 ? "+" : ""}{net} <span style={{ fontSize: 12 }}>kcal</span>
                </div>
              </div>
              <div style={{ background: netColor + "20", borderRadius: 8, padding: "4px 12px" }}>
                <div style={{ fontSize: 12, fontWeight: 800, color: netColor }}>{netLabel}</div>
              </div>
            </div>

            {/* 消費内訳（筋トレ分があれば表示） */}
            {workoutBurn > 0 && (
              <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
                <div style={{ flex: 1, background: "#fafafa", borderRadius: 8, padding: "7px 10px", textAlign: "center" }}>
                  <div style={{ fontSize: 10, color: SUB }}>基礎代謝</div>
                  <div style={{ fontSize: 14, fontWeight: 700, color: TEXT }}>{settings.bmr} kcal</div>
                </div>
                <div style={{ flex: 1, background: "#fafafa", borderRadius: 8, padding: "7px 10px", textAlign: "center" }}>
                  <div style={{ fontSize: 10, color: SUB }}>💪 筋トレ消費</div>
                  <div style={{ fontSize: 14, fontWeight: 700, color: "#3b82f6" }}>{workoutBurn} kcal</div>
                </div>
              </div>
            )}

            {/* PFCバー */}
            <MacroBarLight label="P(タンパク質)" current={totalP} target={settings.protein} color={G} />
            <MacroBarLight label="F(脂質)" current={totalF} target={settings.fat}     color="#f59e0b" />
            <MacroBarLight label="C(炭水化物)" current={totalC} target={settings.carbs}   color="#3b82f6" />
          </div>
        );
      })()}

      {/* Quick actions */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 12 }}>
        {[
          { label: "食事を記録する", icon: "🍽️", action: () => setTab("meal") },
          { label: "筋トレを記録する", icon: "🏋️", action: () => setTab("workout") },
        ].map(a => (
          <button key={a.label} onClick={a.action} style={{ background: CARD, border: `1px solid ${BORDER}`, borderRadius: 16, padding: "18px 12px", cursor: "pointer", boxShadow: "0 1px 4px rgba(0,0,0,0.06)", display: "flex", flexDirection: "column", alignItems: "center", gap: 6 }}>
            <div style={{ width: 44, height: 44, borderRadius: 12, background: "#f0fdf4", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>{a.icon}</div>
            <div style={{ fontSize: 12, fontWeight: 700, color: TEXT, textAlign: "center" }}>{a.label}</div>
          </button>
        ))}
      </div>

      {/* Water tracking card */}
      <div style={{ ...card(), border: "1.5px solid #bae6fd", background: "#f0f9ff" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
          <div style={{ fontSize: 13, fontWeight: 800, color: "#0369a1" }}>💧 水分摂取</div>
          <div style={{ fontSize: 14, fontWeight: 800, color: "#0ea5e9" }}>
            {todayWater.toFixed(1)}<span style={{ fontSize: 11, color: SUB, marginLeft: 2 }}>/ {waterTarget}L</span>
          </div>
        </div>
        <div style={{ background: "#e0f2fe", borderRadius: 6, height: 8, overflow: "hidden", marginBottom: 10 }}>
          <div style={{ width: `${Math.min(100, (todayWater / waterTarget) * 100)}%`, height: "100%", background: "#0ea5e9", borderRadius: 6, transition: "width 0.4s" }} />
        </div>
        <div style={{ display: "flex", gap: 6, marginBottom: 10 }}>
          {[0.1, 0.2, 0.5].map(amt => (
            <button key={amt} onClick={() => {
              const next = Math.round((todayWater + amt) * 10) / 10;
              setHealthData(p => ({ ...p, [selectedDate]: { ...todayHealth, water: next } }));
            }} style={{ flex: 1, padding: "9px 0", border: "1px solid #bae6fd", borderRadius: 10, background: "#fff", color: "#0ea5e9", fontSize: 14, fontWeight: 800, cursor: "pointer" }}>
              +{amt}L
            </button>
          ))}
          <button onClick={() => {
            const next = Math.max(0, Math.round((todayWater - 0.1) * 10) / 10);
            setHealthData(p => ({ ...p, [selectedDate]: { ...todayHealth, water: next } }));
          }} style={{ padding: "9px 14px", border: `1px solid ${BORDER}`, borderRadius: 10, background: "#fff", color: SUB, fontSize: 14, cursor: "pointer" }}>
            −
          </button>
        </div>
        <div style={{ display: "flex", gap: 3, flexWrap: "wrap" }}>
          {Array.from({ length: Math.round(waterTarget / 0.2) }).map((_, i) => (
            <span key={i} style={{ fontSize: 18, opacity: i < Math.round(todayWater / 0.2) ? 1 : 0.2 }}>🥤</span>
          ))}
        </div>
      </div>

      {/* Today's meals summary */}
      {allEntries.length > 0 && (
        <div style={card()}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <div style={{ fontSize: 13, fontWeight: 800, color: TEXT }}>今日の記録</div>
            <button onClick={() => setTab("meal")} style={{ background: "none", border: "none", color: G, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>もっと見る ›</button>
          </div>
          {MEAL_TYPES.map(m => {
            const entries = todayMeals[m.key] || [];
            if (!entries.length) return null;
            const kcal = entries.reduce((s, e) => s + (e.calories || 0), 0);
            return (
              <div key={m.key} style={{ display: "flex", alignItems: "flex-start", gap: 10, padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
                <div style={{ width: 48, height: 48, borderRadius: 10, background: "#f0fdf4", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, flexShrink: 0 }}>{m.emoji}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ display: "flex", justifyContent: "space-between" }}>
                    <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>{m.label}</div>
                    <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>{kcal} kcal</div>
                  </div>
                  <div style={{ fontSize: 12, color: SUB, marginTop: 2 }}>{entries.map(e => e.name).join("、")}</div>
                  <div style={{ fontSize: 11, color: SUB, marginTop: 3 }}>P {Math.round(entries.reduce((s, e) => s + e.protein, 0))}g　F {Math.round(entries.reduce((s, e) => s + e.fat, 0))}g　C {Math.round(entries.reduce((s, e) => s + e.carbs, 0))}g &nbsp;&nbsp;<span style={{ color: G }}>✓</span></div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Today's workouts summary */}
      {todayWorkouts.length > 0 && (
        <div style={card()}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <div style={{ fontSize: 13, fontWeight: 800, color: TEXT }}>💪 今日の筋トレ</div>
            <button onClick={() => setTab("workout")} style={{ background: "none", border: "none", color: G, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>詳細 ›</button>
          </div>
          {todayWorkouts.map(w => (
            <div key={w.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 0", borderBottom: `1px solid ${BORDER}` }}>
              <div>
                <div style={{ fontSize: 13, fontWeight: 600, color: TEXT }}>{w.exercise}</div>
                <div style={{ fontSize: 11, color: SUB }}>{w.weight > 0 ? `${w.weight}kg × ` : "自重 × "}{w.reps}回 × {w.sets}セット</div>
              </div>
              <div style={{ width: 28, height: 28, borderRadius: "50%", background: "#f0fdf4", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14 }}>✓</div>
            </div>
          ))}
        </div>
      )}

      {/* Health metrics */}
      <div style={card()}>
        <div style={{ fontSize: 13, fontWeight: 800, color: TEXT, marginBottom: 12 }}>ヘルスケア</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 12 }}>
          {[
            { key: "weight", label: "体重", unit: "kg", icon: "⚖️", placeholder: "84.0", step: "0.1" },
            { key: "bodyFat", label: "体脂肪率", unit: "%", icon: "📊", placeholder: "25.0", step: "0.1" },
            { key: "burnCalories", label: "消費カロリー", unit: "kcal", icon: "🔥", placeholder: "500", step: "1" },
            { key: "steps", label: "歩数", unit: "歩", icon: "👟", placeholder: "8000", step: "1" },
          ].map(f => (
            <HealthInput
              key={f.key}
              fieldKey={f.key}
              label={f.label}
              unit={f.unit}
              icon={f.icon}
              placeholder={f.placeholder}
              step={f.step}
              savedValue={todayHealth[f.key] ?? ""}
              onCommit={(key, val) => {
                const u = { ...todayHealth, [key]: val };
                setHealthData(p => ({ ...p, [selectedDate]: u }));
                if (key === "weight") handleSaveActual(selectedDate, val);
              }}
            />
          ))}
        </div>
        {/* Steps bar */}
        {todayHealth.steps > 0 && (
          <div style={{ marginBottom: 12 }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: SUB, marginBottom: 4 }}>
              <span>👟 歩数</span><span style={{ color: TEXT, fontWeight: 700 }}>{(todayHealth.steps || 0).toLocaleString()} / 10,000 歩</span>
            </div>
            <div style={{ background: "#f0f0f0", borderRadius: 6, height: 8, overflow: "hidden" }}>
              <div style={{ width: `${Math.min(100, (todayHealth.steps || 0) / 10000 * 100)}%`, height: "100%", background: G, borderRadius: 6 }} />
            </div>
          </div>
        )}

      </div>

      {/* Weight journey compact */}
      <div style={{ ...card(), cursor: "pointer" }} onClick={() => setTab("weight")}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
          <div style={{ fontSize: 13, fontWeight: 800, color: TEXT }}>📈 体重ジャーニー</div>
          <div style={{ fontSize: 12, color: G, fontWeight: 700 }}>{progress.toFixed(1)}% 達成 ›</div>
        </div>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: SUB, marginBottom: 6 }}>
          <span>スタート {startWeight}kg</span><span>目標 {finalGoal}kg</span>
        </div>
        <div style={{ background: "#f0f0f0", borderRadius: 6, height: 8, overflow: "hidden" }}>
          <div style={{ width: `${progress}%`, height: "100%", background: `linear-gradient(90deg, ${G}, #22d3ee)`, borderRadius: 6 }} />
        </div>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: SUB, marginTop: 6 }}>
          <span>現在 <strong style={{ color: TEXT }}>{currentWeight}kg</strong></span>
          <span>今週目標 <strong style={{ color: TEXT }}>{thisWeekPlan?.plan ?? "—"}kg</strong></span>
          <span>残り <strong style={{ color: "#f59e0b" }}>{(currentWeight - finalGoal).toFixed(1)}kg</strong></span>
        </div>
      </div>
    </div>
  );
  }

  // ====== WEIGHT ======
  function WeightTab() { return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      <div style={{ padding: "16px 0 8px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>体重管理</div>
      </div>
      <div style={card({ background: "#f0fdf4", border: `1px solid #bbf7d0` })}>
        <div style={{ fontSize: 11, color: G, letterSpacing: 1, marginBottom: 4, fontWeight: 700 }}>WEIGHT JOURNEY</div>
        <div style={{ fontSize: 28, fontWeight: 900, color: TEXT }}>{currentWeight}<span style={{ fontSize: 14, color: SUB, marginLeft: 2 }}>kg</span><span style={{ fontSize: 13, color: SUB, marginLeft: 10, fontWeight: 400 }}>→ {finalGoal}kg</span></div>
        <div style={{ marginTop: 12 }}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: SUB, marginBottom: 5 }}>
            <span>{startWeight}kg</span><span style={{ color: G, fontWeight: 700 }}>{progress.toFixed(1)}% 達成</span><span>{finalGoal}kg</span>
          </div>
          <div style={{ background: "#d1fae5", borderRadius: 8, height: 10, overflow: "hidden" }}>
            <div style={{ width: `${progress}%`, height: "100%", background: `linear-gradient(90deg, ${G}, #22d3ee)`, borderRadius: 8 }} />
          </div>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: SUB, marginTop: 6 }}>
            <span>残り <strong style={{ color: "#f59e0b" }}>{(currentWeight - finalGoal).toFixed(1)}kg</strong></span>
            <span>今週目標 <strong style={{ color: TEXT }}>{thisWeekPlan?.plan ?? "—"}kg</strong></span>
          </div>
        </div>
      </div>
      <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
        {[["chart","📈 グラフ"],["milestones","🏆 目標"],["list","📋 一覧"]].map(([k, l]) => (
          <button key={k} style={miniTab(weightView === k)} onClick={() => setWeightView(k)}>{l}</button>
        ))}
      </div>
      {weightView === "chart" && (
        <div style={card()}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>体重推移</div>
            <div style={{ display: "flex", gap: 4 }}>
              {[["3m","3M"],["6m","6M"],["all","全"]].map(([k, l]) => (
                <button key={k} onClick={() => setChartRange(k)} style={{ padding: "3px 8px", border: `1px solid ${chartRange === k ? G : BORDER}`, borderRadius: 6, fontSize: 10, cursor: "pointer", background: chartRange === k ? G : "#fff", color: chartRange === k ? "#fff" : SUB }}>{l}</button>
              ))}
            </div>
          </div>
          <div style={{ display: "flex", gap: 14, marginBottom: 8 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 4 }}><svg width={16} height={3}><line x1={0} y1={1.5} x2={16} y2={1.5} stroke={G} strokeWidth={2} /></svg><span style={{ fontSize: 10, color: SUB }}>実績</span></div>
            <div style={{ display: "flex", alignItems: "center", gap: 4 }}><svg width={16} height={3}><line x1={0} y1={1.5} x2={16} y2={1.5} stroke="#60a5fa" strokeWidth={2} strokeDasharray="4,2" /></svg><span style={{ fontSize: 10, color: SUB }}>計画</span></div>
          </div>
          <WeightChart actual={actual} viewRange={viewRange} planData={planData} />
        </div>
      )}
      {weightView === "milestones" && (
        <div>{MILESTONES.map(m => <MilestoneCard key={m.weight} milestone={m} currentWeight={currentWeight} planData={planData} />)}</div>
      )}
      {weightView === "list" && (
        <div>
          {months.map(month => {
            const entries = planData.filter(d => d.date.startsWith(month));
            const [year, mon] = month.split("-");
            return (
              <div key={month} style={{ marginBottom: 14 }}>
                <div style={{ fontSize: 11, color: SUB, fontWeight: 700, marginBottom: 6 }}>{parseInt(mon)}月 {year}</div>
                {entries.map(entry => <WeekRow key={entry.date} entry={entry} actualWeight={actual.find(a => a.date === entry.date)?.weight} isThisWeek={thisWeekPlan?.date === entry.date} onSave={handleSaveActual} />)}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
  }

  // ====== MEAL ======
  // MealTab は DietApp の外（トップレベル）に定義 → stateが保持される
  // DietApp側では <MealTab ... props /> として呼び出す

  // ====== WORKOUT ======
  // WorkoutTab は DietApp の外（トップレベル）に定義


    // ====== CALENDAR ======
  const CalendarTab = () => {
    const [calYear, setCalYear] = useState(new Date().getFullYear());
    const [calMonth, setCalMonth] = useState(new Date().getMonth());
    const [calSelected, setCalSelected] = useState(today);

    const daysInMonth = new Date(calYear, calMonth + 1, 0).getDate();
    const firstDow = new Date(calYear, calMonth, 1).getDay(); // 0=Sun
    const todayObj = new Date(today);
    const monthKey = (y, m) => `${y}-${String(m+1).padStart(2,'0')}`;

    // Get workout/meal dots for a date
    function getDots(ds) {
      const dots = [];
      const w = workouts[ds]; if (w && w.length > 0) dots.push({ color: "#3b82f6", label: "筋トレ" });
      const m = meals[ds]; if (m && Object.values(m).flat().length > 0) dots.push({ color: G, label: "食事" });
      const h = healthData[ds]; if (h && h.water > 0) dots.push({ color: "#0ea5e9", label: "水分" });
      return dots;
    }

    const calDate = calSelected || today;
    const selWorkouts = workouts[calDate] || [];
    const selMeals = meals[calDate] || {};
    const selMealEntries = Object.values(selMeals).flat();
    const selWater = (healthData[calDate] || {}).water || 0;

    return (
      <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
        {/* Month header */}
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "16px 0 12px" }}>
          <div style={{ fontSize: 20, fontWeight: 800, color: TEXT }}>{calYear}年 {calMonth + 1}月</div>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <button onClick={() => { let m = calMonth - 1, y = calYear; if (m < 0) { m = 11; y--; } setCalMonth(m); setCalYear(y); }}
              style={{ width: 32, height: 32, borderRadius: "50%", border: `1px solid ${BORDER}`, background: "#fff", cursor: "pointer", fontSize: 16, color: TEXT }}>‹</button>
            <button onClick={() => { setCalMonth(new Date().getMonth()); setCalYear(new Date().getFullYear()); }}
              style={{ padding: "4px 10px", border: `1px solid ${BORDER}`, borderRadius: 8, background: "#fff", cursor: "pointer", fontSize: 11, color: TEXT, fontWeight: 700 }}>今月</button>
            <button onClick={() => { let m = calMonth + 1, y = calYear; if (m > 11) { m = 0; y++; } setCalMonth(m); setCalYear(y); }}
              style={{ width: 32, height: 32, borderRadius: "50%", border: `1px solid ${BORDER}`, background: "#fff", cursor: "pointer", fontSize: 16, color: TEXT }}>›</button>
          </div>
        </div>

        {/* Day-of-week header */}
        <div style={card({ padding: "10px 0 4px" })}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", marginBottom: 6 }}>
            {["日","月","火","水","木","金","土"].map((d, i) => (
              <div key={d} style={{ textAlign: "center", fontSize: 12, fontWeight: 700, color: i === 0 ? "#ef4444" : i === 6 ? "#3b82f6" : SUB, paddingBottom: 4 }}>{d}</div>
            ))}
          </div>

          {/* Calendar grid */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gap: "2px 0" }}>
            {Array.from({ length: firstDow }).map((_, i) => <div key={"e" + i} />)}
            {Array.from({ length: daysInMonth }).map((_, i) => {
              const day = i + 1;
              const ds = `${calYear}-${String(calMonth + 1).padStart(2,'0')}-${String(day).padStart(2,'0')}`;
              const isToday = ds === today;
              const isSel = ds === calSelected;
              const dots = getDots(ds);
              const dow = (firstDow + i) % 7;
              return (
                <div key={day} onClick={() => setCalSelected(ds)}
                  style={{ display: "flex", flexDirection: "column", alignItems: "center", padding: "4px 2px", cursor: "pointer" }}>
                  <div style={{
                    width: 34, height: 34, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center",
                    fontSize: 14, fontWeight: isToday || isSel ? 800 : 400,
                    background: isToday ? "#1a1a1a" : isSel ? "#f0fdf4" : "transparent",
                    color: isToday ? "#fff" : isSel ? G : dow === 0 ? "#ef4444" : dow === 6 ? "#3b82f6" : TEXT,
                    border: isSel && !isToday ? `2px solid ${G}` : "2px solid transparent",
                  }}>{day}</div>
                  <div style={{ display: "flex", gap: 2, marginTop: 2, height: 5 }}>
                    {dots.map((d, di) => <div key={di} style={{ width: 5, height: 5, borderRadius: "50%", background: d.color }} />)}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Selected day detail */}
        <div style={{ marginTop: 8 }}>
          {/* 日付ヘッダー + 凡例 */}
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <div style={{ fontSize: 16, fontWeight: 800, color: TEXT }}>
              {calMonth + 1}月{parseInt(calDate.split("-")[2])}日
            </div>
            <div style={{ display: "flex", gap: 10 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                <div style={{ width: 8, height: 8, borderRadius: "50%", background: "#3b82f6" }} />
                <span style={{ fontSize: 10, color: SUB }}>筋トレ</span>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                <div style={{ width: 8, height: 8, borderRadius: "50%", background: G }} />
                <span style={{ fontSize: 10, color: SUB }}>食事</span>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                <div style={{ width: 8, height: 8, borderRadius: "50%", background: "#0ea5e9" }} />
                <span style={{ fontSize: 10, color: SUB }}>水分</span>
              </div>
            </div>
          </div>

          {selWorkouts.length === 0 && selMealEntries.length === 0 && selWater === 0 && (
            <div style={{ ...card(), textAlign: "center", padding: 28 }}>
              <div style={{ fontSize: 32, marginBottom: 8 }}>📭</div>
              <div style={{ fontSize: 13, color: SUB, marginBottom: 16 }}>この日の記録はありません</div>
              <div style={{ display: "flex", gap: 8 }}>
                <button onClick={() => { setSelectedDate(calDate); setTab("meal"); }}
                  style={{ flex: 1, padding: "10px 0", background: "#f0fdf4", border: `1px solid #bbf7d0`, borderRadius: 10, color: G, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
                  🍽️ 食事を記録
                </button>
                <button onClick={() => { setSelectedDate(calDate); setTab("workout"); }}
                  style={{ flex: 1, padding: "10px 0", background: "#eff6ff", border: `1px solid #bfdbfe`, borderRadius: 10, color: "#3b82f6", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
                  💪 筋トレを記録
                </button>
              </div>
            </div>
          )}

          {/* 食事カード（緑） */}
          {selMealEntries.length > 0 && (
            <div style={{ ...card(), border: "1.5px solid #bbf7d0", background: "#f0fdf4" }}>
              {/* ヘッダー */}
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <div style={{ width: 10, height: 10, borderRadius: "50%", background: G, flexShrink: 0 }} />
                  <span style={{ fontSize: 14, fontWeight: 800, color: "#15803d" }}>食事記録</span>
                </div>
                <div style={{ fontSize: 13, fontWeight: 800, color: G }}>
                  計 {selMealEntries.reduce((s, e) => s + (e.calories || 0), 0)} kcal
                </div>
              </div>
              {/* 食事タイプ別 */}
              {MEAL_TYPES.map(mt => {
                const es = selMeals[mt.key] || [];
                if (!es.length) return null;
                const kcal = es.reduce((s, e) => s + (e.calories || 0), 0);
                return (
                  <div key={mt.key} style={{ marginBottom: 10, paddingBottom: 10, borderBottom: "1px solid #d1fae5" }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
                      <div style={{ fontSize: 12, fontWeight: 700, color: "#15803d" }}>{mt.emoji} {mt.label}</div>
                      <div style={{ fontSize: 11, color: G, fontWeight: 700 }}>{kcal} kcal</div>
                    </div>
                    {es.map((e, ei) => (
                      <div key={ei} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "4px 0" }}>
                        <div style={{ fontSize: 13, color: TEXT, fontWeight: 500 }}>{e.name}</div>
                        <div style={{ fontSize: 11, color: SUB, textAlign: "right" }}>
                          P:{e.protein}g F:{e.fat}g C:{e.carbs}g
                        </div>
                      </div>
                    ))}
                  </div>
                );
              })}
              <div style={{ display: "flex", gap: 16, marginTop: 4 }}>
                {(() => {
                  const totalP = selMealEntries.reduce((s,e)=>s+(e.protein||0),0);
                  const totalF = selMealEntries.reduce((s,e)=>s+(e.fat||0),0);
                  const totalC = selMealEntries.reduce((s,e)=>s+(e.carbs||0),0);
                  return [
                    { label: "P", val: Math.round(totalP), color: G },
                    { label: "F", val: Math.round(totalF), color: "#f59e0b" },
                    { label: "C", val: Math.round(totalC), color: "#3b82f6" },
                  ].map(m => (
                    <div key={m.label} style={{ flex: 1, textAlign: "center", background: "#fff", borderRadius: 8, padding: "6px 0" }}>
                      <div style={{ fontSize: 16, fontWeight: 800, color: m.color }}>{m.val}g</div>
                      <div style={{ fontSize: 10, color: SUB }}>{m.label}</div>
                    </div>
                  ));
                })()}
              </div>
            </div>
          )}

          {selWorkouts.length > 0 && (
            <div style={{ ...card(), border: "1.5px solid #bfdbfe", background: "#eff6ff" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <div style={{ width: 10, height: 10, borderRadius: "50%", background: "#3b82f6", flexShrink: 0 }} />
                  <span style={{ fontSize: 14, fontWeight: 800, color: "#1d4ed8" }}>筋トレ記録</span>
                </div>
                <div style={{ fontSize: 13, fontWeight: 800, color: "#3b82f6" }}>{selWorkouts.length}種目</div>
              </div>
              {selWorkouts.map((w, wi) => (
                <div key={w.id} style={{ padding: "8px 0", borderBottom: wi < selWorkouts.length - 1 ? "1px solid #dbeafe" : "none" }}>
                  <div style={{ fontSize: 13, fontWeight: 700, color: TEXT }}>{w.exercise}</div>
                  <div style={{ fontSize: 11, color: "#3b82f6", marginTop: 2 }}>
                    {w.isCardio
                      ? `🏃 ${w.reps}分`
                      : `${w.weight > 0 ? w.weight + "kg" : "自重"} × ${w.reps}回 × ${w.sets}セット`}
                    {w.memo ? <span style={{ color: SUB }}> · {w.memo}</span> : ""}
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* 水分カード（水色） */}
          {selWater > 0 && (
            <div style={{ ...card(), border: "1.5px solid #bae6fd", background: "#f0f9ff" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <div style={{ width: 10, height: 10, borderRadius: "50%", background: "#0ea5e9", flexShrink: 0 }} />
                  <span style={{ fontSize: 14, fontWeight: 800, color: "#0369a1" }}>水分摂取</span>
                </div>
                <div style={{ fontSize: 16, fontWeight: 800, color: "#0ea5e9" }}>{selWater.toFixed(1)}L</div>
              </div>
              <div style={{ background: "#e0f2fe", borderRadius: 6, height: 8, overflow: "hidden", marginBottom: 8 }}>
                <div style={{ width: `${Math.min(100, (selWater / waterTarget) * 100)}%`, height: "100%", background: "#0ea5e9", borderRadius: 6 }} />
              </div>
              <div style={{ fontSize: 11, color: "#0369a1", textAlign: "right" }}>目標 {waterTarget}L の {Math.round((selWater/waterTarget)*100)}%</div>
              <div style={{ display: "flex", gap: 3, marginTop: 8, flexWrap: "wrap" }}>
                {Array.from({ length: Math.round(waterTarget / 0.2) }).map((_, i) => (
                  <span key={i} style={{ fontSize: 16, opacity: i < Math.round(selWater / 0.2) ? 1 : 0.2 }}>🥤</span>
                ))}
              </div>
            </div>
          )}
        </div>
      </div>
    );
  };

  // ====== DIARY ======
  function DiaryTab() { return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      <div style={{ padding: "16px 0 8px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>日記</div>
      </div>
      <div style={card()}>
        {lbl(`📝 ${selectedDate}`)}
        <textarea value={diaryText} onChange={e => setDiaryText(e.target.value)} placeholder="今日の食事、体調、気づいたこと..." style={{ ...inp, resize: "vertical", minHeight: 180, lineHeight: 1.8 }} />
        <button style={primaryBtn()} onClick={handleSaveDiary}>💾 保存{notionDbId ? " & Notionへ反映" : ""}</button>
        {diaryStatus && <div style={{ textAlign: "center", marginTop: 8, fontSize: 13, color: G }}>{diaryStatus}</div>}
      </div>
      <div style={card()}>
        {lbl("🔗 Notion連携")}
        <input style={inp} placeholder="Notion データベースID" value={notionDbId} onChange={e => setNotionDbId(e.target.value)} />
        <div style={{ fontSize: 11, color: SUB, marginTop: 8, lineHeight: 1.6 }}>ClaudeのNotionコネクターを有効化してDBのIDを入力してください。</div>
      </div>
    </div>
  );
  }

  // ====== SETTINGS ======
  function SettingsTab() { return (
    <div style={{ padding: "0 16px", boxSizing: "border-box", width: "100%" }}>
      <div style={{ padding: "16px 0 8px" }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: TEXT }}>設定</div>
      </div>
      {[
        { title: "🏋️ 基本情報", fields: [["height","身長 (cm)"],["weight","現在体重 (kg)"],["targetWeight","目標体重 (kg)"],["bmr","基礎代謝 (kcal)"]] },
        { title: "🎯 カロリー目標", fields: [["targetCalories","目標摂取カロリー (kcal)"],["targetBurn","1日消費目標 (kcal)"]] },
        { title: "💧 水分目標", fields: [["waterTarget","1日の水分目標 (L)"]] },
        { title: "💪 PFC目標 (g/日)", fields: [["protein","タンパク質 (P)"],["fat","脂質 (F)"],["carbs","炭水化物 (C)"]] },
      ].map(section => (
        <div key={section.title} style={card()}>
          {lbl(section.title)}
          {section.fields.map(([k, l]) => (
            <div key={k} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
              <span style={{ fontSize: 13, color: TEXT }}>{l}</span>
              <input type="number" inputMode="decimal"
                defaultValue={editSettings[k]}
                onBlur={e => setEditSettings(p => ({ ...p, [k]: parseFloat(e.target.value) || 0 }))}
                onKeyDown={e => { if (e.key === "Enter") e.target.blur(); }}
                key={k + "_" + editSettings[k]}
                style={{ width: 90, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "6px 10px", fontSize: 14, textAlign: "right", outline: "none", color: TEXT }} />
            </div>
          ))}
        </div>
      ))}
      {/* 体重計画設定 */}
      <div style={card()}>
        {lbl("📊 体重計画の設定")}
        <div style={{ fontSize: 11, color: SUB, marginBottom: 12, lineHeight: 1.6 }}>
          毎週「その週の体重 × 週次減少率」だけ減量する計画を自動生成します。<br />
          エクセルの値 (1.05%) が推奨値です。
        </div>

        {/* エクセル or 動的切替 */}
        <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
          {[
            { val: true,  label: "📋 エクセルの計画値" },
            { val: false, label: "⚙️ 動的に計算" },
          ].map(opt => (
            <button key={String(opt.val)}
              onClick={() => setEditSettings(p => ({ ...p, useExcelPlan: opt.val }))}
              style={{ flex: 1, padding: "10px 8px", borderRadius: 10, border: `2px solid ${editSettings.useExcelPlan === opt.val ? G : BORDER}`, background: editSettings.useExcelPlan === opt.val ? "#f0fdf4" : "#fff", color: editSettings.useExcelPlan === opt.val ? G : SUB, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
              {opt.label}
            </button>
          ))}
        </div>

        {/* 動的計算モードの設定 */}
        {editSettings.useExcelPlan === false && (
          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
              <span style={{ fontSize: 13, color: TEXT }}>スタート日</span>
              <input type="date" defaultValue={editSettings.planStartDate}
                onBlur={e => setEditSettings(p => ({ ...p, planStartDate: e.target.value }))}
                style={{ border: `1px solid ${BORDER}`, borderRadius: 8, padding: "6px 10px", fontSize: 13, outline: "none", color: TEXT }} />
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 0", borderBottom: `1px solid ${BORDER}` }}>
              <span style={{ fontSize: 13, color: TEXT }}>スタート体重 (kg)</span>
              <input type="number" inputMode="decimal" step="0.1"
                defaultValue={editSettings.planStartWeight}
                onBlur={e => setEditSettings(p => ({ ...p, planStartWeight: parseFloat(e.target.value) || 85 }))}
                onKeyDown={e => { if (e.key === "Enter") e.target.blur(); }}
                style={{ width: 90, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "6px 10px", fontSize: 14, textAlign: "right", outline: "none", color: TEXT }} />
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 0" }}>
              <div>
                <span style={{ fontSize: 13, color: TEXT }}>週次減少率 (%)</span>
                <div style={{ fontSize: 10, color: SUB, marginTop: 2 }}>推奨: 1.05%（エクセル準拠）</div>
              </div>
              <input type="number" inputMode="decimal" step="0.05"
                defaultValue={editSettings.planWeeklyPct}
                onBlur={e => setEditSettings(p => ({ ...p, planWeeklyPct: parseFloat(e.target.value) || 1.05 }))}
                onKeyDown={e => { if (e.key === "Enter") e.target.blur(); }}
                style={{ width: 90, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "6px 10px", fontSize: 14, textAlign: "right", outline: "none", color: TEXT }} />
            </div>
            {/* プレビュー */}
            {(() => {
              const preview = calcPlanData(
                editSettings.planStartDate || "2026-05-24",
                editSettings.planStartWeight || 85,
                editSettings.planWeeklyPct || 1.05
              );
              return (
                <div style={{ background: "#f9f9f9", borderRadius: 10, padding: 12, marginTop: 8 }}>
                  <div style={{ fontSize: 11, color: SUB, marginBottom: 6, fontWeight: 700 }}>プレビュー（最初の5週）</div>
                  {preview.slice(0, 5).map((p, i) => (
                    <div key={i} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: TEXT, padding: "3px 0" }}>
                      <span>{p.date}</span><span style={{ fontWeight: 700 }}>{p.plan}kg</span>
                    </div>
                  ))}
                </div>
              );
            })()}
          </div>
        )}

        {/* エクセルモードのときは最初の数週を表示 */}
        {editSettings.useExcelPlan !== false && (
          <div style={{ background: "#f9f9f9", borderRadius: 10, padding: 12 }}>
            <div style={{ fontSize: 11, color: SUB, marginBottom: 6, fontWeight: 700 }}>エクセル計画値（最初の5週）</div>
            {EXCEL_PLAN_DATA.slice(0, 5).map((p, i) => (
              <div key={i} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: TEXT, padding: "3px 0" }}>
                <span>{p.date}</span><span style={{ fontWeight: 700 }}>{p.plan}kg</span>
              </div>
            ))}
          </div>
        )}
      </div>

      <button style={primaryBtn()} onClick={() => { setSettings({ ...editSettings }); alert("設定を保存しました"); }}>✅ 設定を保存</button>
      <div style={{ marginTop: 16, padding: 14, background: "#f9f9f9", borderRadius: 12, fontSize: 11, color: SUB, lineHeight: 1.9 }}>
        <div style={{ fontWeight: 700, marginBottom: 4, color: TEXT }}>📊 エクセル初期値</div>
        身長177cm · 体重84kg · 基礎代謝1,837kcal<br />目標摂取2,000kcal · 消費目標806kcal/日 · 最終目標51.1kg
      </div>
    </div>
  );
  }

  // ====== RENDER ======
  return (
    <div style={{ background: BG, minHeight: "100vh", maxWidth: 430, margin: "0 auto", fontFamily: "'Noto Sans JP', -apple-system, sans-serif", color: TEXT, paddingBottom: 80, overflowX: "hidden", width: "100%" }}>
      <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@400;600;700;800;900&display=swap" rel="stylesheet" />

      {/* Status bar area + header */}
      <div style={{ background: "#fff", borderBottom: `1px solid ${BORDER}`, padding: "14px 20px 10px", display: "flex", justifyContent: "space-between", alignItems: "center", position: "sticky", top: 0, zIndex: 50 }}>
        <div>
          <div style={{ fontSize: 16, fontWeight: 900, color: TEXT }}>Diet Tracker</div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          {tab !== "weight" && tab !== "calendar" && (
            <div style={{ display: "flex", alignItems: "center", gap: 6, background: "#f9f9f9", border: `1px solid ${BORDER}`, borderRadius: 8, padding: "5px 10px" }}>
              <input type="date" value={selectedDate} onChange={e => setSelectedDate(e.target.value)}
                style={{ background: "none", border: "none", fontSize: 12, color: TEXT, outline: "none" }} />
              <button onClick={() => setSelectedDate(today)} style={{ background: "none", border: "none", color: G, fontSize: 11, cursor: "pointer", padding: 0, fontWeight: 700 }}>今日</button>
            </div>
          )}
        </div>
      </div>

      {/* Content */}
      <div>
        {tab === "home"     && <HomeTab />}
        {tab === "weight"   && <WeightTab />}
        {tab === "meal"     && (
          <MealTab
            todayMeals={todayMeals}
            selectedDate={selectedDate}
            onAddEntry={(mealType, entry) => setMeals(p => ({ ...p, [selectedDate]: { ...p[selectedDate], [mealType]: [...(p[selectedDate]?.[mealType] || []), entry] } }))}
            onDeleteEntry={(mealType, id) => setMeals(p => ({ ...p, [selectedDate]: { ...p[selectedDate], [mealType]: (p[selectedDate]?.[mealType] || []).filter(e => e.id !== id) } }))}
          />
        )}
        {tab === "workout"  && (
          <WorkoutTab
            todayWorkouts={todayWorkouts}
            workoutCat={workoutCat}
            setWorkoutCat={setWorkoutCat}
            workoutModal={workoutModal}
            setWorkoutModal={setWorkoutModal}
            getLastRecord={getLastRecord}
            handleDeleteWorkout={handleDeleteWorkout}
            handleSaveWorkout={handleSaveWorkout}
          />
        )}
        {tab === "calendar" && <CalendarTab />}
        {tab === "diary"    && <DiaryTab />}
        {tab === "settings" && <SettingsTab />}
      </div>

      {/* Bottom Nav */}
      <div style={{ position: "fixed", bottom: 0, left: "50%", transform: "translateX(-50%)", width: "100%", maxWidth: 430, background: "#fff", borderTop: `1px solid ${BORDER}`, display: "flex", zIndex: 100, paddingBottom: "env(safe-area-inset-bottom)" }}>
        {NAV_TABS.map(t => (
          <button key={t.key} onClick={() => setTab(t.key)} style={{ flex: 1, padding: "10px 0 12px", border: "none", background: "none", cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", gap: 3 }}>
            <NavIcon path={t.icon} active={tab === t.key} />
            <span style={{ fontSize: 9, fontWeight: 700, color: tab === t.key ? G : "#bbb" }}>{t.label}</span>
          </button>
        ))}
      </div>
    </div>
  );
}

// ===================== MOUNT =====================
const rootEl = document.getElementById("root");
const root = ReactDOM.createRoot(rootEl);
root.render(<DietApp />);
