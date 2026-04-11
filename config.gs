/**
 * アプリケーションの初期設定（設定ファイル）
 * index.htmlやcode.gsで参照されます
 */

const APP_CONFIG = {
  // アラーム音量 (0.0 〜 1.0)
  alarmVolume: 1.0,
  
  // 精製方法のデフォルト値 ("Washed", "Natural", "Honey", "Other" など)
  defaultProcess: "Washed",
  
  // 焙煎度のデフォルト値 ("Light", "Medium-Light", "Medium", "Medium-Dark", "Dark" など)
  defaultRoastLevel: "Medium"
};

// HTMLテンプレートに渡すために関数化しておく
function getAppConfig() {
  return APP_CONFIG;
}
