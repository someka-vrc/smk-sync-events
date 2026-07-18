/**
 * 
 * スクリプトプロパティ
 * 
 * スクリプトプロパティを事前に設定してください。
 * （プロジェクトの設定 → スクリプト プロパティ）
 * 
 * GitHubでの準備：
 * - Publicリポジトリを1個作る
 * - Fine-grained PAT(Personal Access Token)発行
 *   - Settings（自分のアカウント） → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token
 *   - Token name: 識別しやすい名前 ex)リポジトリ名-gas
 *   - Description: 説明 ex)kemo-caleに書き込むgasに与える
 *   - Resource owner: 自分
 *   - Expiration: 有効期限。任意で長くしてもよいが無期限は非推奨
 *   - Repository access: 対象リポジトリ。 `Only select repositories` を選択し、対象プロジェクトを選択
 *   - Permissions: 与える許可。 Add Permissions をクリックして `Contents` を選択し、 Access には `Read and write` を指定
 * 
 * @typedef {Object} AppConfig
 * @property {string} calendarId CALENDAR_ID 対象のGoogleカレンダーID ex)abcdefg1234567890@group.calendar.google.com
 * @property {string} githubToken GITHUB_TOKEN GitHubのFine-grained PAT ex)github_pat_11ABCDEFG0abcdefghijklmn_XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
 * @property {string} githubOwner GITHUB_OWNER GitHubリポジトリのオーナー名 ex)someka-vrc
 * @property {string} githubRepo GITHUB_REPO GitHubリポジトリ名 ex)smk-vrc-calendar
 * @property {string} githubBranch GITHUB_BRANCH 対象のブランチ名（デフォルト: 'main'） ex)main
 * @property {number} upcomingDaysAhead UPCOMING_DAYS_AHEAD 直近何日分のイベントを取得するか ex)7
 * @property {string} upcomingPath UPCOMING_PATH リポジトリ内の書き込み先ファイルパス ex)data/upcoming.json
 * @property {string} recurringPath RECURRING_PATH リポジトリ内の書き込み先ファイルパス ex)data/recurring.json
 * @property {number} uploadIntervalMin UPLOAD_INTERVAL_MIN jsonファイルを自動アップロードする間隔（分） ex)30
 */

/**
 * スクリプトプロパティから設定情報を取得し、検証したオブジェクトを返します。
 * 必須プロパティが不足している場合はエラーをスローします。
 * 
 * @private
 * @returns {AppConfig} 設定情報のオブジェクト
 * @throws {Error} 必須のスクリプトプロパティが設定されていない場合
 */
function getConfig_() {
  const sp = PropertiesService.getScriptProperties();
  const required = [
    'CALENDAR_ID',
    'GITHUB_TOKEN', 'GITHUB_OWNER', 'GITHUB_REPO',
    'UPCOMING_PATH', 'RECURRING_PATH', 'UPCOMING_DAYS_AHEAD',
    'UPLOAD_INTERVAL_MIN'
  ];
  const values = {};
  const missing = [];

  required.forEach(key => {
    const v = sp.getProperty(key);
    if (!v) missing.push(key);
    values[key] = v;
  });

  if (missing.length > 0) {
    throw new Error(`スクリプトプロパティが設定されていません ${missing.join(', ')}。プロジェクトの設定 → スクリプト プロパティ で設定してください。`);
  }

  return {
    calendarId: values.CALENDAR_ID,
    upcomingDaysAhead: Number(values.UPCOMING_DAYS_AHEAD),
    githubToken: values.GITHUB_TOKEN,
    githubOwner: values.GITHUB_OWNER,
    githubRepo: values.GITHUB_REPO,
    githubBranch: sp.getProperty('GITHUB_BRANCH') || 'main',
    upcomingPath: values.UPCOMING_PATH,
    recurringPath: values.RECURRING_PATH,
    uploadIntervalMin: Number(values.UPLOAD_INTERVAL_MIN)
  };
}