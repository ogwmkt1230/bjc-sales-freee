/**
 * Secret CLASPRC_JSON を clasp 2.x が読める形で ~/.clasprc.json に書く。
 * clasp 3.x で login したファイル（tokens.default 形式）も、clasp 2.x の形（token 形式）に直す。
 *   CLASPRC_JSON='...' node scripts/write-clasprc.js
 */
const fs = require('fs');
const os = require('os');
const path = require('path');

const src = process.env.CLASPRC_JSON;
if (!src) { console.error('CLASPRC_JSON が空です'); process.exit(1); }
let j;
try { j = JSON.parse(src); } catch (e) { console.error('CLASPRC_JSON がJSONとして読めません（ファイルの中身を丸ごと貼り付けてください）'); process.exit(1); }

let out;
if (j.token && j.token.refresh_token) {
  out = j; // clasp 2.x の形式そのまま
} else if (j.tokens && (j.tokens.default || Object.values(j.tokens)[0])) {
  const t = j.tokens.default || Object.values(j.tokens)[0];
  if (!t.refresh_token || !t.client_id || !t.client_secret) {
    console.error('clasp 3.x 形式ですが refresh_token / client_id / client_secret が見つかりません');
    process.exit(1);
  }
  out = {
    token: {
      access_token: t.access_token || '',
      refresh_token: t.refresh_token,
      scope: t.scope || '',
      token_type: t.token_type || 'Bearer',
      id_token: t.id_token || '',
      expiry_date: t.expiry_date || 0,
    },
    oauth2ClientSettings: { clientId: t.client_id, clientSecret: t.client_secret, redirectUri: 'http://localhost' },
    isLocalCreds: false,
  };
  console.log('clasp 3.x 形式の認証情報を clasp 2.x 形式に変換しました');
} else {
  console.error('CLASPRC_JSON の形式がわかりません（token も tokens もありません）。clasp login で作られた .clasprc.json の中身を登録してください');
  process.exit(1);
}
fs.writeFileSync(path.join(os.homedir(), '.clasprc.json'), JSON.stringify(out));
