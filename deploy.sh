#!/usr/bin/env bash
# supervision 部署同步（gateway 模型，模式同 hqz-survey；C03 不影响其他业务）
# 踩坑固化：rsync --exclude 用 '/'-锚定模式（模板教训：裸文件名/带目录前缀易错）
set -euo pipefail
REMOTE=${REMOTE:-www@forest.bibook.top}
DEST=${DEST:-/home/www/bibook_deploy/apps/supervision}
APPSPEC=${APPSPEC:-./deploy/supervision.appspec}
DB=${DB:-/home/www/bibook_deploy/apps/forest-data/web/forest_web.db}

if [ ! -f "$APPSPEC" ]; then
  echo "缺少 appspec：$APPSPEC" >&2
  exit 2
fi

echo "0/6 预检 forest-data 凭证（统一账号靠它，缺一个全员登录失效）"
if ! ssh "$REMOTE" "test -r /home/www/bibook_deploy/apps/forest-data/web/.secret_key && test -r '$DB'"; then
  echo "预检失败：gateway 进程读不到 forest-data 的 .secret_key 或 forest_web.db" >&2
  echo "  期望：/home/www/bibook_deploy/apps/forest-data/web/{.secret_key,forest_web.db} 对 www 可读" >&2
  exit 3
fi

# 1. 同步应用代码（路由 + 解析/判定积木；数据目录不覆盖）
# 注意：v0.35 起新增 flow_config/flow_tpl，v0.43 起新增 wb_parse/flow_hit，
# v0.45 起新增 flow_judge，v0.56 起新增 sup_auth（**不能叫 auth.py**：gateway 进程里
# forest-data 已占用 sys.modules['auth']，同名 import 会拿到 forest 的模块 → 启动即崩）
echo "1/6 同步代码 → $REMOTE:$DEST"
rsync -avz --exclude '__pycache__/' --exclude '*.pyc' --exclude '.DS_Store' \
  ./main.py ./sup_auth.py ./param_parser.py ./flow_parser.py ./flow_config.py ./flow_tpl.py \
  ./flow_judge.py ./wb_parse.py ./flow_hit.py ./sync_cloud.py ./track_export.py "$REMOTE:$DEST/"
rsync -avz --exclude '__pycache__/' --exclude '.DS_Store' ./templates/ "$REMOTE:$DEST/templates/"
rsync -avz --exclude '__pycache__/' --exclude '.DS_Store' ./static/ "$REMOTE:$DEST/static/"

# 2. appspec 丢进 gateway apps_root（新项目接入 = 一份 appspec，零改 gateway）
echo "2/6 同步 appspec"
scp -q "$APPSPEC" "$REMOTE:/home/www/bibook_deploy/apps/gateway/apps_root/supervision.appspec"

# 3. 首页 apps 表登记（幂等：已存在则跳过）
echo "3/6 首页 apps 表登记（幂等）"
ssh "$REMOTE" "sqlite3 /home/www/bibook_deploy/apps/forest-data/web/forest_web.db \
  'INSERT OR IGNORE INTO apps(code,name,description,base_path,is_active,created_at) \
   VALUES(\"supervision\",\"监督验收\",\"通用Excel网格填表+拍照轨迹\",\"/supervision\",1,datetime(\"now\",\"localtime\"))'"

# 4. 重启 gateway（影响面：所有 app 短暂重启，与 survey/cam 部署同风险等级）
echo "4/6 重启 gateway"
ssh "$REMOTE" "systemctl --user restart gateway.service"

# 5. 生产验证：首页给统一登录入口，后台未登录必须跳 forest-data 登录页
echo "5/6 生产验证"
for _ in $(seq 1 10); do
  sleep 1
  code=$(curl -s -o /dev/null -w "%{http_code}" https://forest.bibook.top/supervision/)
  [ "$code" != "000" ] && break
done
home_html=$(curl -s https://forest.bibook.top/supervision/)
admin_loc=$(curl -s -o /dev/null -w "%{redirect_url}" https://forest.bibook.top/supervision/admin)
echo "[deploy] synced to $DEST; GET /supervision/ → $code；/admin → $admin_loc"
if printf '%s' "$home_html" | grep -q '去登录'; then
  echo "  ✅ 首页统一登录入口正常"
else
  echo "  ⚠️ 首页未出现「去登录」，检查模板/缓存" >&2
fi
case "$admin_loc" in
  *forest/login*) echo "  ✅ 未登录访问 /admin 跳 forest-data 登录页（统一账号）" ;;
  *) echo "  ⚠️ /admin 未跳到 /forest/login，检查 .secret_key / FOREST_DB / gateway 日志" >&2 ;;
esac
