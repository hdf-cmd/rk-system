# -*- coding: utf-8 -*-
"""企业微信群机器人 webhook 推送（只发不收）。
配置：环境变量 RK_WEBHOOK 设为群机器人 webhook 地址；未配置则不发送。
"""
import json
import os
import urllib.request


def send_markdown(text):
    url = os.environ.get("RK_WEBHOOK", "").strip()
    if not url:
        return {"sent": False, "reason": "未配置 RK_WEBHOOK"}
    body = json.dumps({"msgtype": "markdown", "markdown": {"content": text}}, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"})
    try:
        resp = json.loads(urllib.request.urlopen(req, timeout=15).read().decode("utf-8"))
        return {"sent": resp.get("errcode") == 0, "resp": resp}
    except Exception as e:
        return {"sent": False, "reason": f"{type(e).__name__}: {e}"}


def missing_text(unit, missing, rows, name):
    lines = ["**入库信息卡待补全提醒**", f"> 单位：{unit or '（未填写）'}",
             f"> 生成文件：{name}（{rows} 行）", "> 以下信息需要补充后才能完成信息卡："]
    for i, m in enumerate(missing, 1):
        lines.append(f"> {i}. {m}")
    lines += ["", "请尽快回复上述内容，谢谢。"]
    return "\n".join(lines)
