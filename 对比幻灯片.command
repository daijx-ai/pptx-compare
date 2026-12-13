#!/bin/zsh -f
# Compare locally. Never interpolate file names into AppleScript source.
setopt NO_UNSET
umask 077
here=${0:A:h}
fail() {
    print -ru2 -- "$1"
    command osascript - "$1" <<'APPLESCRIPT' >/dev/null
on run argv
    display alert "幻灯片对照" message (item 1 of argv) as warning buttons {"知道了"} default button 1
end run
APPLESCRIPT
    exit 2
}

[[ -f "$here/compare.py" ]] || fail "请解压完整工具包，并把入口和 compare.py 放在同一目录。"
python_bin=''
for candidate in "${commands[python3]-}" /opt/homebrew/bin/python3 /usr/local/bin/python3; do
    [[ -x "$candidate" && "$candidate" != /usr/bin/python3 ]] || continue
    if "$candidate" -IB -c 'import sys; sys.exit(sys.version_info < (3,10))' 2>/dev/null; then
        python_bin=$candidate
        break
    fi
done
[[ -n "$python_bin" ]] || fail "没有找到 Python 3.10 或更新版。未开始比较。可直接打开 example.html 看示例。"

choose_pptx() {
    command osascript - "$1" <<'APPLESCRIPT'
on run argv
    try
        set chosenFile to choose file with prompt (item 1 of argv) of type {"pptx"}
        return POSIX path of chosenFile
    on error number -128
        return ""
    end try
end run
APPLESCRIPT
}
original=$(choose_pptx "第一步　选择原版 PPTX。只检查文件结构，无需 PowerPoint。") || fail "未能选择原版，请确认可以读取该文件。"
[[ -n "$original" ]] || exit 0
edited=$(choose_pptx "第二步　原版为「${original:t}」。请选择修改后的 PPTX。") || fail "未能选择改版，请确认可以读取该文件。"
[[ -n "$edited" ]] || exit 0

pages=$(command osascript - "${original:t}" "${edited:t}" <<'APPLESCRIPT'
on run argv
    set summaryText to "原版　" & (item 1 of argv) & return & "改版　" & (item 2 of argv) & return & return & "本次检查文字、页序、图片和元素位置。示意图不代表实际渲染。报告保存在改版旁。" & return & return & "选填原页码（仅标题和副标题），或指定文本框（如 1#3）。数字、单位和范围变化仍需复核。"
    try
        set reply to display dialog summaryText default answer "" with title "幻灯片对照" buttons {"取消", "开始对比"} default button "开始对比" cancel button "取消"
        return "OK:" & (text returned of reply)
    on error number -128
        return ""
    end try
end run
APPLESCRIPT
) || fail "未能确认比较选项，未生成报告。"
[[ -n "$pages" ]] || exit 0
[[ "$pages" == OK:* ]] || fail "未能读取比较选项。"
pages=${pages#OK:}
pages=${pages//，/,}
args=()
if [[ -n "${pages//[[:space:]]/}" ]]; then
    [[ "$pages" =~ '^[[:space:]]*[1-9][0-9]*(#[0-9]+)?[[:space:]]*(,[[:space:]]*[1-9][0-9]*(#[0-9]+)?[[:space:]]*)*$' ]] || fail "请用逗号隔开原版页码，例如 1,3。未生成报告。"
    args=(--expect-text "$pages")
fi

base="${edited:h}/幻灯片对照"
output="$base.html"
integer n=1
while [[ -e "$output" || -L "$output" ]]; do
    (( ++n ))
    output="$base ($n).html"
done
result=$("$python_bin" -IB "$here/compare.py" "$original" "$edited" "${args[@]}" -o "$output" 2>&1)
code=$?
if (( code != 0 && code != 1 )) || [[ ! -s "$output" || -L "$output" ]]; then
    fail "比较未完成。请确认文件是可读取的本地 PPTX，且改版所在文件夹可以写入。未打开报告。
${result[1,400]}"
fi
print -r -- "$result"
command open "$output" || fail "报告已生成，未能自动打开。可双击此文件查看。
$output"
exit 0
