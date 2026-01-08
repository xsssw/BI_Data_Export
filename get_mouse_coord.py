import pyautogui
import time

print("="*60)
print("          终极坐标捕捉工具（直接显示+手动记录）")
print("="*60)
print("操作步骤：")
print("  1. 把鼠标移到目标位置（比如Excel按钮），不要动！")
print("  2. 等待3秒后，工具会自动显示当前坐标！")
print("  3. 你手动复制坐标，粘贴到导出脚本即可！")
print("="*60 + "\n")

# 倒计时提示
for i in range(3, 0, -1):
    print(f"\r倒计时 {i} 秒后获取坐标（请把鼠标移到目标位置）...", end="", flush=True)
    time.sleep(1)

# 获取并显示坐标（核心：直接读取，无任何交互）
x, y = pyautogui.position()
print(f"\n\n🎉 已获取鼠标坐标！")
print(f"👉 目标位置坐标：X = {x} , Y = {y}")

# 自动保存到文件（双保险）
with open("mouse_coords.txt", "w", encoding="utf-8") as f:
    f.write(f"# 终极版捕捉的坐标（直接复制用）\ncoord_x = {x}\ncoord_y = {y}")
print(f"\n📄 坐标已自动保存到：mouse_coords.txt")
print("\n✅ 操作完成！直接复制上面的X/Y值到你的导出脚本即可！")