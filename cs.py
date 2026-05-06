import sys
sys.path.insert(0, r'F:\桌面\测试\treacs\f')

from dual_store import _mysql_save_calendar_event
print("开始测试...")
try:
    _mysql_save_calendar_event('2026-03-12', 1, '测试规则', '成功', '咖啡豆', 100.0, '测试商家')
    print("✓ 写入成功")
except Exception as e:
    print(f"✗ 写入失败: {e}")
    import traceback
    traceback.print_exc()