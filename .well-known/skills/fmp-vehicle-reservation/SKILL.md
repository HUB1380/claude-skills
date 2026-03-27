---
name: fmp-vehicle-reservation
description: |
  FMP平台批量约车全流程自动化工具。
  自动完成：修改Excel日期/车牌 → 上传批量预约 → 批量派发审批。
  关键词：约车, FMP, 批量预约, 审批, 约车审批, 派发, 批量约车
author: claude
---

# FMP 批量约车工具

自动完成FMP平台的批量约车全流程：修改Excel → 上传预约 → 批量审批派发。

## 触发关键词

约车、FMP约车、批量预约、约车审批、帮我约车

## 执行流程（Claude 必须按此流程操作）

用户触发此 skill 时，按以下步骤执行：

### 步骤 1：收集信息

使用 AskUserQuestion 询问用户：
1. **约车日期**：开始日期和结束日期（如：3月30日 到 3月31日）
2. **车牌是否变更**：是否需要修改车牌列表（默认使用现有10辆）

### 步骤 2：修改 Excel

调用 `fmp_reserve.py update-excel` 生成新的约车单：
```bash
py -3 C:/Users/zhang/.claude/skills/fmp-vehicle-reservation/fmp_reserve.py update-excel --start 2026-03-30 --end 2026-03-31
```

规则：
- 每辆车每天分两段：白班 09:00-21:00，夜班 21:00-23:59（单次不超过12小时）
- 其他字段（城市/任务名/RMP授权等）保持不变

### 步骤 3：上传批量预约

调用 `fmp_reserve.py upload` 上传Excel到FMP：
```bash
py -3 C:/Users/zhang/.claude/skills/fmp-vehicle-reservation/fmp_reserve.py upload
```

观察上传结果，统计成功/失败数量，记录失败原因。

### 步骤 4：批量审批派发

调用 `fmp_reserve.py approve` 完成审批：
```bash
py -3 C:/Users/zhang/.claude/skills/fmp-vehicle-reservation/fmp_reserve.py approve --start 2026-03-30 --end 2026-03-31
```

操作：Just check my tasks → 日期筛选(开始到结束) → 100条/页 → 全选 → Batch assign

### 步骤 5：汇报结果

向用户汇报：
- 成功预约的条数
- 失败的条数及原因（如时间冲突）
- 审批是否全部完成

## 配置说明

### 固定配置（存储在脚本中）

| 配置项 | 值 |
|--------|-----|
| Excel路径 | `D:\360MoveData\Users\zhang\Documents\任务预约导入.xlsx` |
| Chrome配置文件 | `C:\Users\zhang\.claude\chrome_profile` |
| 预约页面 | `https://fmp.momenta.works/reserveVehicle` |
| 审批页面 | `https://fmp.momenta.works/newTaskManage/Others` |
| 时区 | 北京 |
| 任务名称 | APA测试 |
| 执行城市 | 长春 |
| 产品模块 | APA |
| 客户项目/费用归属 | 庙香山 |
| 安全员类型 | 共用 |
| RMP授权用户 | tao.jiang,xi.zhang.ext |

### 默认车牌列表（10辆）

```
P301008620-A86517, C100108620-B21984, C255108620-A67835
C095108620-J99999, C100108620-B09704, P201008620-S22065
C001068620-D73690, C001068620-D12322, C001068620-D73689
浙B947JD
```

## 常见问题

### Q: 上传后提示"时间冲突"
说明该车辆在该时间段已有预约，需要先取消原有预约或跳过该车。

### Q: 审批页面登录失败
页面使用SSO单点登录，脚本会自动等待登录完成（最多3分钟）。

### Q: 如何修改默认车牌？
直接告诉Claude："把XX车牌替换成YY"，Claude会更新Excel后重新上传。
