---
title: 範例
---
# 範例文件

**重點：**這段測試中文粗體，也有 *斜體*、~~刪除線~~ 與 `行內程式碼`。

前往[第二節](#第二節-表格)、[另一份文件](docs/second.md#細節)、[外部網站](https://commonmark.org)。

![示意圖](docs/圖.svg)

![不存在的圖](nope.png)

## 第一節：清單

- [x] 已完成
- [ ] 未完成
  1. 子項目

> 引用文字

```js
// 註解
const add = (a, b) => a + b;
console.log("總和", add(1, 2));
```

```powershell
Get-ChildItem -Path "C:\" | Where-Object { $_.Length -gt 10 }
```

## 第二節 表格

| 欄位 | 說明 | 數量 |
|:-----|:----:|-----:|
| 甲   | 置中 | 10   |
| 乙   | 置中 | 200  |

## 第三節 圖表

```mermaid
flowchart LR
  A[提出申請] --> B{主管審核}
  B -- 通過 --> C[結案]
  B -- 退回 --> A
```
