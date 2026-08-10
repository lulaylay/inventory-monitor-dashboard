# 库存滚动监测看板

本项目用于每周滚动读取销量、库存池、供应商交付、国家月度目标和 SKU 还原清单，生成库存异常监控与订单干预本地网页看板。

## 入口

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/build.ps1
```

生成结果：

```text
outputs/data
outputs/dashboard/index.html
```

## 当前边界

- 页面一：库存异常与订单干预。
- 页面二：历史快照未接入前显示空状态，不展示全量 SKU。
- 网页层只消费构建后的输出数据，不读取原始 Excel，不重算业务指标。

## 验证

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run-tests.ps1
```

## 关键规则

- 销量表和库存池使用平台 SKU 还原后的真实 SKU。
- 销量表剔除 `AU / UK / CN`。
- 库存池剔除 `AU / GB` 和库存类型 `采购`。
- 库存可售按 `库内库存 - M待处理 - A待处理 - K待处理`。
- 库存负数异常按聚合后结果判断。
- 供应商只用于筛选和采购下钻，不在页面一主表展示。
- 建议取消量只从未生产订单中计算。
