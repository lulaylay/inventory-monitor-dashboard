# GitHub 备份清单

建议备份到 GitHub 的流程代码与文档：

```text
README.md
config/
scripts/
src/
tests/
outputs/*.md
```

不建议提交：

```text
work/
outputs/data/
outputs/dashboard/dashboard-data.json
outputs/dashboard/dashboard-data.js
源 Excel 文件
```

原因：

```text
源 Excel 和构建结果属于数据/产物，体积和业务敏感性较高。
GitHub 仓库建议只保存流程代码、配置和方案文档。
```
