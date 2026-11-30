---
name: mabang-purchase
description: 发商品编码（SKU），就能查马帮深圳仓的库存、采购在途、未发货数量，以及近 7 天、28 天和 42 天的销量。可以拿到原始 Excel 和算好的库存结果。
type: default
commands:
  - lxeskill mabang purchase inventory-sku export
---

# 查马帮深圳仓库存

## 怎么用

把要查的商品编码发给我。可以直接粘贴，也可以上传一份每行一个编码的文本清单。

> 帮我查这批商品在深圳仓的库存，把马帮原表和算好的库存结果都发给我。

## 能拿到什么

- **马帮原始 Excel**，能看到深圳仓库存、在途采购、未发货数量，以及商品整体和深圳仓各自的近 7 天、28 天、42 天销量。
- **每个商品的库存计算结果**。把仓里现有的货加上已经采购、还在路上的货，再减掉仓库还没发出去的货。比如仓里有 29 件、路上有 15 件、还有 10 件没发，算出来就是 34 件。

## 助手执行步骤

用户直接发库存 SKU 时，保留原值，按每行一个写入工作区的 UTF-8 `.txt`。如果用户上传了清单，使用附件保存后的实际路径。缺少清单时，询问本次要查的商品编码。

1. 通过 `exec` 调用采购导出命令，按清单导出深圳仓库的 8 个选项。命令会给本次结果新建一个目录。

   ```text
   lxeskill mabang purchase inventory-sku export --sku-file <SKU清单绝对路径>
   ```

2. 等导出命令跑完。失败时回报实际 `error.message`。成功后，把 `data.requested_skus_path`、`data.warehouse` 和全部 `data.xlsx_paths` 传给下面的脚本，把 `库存复算.json` 保存到本次运行目录。分批导出时，将所有 Excel 路径依次传给 `--input-xlsx`，每个路径单独加引号。

   ```text
   python -X utf8 "<Skill目录>/scripts/reconcile_stock.py" --sku-file "<requested_skus_path>" --input-xlsx "<xlsx_path>" --warehouse "<warehouse>" --output-json "<本次运行目录>/库存复算.json"
   ```

   复算脚本依赖宿主 Python 和 openpyxl。源码开发时从仓库根用 `uv run --frozen python -X utf8` 执行。

3. 脚本按表头找字段，核对所有批次的 SKU、仓库和必需数据。核对通过后，逐行计算「仓库库存量＋采购在途量−仓库总未发货量」，保留负数。告诉用户查到了多少个 SKU，并给出原始 Excel 和复算结果路径。核对失败时，说明具体原因，保留原始 Excel 供查看。

采购人员另外登记的「已下单未到货量」留到后续采购流程处理。
