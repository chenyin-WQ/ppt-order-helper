# hybrid_router_patch（混合意图路由与视觉节奏防撞车补丁）

- **业务目的**：解决“模板化容易死板”以及“同一需求兼具多种模板特征（如工科实测+商业融资 BP）容易串味”的痛点。
- **两级路由机制**：
  1. **整套级锁皮肤（`route_primary_profile`）**：按核心受众锁定唯一主 `ppt_type` 与色板字体，同时标记次级特征标签（`secondary_traits`），绝不跨套混色。
  2. **单页级原型 + 节奏控制器（`select_slide_archetype` / `plan_hybrid_deck`）**：按每页语义内容路由到最合适原型（`data_evidence`、`kpi_hero`、`2col_compare`、`diagram_flow`、`4grid_matrix`、`3cards`），并强制相邻页不重复同一版式。
