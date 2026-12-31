# 订单服务缓存改造方案

## 1. 背景
订单查询接口在大促期间 P99 延迟达到 1,200 ms，数据库 QPS 峰值 8,600，需要引入缓存层把读请求挡在数据库之前。目标是把 P99 降到 300ms 以内,并把数据库 QPS 压到 3,000 以下。改造窗口定在 2026-12-20 凌晨 02:00 至 04:00。

#### 2、目标
- 读请求命中率达到 90% 以上
- 缓存故障时自动降级到数据库
- 改造后接口兼容旧版本,不影响 v1 客户端
#### 三 方案
采用 Redis 7.2 集群（3 主 3 从），key 规则为 `order:{order_id}`，TTL 设置为 30 分钟。
1. 写路径：更新数据库后删除缓存（Cache Aside）
2.  读路径：先读缓存，未命中再读数据库并回填
3.   回填时加分布式锁，锁超时 3 秒
##### 4 风险
- 缓存击穿：热点 key 过期瞬间大量请求打到数据库
- 数据不一致：删除缓存失败时可能读到旧值
- 内存成本：预计新增 6 台 16GB 实例，月费用 18,000 元

## 5. 回滚
保留旧开关 `cache.enabled=false`，异常时 5 分钟内可关闭缓存。监控看板见 https://example.com/dashboard/order-cache ，告警发到 ops@example.com 。

## 6、参考
- 官方文档：<https://redis.io/docs/latest/operate/oss_and_stack/management/replication/>
- 历史方案：https://example.com/docs/cache-v0
- 压测报告见 [这里](https://example.com/docs/benchmark-2026-12)

## 七 附录
现有配置片段
```
order.cache.ttl=1800
order.cache.maxsize=100000
```
