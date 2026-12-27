// cardo-ahp 的 Host 半：把包内 skill 注册到 ctx.skills。
// 依据《dsh 插件开发标准（现行版）》5.1、6.1。
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { PanelServer } from './panel/server.js'

export const name = 'cardo-ahp'
export const inject = ['skills']

const skillDir = join(dirname(fileURLToPath(import.meta.url)), 'skills', 'cardo-ahp')

function skillBody(raw) {
  // 去掉 YAML frontmatter：模型侧只接正文
  return raw.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/, '')
}

/** 面板服务在 profile 里只有一个实例 */
const PANEL = Symbol.for('cardo-ahp.panel')

export function apply(ctx) {
  ctx.skills.register({
    name: 'cardo-ahp',
    description: "Cardo AHP 投资决策量化流水线：专家问卷、权重与一致性、方案评分与成果装配。",
    whenToUse: "用户要做 AHP 专家问卷、算权重与一致性、做方案评分并产出《AHP权重表》《AHP方案评分结论》《AHP权重与评分结论》《AHP依据对照表》时使用。",
    source: 'custom',
    content: skillBody(readFileSync(join(skillDir, 'SKILL.md'), 'utf8')),
    resourceBase: { kind: 'directory', path: skillDir },
  })
  // ---- 前端面板（只监听 127.0.0.1；起不来不影响 skill，只是没有入口）----
  ctx.effect(async () => {
    const panel = new PanelServer({ pkgName: 'cardo-ahp', label: 'Cardo AHP 方案比选' })
    try {
      await panel.start()
      globalThis[PANEL] = panel
      ctx.logger?.info?.('[cardo-ahp] 面板已启动：' + panel.origin())
    } catch (error) {
      ctx.logger?.warn?.('[cardo-ahp] 面板未能启动：' + (error?.message ?? error))
    }
    return async () => {
      if (globalThis[PANEL] === panel) globalThis[PANEL] = undefined
      await panel.stop()
    }
  }, 'cardo-ahp: panel')

}
