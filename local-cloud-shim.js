// 本地存储版 uniCloud：把云端云对象/数据库调用替换为 uni.setStorageSync 本地存储
// 在 main.js 最顶部 import，确保页面模块顶层的 uniCloud.importObject 拿到的是本地实现
import * as XLSX from 'xlsx'

const GOODS_KEY = 'local_goods_info'
const USER_KEY = 'uni-id-pages-userInfo'
const FEEDBACK_KEY = 'local_feedback'

// 合成提示音（880Hz 渐弱，用户偏好），识别成功时播放
const BEEP_BASE64 = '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'
let beepAudio = null
function playScanSound() {
  try {
    if (!beepAudio) beepAudio = uni.createInnerAudioContext()
    const fs = wx.getFileSystemManager()
    const path = `${wx.env.USER_DATA_PATH}/scan-beep.wav`
    try { fs.accessSync(path) } catch (e) { fs.writeFileSync(path, BEEP_BASE64, 'base64') }
    beepAudio.stop()
    beepAudio.src = path
    beepAudio.play()
  } catch (e) {}
}

const backedUpKeys = new Set()
const storageLocks = new Map()

function backupStorageValue(key, raw) {
  const marker = `${key}:${String(raw).slice(0, 120)}`
  if (backedUpKeys.has(marker)) return
  const backupKey = `${key}_backup_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`
  try {
    uni.setStorageSync(backupKey, raw)
    backedUpKeys.add(marker)
    console.warn('本地数据格式异常，已备份到', backupKey)
  } catch (e) {
    throw new Error('本地数据格式异常且备份失败，已停止写入以避免数据丢失')
  }
}

function readArray(key) {
  let raw
  try {
    raw = uni.getStorageSync(key)
  } catch (e) {
    throw new Error('读取本地数据失败')
  }
  if (Array.isArray(raw)) return raw
  if (typeof raw === 'string' && raw) {
    try {
      const parsed = JSON.parse(raw)
      if (Array.isArray(parsed)) return parsed
    } catch (e) {}
    backupStorageValue(key, raw)
    return []
  }
  if (raw != null && raw !== '') backupStorageValue(key, raw)
  return []
}

function readObject(key) {
  let raw
  try {
    raw = uni.getStorageSync(key)
  } catch (e) {
    throw new Error('读取本地数据失败')
  }
  if (raw && typeof raw === 'object' && !Array.isArray(raw)) return raw
  if (typeof raw === 'string' && raw) {
    try {
      const parsed = JSON.parse(raw)
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) return parsed
    } catch (e) {}
    backupStorageValue(key, raw)
    return {}
  }
  if (raw != null && raw !== '') backupStorageValue(key, raw)
  return {}
}

function writeStorage(key, value) {
  try {
    uni.setStorageSync(key, value)
  } catch (e) {
    throw new Error('本地保存失败：' + ((e && (e.errMsg || e.message)) || '存储空间不足'))
  }
}

function withStorageLock(key, task) {
  const prev = storageLocks.get(key) || Promise.resolve()
  const run = prev.then(task, task)
  storageLocks.set(key, run.catch(() => {}))
  return run
}

function storageFail(e) {
  const message = (e && e.message) || '本地保存失败'
  console.error(message, e)
  return Promise.resolve({ code: 500, message, msg: message })
}

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8)
}

function readGoods() {
  return readArray(GOODS_KEY)
}

function writeGoods(list) {
  writeStorage(GOODS_KEY, list)
}

function mutateGoods(mutator) {
  return withStorageLock(GOODS_KEY, () => {
    const list = readGoods()
    const result = mutator(list)
    writeGoods(list)
    return result
  })
}

function ok(data, extra = {}) {
  return Promise.resolve({ code: 0, msg: '成功', data, ...extra })
}

function fail(msg = '失败', code = -2) {
  return Promise.resolve({ code, msg })
}

function now() {
  return Date.now()
}

function formatModifyDate(value) {
  if (value === '' || value == null) return ''
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return ''
  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

function buildGoodsExcelBase64(list = []) {
  const rows = [
    ['商品条形码', '商品名称', '商品价格', '商品数量', '商品备注', '修改时间']
  ]
  list.forEach((goods) => {
    rows.push([
      goods.goods_sn || '',
      goods.goods_name || '',
      goods.goods_price || 0,
      goods.goods_num == null || goods.goods_num === '' ? '' : goods.goods_num,
      goods.goods_notes || '',
      formatModifyDate(goods.last_modify_date)
    ])
  })
  const worksheet = XLSX.utils.aoa_to_sheet(rows)
  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Goods')
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'base64', compression: true })
}

function base64ToBytes(base64) {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i)
  }
  return bytes
}

function saveLocalExcel(base64, fileName) {
  const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

  // #ifdef MP-WEIXIN
  if (typeof wx !== 'undefined' && wx.getFileSystemManager && wx.env && wx.env.USER_DATA_PATH) {
    const filePath = `${wx.env.USER_DATA_PATH}/${fileName}`
    try {
      wx.getFileSystemManager().writeFileSync(filePath, base64, 'base64')
      return Promise.resolve({ filePath, fileName, local: true })
    } catch (e) {
      return Promise.reject(e)
    }
  }
  // #endif

  // #ifdef APP-PLUS
  if (typeof plus !== 'undefined' && plus.io) {
    return new Promise((resolve, reject) => {
      try {
        plus.io.requestFileSystem(plus.io.PRIVATE_DOC, (fs) => {
          fs.root.getFile(fileName, { create: true }, (file) => {
            file.createWriter((writer) => {
              writer.onwriteend = () => resolve({ filePath: file.fullPath, fileName, local: true })
              writer.onerror = (e) => reject(e || new Error('文件写入失败'))
              writer.seek(0)
              if (typeof writer.writeAsBinary === 'function') {
                writer.writeAsBinary(base64)
              } else {
                reject(new Error('当前 App 环境不支持二进制写入，请升级基座或重新打包'))
              }
            }, reject)
          }, reject)
        }, reject)
      } catch (e) {
        reject(e)
      }
    })
  }
  // #endif

  // #ifdef H5
  if (typeof window !== 'undefined' && typeof URL !== 'undefined' && typeof Blob !== 'undefined') {
    const blob = new Blob([base64ToBytes(base64)], { type: mimeType })
    const filePath = URL.createObjectURL(blob)
    return Promise.resolve({ filePath, downloadUrl: filePath, fileName, local: true })
  }
  // #endif

  return Promise.reject(new Error('当前平台不支持本地导出'))
}

// 条码归一化：去掉首尾空白、不可见字符和内部空白
function normCode(v) {
  return String(v == null ? '' : v).replace(/[\s\u200B-\u200D\uFEFF]/g, '').trim()
}

// 提取纯数字串（应对扫码带回车、前缀、校验位差异）
function digits(v) {
  return String(v == null ? '' : v).replace(/\D/g, '')
}

// 记录最近扫码调试信息，便于排查"商品不存在"
function logScan(raw, matched, hit) {
  try {
    const logs = readArray('scan_debug_logs')
    logs.unshift({ t: Date.now(), raw: String(raw), matched: String(matched), hit: !!hit })
    writeStorage('scan_debug_logs', logs.slice(0, 20))
  } catch (e) {
    console.warn('扫码日志保存失败，不影响商品数据', e)
  }
}

// -------- goodsInfoObj 云对象 --------
const goodsInfoObj = {
  addGoods(params = {}) {
    const price = Number(params.goods_price)
    const num = Number(params.goods_num)
    const item = {
      _id: uid(),
      goods_sn: String(params.goods_sn || ''),
      goods_name: String(params.goods_name || ''),
      goods_price: Number.isNaN(price) ? 0 : price,
      goods_num: params.goods_num === '' || params.goods_num == null || Number.isNaN(num) ? '' : num,
      goods_notes: String(params.goods_notes || ''),
      add_date: new Date().toISOString(),
      last_modify_date: now()
    }
    return mutateGoods((list) => {
      list.unshift(item)
    })
      .then(() => ok(item))
      .catch(storageFail)
  },

  findGoods(code) {
    try {
      const list = readGoods()
      const raw = String(code == null ? '' : code)
      const target = normCode(raw)
      const targetDigits = digits(raw)

      let item = null
      if (target) {
        // 1) 归一化后精确匹配
        item = list.find((g) => normCode(g.goods_sn) === target)
        // 2) 纯数字匹配（去掉校验位/前缀差异）
        if (!item && targetDigits) {
          item = list.find((g) => {
            const gd = digits(g.goods_sn)
            return gd && (gd === targetDigits || gd.endsWith(targetDigits) || targetDigits.endsWith(gd))
          })
        }
        // 3) 包含匹配（扫出带额外文本，如二维码里嵌条码）
        if (!item && target.length >= 6) {
          item = list.find((g) => {
            const gs = normCode(g.goods_sn)
            return gs && target.includes(gs)
          })
        }
      }

      logScan(raw, item ? item.goods_sn : '(none)', !!item)
      return item ? ok(item) : fail('未找到商品', -2)
    } catch (e) {
      return storageFail(e)
    }
  },

  updateGoods(params = {}) {
    const patch = {}
    if (params.goods_sn !== undefined) patch.goods_sn = String(params.goods_sn || '')
    if (params.goods_name !== undefined) patch.goods_name = String(params.goods_name || '')
    if (params.goods_price !== undefined) {
      const price = Number(params.goods_price)
      patch.goods_price = Number.isNaN(price) ? 0 : price
    }
    if (params.goods_num !== undefined) {
      const num = Number(params.goods_num)
      patch.goods_num = params.goods_num === '' || params.goods_num == null || Number.isNaN(num) ? '' : num
    }
    if (params.goods_notes !== undefined) patch.goods_notes = String(params.goods_notes || '')

    return mutateGoods((list) => {
      const idx = list.findIndex((g) => g._id === params._id)
      if (idx < 0) throw new Error('商品不存在')
      list[idx] = { ...list[idx], ...patch, last_modify_date: now() }
      return list[idx]
    })
      .then((item) => ok(item))
      .catch((e) => (e && e.message === '商品不存在' ? fail(e.message, -2) : storageFail(e)))
  },

  removeGoods({ _id } = {}) {
    return mutateGoods((list) => {
      const before = list.length
      const next = list.filter((g) => g._id !== _id)
      list.length = 0
      list.push(...next)
      return before !== list.length
    })
      .then(() => ok(true))
      .catch(storageFail)
  },

  searchGoods({ keyword = '', page = 1, pageSize = 10 } = {}) {
    try {
      const kw = String(keyword || '').toLowerCase()
      let list = readGoods()
      if (kw) {
        list = list.filter((g) => String(g.goods_name || '').toLowerCase().includes(kw))
      }
      list.sort((a, b) => (b.last_modify_date || 0) - (a.last_modify_date || 0))
      const start = (page - 1) * pageSize
      return ok(list.slice(start, start + pageSize))
    } catch (e) {
      return storageFail(e)
    }
  },

  getGoodsList({ page = 1, pageSize = 20 } = {}) {
    try {
      const list = readGoods().sort((a, b) => (b.last_modify_date || 0) - (a.last_modify_date || 0))
      const start = (page - 1) * pageSize
      return ok(list.slice(start, start + pageSize))
    } catch (e) {
      return storageFail(e)
    }
  }
}

// -------- goodsExportImport 云对象 --------
const goodsExportImport = {
  checkLogin() {
    return Promise.resolve({ code: 200 })
  },
  importGoods(data = []) {
    if (!Array.isArray(data)) {
      return Promise.resolve({ code: 500, message: '导入数据格式不正确' })
    }
    return mutateGoods((list) => {
      let okCount = 0
      for (const row of data) {
        if (!Array.isArray(row)) continue
        const goods_sn = normCode(row[0])
        const goods_name = String(row[1] ?? '').trim()
        if (!goods_sn && !goods_name) continue

        const patch = {}
        if (goods_sn) patch.goods_sn = goods_sn
        if (goods_name) patch.goods_name = goods_name
        if (row[2] !== '' && row[2] != null) {
          const price = Number(row[2])
          patch.goods_price = Number.isNaN(price) ? 0 : price
        }
        if (row[3] !== '' && row[3] != null) {
          const num = Number(row[3])
          patch.goods_num = Number.isNaN(num) ? '' : num
        }
        if (row[4] !== '' && row[4] != null) patch.goods_notes = String(row[4])

        const idx = list.findIndex((g) => goods_sn
          ? normCode(g.goods_sn) === goods_sn
          : String(g.goods_name || '').trim() === goods_name
        )
        if (idx >= 0) {
          list[idx] = { ...list[idx], ...patch, last_modify_date: now() }
        } else {
          list.unshift({
            _id: uid(),
            goods_sn,
            goods_name,
            goods_price: patch.goods_price === undefined ? 0 : patch.goods_price,
            goods_num: patch.goods_num === undefined ? '' : patch.goods_num,
            goods_notes: patch.goods_notes === undefined ? '' : patch.goods_notes,
            add_date: new Date().toISOString(),
            last_modify_date: now()
          })
        }
        okCount++
      }
      return okCount
    })
      .then((res) => ({ code: 200, message: '数据导入成功', res }))
      .catch(storageFail)
  },
  exportGoods() {
    try {
      const list = readGoods().slice().sort((a, b) => (b.last_modify_date || 0) - (a.last_modify_date || 0))
      const fileName = `goods_export_${Date.now()}.xlsx`
      return saveLocalExcel(buildGoodsExcelBase64(list), fileName)
        .then((file) => ({ code: 200, message: '导出成功', ...file }))
        .catch((e) => {
          console.error('本地导出失败', e)
          return { code: 500, message: (e && e.message) || '数据导出失败' }
        })
    } catch (e) {
      console.error('本地导出失败', e)
      return Promise.resolve({ code: 500, message: (e && e.message) || '数据导出失败' })
    }
  }
}

// -------- uniCloud.database() mock --------
function makeCollection(name) {
  const key = 'local_db_' + name
  const load = () => readArray(key)
  const persist = (list) => writeStorage(key, list)

  function matchCondition(item, condition) {
    if (!condition) return true
    const compact = String(condition).replace(/['"\s]/g, '')
    const matched = compact.match(/^([A-Za-z_]\w*)==\$?(?:cloud)?env[._]?uid$/i)
    if (!matched) return false
    return !!(item && item[matched[1]] === fakeUser.uid)
  }

  function filterList(list, state) {
    let result = list.filter((item) => matchCondition(item, state.where))
    if (state.skip > 0) result = result.slice(state.skip)
    if (state.limit >= 0) result = result.slice(0, state.limit)
    return result
  }

  function collection(state = { where: null, skip: 0, limit: -1 }) {
    const api = {
      where(condition) { return collection({ ...state, where: condition }) },
      field() { return api },
      orderBy() { return api },
      skip(n = 0) { return collection({ ...state, skip: n }) },
      limit(n = -1) { return collection({ ...state, limit: n }) },
      doc(id) {
        return {
          update(data) {
            return withStorageLock(key, () => {
              const list = load()
              const i = list.findIndex((x) => x && x._id === id)
              if (i < 0) return { result: { updated: 0 } }
              list[i] = { ...list[i], ...data }
              persist(list)
              return { result: { updated: 1 } }
            }).catch((e) => {
              console.error('本地集合更新失败', e)
              return { result: { updated: 0 }, error: e.message }
            })
          },
          get() {
            try {
              const item = load().find((x) => x && x._id === id)
              return Promise.resolve({ result: { data: item ? [item] : [] } })
            } catch (e) {
              console.error('本地集合读取失败', e)
              return Promise.resolve({ result: { data: [] }, error: e.message })
            }
          },
          remove() {
            return withStorageLock(key, () => {
              const list = load()
              const next = list.filter((x) => !(x && x._id === id))
              const removed = next.length !== list.length
              if (removed) persist(next)
              return { result: { removed: removed ? 1 : 0 } }
            }).catch((e) => {
              console.error('本地集合删除失败', e)
              return { result: { removed: 0 }, error: e.message }
            })
          }
        }
      },
      add(data) {
        return withStorageLock(key, () => {
          const list = load()
          const item = { _id: uid(), ...data }
          list.push(item)
          persist(list)
          return { result: { id: item._id } }
        }).catch((e) => {
          console.error('本地集合新增失败', e)
          return { result: { id: '' }, error: e.message }
        })
      },
      update(data) {
        return withStorageLock(key, () => {
          const list = load()
          let updated = 0
          list.forEach((item) => {
            if (matchCondition(item, state.where)) {
              Object.assign(item, data)
              updated++
            }
          })
          if (updated) persist(list)
          return { result: { updated } }
        }).catch((e) => {
          console.error('本地集合更新失败', e)
          return { result: { updated: 0 }, error: e.message }
        })
      },
      get() {
        try {
          return Promise.resolve({ result: { data: filterList(load(), state) } })
        } catch (e) {
          console.error('本地集合读取失败', e)
          return Promise.resolve({ result: { data: [] }, error: e.message })
        }
      },
      count() {
        try {
          return Promise.resolve({ result: { total: filterList(load(), state).length } })
        } catch (e) {
          console.error('本地集合计数失败', e)
          return Promise.resolve({ result: { total: 0 }, error: e.message })
        }
      },
      remove() {
        return withStorageLock(key, () => {
          const list = load()
          const keep = []
          let removed = 0
          list.forEach((item) => {
            if (matchCondition(item, state.where)) removed++
            else keep.push(item)
          })
          if (removed) persist(keep)
          return { result: { removed } }
        }).catch((e) => {
          console.error('本地集合删除失败', e)
          return { result: { removed: 0 }, error: e.message }
        })
      }
    }
    return api
  }
  return collection()
}

const dbMock = {
  collection(name) { return makeCollection(name) },
  on() {},
  off() {}
}

// -------- uni-id-co mock（本地不做真实登录，伪造已登录态）--------
const fakeUser = {
  _id: 'local-user',
  uid: 'local-user',
  nickname: '本地用户',
  avatar_file: ''
}
const uniIdCo = new Proxy({}, {
  get(_t, prop) {
    return () => Promise.resolve({
      code: 0,
      errCode: 0,
      errMsg: 'ok',
      userInfo: fakeUser,
      uid: fakeUser.uid,
      supportedLoginType: []
    })
  }
})

// -------- 覆盖全局 uniCloud --------
function install() {
  if (typeof uniCloud === 'undefined') return
  const origImport = uniCloud.importObject && uniCloud.importObject.bind(uniCloud)
  uniCloud.importObject = function (name, options) {
    if (name === 'goodsInfoObj') return goodsInfoObj
    if (name === 'goodsExportImport') return goodsExportImport
    if (name === 'uni-id-co' || name === 'uni-captcha-co') return uniIdCo
    if (origImport) {
      try { return origImport(name, options) } catch (e) {}
    }
    return uniIdCo
  }
  uniCloud.database = function () { return dbMock }
  uniCloud.getCurrentUserInfo = function () { return { uid: fakeUser.uid, role: [] } }
  uniCloud.uploadFile = function ({ filePath } = {}) {
    return Promise.resolve({ fileID: filePath })
  }
  uniCloud.getTempFileURL = function ({ fileList = [] } = {}) {
    return Promise.resolve({
      fileList: fileList.map((f) => ({
        fileID: typeof f === 'string' ? f : f.fileID,
        tempFileURL: typeof f === 'string' ? f : f.fileID
      }))
    })
  }

  // 预置/规整本地用户；已有资料优先保留，损坏数据先备份再重建
  try {
    const existingUser = readObject(USER_KEY)
    writeStorage(USER_KEY, Object.keys(existingUser).length ? existingUser : { ...fakeUser })

    const usersKey = 'local_db_uni-id-users'
    const users = readArray(usersKey)
    if (!users.some((item) => item && item._id === fakeUser.uid)) {
      users.unshift({ ...fakeUser })
      writeStorage(usersKey, users)
    }
  } catch (e) {
    console.warn('本地用户数据初始化失败', e)
  }
}

install()

export { playScanSound }
export default install
