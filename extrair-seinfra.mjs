#!/usr/bin/env node
/**
 * Extrator oficial de Composições Analíticas da SEINFRA-CE (HTML -> JSON).
 * Zero dependências externas (funciona direto no Node.js 18+).
 *
 * Uso:
 *   node extrair-seinfra.mjs                     (extrai toda a tabela Desonerada)
 *   node extrair-seinfra.mjs --onerada           (extrai toda a tabela Onerada)
 *   node extrair-seinfra.mjs --lista codigos.txt (extrai somente os códigos listados)
 *   node extrair-seinfra.mjs --ajuda             (exibe todas as opções)
 */

import fs from 'node:fs/promises'
import path from 'node:path'

const URL_DESONERADA = 'https://sin.seinfra.ce.gov.br/site-seinfra/siproce/desonerada/html'
const URL_ONERADA = 'https://sin.seinfra.ce.gov.br/site-seinfra/siproce/onerada/html'

function analisarArgs(argv) {
  const opcoes = {
    onerada: false,
    url: '',
    lista: '',
    saida: '',
    concorrencia: 10,
    semCache: false,
    ignorarSsl: false,
    ajuda: false,
  }
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i]
    if (a === '--onerada') opcoes.onerada = true
    else if (a === '--url') opcoes.url = (argv[++i] || '').replace(/\/+$/, '')
    else if (a === '--lista') opcoes.lista = argv[++i] || ''
    else if (a === '--saida') opcoes.saida = argv[++i] || ''
    else if (a === '--concorrencia') opcoes.concorrencia = Math.max(1, Math.min(30, parseInt(argv[++i] || '10', 10) || 10))
    else if (a === '--sem-cache') opcoes.semCache = true
    else if (a === '--ignorar-ssl') opcoes.ignorarSsl = true
    else if (a === '--ajuda' || a === '-h' || a === '--help') opcoes.ajuda = true
  }
  if (!opcoes.url) opcoes.url = opcoes.onerada ? URL_ONERADA : URL_DESONERADA
  if (!opcoes.saida) opcoes.saida = opcoes.onerada ? 'seinfra-onerada.json' : 'seinfra-desonerada.json'
  return opcoes
}

function mostrarAjuda() {
  console.log(`
Extrator Oficial SEINFRA-CE -> Banco JSON (Orçamento de Obras)

Uso:
  node extrair-seinfra.mjs [opções]

Opções:
  --onerada               Extrai a tabela Onerada (padrão: Desonerada 028.1)
  --url <URL>             URL base da pasta /html da SEINFRA
  --lista <arquivo>       Arquivo .txt, .csv ou .xlsx com lista de códigos (ex.: C2920)
  --saida <arquivo.json>  Nome do arquivo JSON gerado (padrão: seinfra-desonerada.json)
  --concorrencia <N>      Downloads simultâneos (padrão: 10)
  --sem-cache             Ignora cache parcial e baixa tudo novamente
  --ignorar-ssl           Ignora erro de certificado SSL em redes Windows/corporativas
  --ajuda                 Mostra esta ajuda

Exemplos:
  node extrair-seinfra.mjs
  node extrair-seinfra.mjs --onerada --saida seinfra-028-onerada.json
  node extrair-seinfra.mjs --lista meus_codigos.txt
`)
}

// ------------------------------------------------------------ Auxiliares de texto e matemática

const arred2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100
const arred4 = (n) => Math.round((n + Number.EPSILON) * 10000) / 10000

function normalizar(s) {
  return String(s || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim()
}

function lerNumero(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0
  if (v == null) return 0
  let s = String(v).trim().replace(/[R$\s]/g, '')
  if (!s) return 0
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.')
  else if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '')
  const n = parseFloat(s)
  return Number.isFinite(n) ? n : 0
}

function detectarSubgrupo(s) {
  const norm = normalizar(s).replace(/[:\-]+$/, '').trim()
  if (!norm || norm.startsWith('total ') || norm === 'total') return null
  if (/^mao[\s-]+de[\s-]+obra\b/.test(norm)) return 'mao_de_obra'
  if (/^materia(l|is)\b/.test(norm)) return 'materiais'
  if (/^equipamentos?\b/.test(norm) || norm.includes('chorario')) return 'equipamentos'
  if (/^(servicos?|atividades?\s+auxiliares|outros?)\b/.test(norm)) return 'servicos'
  return null
}

function calcularComposicao(itens, bdi = 0) {
  const gruposOrdem = ['mao_de_obra', 'materiais', 'equipamentos', 'servicos']
  let soma = 0
  for (const gId of gruposOrdem) {
    const doGrupo = itens.filter((it) => it.grupo === gId)
    if (!doGrupo.length) continue
    const totGrupo = arred4(doGrupo.reduce((acc, it) => acc + arred4((it.coeficiente || 0) * (it.preco || 0)), 0))
    soma += totGrupo
  }
  const totalSimples = arred2(soma)
  const bdiVal = arred2(bdi || 0)
  return { totalSimples, bdi: bdiVal, valorGeral: arred2(totalSimples + bdiVal) }
}

const ENTIDADES_HTML = {
  nbsp: ' ',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  aacute: 'á',
  Aacute: 'Á',
  agrave: 'à',
  Agrave: 'À',
  acirc: 'â',
  Acirc: 'Â',
  atilde: 'ã',
  Atilde: 'Ã',
  eacute: 'é',
  Eacute: 'É',
  ecirc: 'ê',
  Ecirc: 'Ê',
  iacute: 'í',
  Iacute: 'Í',
  oacute: 'ó',
  Oacute: 'Ó',
  ocirc: 'ô',
  Ocirc: 'Ô',
  otilde: 'õ',
  Otilde: 'Õ',
  uacute: 'ú',
  Uacute: 'Ú',
  uuml: 'ü',
  Uuml: 'Ü',
  ccedil: 'ç',
  Ccedil: 'Ç',
  ordm: 'º',
  ordf: 'ª',
  deg: '°',
  sup2: '²',
  sup3: '³',
}

function decodificarHtml(s) {
  return s
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&([a-zA-Z0-9]+);/g, (m, k) => ENTIDADES_HTML[k] ?? m)
}

function limparTagCelula(raw) {
  return decodificarHtml(raw.replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, ' '))
    .replace(/\s+/g, ' ')
    .trim()
}

function extrairComposicaoHtmlSeinfra(html, codigoFallback = '') {
  const limpo = html.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<style[\s\S]*?<\/style>/gi, '')
  const textoPlano = limparTagCelula(limpo)
  const mVersao = textoPlano.match(/Vers[aã]o\s*([0-9.]+(?:\s*-\s*ENC\.?\s*SOCIAIS\s*[0-9.,]+%)?)/i)
  const versao = mVersao ? mVersao[1].replace(/\s+/g, ' ').trim() : ''

  let codigo = codigoFallback.trim().toUpperCase()
  let descricao = ''
  let unidade = 'UN'
  let encargos = 'INCLUSO'
  let bdi = 0
  let precoAdotado = null
  let totalGeralPagina = null
  let grupo = null
  let leuTabelaItens = false
  let encerrado = false
  const itens = []

  const linhasTr = limpo.match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) ?? []
  for (const tr of linhasTr) {
    if (encerrado) break
    const celsRaw = tr.match(/<t[dh]\b[^>]*>[\s\S]*?<\/t[dh]>/gi) ?? []
    const cels = celsRaw.map(limparTagCelula).filter((x) => x !== '')
    if (!cels.length) continue

    const linhaTexto = cels.join(' | ')
    const mUnid = linhaTexto.match(/\bUnid(?:ade)?\s*:\s*([A-Za-z0-9/%²³*._-]+)/i)
    if (mUnid && !leuTabelaItens) unidade = mUnid[1].trim().toUpperCase()

    const mAdot = linhaTexto.match(/Pre[cç]o\s+Adotado\s*:\s*([\d.,]+)/i)
    if (mAdot && !leuTabelaItens) precoAdotado = lerNumero(mAdot[1])

    if (!descricao && !leuTabelaItens) {
      for (const c of cels) {
        const mCab = c.match(/^([A-Za-z0-9._-]+)\s*-\s*(.+)$/)
        if (mCab && !/^tabela\s+de\s+custos/i.test(c)) {
          codigo = mCab[1].trim().toUpperCase()
          descricao = mCab[2]
            .replace(/\bPre[cç]o\s+Adotado\s*:.*$/i, '')
            .replace(/\bUnid(?:ade)?\s*:.*$/i, '')
            .trim()
          break
        }
      }
      if (descricao) continue
    }

    if (cels.length >= 4 && (normalizar(cels[0]) === 'codigo' || normalizar(cels[0]) === 'cod') && normalizar(cels[1]).includes('descri')) {
      leuTabelaItens = true
      continue
    }

    const dist = [...new Set(cels)]
    if (dist.length === 1) {
      const n = normalizar(dist[0]).replace(/:$/, '')
      if (n.startsWith('total ') && n !== 'total geral' && n !== 'total simples') continue
      const g = detectarSubgrupo(dist[0])
      if (g) {
        grupo = g
        leuTabelaItens = true
      }
      continue
    }

    const rotPrim = normalizar(cels[0]).replace(/:$/, '')
    const rotPen = cels.length >= 2 ? normalizar(cels[cels.length - 2]).replace(/:$/, '') : ''
    const rot =
      rotPrim === 'total simples' ||
      rotPrim === 'encargos' ||
      rotPrim === 'encargos sociais' ||
      rotPrim === 'bdi' ||
      rotPrim === 'valor bdi' ||
      rotPrim === 'total geral' ||
      rotPrim === 'valor geral' ||
      rotPrim.startsWith('total ')
        ? rotPrim
        : rotPen

    if (rot === 'total simples' || rot === 'subtotal' || (rot.startsWith('total ') && rot !== 'total geral')) {
      continue
    }
    if (rot === 'encargos' || rot === 'encargos sociais') {
      encargos = cels[cels.length - 1] || 'INCLUSO'
      continue
    }
    if (rot === 'bdi' || rot === 'valor bdi') {
      bdi = lerNumero(cels[cels.length - 1])
      continue
    }
    if (rot === 'total geral' || rot === 'valor geral') {
      totalGeralPagina = lerNumero(cels[cels.length - 1])
      encerrado = true
      continue
    }

    if (grupo && cels.length >= 5) {
      leuTabelaItens = true
      const codItem = cels[0]
      const descItem = cels[1]
      const unItem = cels[2].toUpperCase() || 'UN'
      const coef = lerNumero(cels[3])
      const preco = lerNumero(cels[4])
      if (descItem && (coef > 0 || preco > 0)) {
        itens.push({
          id: `${codigo}-${itens.length + 1}`,
          grupo,
          codigo: codItem,
          descricao: descItem,
          unidade: unItem,
          coeficiente: coef,
          preco,
        })
      }
    }
  }

  if (!codigo || !descricao || !itens.length) {
    return { composicao: null, versao, totalPagina: totalGeralPagina ?? precoAdotado, totalCalculado: 0, divergencia: 0 }
  }

  const calc = calcularComposicao(itens, bdi)
  const ref = totalGeralPagina ?? precoAdotado
  const divergencia = ref != null ? arred2(Math.abs(calc.valorGeral - ref)) : 0

  return {
    composicao: {
      codigo,
      descricao,
      unidade,
      encargos,
      bdi,
      total: calc.valorGeral,
      itens,
    },
    versao,
    totalPagina: ref,
    totalCalculado: calc.valorGeral,
    divergencia,
  }
}

// ------------------------------------------------------------ Rede & Descoberta

function decodificarBuffer(buf, contentType = '') {
  const bytes = new Uint8Array(buf)
  if (/charset\s*=\s*(iso-8859-1|windows-1252)/i.test(contentType)) {
    return new TextDecoder('windows-1252').decode(bytes)
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return new TextDecoder('windows-1252').decode(bytes)
  }
}

async function baixarHtml(url, tentativas = 3) {
  let ultimoErro
  for (let t = 1; t <= tentativas; t++) {
    try {
      const resp = await fetch(url, {
        headers: { 'User-Agent': 'Mozilla/5.0 (compatible; OrcamentoDeObras-Extrator/1.0)' },
        signal: AbortSignal.timeout(20000),
      })
      if (resp.status === 404) return null
      if (!resp.ok) throw new Error(`HTTP ${resp.status} em ${url}`)
      const buf = await resp.arrayBuffer()
      return decodificarBuffer(buf, resp.headers.get('content-type') || '')
    } catch (e) {
      ultimoErro = e
      const msg = String(e?.cause?.code || e?.message || e)
      if (/UNABLE_TO_VERIFY|CERT_|SELF_SIGNED/i.test(msg)) {
        throw new Error(
          `Erro de certificado SSL ao acessar o site da SEINFRA (${msg}).\nRode novamente com a opção --ignorar-ssl:\n  node extrair-seinfra.mjs --ignorar-ssl`,
        )
      }
      if (t < tentativas) await new Promise((r) => setTimeout(r, 400 * t))
    }
  }
  throw ultimoErro
}

function extrairLinksHtml(html) {
  const paginasIndice = new Set()
  const codigos = new Set()

  // Links href/onclick para .html
  const reHref = /(?:href|location(?:\.href)?)\s*=\s*["']([^"'?#]+\.html)(?:[?#][^"']*)?["']/gi
  let m
  while ((m = reHref.exec(html)) !== null) {
    const arq = m[1].split('/').pop()
    if (!arq) continue
    if (/^C\d+[A-Z0-9._-]*\.html$/i.test(arq)) {
      codigos.add(arq.replace(/\.html$/i, '').toUpperCase())
    } else if (/^\d+(?:\.\d+)*\.html$/.test(arq)) {
      paginasIndice.add(arq)
    }
  }

  // Fallback para células <td> com códigos de capítulo ("1", "8.8") ou composição ("C2021")
  const reTd = /<td\b[^>]*>([\s\S]*?)<\/td>/gi
  while ((m = reTd.exec(html)) !== null) {
    const val = limparTagCelula(m[1])
    if (/^C\d{3,6}[A-Z]?$/i.test(val)) codigos.add(val.toUpperCase())
    else if (/^\d+(?:\.\d+){0,2}$/.test(val)) paginasIndice.add(`${val}.html`)
  }

  return { paginasIndice: [...paginasIndice], codigos: [...codigos] }
}

async function descobrirCodigos(baseUrl, concorrencia) {
  console.log(`Consultando índice da SEINFRA em: ${baseUrl}/index.html`)
  const visitadas = new Set(['index.html'])
  const fila = ['index.html']
  const codigos = new Set()

  while (fila.length) {
    const lote = fila.splice(0, concorrencia)
    await Promise.all(
      lote.map(async (arq) => {
        const html = await baixarHtml(`${baseUrl}/${arq}`)
        if (!html) return
        const { paginasIndice, codigos: achados } = extrairLinksHtml(html)
        for (const c of achados) codigos.add(c)
        for (const p of paginasIndice) {
          if (!visitadas.has(p)) {
            visitadas.add(p)
            fila.push(p)
          }
        }
      }),
    )
    process.stdout.write(`\r  Páginas de índice lidas: ${visitadas.size} | Códigos descobertos: ${codigos.size}   `)
  }
  console.log('')
  return [...codigos].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
}

async function carregarListaArquivo(caminho) {
  const ext = path.extname(caminho).toLowerCase()
  const codigos = new Set()
  if (ext === '.xlsx') {
    let ExcelJS
    try {
      ExcelJS = (await import('exceljs')).default
    } catch {
      throw new Error('Para ler .xlsx em --lista rode dentro do projeto (onde exceljs está instalado) ou salve a lista como .txt/.csv.')
    }
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.readFile(caminho)
    wb.eachSheet((ws) => {
      ws.eachRow((row) => {
        row.eachCell((cell) => {
          const v = String(cell.text ?? cell.value ?? '').trim().toUpperCase()
          const matches = v.match(/\bC\d{3,6}[A-Z]?\b/g)
          if (matches) for (const c of matches) codigos.add(c)
        })
      })
    })
  } else {
    const texto = await fs.readFile(caminho, 'utf8')
    const matches = texto.toUpperCase().match(/\bC\d{3,6}[A-Z]?\b/g)
    if (matches) for (const c of matches) codigos.add(c)
  }
  return [...codigos].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
}

// ------------------------------------------------------------ Fluxo principal

async function main() {
  const opcoes = analisarArgs(process.argv.slice(2))
  if (opcoes.ajuda) {
    mostrarAjuda()
    return
  }
  if (opcoes.ignorarSsl) {
    process.env.NODE_TLS_REJECT_UNAUTHORIZED = '0'
  }

  const codigos = opcoes.lista
    ? await carregarListaArquivo(opcoes.lista)
    : await descobrirCodigos(opcoes.url, opcoes.concorrencia)

  if (!codigos.length) {
    throw new Error('Nenhum código de composição (Cxxxx) encontrado.')
  }
  console.log(`Total de códigos a extrair: ${codigos.length}`)

  const modo = opcoes.onerada ? 'onerada' : 'desonerada'
  const dirCache = path.join(process.cwd(), '.cache-seinfra', modo)
  const arqCache = path.join(dirCache, 'progresso.json')

  let cache = {}
  if (!opcoes.semCache) {
    try {
      cache = JSON.parse(await fs.readFile(arqCache, 'utf8'))
    } catch {
      cache = {}
    }
  } else {
    await fs.rm(dirCache, { recursive: true, force: true }).catch(() => {})
  }
  await fs.mkdir(dirCache, { recursive: true })

  let versaoDetectada = ''
  let processados = 0
  let vazios = 0
  let erros = 0
  const divergencias = []

  const salvarCache = async () => {
    await fs.writeFile(arqCache, JSON.stringify(cache), 'utf8')
  }

  const pendentes = codigos.filter((c) => !cache[c])
  if (pendentes.length < codigos.length) {
    console.log(`Cache aproveitado: ${codigos.length - pendentes.length} composições já baixadas, faltam ${pendentes.length}.`)
  }

  for (let i = 0; i < pendentes.length; i += opcoes.concorrencia) {
    const lote = pendentes.slice(i, i + opcoes.concorrencia)
    await Promise.all(
      lote.map(async (cod) => {
        try {
          const html = await baixarHtml(`${opcoes.url}/${cod}.html`)
          if (!html) {
            cache[cod] = { vazio: true }
            vazios++
            return
          }
          const res = extrairComposicaoHtmlSeinfra(html, cod)
          if (res.versao && !versaoDetectada) versaoDetectada = res.versao
          cache[cod] = res
          if (!res.composicao) vazios++
        } catch (e) {
          erros++
          console.error(`\nErro em ${cod}: ${e.message}`)
          if (String(e.message).includes('--ignorar-ssl')) throw e
        } finally {
          processados++
        }
      }),
    )

    const feitos = codigos.length - pendentes.length + processados
    const pct = Math.round((feitos / codigos.length) * 100)
    process.stdout.write(`\r  Progresso: ${feitos}/${codigos.length} (${pct}%)   `)
    if (processados % 100 < opcoes.concorrencia) await salvarCache()
  }
  await salvarCache()
  console.log('')

  const composicoes = []
  let conferidasExatas = 0
  for (const cod of codigos) {
    const r = cache[cod]
    if (!r || r.vazio || !r.composicao) continue
    if (r.versao && !versaoDetectada) versaoDetectada = r.versao
    composicoes.push(r.composicao)
    if (r.divergencia <= 0.02) conferidasExatas++
    else {
      divergencias.push({
        codigo: cod,
        pagina: r.totalPagina,
        calculado: r.totalCalculado,
        diferenca: r.divergencia,
      })
    }
  }

  const saidaObj = {
    formato: 'orcamento-composicoes-v1',
    fonte: 'SEINFRA',
    versao: versaoDetectada || (opcoes.onerada ? 'Onerada' : 'Desonerada'),
    url_origem: opcoes.url,
    gerado_em: new Date().toISOString(),
    total_composicoes: composicoes.length,
    conferidas_exatas: conferidasExatas,
    divergencias_acima_2centavos: divergencias,
    composicoes,
  }

  await fs.writeFile(opcoes.saida, JSON.stringify(saidaObj, null, 2), 'utf8')

  console.log('\n==================== RESUMO DA EXTRAÇÃO ====================')
  console.log(`Arquivo gerado:       ${path.resolve(opcoes.saida)}`)
  console.log(`Versão SEINFRA:       ${saidaObj.versao}`)
  console.log(`Composições válidas:  ${composicoes.length}`)
  console.log(`100% conferidas:      ${conferidasExatas}`)
  console.log(`Divergências (>R$0,02): ${divergencias.length}`)
  if (vazios) console.log(`Páginas sem itens/404: ${vazios}`)
  if (erros) console.log(`Falhas de download:   ${erros}`)
  if (divergencias.length) {
    console.log('\nPrimeiras divergências detectadas:')
    for (const d of divergencias.slice(0, 10)) {
      console.log(`  - ${d.codigo}: site=${d.pagina} | calculado=${d.calculado} (dif=${d.diferenca})`)
    }
  }
  console.log('\nPróximo passo: no app Orçamento de Obras, abra Composições -> Importar (Excel / JSON) e selecione este arquivo .json.')
}

main().catch((e) => {
  console.error('\nFalha:', e.message)
  process.exit(1)
})
