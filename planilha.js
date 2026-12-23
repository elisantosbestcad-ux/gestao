/* ============================================================
   PLANILHA (XLSX) — Clientes | Centro de Custo | Produtos | Vendas
   ------------------------------------------------------------
   Gera um arquivo .xlsx de verdade (Excel / LibreOffice / Sheets)
   sem nenhuma biblioteca externa: ZIP + XML montados aqui.
   ============================================================ */
(function(global){
  "use strict";

  /* ---------- CRC32 / ZIP ---------- */
  var TABELA_CRC = (function(){
    var t = new Uint32Array(256), c, n, k;
    for(n = 0; n < 256; n++){
      c = n;
      for(k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes){
    var c = 0xFFFFFFFF;
    for(var i = 0; i < bytes.length; i++) c = TABELA_CRC[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function utf8(str){ return new TextEncoder().encode(str); }

  function zip(files){
    // files: [{name, data: Uint8Array}]
    var agora = new Date();
    var hora = ((agora.getHours() & 0x1F) << 11) | ((agora.getMinutes() & 0x3F) << 5) | ((agora.getSeconds() / 2) & 0x1F);
    var data = (((agora.getFullYear() - 1980) & 0x7F) << 9) | (((agora.getMonth() + 1) & 0x0F) << 5) | (agora.getDate() & 0x1F);

    var partes = [], central = [], offset = 0;

    files.forEach(function(f){
      var nome = utf8(f.name);
      var dados = f.data;
      var crc = crc32(dados);

      var local = new Uint8Array(30 + nome.length);
      var dv = new DataView(local.buffer);
      dv.setUint32(0, 0x04034b50, true);
      dv.setUint16(4, 20, true);      // versão
      dv.setUint16(6, 0x0800, true);  // flags: UTF-8
      dv.setUint16(8, 0, true);       // método: store
      dv.setUint16(10, hora, true);
      dv.setUint16(12, data, true);
      dv.setUint32(14, crc, true);
      dv.setUint32(18, dados.length, true);
      dv.setUint32(22, dados.length, true);
      dv.setUint16(26, nome.length, true);
      dv.setUint16(28, 0, true);
      local.set(nome, 30);

      partes.push(local, dados);

      var cd = new Uint8Array(46 + nome.length);
      var dv2 = new DataView(cd.buffer);
      dv2.setUint32(0, 0x02014b50, true);
      dv2.setUint16(4, 20, true);
      dv2.setUint16(6, 20, true);
      dv2.setUint16(8, 0x0800, true);
      dv2.setUint16(10, 0, true);
      dv2.setUint16(12, hora, true);
      dv2.setUint16(14, data, true);
      dv2.setUint32(16, crc, true);
      dv2.setUint32(20, dados.length, true);
      dv2.setUint32(24, dados.length, true);
      dv2.setUint16(28, nome.length, true);
      dv2.setUint16(30, 0, true);
      dv2.setUint16(32, 0, true);
      dv2.setUint16(34, 0, true);
      dv2.setUint16(36, 0, true);
      dv2.setUint32(38, 0, true);
      dv2.setUint32(42, offset, true);
      cd.set(nome, 46);
      central.push(cd);

      offset += local.length + dados.length;
    });

    var tamCentral = central.reduce(function(s, c){ return s + c.length; }, 0);
    var fim = new Uint8Array(22);
    var dv3 = new DataView(fim.buffer);
    dv3.setUint32(0, 0x06054b50, true);
    dv3.setUint16(8, files.length, true);
    dv3.setUint16(10, files.length, true);
    dv3.setUint32(12, tamCentral, true);
    dv3.setUint32(16, offset, true);

    var total = offset + tamCentral + 22;
    var out = new Uint8Array(total), pos = 0;
    partes.forEach(function(p){ out.set(p, pos); pos += p.length; });
    central.forEach(function(c){ out.set(c, pos); pos += c.length; });
    out.set(fim, pos);
    return out;
  }

  /* ---------- XML / células ---------- */
  function xmlEsc(s){
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&apos;")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
  }

  function colLetra(n){ // 1 -> A
    var s = "";
    while(n > 0){ var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  var ESTILO = { texto:1, titulo:2, moeda:3, numero:4, data:5, cabecalho:6, percentual:7 };

  function celula(ref, valor, tipo){
    if(valor === null || valor === undefined || valor === "") return "";
    if(tipo === "num" || tipo === "moeda" || tipo === "perc"){
      var n = Number(valor);
      if(!isFinite(n)) return "";
      var s = tipo === "perc" ? ESTILO.percentual : (tipo === "moeda" ? ESTILO.moeda : ESTILO.numero);
      return '<c r="' + ref + '" s="' + s + '"><v>' + n + '</v></c>';
    }
    if(tipo === "data"){
      // serial do Excel (base 1899-12-30)
      var p = String(valor).split("-");
      if(p.length !== 3) return '<c r="' + ref + '" t="inlineStr" s="' + ESTILO.texto + '"><is><t>' + xmlEsc(valor) + '</t></is></c>';
      var dias = Math.round((Date.UTC(+p[0], +p[1] - 1, +p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
      return '<c r="' + ref + '" s="' + ESTILO.data + '"><v>' + dias + '</v></c>';
    }
    return '<c r="' + ref + '" t="inlineStr" s="' + (tipo === "titulo" ? ESTILO.titulo : ESTILO.texto) + '"><is><t>' + xmlEsc(valor) + '</t></is></c>';
  }

  /**
   * abas: [{ nome, colunas:[{titulo, largura, tipo}], linhas:[[valores...]], totais:[...] }]
   * totais: linha final em negrito, com fórmulas/valores já calculados (opcional)
   */
  function montarSheet(aba){
    var nCols = aba.colunas.length;
    var cols = aba.colunas.map(function(c, i){
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + (c.largura || 16) + '" customWidth="1"/>';
    }).join("");

    var rows = [];
    var r = 1;
    // Cabeçalho
    var cab = aba.colunas.map(function(c, i){
      return '<c r="' + colLetra(i + 1) + r + '" t="inlineStr" s="' + ESTILO.cabecalho + '"><is><t>' + xmlEsc(c.titulo) + '</t></is></c>';
    }).join("");
    rows.push('<row r="' + r + '" ht="22" customHeight="1">' + cab + '</row>');
    r++;

    aba.linhas.forEach(function(linha){
      var cells = linha.map(function(v, i){
        var col = aba.colunas[i] || {};
        return celula(colLetra(i + 1) + r, v, col.tipo);
      }).join("");
      rows.push('<row r="' + r + '">' + cells + '</row>');
      r++;
    });

    if(aba.totais && aba.totais.length){
      var tc = aba.totais.map(function(v, i){
        var col = aba.colunas[i] || {};
        var ref = colLetra(i + 1) + r;
        if(typeof v === "object" && v && v.formula){
          return '<c r="' + ref + '" s="' + (col.tipo === "moeda" ? ESTILO.moeda : ESTILO.numero) + '"><f>' + xmlEsc(v.formula) + '</f></c>';
        }
        if(v === null || v === undefined || v === "") return "";
        return celula(ref, v, col.tipo === "perc" ? "perc" : (col.tipo === "moeda" ? "moeda" : (col.tipo === "num" ? "num" : "texto")));
      }).join("");
      rows.push('<row r="' + r + '" s="1">' + tc + '</row>');
      r++;
    }

    var ultimaLinha = r - 1;
    var ref = "A1:" + colLetra(nCols) + Math.max(1, ultimaLinha);
    var autofiltro = aba.linhas.length ? '<autoFilter ref="' + ref + '"/>' : "";

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetViews><sheetView workbookViewId="0" tabSelected="' + (aba.ativa ? 1 : 0) + '">' +
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
      '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' +
      '<cols>' + cols + '</cols>' +
      '<sheetData>' + rows.join("") + '</sheetData>' +
      autofiltro +
      '</worksheet>';
  }

  var ESTILOS_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="3">' +
      '<numFmt numFmtId="164" formatCode="&quot;R$&quot;\\ #,##0.00"/>' +
      '<numFmt numFmtId="165" formatCode="#,##0.00"/>' +
      '<numFmt numFmtId="166" formatCode="0.00&quot;%&quot;"/>' +
    '</numFmts>' +
    '<fonts count="4">' +
      '<font><sz val="11"/><name val="Calibri"/><color rgb="FF1A2740"/></font>' +
      '<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FF1A2740"/></font>' +
      '<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>' +
      '<font><b/><sz val="12"/><name val="Calibri"/><color rgb="FF1A2740"/></font>' +
    '</fonts>' +
    '<fills count="4">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1A2740"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF3E9D2"/><bgColor indexed="64"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border><left style="thin"><color rgb="FFD9D2C2"/></left><right style="thin"><color rgb="FFD9D2C2"/></right>' +
      '<top style="thin"><color rgb="FFD9D2C2"/></top><bottom style="thin"><color rgb="FFD9D2C2"/></bottom><diagonal/></border>' +
    '</borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="8">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +                                        /* 0 normal */
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment vertical="center"/></xf>' + /* 1 texto */
      '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0"/>' +                                        /* 2 título */
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>' + /* 3 moeda */
      '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>' + /* 4 número */
      '<xf numFmtId="14" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>' + /* 5 data */
      '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>' + /* 6 cabeçalho */
      '<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>' + /* 7 percentual */
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>';

  function nomeAbaValido(nome){
    return String(nome).replace(/[\\\/\?\*\[\]:]/g, "-").slice(0, 31) || "Aba";
  }

  function gerar(abas){
    var arquivos = [];

    var sheetsTags = abas.map(function(a, i){
      return '<sheet name="' + xmlEsc(nomeAbaValido(a.nome)) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
    }).join("");
    var relsSheets = abas.map(function(a, i){
      return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    }).join("");

    arquivos.push({ name: "[Content_Types].xml", data: utf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      abas.map(function(a, i){
        return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      }).join("") +
      '</Types>'
    )});

    arquivos.push({ name: "_rels/.rels", data: utf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>'
    )});

    arquivos.push({ name: "xl/workbook.xml", data: utf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' + sheetsTags + '</sheets>' +
      '</workbook>'
    )});

    arquivos.push({ name: "xl/_rels/workbook.xml.rels", data: utf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      relsSheets +
      '<Relationship Id="rId' + (abas.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>'
    )});

    arquivos.push({ name: "xl/styles.xml", data: utf8(ESTILOS_XML) });

    abas.forEach(function(a, i){
      arquivos.push({ name: "xl/worksheets/sheet" + (i + 1) + ".xml", data: utf8(montarSheet(a)) });
    });

    return zip(arquivos);
  }

  global.PlanilhaXLSX = { gerar: gerar, nomeAbaValido: nomeAbaValido };
})(window);
