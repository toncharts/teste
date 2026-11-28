
/*
 * TonCharts: filtros XLSX com carregamento sob demanda.
 * HTML: script id="tonchartsFiltros"
 * JSON: dados/anos.json
 */

(function (root, factory) {
  'use strict';

  var api = factory(root);

  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  }

  if (root && root.document) {
    root.TonChartsFiltros = api;

    if (root.document.readyState === 'loading') {
      root.document.addEventListener(
        'DOMContentLoaded',
        api.init,
        { once: true }
      );
    } else {
      api.init();
    }
  }
})(
  typeof window !== 'undefined' ? window : globalThis,
  function (root) {
    'use strict';

    var TIME_ZONE = 'America/Sao_Paulo';
    var PAGE_SIZE = 50;
    var MAX_PARALLEL = 3;

    var collator = new Intl.Collator('pt-BR', {
      sensitivity: 'base',
      numeric: true
    });

    var integerFormat = new Intl.NumberFormat('pt-BR');

    var localFormatter = new Intl.DateTimeFormat('en-CA', {
      timeZone: TIME_ZONE,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hourCycle: 'h23'
    });

    function clean(value) {
      return value == null ? '' : String(value).trim();
    }

    function fold(value) {
      return clean(value)
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toLocaleLowerCase('pt-BR')
        .replace(/\s+/g, ' ');
    }

    function identity(value) {
      return clean(value)
        .normalize('NFKC')
        .toLocaleLowerCase('pt-BR')
        .replace(/\s+/g, ' ');
    }

    function pad(value) {
      return String(value).padStart(2, '0');
    }

    function utcDate(year, month, day, hour, minute, second) {
      var d = new Date(0);

      d.setUTCFullYear(year, month - 1, day);
      d.setUTCHours(hour || 0, minute || 0, second || 0, 0);

      return d;
    }

    function validParts(year, month, day, hour, minute, second) {
      if (![year, month, day, hour, minute, second].every(Number.isInteger)) {
        return false;
      }

      if (
        year < 1000 || year > 9999 ||
        month < 1 || month > 12 ||
        day < 1 || day > 31 ||
        hour < 0 || hour > 23 ||
        minute < 0 || minute > 59 ||
        second < 0 || second > 59
      ) {
        return false;
      }

      var d = utcDate(year, month, day, hour, minute, second);

      return (
        d.getUTCFullYear() === year &&
        d.getUTCMonth() + 1 === month &&
        d.getUTCDate() === day
      );
    }

    function dateRecord(year, month, day, hour, minute, second) {
      if (!validParts(year, month, day, hour, minute, second)) {
        throw new Error('Data ou horário inválido.');
      }

      var date = String(year) + '-' + pad(month) + '-' + pad(day);
      var time = pad(hour) + ':' + pad(minute) + ':' + pad(second);

      return {
        data: date,
        data_hora: date + 'T' + time,
        exibicao: pad(day) + '/' + pad(month) + '/' + year + ' ' + time
      };
    }

    function instantToLocal(value) {
      var instant = value instanceof Date ? value : new Date(value);

      if (!Number.isFinite(instant.getTime())) {
        throw new Error('Data com fuso inválida.');
      }

      var p = {};

      localFormatter.formatToParts(instant).forEach(function (part) {
        p[part.type] = part.value;
      });

      return dateRecord(
        +p.year,
        +p.month,
        +p.day,
        +p.hour,
        +p.minute,
        +p.second
      );
    }

    function normalizeDate(value, excelParser, date1904) {
      if (typeof value === 'number') {
        if (!Number.isFinite(value)) {
          throw new Error('Número de data inválido.');
        }

        var parser = excelParser || (
          root.XLSX &&
          root.XLSX.SSF &&
          root.XLSX.SSF.parse_date_code
        );

        if (typeof parser !== 'function') {
          throw new Error('Leitor de datas do Excel indisponível.');
        }

        var p = parser(value, { date1904: !!date1904 });

        if (
          !p ||
          !validParts(
            +p.y, +p.m, +p.d,
            +p.H || 0,
            +p.M || 0,
            +p.S || 0
          )
        ) {
          throw new Error('Data do Excel inválida.');
        }

        var rounded = utcDate(
          +p.y, +p.m, +p.d,
          +p.H || 0,
          +p.M || 0,
          0
        );

        rounded.setUTCSeconds(
          Math.round((+p.S || 0) + (+p.u || 0))
        );

        return dateRecord(
          rounded.getUTCFullYear(),
          rounded.getUTCMonth() + 1,
          rounded.getUTCDate(),
          rounded.getUTCHours(),
          rounded.getUTCMinutes(),
          rounded.getUTCSeconds()
        );
      }

      if (value instanceof Date) {
        return instantToLocal(value);
      }

      var input = clean(value);

      var iso = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d{1,9})?)?(Z|[+-]\d{2}:?\d{2})?)?$/i.exec(input);

      if (iso) {
        var year = +iso[1];
        var month = +iso[2];
        var day = +iso[3];
        var hour = +(iso[4] || 0);
        var minute = +(iso[5] || 0);
        var second = +(iso[6] || 0);

        if (!validParts(year, month, day, hour, minute, second)) {
          throw new Error('Data ISO inválida.');
        }

        if (iso[7]) {
          var offset = iso[7].toUpperCase();

          if (offset !== 'Z') {
            var digits = offset.replace(':', '');

            if (
              +digits.slice(1, 3) > 23 ||
              +digits.slice(3, 5) > 59
            ) {
              throw new Error('Fuso inválido.');
            }

            offset = digits.slice(0, 3) + ':' + digits.slice(3);
          }

          return instantToLocal(
            iso[1] + '-' + iso[2] + '-' + iso[3] +
            'T' + pad(hour) + ':' + pad(minute) +
            ':' + pad(second) + offset
          );
        }

        return dateRecord(year, month, day, hour, minute, second);
      }

      var br = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(input);

      if (br) {
        return dateRecord(
          +br[3], +br[2], +br[1],
          +(br[4] || 0),
          +(br[5] || 0),
          +(br[6] || 0)
        );
      }

      throw new Error(
        'Use data do Excel, DD/MM/AAAA HH:MM:SS ou AAAA-MM-DD HH:MM:SS.'
      );
    }

    function normalizeWeek(value, allowLegacy) {
      if (value == null || clean(value) === '') {
        return '';
      }

      if (typeof value === 'number') {
        if (!Number.isSafeInteger(value) || value < 1) {
          throw new Error('A semana deve ser um inteiro positivo.');
        }

        return String(value);
      }

      var s = clean(value);

      if (/^\+?\d+(?:[.,]0+)?$/.test(s)) {
        var number = Number(s.replace(',', '.'));

        if (Number.isSafeInteger(number) && number >= 1) {
          return String(number);
        }
      }

      if (
        allowLegacy &&
        /^\d{4}[-_]S\d{1,3}$/i.test(s)
      ) {
        return s;
      }

      throw new Error('A semana deve ser um número inteiro positivo.');
    }

    function validateFilters(input) {
      input = input || {};

      var start = clean(input.inicio);
      var end = clean(input.fim);

      [start, end].forEach(function (d, index) {
        if (!d) return;

        if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) {
          throw new Error(
            'Informe uma data ' +
            (index ? 'final' : 'inicial') +
            ' válida.'
          );
        }

        normalizeDate(d);
      });

      if (start && end && start > end) {
        throw new Error(
          'A data inicial deve ser anterior ou igual à final.'
        );
      }

      var week = normalizeWeek(input.semana, false);

      var order = (
        ['recente', 'antiga', 'artista', 'musica'].indexOf(input.ordem) >= 0
      ) ? input.ordem : 'recente';

      return {
        inicio: start,
        fim: end,
        semana: week,
        busca: clean(input.busca),
        ordem: order
      };
    }

    function normalizeRows(rows, options) {
      options = options || {};

      var records = [];
      var errors = [];
      var invalid = 0;
      var missingWeeks = 0;

      rows.forEach(function (row, index) {
        if (
          !row ||
          Object.values(row).every(function (v) {
            return v == null || clean(v) === '';
          })
        ) {
          return;
        }

        var line = index + 2;

        try {
          var artist = clean(row.artista);
          var song = clean(row.musica);

          if (!artist || !song) {
            throw new Error('Artista e música são obrigatórios.');
          }

          var date = normalizeDate(
            row.data_hora,
            options.excelParser,
            options.date1904
          );

          if (
            options.year &&
            +date.data.slice(0, 4) !== options.year
          ) {
            throw new Error('Data fora do ano do arquivo.');
          }

          var week = normalizeWeek(row.semana, true);

          if (!week) {
            missingWeeks++;
          }

          var record = {
            artista: artist,
            musica: song,
            data: date.data,
            data_hora: date.data_hora,
            data_exibicao: date.exibicao,
            semana: week,
            arquivo: options.file || '',
            linha: line,
            _ordem: (options.index || 0) * 10000000 + index
          };

          Object.defineProperty(record, '_busca', {
            value: fold(artist) + '\n' + fold(song),
            enumerable: false
          });

          records.push(record);
        } catch (error) {
          invalid++;

          if (errors.length < 3) {
            errors.push(
              'linha ' + line + ': ' + error.message
            );
          }
        }
      });

      return {
        registros: records,
        invalidos: invalid,
        erros: errors,
        semSemana: missingWeeks
      };
    }

    function filterRecords(records, filters) {
      var search = fold(filters.busca);

      return records.filter(function (r) {
        return (
          (!filters.inicio || r.data >= filters.inicio) &&
          (!filters.fim || r.data <= filters.fim) &&
          (!filters.semana || r.semana === filters.semana) &&
          (
            !search ||
            (
              r._busca ||
              fold(r.artista) + '\n' + fold(r.musica)
            ).includes(search)
          )
        );
      });
    }

    function sortRecords(records, order) {
      return records.slice().sort(function (a, b) {
        var compared = 0;

        if (order === 'artista') {
          compared = collator.compare(a.artista, b.artista) ||
            collator.compare(a.musica, b.musica);
        }

        if (order === 'musica') {
          compared = collator.compare(a.musica, b.musica) ||
            collator.compare(a.artista, b.artista);
        }

        if (compared) return compared;

        var date = a.data_hora < b.data_hora
          ? -1
          : a.data_hora > b.data_hora
            ? 1
            : 0;

        return (
          (order === 'recente' ? -date : date) ||
          (a._ordem || 0) - (b._ordem || 0)
        );
      });
    }

    function summarizeRecords(records) {
      var artists = new Set();
      var songs = new Set();

      records.forEach(function (r) {
        var artist = identity(r.artista);

        artists.add(artist);
        songs.add(
          artist + '\u0000' + identity(r.musica)
        );
      });

      return {
        reproducoes: records.length,
        artistas: artists.size,
        musicas: songs.size
      };
    }

    function parseManifest(value, manifestURL) {
      var list = Array.isArray(value)
        ? value
        : value && value.arquivos;

      if (!Array.isArray(list)) {
        throw new Error(
          'anos.json deve conter uma lista "arquivos".'
        );
      }

      var seen = new Set();

      return list.map(function (item, index) {
        if (
          typeof item !== 'string' ||
          !/^[^/\\?#\u0000-\u001f]+\.xlsx$/i.test(item.trim())
        ) {
          throw new Error(
            'Use apenas nomes de arquivos XLSX.'
          );
        }

        var name = item.trim();

        if (seen.has(name)) {
          throw new Error(
            'O manifesto repete ' + name + '.'
          );
        }

        seen.add(name);

        var year = /^(\d{4})(?:-(\d{4}))?\.xlsx$/i.exec(name);

        if (!year) {
          throw new Error(
            'Nome inválido: ' + name +
            '. Use AAAA.xlsx ou AAAA-AAAA.xlsx.'
          );
        }

        var inicio = +year[1];
        var fim = +(year[2] || year[1]);

        if (fim < inicio) {
          throw new Error(
            'Intervalo de anos inválido em ' + name
          );
        }

        return {
          nome: name,
          ano: year[2] ? null : inicio,
          anoInicio: inicio,
          anoFim: fim,
          url: new URL(name, manifestURL).href,
          index: index
        };
      });
    }

    function selectEntries(entries, filters) {
      var min = filters.inicio
        ? +filters.inicio.slice(0, 4)
        : -Infinity;

      var max = filters.fim
        ? +filters.fim.slice(0, 4)
        : Infinity;

      return entries.filter(function (entry) {
        return (
          entry.anoFim >= min &&
          entry.anoInicio <= max
        );
      });
    }

    function computePreset(value, now) {
      if (value === 'all') {
        return { inicio: '', fim: '' };
      }

      var match = /^(1|3|6|12)m$/.exec(value);

      if (!match) return null;

      var end = instantToLocal(now || new Date()).data;
      var parts = end.split('-').map(Number);

      var d = utcDate(parts[0], parts[1], 1);

      d.setUTCMonth(
        d.getUTCMonth() - +match[1]
      );

      var last = utcDate(
        d.getUTCFullYear(),
        d.getUTCMonth() + 2,
        1
      );

      last.setUTCDate(0);

      d.setUTCDate(
        Math.min(parts[2], last.getUTCDate())
      );

      var start =
        String(d.getUTCFullYear()) + '-' +
        pad(d.getUTCMonth() + 1) + '-' +
        pad(d.getUTCDate());

      return {
        inicio: start,
        fim: end
      };
    }

    var state = null;

    function init() {
      if (!root.document || state) return;

      var doc = root.document;
      var script = doc.getElementById('tonchartsFiltros');

      var ids = [
        'dataInicio',
        'dataFim',
        'semanaId',
        'buscaHistorico',
        'aplicarConsulta',
        'limparConsulta',
        'consultaEstado',
        'historicoResultados',
        'totalReproducoes',
        'totalArtistas',
        'totalMusicas',
        'historicoCorpo',
        'historicoVazio',
        'historicoCarregamento',
        'historicoPaginacao',
        'historicoAnterior',
        'historicoProximo',
        'historicoPagina',
        'ordemHistorico',
        'historicoArquivos'
      ];

      var ui = {};

      ids.forEach(function (id) {
        ui[id] = doc.getElementById(id);
      });

      if (
        !script ||
        ids.some(function (id) {
          return !ui[id];
        })
      ) {
        if (root.console) {
          root.console.warn(
            'TonCharts: faltam elementos de consulta no HTML.'
          );
        }

        return;
      }

      var manifestURL;

      try {
        manifestURL = new URL(
          script.dataset.dados || '../dados/anos.json',
          doc.baseURI
        ).href;
      } catch (_) {
        ui.consultaEstado.textContent =
          'O caminho da pasta de dados é inválido.';

        return;
      }

      state = {
        ui: ui,
        doc: doc,
        manifestURL: manifestURL,
        manifest: null,
        manifestPromise: null,
        cache: new Map(),
        token: 0,
        page: 1,
        records: [],
        partial: false,
        busy: false,
        timer: null,
        active: 0,
        queue: [],
        unavailable: false
      };

      function status(message, kind) {
        ui.consultaEstado.textContent = message;
        ui.consultaEstado.dataset.estado = kind || 'info';
      }

      state.status = status;

      function setBusy(busy) {
        state.busy = busy;

        ui.aplicarConsulta.disabled = busy;
        ui.historicoCarregamento.hidden = !busy;

        ui.historicoResultados.setAttribute(
          'aria-busy',
          String(busy)
        );

        ui.historicoAnterior.disabled =
          busy || state.page <= 1;

        ui.historicoProximo.disabled =
          busy ||
          state.page >= Math.ceil(
            state.records.length / PAGE_SIZE
          );
      }

      state.setBusy = setBusy;

      function readFilters() {
        if (
          [ui.dataInicio, ui.dataFim, ui.semanaId].some(
            function (field) {
              return (
                field.validity &&
                field.validity.badInput
              );
            }
          )
        ) {
          throw new Error(
            'Confira as datas e o número da semana.'
          );
        }

        return validateFilters({
          inicio: ui.dataInicio.value,
          fim: ui.dataFim.value,
          semana: ui.semanaId.value,
          busca: ui.buscaHistorico.value,
          ordem: ui.ordemHistorico.value
        });
      }

      state.readFilters = readFilters;

      // Consulta apenas por ação explícita.

      ui.aplicarConsulta.addEventListener('click', apply);

      // Limpar não inicia uma nova consulta.

      ui.limparConsulta.addEventListener('click', function () {
        ui.dataInicio.value = '';
        ui.dataFim.value = '';
        ui.semanaId.value = '';
        ui.buscaHistorico.value = '';
        ui.ordemHistorico.value = 'recente';

        clearTimeout(state.timer);

        state.token++;
        state.records = [];
        state.page = 1;
        state.unavailable = false;

        ui.historicoArquivos.textContent = '';

        status(
          'Selecione os filtros e clique em Aplicar para consultar os dados.',
          'info'
        );

        render();
      });

      // Enter executa a consulta.

      [
        ui.dataInicio,
        ui.dataFim,
        ui.semanaId
      ].forEach(function (field) {
        field.addEventListener('keydown', function (event) {
          if (event.key === 'Enter') {
            event.preventDefault();
            apply();
          }
        });
      });

      ui.buscaHistorico.addEventListener(
        'keydown',
        function (event) {
          if (event.key === 'Enter') {
            event.preventDefault();
            apply();
          }
        }
      );

      ui.historicoAnterior.addEventListener(
        'click',
        function () {
          if (!state.busy && state.page > 1) {
            state.page--;
            render();
          }
        }
      );

      ui.historicoProximo.addEventListener(
        'click',
        function () {
          if (
            !state.busy &&
            state.page <
            Math.ceil(state.records.length / PAGE_SIZE)
          ) {
            state.page++;
            render();
          }
        }
      );

      var heroPreset = doc.querySelector(
        '.seletor-periodo-hero'
      );

      if (heroPreset) {
        heroPreset.addEventListener('change', function () {
          var period = computePreset(heroPreset.value);

          if (period) {
            ui.dataInicio.value = period.inicio;
            ui.dataFim.value = period.fim;
          }
        });
      }

      if (new URL(doc.baseURI).protocol === 'file:') {
        status(
          'Abra o site pelo GitHub Pages ou por um servidor local.',
          'erro'
        );

        ui.aplicarConsulta.disabled = true;
        return;
      }

      if (
        !root.XLSX ||
        !root.XLSX.read ||
        !root.XLSX.SSF
      ) {
        status(
          'O leitor de Excel não carregou. Verifique o SheetJS no HTML.',
          'erro'
        );

        ui.aplicarConsulta.disabled = true;
        return;
      }

      ui.aplicarConsulta.disabled = false;

      status(
        'Selecione os filtros e clique em Aplicar para consultar os dados.',
        'info'
      );

      ui.historicoArquivos.textContent = '';

      render();
    }

    function schedule(work) {
      return new Promise(function (resolve, reject) {
        state.queue.push({
          work: work,
          resolve: resolve,
          reject: reject
        });

        drain();
      });
    }

    function drain() {
      while (
        state.active < MAX_PARALLEL &&
        state.queue.length
      ) {
        var task = state.queue.shift();

        state.active++;

        (function (current) {
          Promise.resolve()
            .then(current.work)
            .then(current.resolve, current.reject)
            .finally(function () {
              state.active--;
              drain();
            });
        })(task);
      }
    }

    async function loadManifest() {
      if (state.manifest) {
        return state.manifest;
      }

      if (!state.manifestPromise) {
        state.manifestPromise = (async function () {
          var response = await root.fetch(
            state.manifestURL,
            {
              cache: 'no-cache',
              credentials: 'same-origin'
            }
          );

          if (!response.ok) {
            throw new Error(
              'Não foi possível abrir anos.json (HTTP ' +
              response.status + ').'
            );
          }

          var manifest = parseManifest(
            await response.json(),
            state.manifestURL
          );

          state.manifest = manifest;

          return manifest;
        })().catch(function (error) {
          state.manifestPromise = null;
          throw error;
        });
      }

      return state.manifestPromise;
    }

    function loadFile(entry) {
      if (state.cache.has(entry.url)) {
        return state.cache.get(entry.url);
      }

      var promise = schedule(async function () {
        var response = await root.fetch(
          entry.url,
          {
            cache: 'no-cache',
            credentials: 'same-origin'
          }
        );

        if (!response.ok) {
          throw new Error(
            'HTTP ' + response.status +
            '. Confira nome e pasta do arquivo.'
          );
        }

        var workbook = root.XLSX.read(
          await response.arrayBuffer(),
          { cellDates: false }
        );

        var name = workbook.SheetNames.find(
          function (n) {
            return n.toLocaleLowerCase('pt-BR') === 'scrobbles';
          }
        ) || workbook.SheetNames[0];

        if (!name || !workbook.Sheets[name]) {
          throw new Error(
            'A planilha não contém uma aba legível.'
          );
        }

        var grid = root.XLSX.utils.sheet_to_json(
          workbook.Sheets[name],
          {
            header: 1,
            defval: '',
            raw: true,
            blankrows: true,
            range: 0
          }
        );

        if (!grid.length) {
          throw new Error(
            'A primeira linha deve conter os cabeçalhos.'
          );
        }

        var headers = grid[0].map(function (h) {
          return fold(h).replace(/[^a-z0-9]/g, '');
        });

        var required = [
          'artista',
          'musica',
          'datahora',
          'semana'
        ];

        if (
          required.some(function (key) {
            return headers.indexOf(key) < 0;
          })
        ) {
          throw new Error(
            'Use artista, musica, data_hora e semana.'
          );
        }

        if (
          required.some(function (key) {
            return (
              headers.indexOf(key) !==
              headers.lastIndexOf(key)
            );
          })
        ) {
          throw new Error('Há cabeçalhos repetidos.');
        }

        var indices = required.map(function (key) {
          return headers.indexOf(key);
        });

        var rows = grid.slice(1).map(function (r) {
          return {
            artista: r[indices[0]],
            musica: r[indices[1]],
            data_hora: r[indices[2]],
            semana: r[indices[3]]
          };
        });

        return normalizeRows(rows, {
          file: entry.nome,
          year: entry.ano,
          index: entry.index,
          date1904: !!(
            workbook.Workbook &&
            workbook.Workbook.WBProps &&
            workbook.Workbook.WBProps.date1904
          ),
          excelParser: root.XLSX.SSF.parse_date_code
        });
      }).catch(function (error) {
        if (state.cache.get(entry.url) === promise) {
          state.cache.delete(entry.url);
        }

        throw error;
      });

      state.cache.set(entry.url, promise);

      return promise;
    }

    async function loadEntries(entries, token) {
      var next = 0;
      var results = [];

      async function worker() {
        while (
          next < entries.length &&
          token === state.token
        ) {
          var entry = entries[next++];

          try {
            results.push({
              entry: entry,
              value: await loadFile(entry)
            });
          } catch (error) {
            results.push({
              entry: entry,
              error: clean(
                error && error.message || error
              )
            });
          }
        }
      }

      await Promise.all(
        Array.from(
          {
            length: Math.min(
              MAX_PARALLEL,
              entries.length
            )
          },
          worker
        )
      );

      return results.sort(function (a, b) {
        return a.entry.index - b.entry.index;
      });
    }

    async function apply() {
      if (!state) return;

      clearTimeout(state.timer);

      var token = ++state.token;
      var filters;

      try {
        filters = state.readFilters();
      } catch (error) {
        state.setBusy(false);

        state.status(
          error.message + ' A consulta não foi aplicada.',
          'erro'
        );

        return;
      }

      if (!root.XLSX || !root.XLSX.read) {
        state.status(
          'O leitor de Excel não está disponível.',
          'erro'
        );

        return;
      }

      if (
        new URL(state.doc.baseURI).protocol === 'file:'
      ) {
        state.status(
          'Publique no GitHub Pages para consultar XLSX.',
          'erro'
        );

        return;
      }

      state.setBusy(true);

      state.status(
        'Carregando os arquivos do intervalo solicitado…',
        'carregando'
      );

      try {
        var manifest = await loadManifest();

        if (token !== state.token) return;

        var entries = selectEntries(
          manifest,
          filters
        );

        var results = await loadEntries(
          entries,
          token
        );

        if (token !== state.token) return;

        var all = [];
        var failures = [];
        var invalid = 0;
        var missingWeeks = 0;
        var notes = [];
        var success = 0;

        results.forEach(function (result) {
          if (result.error) {
            failures.push(result.entry.nome);

            notes.push(
              result.entry.nome + ': ' +
              result.error.slice(0, 240)
            );

            return;
          }

          success++;

          result.value.registros.forEach(function (record) {
            all.push(record);
          });

          invalid += result.value.invalidos;
          missingWeeks += result.value.semSemana;

          if (result.value.invalidos) {
            notes.push(
              result.entry.nome + ': ' +
              result.value.invalidos +
              ' linha(s) ignorada(s). ' +
              result.value.erros.join(' | ')
            );
          }
        });

        if (missingWeeks) {
          notes.push(
            integerFormat.format(missingWeeks) +
            ' reprodução(ões) sem identificador de semana.'
          );
        }

        state.records = sortRecords(
          filterRecords(all, filters),
          filters.ordem
        );

        state.page = 1;

        state.unavailable =
          entries.length === 0 ||
          success === 0;

        state.partial =
          state.unavailable ||
          failures.length > 0 ||
          invalid > 0 ||
          (
            Boolean(filters.semana) &&
            missingWeeks > 0
          );

        state.filters = filters;

        var summary = summarizeRecords(
          state.records
        );

        var prefix = state.unavailable
          ? 'Não foi possível carregar os arquivos deste intervalo.'
          : integerFormat.format(summary.reproducoes) +
            ' reprodução(ões) encontrada(s).';

        if (!entries.length) {
          prefix = manifest.length
            ? 'Nenhum arquivo cadastrado para este intervalo.'
            : 'Liste os arquivos em anos.json.';
        }

        if (state.partial && entries.length) {
          prefix +=
            ' Resultado parcial: confira os avisos.';
        }

        state.status(
          prefix,
          state.partial ? 'aviso' : 'sucesso'
        );

        var fileSummary =
          success + ' de ' +
          entries.length +
          ' arquivo(s) consultado(s).';

        if (entries.length) {
          fileSummary += ' ' +
            entries.map(function (e) {
              return e.nome;
            }).join(', ') + '.';
        }

        if (notes.length) {
          fileSummary += '\n' + notes.join('\n');
        }

        state.ui.historicoArquivos.textContent =
          fileSummary;

        render();

        root.dispatchEvent(
          new root.CustomEvent('toncharts:filtrado', {
            detail: {
              registros: state.records.slice(),
              resumo: summary,
              filtros: Object.assign({}, filters),
              parcial: state.partial
            }
          })
        );
      } catch (error) {
        if (token !== state.token) return;

        state.records = [];
        state.unavailable = true;
        state.partial = true;
        state.page = 1;

        state.status(
          'A consulta não pôde ser concluída. ' +
          clean(error && error.message || error),
          'erro'
        );

        state.ui.historicoArquivos.textContent =
          'Confira anos.json e os arquivos publicados.';

        render();
      } finally {
        if (token === state.token) {
          state.setBusy(false);
        }
      }
    }

    function render() {
      if (!state) return;

      var ui = state.ui;
      var doc = state.doc;

      var summary = summarizeRecords(
        state.records
      );

      ui.totalReproducoes.textContent =
        state.unavailable
          ? 'Indisponível'
          : integerFormat.format(summary.reproducoes);

      ui.totalArtistas.textContent =
        state.unavailable
          ? 'Indisponível'
          : integerFormat.format(summary.artistas);

      ui.totalMusicas.textContent =
        state.unavailable
          ? 'Indisponível'
          : integerFormat.format(summary.musicas);

      var pages = Math.max(
        1,
        Math.ceil(state.records.length / PAGE_SIZE)
      );

      state.page = Math.min(
        state.page,
        pages
      );

      var from = (
        state.page - 1
      ) * PAGE_SIZE;

      var fragment = doc.createDocumentFragment();

      state.records
        .slice(from, from + PAGE_SIZE)
        .forEach(function (record) {
          var tr = doc.createElement('tr');

          [
            record.artista,
            record.musica
          ].forEach(function (value) {
            var td = doc.createElement('td');

            td.textContent = value;
            tr.appendChild(td);
          });

          var dateCell = doc.createElement('td');
          var time = doc.createElement('time');

          time.dateTime = record.data_hora;
          time.textContent = record.data_exibicao;

          dateCell.appendChild(time);

          dateCell.title =
            record.arquivo +
            ', linha ' +
            record.linha;

          tr.appendChild(dateCell);

          var week = doc.createElement('td');

          week.textContent =
            record.semana || 'Não informada';

          tr.appendChild(week);

          fragment.appendChild(tr);
        });

      ui.historicoCorpo.replaceChildren(
        fragment
      );

      ui.historicoVazio.hidden =
        state.records.length > 0;

      ui.historicoVazio.textContent =
        state.unavailable
          ? 'Os resultados estão indisponíveis.'
          : 'Nenhuma reprodução corresponde aos filtros escolhidos.';

      ui.historicoPaginacao.hidden =
        state.records.length <= PAGE_SIZE;

      ui.historicoPagina.textContent =
        'Página ' +
        state.page +
        ' de ' +
        pages +
        ' · ' +
        integerFormat.format(state.records.length) +
        ' registros';

      ui.historicoAnterior.disabled =
        state.busy ||
        state.page <= 1;

      ui.historicoProximo.disabled =
        state.busy ||
        state.page >= pages;
    }

    return {
      init: init,
      aplicar: apply,

      recarregar: function () {
        if (state) {
          state.cache.clear();
          state.manifest = null;
          state.manifestPromise = null;

          return apply();
        }
      },

      normalizeDate: normalizeDate,
      normalizeWeek: normalizeWeek,
      normalizeRows: normalizeRows,
      validateFilters: validateFilters,
      filterRecords: filterRecords,
      sortRecords: sortRecords,
      summarizeRecords: summarizeRecords,
      parseManifest: parseManifest,
      selectEntries: selectEntries,
      computePreset: computePreset,
      fold: fold,
      timeZone: TIME_ZONE,
      pageSize: PAGE_SIZE
    };
  }
);
