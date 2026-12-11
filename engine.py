import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook


@dataclass(frozen=True)
class Rule:
    operation: str
    source: str
    destination: str

    def __post_init__(self):
        for field in ('operation', 'source', 'destination'):
            object.__setattr__(self, field, getattr(self, field).strip())
        if not re.fullmatch(r'[0-9]+', self.operation):
            raise ValueError('Informe o número da Operação relacionada, apenas com dígitos.')
        if not self.source or not self.destination or normalize(self.source) == normalize(self.destination):
            raise ValueError('Informe dois tipos de operação diferentes.')


def normalize(value):
    value = unicodedata.normalize('NFKD', str(value or '').casefold())
    return ' '.join(''.join(c for c in value if not unicodedata.combining(c)).split())


DEFAULT_RULES = (
    Rule('185499455299', 'Tarifa de financiamento', 'Tarifa por vender no Mercado Livre'),
    Rule('187849248547', 'Cancelamento de custo por absorção da tarifa parcelamento',
         'Devolução por Compra Garantida'),
)


@dataclass(frozen=True)
class Change:
    source_row: int
    destination_row: int
    source_value: Decimal
    destination_value: Decimal

    @property
    def total(self):
        return self.source_value + self.destination_value


@dataclass(frozen=True)
class Result:
    rule: Rule
    status: str
    change: Change | None = None


def money(cell):
    value = cell.value
    raw = str(value).strip()
    if isinstance(value, str) and ',' in raw:
        if not re.fullmatch(r'[+-]?(?:[0-9]+|[0-9]{1,3}(?:\.[0-9]{3})+),[0-9]{1,2}', raw):
            raise ValueError('Valor inválido na linha ' + str(cell.row))
        raw = raw.replace('.', '').replace(',', '.')
    if not re.fullmatch(r'[+-]?[0-9]{1,13}(?:\.[0-9]{1,2})?', raw):
        raise ValueError('Valor monetário inválido na linha ' + str(cell.row))
    return Decimal(raw).quantize(Decimal('0.01'))


class WorksheetAdjustments:
    def __init__(self, path):
        self.path = Path(path).resolve()
        if self.path.suffix.lower() != '.xlsx':
            raise ValueError('Selecione um arquivo .xlsx.')
        self.original = self.path.read_bytes()
        self.workbook = load_workbook(BytesIO(self.original), rich_text=True)
        required = {'operacao relacionada', 'tipo de operacao', 'valor'}
        candidates = []
        for sheet in self.workbook.worksheets:
            headers = [normalize(cell.value) for cell in sheet[1]]
            if required <= set(headers):
                if any(headers.count(key) > 1 for key in required):
                    raise ValueError(f'A aba {sheet.title} possui colunas obrigatórias duplicadas.')
                candidates.append((sheet, {key: headers.index(key) + 1 for key in required}))
        if len(candidates) != 1:
            raise ValueError('É necessária uma única aba com Operação relacionada, Tipo de operação e Valor na linha 1.')
        self.sheet, cols = candidates[0]
        self.value_column = cols['valor']
        self.types = {}
        self.rows = defaultdict(list)
        for row in self.sheet.iter_rows(min_row=2):
            op = row[cols['operacao relacionada'] - 1].value
            kind = row[cols['tipo de operacao'] - 1].value
            if kind is not None:
                kind_key = normalize(kind)
                self.types.setdefault(kind_key, str(kind).strip())
                if op is not None:
                    self.rows[(str(op).strip(), kind_key)].append(row[0].row)

    def preview(self, rules):
        results = []
        for rule in rules:
            origin = self.rows.get((rule.operation, normalize(rule.source)), [])
            destination = self.rows.get((rule.operation, normalize(rule.destination)), [])
            if not origin and not destination:
                results.append(Result(rule, 'Origem e destino ausentes'))
            elif len(origin) > 1 or len(destination) > 1:
                results.append(Result(rule, 'Mais de uma origem ou destino'))
            elif not origin:
                results.append(Result(rule, 'Linha de origem ausente'))
            elif not destination:
                results.append(Result(rule, 'Linha de destino ausente'))
            else:
                try:
                    source_row, target_row = origin[0], destination[0]
                    change = Change(source_row, target_row,
                                    money(self.sheet.cell(source_row, self.value_column)),
                                    money(self.sheet.cell(target_row, self.value_column)))
                    if abs(change.total) >= Decimal('10000000000000'):
                        raise ValueError('Total fora do limite de precisão do Excel')
                    results.append(Result(rule, 'Pronta', change))
                except ValueError as error:
                    results.append(Result(rule, str(error)))

        uses = Counter(row for result in results if result.change
                       for row in (result.change.source_row, result.change.destination_row))
        conflicts = {row for row, count in uses.items() if count > 1}
        return [
            Result(result.rule, 'Conflito entre regras')
            if result.change and conflicts.intersection(
                (result.change.source_row, result.change.destination_row)
            ) else result
            for result in results
        ]

    def export(self, destination, results):
        destination = Path(destination).resolve()
        if destination == self.path or destination.suffix.lower() != '.xlsx':
            raise ValueError('Escolha um novo arquivo .xlsx para a saída.')
        changes = [result.change for result in results if result.change]
        if not changes:
            raise ValueError('Nenhuma regra pode ser aplicada a esta planilha.')
        sheet = self.sheet
        if (sheet.tables or sheet.merged_cells.ranges or sheet.auto_filter.ref or
                sheet.conditional_formatting or sheet.data_validations.dataValidation or
                sheet._charts or sheet._images or self.workbook.defined_names or
                any(tab.defined_names or any(cell.data_type == 'f' for row in tab for cell in row)
                    for tab in self.workbook.worksheets)):
            raise ValueError('A exportação aceita planilhas de dados simples. Foram encontrados recursos que podem depender das linhas excluídas.')
        try:
            with destination.open('xb') as output:
                try:
                    # Gravar em uma nova instância preserva a prévia para exportações subsequentes.
                    workbook = load_workbook(BytesIO(self.original), rich_text=True)
                    adjusted = workbook[sheet.title]
                    for change in changes:
                        target = adjusted.cell(change.destination_row, self.value_column)
                        total = change.total
                        if isinstance(target.value, str):
                            display = format(total, '.2f')
                            target.value = display.replace('.', ',') if ',' in target.value else display
                        else:
                            target.value = float(total)
                    for row in sorted((change.source_row for change in changes), reverse=True):
                        adjusted.delete_rows(row)
                    workbook.save(output)
                except BaseException:
                    output.close()
                    destination.unlink(missing_ok=True)
                    raise
        except FileExistsError as error:
            raise ValueError('Já existe um arquivo com esse nome. Escolha outro nome para a saída.') from error
