from excel import Excel


class ReaderTestContent(Excel):
    def read_row_question(self, row):
        question = self.ws.cell(row, 1).value
        response = self.ws.cell(row, self.indice_respuesta).value

        if question is None:
            return None

        responses = []
        for index in range(self.cantidad_opciones):
            value = self.ws.cell(row, index + 2).value
            if value:
                responses.append(value.strip())

        return [
            question.strip(),
            *responses,
            response
        ]

    def read_rows(self, row_index=2):
        question = self.read_row_question(row_index)
        rows = []

        while not question is None:
            rows.append(question)
            row_index = row_index + 1
            question = self.read_row_question(row_index)

        return rows

    def process_rows(self, rows):
        preguntas_respuestas = []
        for row in rows:
            enunciado = row[0]
            respuesta = row[-1]

            respuestas = []
            for index, item in enumerate(row[1:(len(row) - 1)]):
                respuestas.append(
                    {
                        'content': item,
                        'correcta': index + 1 == respuesta
                    }
                )
            preguntas_respuestas.append({'enunciado': enunciado, 'respuestas': respuestas})
        return preguntas_respuestas
