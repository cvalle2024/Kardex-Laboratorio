"""Archivo documental independiente del Kardex. No escribe movimientos ni stock."""
import base64
import hashlib
import json
import uuid

SHEET = 'Actas_Archivo'
COLUMNS = ['acta_id', 'version_id', 'creado_en', 'creado_por', 'parte', 'total_partes', 'sha256', 'contenido']
CHUNK_SIZE = 24000  # debajo de los límites Excel (32767) y Sheets (50000)


def pack(acta_id, document, created_at, user):
    raw = json.dumps(document, ensure_ascii=False, sort_keys=True, separators=(',', ':')).encode('utf-8')
    encoded = base64.b64encode(raw).decode('ascii')
    chunks = [encoded[i:i+CHUNK_SIZE] for i in range(0, len(encoded), CHUNK_SIZE)]
    version = 'VER-' + uuid.uuid4().hex
    checksum = hashlib.sha256(raw).hexdigest()
    return [dict(zip(COLUMNS, [acta_id, version, created_at, user, i+1, len(chunks), checksum, 'b64:' + chunk]))
            for i, chunk in enumerate(chunks)]


def unpack(records):
    """Valida integridad, orden y número de partes; falla cerrado si falta alguna."""
    if not records:
        raise ValueError('Versión sin partes.')
    first = records[0]
    # Un reintento de red puede repetir las mismas filas. Se admite solo si
    # los fragmentos son idénticos; los conflictos siguen bloqueando la descarga.
    unique = {}
    for row in records:
        part = int(row['parte'])
        if part in unique and any(str(row[k]) != str(unique[part][k]) for k in COLUMNS):
            raise ValueError('Fragmentos duplicados con contenido diferente.')
        unique[part] = row
    records = list(unique.values())
    total = int(first['total_partes'])
    if total != len(records) or total < 1:
        raise ValueError('Archivo incompleto.')
    ordered = sorted(records, key=lambda x: int(x['parte']))
    if [int(x['parte']) for x in ordered] != list(range(1, total+1)):
        raise ValueError('Partes repetidas o faltantes.')
    for row in ordered:
        if any(str(row[k]) != str(first[k]) for k in ('acta_id','version_id','sha256','total_partes','creado_en','creado_por')) or not str(row['contenido']).startswith('b64:'):
            raise ValueError('Metadatos de archivo inconsistentes.')
    raw = base64.b64decode(''.join(str(x['contenido'])[4:] for x in ordered), validate=True)
    if hashlib.sha256(raw).hexdigest() != first['sha256']:
        raise ValueError('El archivo no supera la verificación de integridad.')
    document = json.loads(raw)
    if document.get('acta_id') != first['acta_id']:
        raise ValueError('Identificador documental inconsistente.')
    if document.get('pdf_b64'):
        pdf = base64.b64decode(document['pdf_b64'], validate=True)
        if not pdf.startswith(b'%PDF-'):
            raise ValueError('Documento PDF inválido.')
    return document


def latest_documents(records):
    """Retorna la última versión completa por acta; no oculta corrupción reciente."""
    versions = {}
    for row in records:
        versions.setdefault((str(row['acta_id']), str(row['version_id'])), []).append(row)
    latest = {}
    # Las fechas ISO se guardan como texto RAW; el orden de la hoja desempata.
    # El archivo sigue siendo correcto incluso si se ordenan las filas manualmente.
    for (acta_id, version_id), rows in sorted(versions.items(), key=lambda item: str(item[1][0]['creado_en'])):
        try:
            latest[acta_id] = {'document': unpack(rows), 'error': '', 'version_id': version_id}
        except Exception as exc:
            latest[acta_id] = {'document': None, 'error': str(exc), 'version_id': version_id}
    return latest


def document_history(records, acta_id):
    """Todas las versiones, incluso las pendientes o dañadas, sin reescribir filas."""
    versions = {}
    for row in records:
        if str(row['acta_id']) == str(acta_id):
            versions.setdefault(str(row['version_id']), []).append(row)
    result = []
    for vid, rows in sorted(versions.items(), key=lambda item: str(item[1][0]['creado_en'])):
        first = rows[0]
        entry = dict(version_id=vid, creado_en=str(first['creado_en']), creado_por=str(first['creado_por']))
        try:
            entry.update(document=unpack(rows), error='')
        except Exception as exc:
            entry.update(document=None, error=str(exc))
        result.append(entry)
    return result


def corrected_document(original, parent_version, name, cargo, reason, user, timestamp):
    """Copia documental: no toca filas de salida ni su huella de identidad."""
    from copy import deepcopy
    name, cargo, reason = name.strip(), cargo.strip(), reason.strip()
    if not name or not reason:
        raise ValueError('El nombre y el motivo son obligatorios.')
    if not original.get('pdf_b64') or not parent_version:
        raise ValueError('Se requiere un PDF archivado válido.')
    old_name = original.get('recibe_nombre') or original.get('solicitante_info', {}).get('responsable') or 'Responsable del sitio'
    old_cargo = original.get('recibe_cargo') or 'Responsable / receptor'
    cargo = cargo or 'Responsable / receptor'
    if (name, cargo) == (old_name, old_cargo):
        raise ValueError('No hay cambios en el receptor.')
    doc = deepcopy(original)
    doc.update(recibe_nombre=name, recibe_cargo=cargo, firma_entrega_b64='', pdf_b64='')
    doc['correccion'] = dict(parent_version=parent_version, nombre_anterior=old_name,
                             cargo_anterior=old_cargo, nombre_nuevo=name, cargo_nuevo=cargo,
                             motivo=reason, usuario=user, fecha=timestamp)
    return doc
