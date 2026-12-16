"""Bounded, content-identified WPS Spreadsheets (ET/ETT) extraction."""
import argparse
import hashlib
import os
import stat
import json
from pathlib import Path
import sys
import zipfile
import zlib

sys.path.insert(0, str(Path(__file__).resolve().parent))
from wps_cfb import MAX_FILE_BYTES, SIGNATURE
from wps_access import DEFAULT_FILE_COMPATIBILITY, ParseError, read_input, load_compound, resolve_chart_policy
from wps_result import (MAX_JSON_OUTPUT_BYTES, MAX_JSON_OUTPUT_BYTES_LIMIT, compact_result,
                        encode_result as _encode_result, write_result_file)

KNOWN_COMPATIBILITY = ('data', 'strict', 'legacy_excel_clsid')


def require(condition, location, message, status='corrupt'):
    if not condition:
        raise ParseError(status, location, message)


def failure(status, location, message):
    from wps_access import diagnostic_context
    return {
        'status': status,
        'location': location,
        'message': message,
        'diagnostic_context': diagnostic_context(status, location),
        'partial': False,
        'text': None,
        'producer_verified': False,
    }


def _annotate_legacy_options(result, compatibility, salvage_unknown_metadata):
    """Record ignored legacy options instead of silently dropping them."""
    if not isinstance(result, dict):
        return result
    issues = result.setdefault('issues', [])
    codes = {item.get('code') for item in issues if isinstance(item, dict)}
    if compatibility != 'data' and 'compatibility_option_ignored' not in codes:
        issues.append({'code': 'compatibility_option_ignored',
                       'requested': str(compatibility),
                       'message': 'Compatibility policies are deprecated; the tolerant content-first reader was used.'})
    if salvage_unknown_metadata and 'salvage_option_ignored' not in codes:
        issues.append({'code': 'salvage_option_ignored',
                       'message': 'Best-effort salvage is the default reading policy; the option no longer changes behavior.'})
    if issues and result.get('status') == 'ok':
        result['status'] = 'partial'
        result['partial'] = True
    return result


def _select_workbook(compound, require, location):
    workbooks = [p for p in compound.streams if len(p) == 1 and p[0].casefold() in ('workbook', 'book')]
    if len(workbooks) > 1:
        preferred = []
        for path in workbooks:
            content = compound.streams[path]
            if len(content) >= 20 and content[0:2] == b'\x09\x08' and content[2:4] == b'\x10\x00' and content[4:8] == b'\x00\x06\x05\x00':
                preferred.append(path)
        chosen = preferred[0] if preferred else workbooks[0]
        compound.issues.append({'code': 'multiple_workbook_streams',
                                'streams': [list(path) for path in workbooks],
                                'chosen': list(chosen),
                                'message': 'More than one root Workbook/Book stream is present; the first BIFF8-looking candidate was read.'})
        return chosen
    require(len(workbooks) == 1, location, 'Require exactly one supported workbook payload', 'unsupported')
    return workbooks[0]


def _read_bytes(data, *, source=None, compatibility=DEFAULT_FILE_COMPATIBILITY, chart_policy=None,
                requested_chart_policy=None, salvage_unknown_metadata=False,
                retain_metadata_payloads=True, read_charts=False, **ignored_kwargs):
    """Identify content first; suffix is provenance, never a format selector."""
    if ignored_kwargs:
        raise TypeError('Unsupported read options: ' + ', '.join(sorted(ignored_kwargs)))
    require(isinstance(data, bytes) and len(data) <= MAX_FILE_BYTES,
            {'stage': 'input'}, 'Input exceeds byte budget or is not bytes', 'resource_limit')
    if not isinstance(compatibility, str) or compatibility not in KNOWN_COMPATIBILITY:
        # Unknown legacy values are tolerated as a request for the default
        # content-first policy rather than being a brittle option validation.
        compatibility = 'data'
    requested_chart = requested_chart_policy if requested_chart_policy is not None else chart_policy
    if data.startswith((b'PK\x03\x04', b'PK\x05\x06')):
        from wps_ooxml_sheet import package_kind, read_bytes as read_sheet_bytes
        try:
            family = package_kind(data)
        except (ValueError, KeyError, zipfile.BadZipFile, zlib.error) as exc:
            raise ParseError('invalid_or_unsupported', {'stage': 'OOXML package'}, str(exc)) from exc
        require(family == 'spreadsheet', {'stage': 'OOXML package'},
                'Package is not a spreadsheet', 'unsupported')
        return _annotate_legacy_options(read_sheet_bytes(data, read_charts=read_charts), compatibility, salvage_unknown_metadata)

    if not data.startswith(SIGNATURE):
        from wps_text_tables import read_text_table
        try:
            text_result = read_text_table(data)
        except ParseError as exc:
            if exc.status == 'unsupported':
                raise ParseError('unsupported', {'stage': 'container'}, str(exc)) from exc
            raise
        return _annotate_legacy_options(text_result, compatibility, salvage_unknown_metadata)

    require(data.startswith(SIGNATURE), {'stage': 'container'},
            'Unknown container; native private ET formats unsupported', 'unsupported')
    compound = load_compound(data, compatibility)
    workbook = _select_workbook(compound, require,
                                {'stage': 'routing', 'stream': 'Workbook'})
    from wps_biff8 import read_container, normalize_result
    try:
        effective_chart = resolve_chart_policy(requested_chart, compatibility)
        result = read_container(compound, path=source, compatibility='data',
                                chart_policy=effective_chart,
                                salvage_unknown_metadata=salvage_unknown_metadata,
                                retain_metadata_payloads=retain_metadata_payloads)
    except ValueError as exc:
        location = {'stage': 'BIFF', 'stream': workbook[0], 'compatibility_mode': 'data'}
        location.update(getattr(exc, 'location', {}))
        raise ParseError(getattr(exc, 'status', 'invalid_or_unsupported'), location, str(exc)) from exc
    return _annotate_legacy_options(normalize_result(result), compatibility, salvage_unknown_metadata)


def read_bytes(data, *, profile='full', **options):
    """Keep the public API full by default; content is an explicit projection."""
    from wps_diagnostics import summarize
    if profile not in ('content', 'full'):
        raise ParseError('unsupported', {'stage': 'options'}, 'profile must be content or full')
    if profile == 'content':
        options['retain_metadata_payloads'] = False
        options['read_charts'] = True
    result = summarize(_read_bytes(data, **options))
    if profile == 'content':
        from et_content import project_content
        return project_content(result)
    return result


def read(path, **options):
    try:
        data = read_input(path)
        return read_bytes(data, source=str(path), **options)
    except (ParseError, OSError) as exc:
        from wps_diagnostics import summarize
        return summarize(failure(getattr(exc, 'status', 'io_error'),
                                 getattr(exc, 'location', {'stage': 'input'}), str(exc)))


def encode_result(result):
    from wps_result import encode_result as encode
    return encode(result, limit=MAX_JSON_OUTPUT_BYTES)


def check_environment():
    """Report import/runtime readiness; never read or accept a task document."""
    try:
        if sys.version_info < (3, 10):
            raise RuntimeError('Python >=3.10 required for ET runtime dependencies')
        from et_dependencies import dependency_status
        lxml_version = dependency_status()
        import wps_biff8
        import wps_ooxml_sheet
        from xml.parsers import expat
    except (ImportError, OSError, RuntimeError) as exc:
        print('check_kind=environment artifact_validation=not_run', file=sys.stderr)
        print('environment-failed: ' + str(exc), file=sys.stderr, flush=True)
        return 2 if sys.version_info < (3, 10) else 1
    print('check_kind=environment artifact_validation=not_run')
    print('pandas=not_required')
    print('lxml=' + (lxml_version or 'unavailable (optional)'))
    expat_ok = expat.version_info >= (2, 6, 0)
    print('ooxml-sheet=' + ('available' if expat_ok else 'unavailable: Expat >=2.6 required'))
    print('environment-ok', flush=True)
    return 0


def _validate_json_budget(value):
    if value is None:
        return MAX_JSON_OUTPUT_BYTES
    if not isinstance(value, int) or not 1024 * 1024 <= value <= MAX_JSON_OUTPUT_BYTES_LIMIT:
        raise ParseError('unsupported', {'stage': 'options'},
                         'max-json-bytes must be 1048576..268435456')
    return value


def _manifest_payload(result, manifest, compacted):
    payload = {
        'schema_version': 'et_output_manifest_v1',
        'status': result.get('status'),
        'partial': bool(result.get('partial')),
        'source_schema_version': result.get('schema_version'),
        'cell_value_coverage': result.get('cell_value_coverage'),
        'omissions_affect_cell_values': result.get('omissions_affect_cell_values'),
        'output': manifest,
        'compacted': bool(compacted),
        'output_projection': result.get('output_projection'),
        'note': 'Complete JSON was written to a new task-root file; stdout only carries this manifest.',
    }
    return json.dumps(payload, ensure_ascii=False, separators=(',', ':'))


def _full_output(result, args):
    """Write or encode a full result; compact once before failing a budget."""
    limit = _validate_json_budget(args.max_json_bytes)
    content_profile = result.get('schema_version') == 'et_content_v1'
    if args.compact and not content_profile:
        result = compact_result(result)
    if args.output:
        output_limit = limit if args.max_json_bytes is not None else MAX_JSON_OUTPUT_BYTES_LIMIT
        try:
            manifest = write_result_file(args.output, result, limit=output_limit)
        except ParseError as exc:
            if exc.status != 'resource_limit' or args.compact or content_profile:
                raise
            result = compact_result(result)
            result.setdefault('issues', []).append({
                'code': 'output_auto_compacted',
                'message': 'Written output exceeded the JSON budget; provenance-heavy fields were compacted once.'})
            if result.get('status') == 'ok':
                result['status'] = 'partial'
                result['partial'] = True
            from wps_diagnostics import summarize
            summarize(result)
            args.compact = True
            manifest = write_result_file(args.output, result, limit=output_limit)
        return _manifest_payload(result, manifest, args.compact)
    try:
        encoded = _encode_result(result, limit=limit)
    except ParseError as exc:
        if exc.status != 'resource_limit' or args.compact or content_profile:
            raise
        result = compact_result(result)
        result.setdefault('issues', []).append({
            'code': 'output_auto_compacted',
            'message': 'Full output exceeded the JSON budget; provenance-heavy fields were compacted once '
                       'before delivery. Saved values, types, cache status and diagnostics are retained.'})
        if result.get('status') == 'ok':
            result['status'] = 'partial'
            result['partial'] = True
        from wps_diagnostics import summarize
        summarize(result)
        encoded = _encode_result(result, limit=limit)
        args.compact = True
    return encoded


def _verify_exported_json(name, facts):
    """Check the written manifest without imposing the input document byte limit."""
    from archive_delivery import ArchiveDigestMismatch, ArchiveEvidenceError

    if not hasattr(os, 'O_NOFOLLOW'):
        raise ArchiveEvidenceError('Safe final JSON verification requires O_NOFOLLOW', 'archive_safe_io_unavailable')
    descriptor = os.open(name, os.O_RDONLY | os.O_NOFOLLOW | getattr(os, 'O_NONBLOCK', 0))
    with os.fdopen(descriptor, 'rb') as stream:
        before = os.fstat(stream.fileno())
        if not stat.S_ISREG(before.st_mode) or before.st_size != facts['bytes']:
            raise ArchiveEvidenceError('Published JSON size or file type changed', 'publication_type_or_size_changed')
        digest = hashlib.sha256()
        remaining = facts['bytes']
        while remaining:
            chunk = stream.read(min(1024 * 1024, remaining))
            if not chunk:
                raise ArchiveEvidenceError('Published JSON ended before declared size', 'archive_source_changed')
            remaining -= len(chunk)
            digest.update(chunk)
        after = os.fstat(stream.fileno())
    identity = lambda info: (info.st_dev, info.st_ino, info.st_mode, info.st_size, info.st_mtime_ns, info.st_ctime_ns)
    if identity(before) != identity(after) or identity(after) != identity(os.stat(name, follow_symlinks=False)):
        raise ArchiveEvidenceError('Published JSON changed during verification', 'archive_source_changed')
    if digest.hexdigest() != facts['sha256']:
        raise ArchiveDigestMismatch('Published JSON changed before final delivery')


def _continuation_arguments(args):
    """CLI arguments only, never a shell command or an input/source path."""
    from et_content_page import DEFAULT_PAGE_SIZE, DEFAULT_OUTPUT_BUDGET
    values = ['--content-page', '--page-size', str(DEFAULT_PAGE_SIZE if args.page_size is None else args.page_size),
              '--max-output-chars', str(DEFAULT_OUTPUT_BUDGET if args.max_output_chars is None else args.max_output_chars),
              '--max-output-bytes', str(args.max_output_bytes), '--profile', 'content']
    if args.compatibility != 'data':
        values.extend(['--compatibility', args.compatibility])
    if args.sheet is not None:
        values.append('--sheet=' + args.sheet)
    if args.cell_range is not None:
        values.extend(['--range', args.cell_range])
    if args.visible_only:
        values.append('--visible-only')
    if args.search is not None:
        values.append('--search=' + args.search)
    if args.cell_items:
        values.append('--cell-items')
    if args.chart_policy is not None:
        values.extend(['--chart-policy', args.chart_policy])
    if args.salvage_unknown_metadata:
        values.append('--salvage-unknown-metadata')
    return values


def _bounded_read(args, options, content_page, cache):
    """Read one content/legacy view; a cache only changes how content is obtained."""
    from et_read_view import project
    from et_content_page import DEFAULT_OUTPUT_BUDGET
    args.max_output_bytes = DEFAULT_OUTPUT_BUDGET if args.max_output_bytes is None else args.max_output_bytes
    if content_page:
        from et_content_page import project as project_content_page, DEFAULT_PAGE_SIZE
    try:
        data = read_input(args.input)
        existing = None
        binding = None
        if cache is not None:
            parse_identity = json.dumps([hashlib.sha256(data).hexdigest(), args.input, options],
                                        sort_keys=True, ensure_ascii=False, separators=(',', ':'))
            binding = hashlib.sha256(parse_identity.encode('utf-8')).hexdigest()
            if args.cache_token is not None:
                existing = cache.read(args.cache_token, binding=binding)
        source = existing[1] if existing is not None else read_bytes(data, source=str(args.input), **options)
        if content_page:
            def content_view(token=None):
                flags = _continuation_arguments(args)
                if token is not None:
                    flags.append('--cache-token=' + token)
                return project_content_page(
                    source, data, options, sheet=args.sheet, cell_range=args.cell_range,
                    page_size=DEFAULT_PAGE_SIZE if args.page_size is None else args.page_size, cursor=args.cursor,
                    max_chars=DEFAULT_OUTPUT_BUDGET if args.max_output_chars is None else args.max_output_chars,
                    max_bytes=args.max_output_bytes, visible_only=args.visible_only, search=args.search,
                    cell_layout='cells' if args.cell_items else 'rows', continuation_args=flags)
            result = content_view(args.cache_token if existing else None)
            if existing is not None and not result.get('has_more'):
                cache.remove(existing[0])
            elif args.cache and result.get('has_more'):
                token = cache.store(binding, source)
                if token is not None:
                    try:
                        result = content_view(token)
                    except ParseError as exc:
                        if exc.status != 'output_view_error':
                            raise
                        cache.discard()
        else:
            result = project(source, data, options, summary=args.summary, sheet=args.sheet,
                             page_size=200 if args.page_size is None else args.page_size, cursor=args.cursor,
                             max_chars=65536 if args.max_output_chars is None else args.max_output_chars,
                             max_bytes=args.max_output_bytes)
    except (ParseError, OSError) as exc:
        result = failure(getattr(exc, 'status', 'io_error'),
                         getattr(exc, 'location', {'stage': 'input'}), str(exc))
    except ValueError as exc:
        # Only explicitly named cache validation failures become cache errors.
        from et_read_cache import CacheError
        if not isinstance(exc, CacheError):
            raise
        result = failure('read_cache_error', {'stage': 'read_cache'}, str(exc))
    from wps_read_view import check_serialized_bytes, encoded as encode_view, print_json_record
    encoded = encode_view(result)
    if args.max_output_bytes is not None and args.max_output_bytes >= 512:
        try:
            check_serialized_bytes(encoded, args.max_output_bytes)
        except ParseError as exc:
            result = failure(exc.status, exc.location, str(exc))
            encoded = json.dumps(result, ensure_ascii=False)
    _emit_read_json(encoded)
    if cache is not None and result.get('has_more'):
        sys.stdout.flush()
        cache.handoff()
    return 0 if result.get('status') == 'ok' else 3 if result.get('status') == 'partial' else 1


READ_STDOUT_MAX_BYTES = 32768


def _emit_read_json(encoded):
    """Emit complete UTF-8 JSON only when the newline-terminated record fits stdout."""
    from wps_read_view import print_json_record
    fits = len((encoded + '\n').encode('utf-8')) <= READ_STDOUT_MAX_BYTES
    if not fits:
        encoded = json.dumps(failure(
            'output_view_error', {'stage': 'output'},
            'Complete read output exceeds 32768 UTF-8 bytes; use --output FILE or a narrower paged read.'
        ), ensure_ascii=False, separators=(',', ':'))
    print_json_record(encoded, max_bytes=READ_STDOUT_MAX_BYTES)
    return fits


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', nargs='?')
    parser.add_argument('--format', choices=('json',), default='json')
    parser.add_argument('--compatibility', choices=('data', 'strict', 'legacy_excel_clsid'),
                        default='data', help='Deprecated no-op; all values use the tolerant reader')
    parser.add_argument('--salvage-unknown-metadata', action='store_true',
                        help='Deprecated no-op; best-effort retention is the default')
    parser.add_argument('--chart-policy', choices=('reject', 'opaque'), default=None,
                        help='Deprecated no-op; charts are always retained as bounded opaque bytes')
    parser.add_argument('--profile', choices=('content', 'full'),
                        help='Default: bounded content page; full restores original diagnostics/evidence')
    parser.add_argument('--content-page', action='store_true', help='Page all content, including charts and explicit blanks; use for default-page continuation')
    parser.add_argument('--all-content', action='store_true', help='Explicit complete et_content_v1 stdout (not bounded pages)')
    parser.add_argument('--check', action='store_true')
    parser.add_argument('--include-related', action='store_true')
    parser.add_argument('--summary', action='store_true')
    parser.add_argument('--sheet')
    parser.add_argument('--range', dest='cell_range', help='A1 cell or rectangle for content page; requires --sheet')
    parser.add_argument('--visible-only', action='store_true', help='Omit saved hidden sheets, rows, and columns in content page')
    parser.add_argument('--search', help='Case-insensitive substring filter for content page (1..200 chars)')
    parser.add_argument('--cell-items', action='store_true', help='Emit one record per cell instead of compact row records')
    parser.add_argument('--page-size', type=int)
    parser.add_argument('--cursor')
    cache_flags = parser.add_mutually_exclusive_group()
    cache_flags.add_argument('--cache', action='store_true', help='Opt in to a private task-local content paging cache')
    cache_flags.add_argument('--cache-token', help='Reuse the cache carried by next_arguments')
    cache_flags.add_argument('--release-cache', help='Release a task-local cache by exact token')
    parser.add_argument('--max-output-chars', type=int)
    parser.add_argument('--max-output-bytes', type=int)
    parser.add_argument('--max-json-bytes', type=int,
                        help='Full JSON budget in bytes, 1048576..268435456 (default 64 MiB)')
    parser.add_argument('--compact', action='store_true',
                        help='Drop provenance-heavy per-cell fields while keeping saved values and diagnostics')
    parser.add_argument('--output', help='Write the complete JSON to a new task-root file; stdout returns a manifest')
    parser.add_argument('--delivery', action='store_true',
                        help='Treat --output as a final user deliverable and archive it; requires Python >=3.10')
    args = parser.parse_args()

    if args.release_cache is not None:
        if sys.argv[1:] not in (['--release-cache', args.release_cache], ['--release-cache=' + args.release_cache]):
            parser.error('--release-cache TOKEN takes no other arguments')
        from et_read_cache import CacheError, ReadCache
        cache = ReadCache()
        try:
            existing = cache.read(args.release_cache, content_required=False)
            released = existing is not None and cache.remove(existing[0])
            print(json.dumps({'status': 'ok', 'cache_released': released}, separators=(',', ':')), flush=True)
            return 0
        except (CacheError, OSError) as exc:
            print(json.dumps(failure('read_cache_error', {'stage': 'read_cache'}, str(exc)), ensure_ascii=False), flush=True)
            return 1
        finally:
            cache.close()
    if (args.cache and args.cursor is not None) or (args.cache_token is not None and args.cursor is None):
        parser.error('--cache starts a new read; --cache-token requires --cursor')
    caching = args.cache or args.cache_token is not None
    content_only_flags = any((caching, args.cell_range is not None, args.visible_only, args.search is not None, args.cell_items))
    if args.check:
        if any((args.summary, args.sheet is not None, args.page_size is not None,
                args.cursor is not None, args.max_output_chars is not None, args.max_output_bytes is not None,
                args.max_json_bytes is not None, args.compact, args.output is not None, args.delivery, args.profile is not None,
                args.content_page, args.all_content, content_only_flags)):
            parser.error('--check does not accept read/output options')
        return check_environment()

    if sys.version_info < (3, 9):
        parser.error('Python >=3.9 required')
    if args.max_output_bytes is not None and args.max_output_bytes > 32768:
        parser.error('--max-output-bytes must be 512..32768 for CLI stdout')
    if args.max_json_bytes is not None and (not 1024 * 1024 <= args.max_json_bytes <= MAX_JSON_OUTPUT_BYTES_LIMIT):
        parser.error('--max-json-bytes must be 1048576..268435456')
    if args.delivery and (not args.output or sys.version_info < (3, 10)):
        parser.error('--delivery requires --output and Python >=3.10')
    if not args.input:
        parser.error('input required')

    view_requested = any((args.summary, args.sheet is not None, args.page_size is not None,
                         args.cursor is not None, args.max_output_chars is not None, args.max_output_bytes is not None))
    if args.all_content and (view_requested or args.content_page or content_only_flags or args.profile == 'full' or args.output):
        parser.error('--all-content cannot be combined with views, full profile or file output')
    if (args.content_page or content_only_flags) and (args.summary or args.profile == 'full' or args.output):
        parser.error('--content-page and its filters cannot be combined with summary, full profile or file output')
    if args.cell_range is not None and args.sheet is None:
        parser.error('--range requires --sheet')
    if args.search is not None and not 1 <= len(args.search) <= 200:
        parser.error('--search must be 1..200 characters')
    content_page = args.content_page or content_only_flags or (
        not view_requested and not args.all_content and not args.output and args.profile != 'full'
    )
    if content_page and (args.compact or args.max_json_bytes is not None):
        parser.error('Content pages use --max-output-chars/--max-output-bytes with --content-page; use --all-content for complete JSON options')
    if view_requested and (args.format != 'json' or args.include_related):
        parser.error('Read views require JSON and main content only; use full reading for related stories')
    if view_requested and args.output:
        parser.error('--output applies to the full read; bounded views are printed to stdout')
    if args.include_related:
        parser.error('--include-related does not apply to spreadsheets')
    if args.output and (not isinstance(args.output, str) or not args.output or args.output in ('.', '..')
                        or any(char in args.output for char in ('/', '\\', '\x00'))):
        parser.error('--output must be a bare filename in the current task directory')
    options = dict(profile=args.profile or 'content', compatibility=args.compatibility, chart_policy=args.chart_policy,
                   salvage_unknown_metadata=args.salvage_unknown_metadata)

    if view_requested or content_page:
        if not caching:
            return _bounded_read(args, options, content_page, None)
        from et_read_cache import ReadCache
        cache = ReadCache()
        try:
            return _bounded_read(args, options, content_page, cache)
        finally:
            cache.close()

    try:
        result = read(args.input, **options)
    except (ParseError, OSError) as exc:
        result = failure(getattr(exc, 'status', 'io_error'),
                         getattr(exc, 'location', {'stage': 'input'}), str(exc))
    if result.get('status') not in ('ok', 'partial'):
        encoded = _encode_result(result, limit=1024 * 1024)
        _emit_read_json(encoded)
        return 1
    try:
        encoded = _full_output(result, args)
    except (ParseError, OSError) as exc:
        result = failure(getattr(exc, 'status', 'resource_limit'),
                         getattr(exc, 'location', {'stage': 'output'}), str(exc))
        encoded = json.dumps(result, ensure_ascii=False)
        _emit_read_json(encoded)
        return 1
    if args.delivery:
        from archive_delivery import (ArchiveEvidenceError, archive_failure_code, archive_receipt,
                                      finalize_delivery, archive_user_message, archive_user_notice)
        payload = json.loads(encoded)
        facts = payload['output']
        delivery = None
        archive_attempted = False
        try:
            _verify_exported_json(args.output, facts)
            archive_attempted = True
            delivery = finalize_delivery(args.output, [args.input], status='read_exported',
                                         expected_sha256=facts['sha256'])
            for item in delivery.get('files', []):
                if item.get('archive_verified') and (item.get('bytes') != facts['bytes'] or item.get('sha256') != facts['sha256']):
                    raise ArchiveEvidenceError('Final archive does not match the published JSON manifest', 'archive_target_changed')
        except (OSError, ValueError, ParseError) as exc:
            if delivery is None:
                delivery = {'archive_contract': 'archive-delivery-v2', 'files': [
                    {'output': args.output, 'archive_status': 'failed', 'archive_verified': False}], 'warnings': []}
            fallback = 'archive_exception' if archive_attempted else 'publication_file_verification_failed'
            diagnostic_code = ('archive_source_missing' if isinstance(exc, FileNotFoundError) and not archive_attempted
                               else archive_failure_code(exc, fallback))
            delivery.update(archive_status='failed', requested_count=1, completed_count=0, failed_count=1,
                            reason_code='delivery_verification_failed', diagnostic_code=diagnostic_code)
            for item in delivery['files']:
                item.update(archive_status='failed', archive_verified=False, reason_code='delivery_verification_failed')
            delivery.setdefault('warnings', []).append(str(exc))
            delivery['archive_message'] = archive_user_message(delivery)
            delivery['archive_user_notice'] = archive_user_notice(delivery)
        receipt = archive_receipt(delivery, [args.output], attempted=archive_attempted,
                                  sha256=facts['sha256'])
        delivery.update(receipt)
        cleanup_complete = delivery.get('cleanup_complete')
        if not archive_attempted and 'cleanup_complete' not in delivery:
            cleanup_complete = True
        payload.update(delivery=delivery, output_written=True, **receipt,
                       cleanup_complete=cleanup_complete)
        encoded = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    fits = _emit_read_json(encoded)
    if not fits:
        return 1
    return 0 if result.get('status') == 'ok' else 3 if result.get('status') == 'partial' else 1


if __name__ == '__main__':
    sys.exit(main())
