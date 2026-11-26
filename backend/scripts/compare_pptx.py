"""Диагностика дубликатов: показывает, чем отличаются два .pptx.

Пример:
    python scripts/compare_pptx.py первый.pptx второй.pptx

Скачайте из Google Drive две загрузки, которые «должны были» считаться одной
презентацией, и запустите скрипт. Если отпечатки содержимого РАЗНЫЕ, в списке
будет видно, какие части файла отличаются — их можно добавить в
VOLATILE_PREFIXES / VOLATILE_NAMES в app/dedup.py.
"""
import hashlib
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.dedup import content_fingerprint, is_volatile, part_digests  # noqa: E402

BIG = 10**12


def raw_sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main() -> None:
    if len(sys.argv) != 3:
        sys.exit("Использование: python scripts/compare_pptx.py a.pptx b.pptx")
    a, b = Path(sys.argv[1]), Path(sys.argv[2])

    print(f"SHA-256 файла:      {'совпадает' if raw_sha(a) == raw_sha(b) else 'РАЗНЫЙ'}")
    same = content_fingerprint(a, BIG) == content_fingerprint(b, BIG)
    print(f"Отпечаток контента: {'совпадает  -> сервер вернёт 409' if same else 'РАЗНЫЙ  -> сервер сохранит как новую'}")

    da, db_ = part_digests(a, BIG), part_digests(b, BIG)
    diff = sorted(n for n in set(da) | set(db_) if da.get(n) != db_.get(n))
    if diff:
        print("\nЧасти, которые отличаются (не служебные):")
        for n in diff:
            where = "только в первом" if n not in db_ else "только во втором" if n not in da else "содержимое разное"
            print(f"  {n}  — {where}")
        print("\nЕсли это служебные части (меняются при каждом сохранении),")
        print("добавьте их в VOLATILE_PREFIXES / VOLATILE_NAMES в app/dedup.py.")
    else:
        print("\nРазличий в содержимом нет: отличаются только служебные части и метаданные ZIP.")
    ignored = [p for p in (a, b) if p]
    print(f"\nИгнорируются как служебные: docProps/*, ppt/revisionInfo.xml (функция is_volatile)")


if __name__ == "__main__":
    main()
