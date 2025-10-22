"""
Script de test pour valider la génération des feuilles de route
"""

from data_processor import DataProcessor
from excel_generator import ExcelGenerator
import os


def test_single_circuit():
    """Teste la génération pour un seul circuit"""
    print("=== TEST 1: Génération Circuit Unique ===\n")

    dp = DataProcessor('Models excel/DATA 20102025.xlsx')
    if not dp.load_data():
        print("❌ Erreur chargement données")
        return False

    # Tester avec ABDELMOUMEN
    filtered = dp.filter_data('20/10/2025', 'ABDELMOUMEN')
    print(f"✓ {len(filtered)} opérations pour ABDELMOUMEN")

    eg = ExcelGenerator('Models excel/Abdelmoumen.xlsx')
    if not eg.load_template():
        print("❌ Erreur chargement template")
        return False

    os.makedirs('output', exist_ok=True)
    if eg.generate_roadmap(filtered, '20/10/2025', 'ABDELMOUMEN', 'output/test_ABDELMOUMEN.xlsx'):
        print("✅ Génération réussie: output/test_ABDELMOUMEN.xlsx\n")
        return True
    else:
        print("❌ Échec de la génération\n")
        return False


def test_multiple_circuits():
    """Teste la génération pour tous les circuits d'une date"""
    print("=== TEST 2: Génération Multiple ===\n")

    dp = DataProcessor('Models excel/DATA 20102025.xlsx')
    dp.load_data()

    circuits = dp.get_circuits_for_date('20/10/2025')
    print(f"✓ {len(circuits)} circuits trouvés pour le 20/10/2025")

    eg = ExcelGenerator('Models excel/Abdelmoumen.xlsx')
    eg.load_template()

    success_count = 0
    os.makedirs('output', exist_ok=True)

    for circuit in circuits[:3]:  # Tester les 3 premiers circuits
        filtered = dp.filter_data('20/10/2025', circuit)
        output_path = f'output/test_{circuit}.xlsx'

        if eg.generate_roadmap(filtered, '20/10/2025', circuit, output_path):
            print(f"  ✓ {circuit}: {len(filtered)} opérations")
            success_count += 1
        else:
            print(f"  ✗ {circuit}: échec")

    print(f"\n✅ {success_count}/{len(circuits[:3])} circuits générés avec succès\n")
    return success_count > 0


def test_data_validation():
    """Teste la validation des données"""
    print("=== TEST 3: Validation des Données ===\n")

    dp = DataProcessor('Models excel/DATA 20102025.xlsx')
    dp.load_data()

    is_valid, errors = dp.validate_data()

    if is_valid:
        print("✅ Toutes les données sont valides\n")
    else:
        print(f"⚠️  {len(errors)} avertissements:")
        for error in errors[:5]:
            print(f"  - {error}")
        print()

    return True


def main():
    """Exécute tous les tests"""
    print("=" * 60)
    print("  TESTS DE GÉNÉRATION DES FEUILLES DE ROUTE")
    print("=" * 60)
    print()

    results = []

    # Test 1
    results.append(("Circuit unique", test_single_circuit()))

    # Test 2
    results.append(("Circuits multiples", test_multiple_circuits()))

    # Test 3
    results.append(("Validation données", test_data_validation()))

    # Résumé
    print("=" * 60)
    print("  RÉSUMÉ DES TESTS")
    print("=" * 60)
    for name, success in results:
        status = "✅ RÉUSSI" if success else "❌ ÉCHEC"
        print(f"{name:25s}: {status}")

    total = sum(1 for _, success in results if success)
    print(f"\nRésultat: {total}/{len(results)} tests réussis")

    if total == len(results):
        print("\n🎉 Tous les tests sont passés avec succès!")
    else:
        print("\n⚠️  Certains tests ont échoué")


if __name__ == "__main__":
    main()
