#define S2I_RDKIT_BUILDING_DLL 1
#include "smiles2img_rdkit.h"

#include <algorithm>
#include <cmath>
#include <cstring>
#include <list>
#include <memory>
#include <mutex>
#include <string>
#include <unordered_map>

#include <RDGeneral/RDLog.h>
#include <RDGeneral/versions.h>
#include <GraphMol/GraphMol.h>
#include <GraphMol/Atom.h>
#include <GraphMol/Descriptors/MolDescriptors.h>
#include <GraphMol/FileParsers/FileParsers.h>
#include <GraphMol/SanitException.h>
#include <GraphMol/SmilesParse/SmilesParse.h>
#include <GraphMol/SmilesParse/SmilesWrite.h>
#include <GraphMol/Substruct/SubstructMatch.h>
#include <inchi.h>

namespace {

std::once_flag g_init_once;
std::mutex g_inchi_mutex;
std::string g_inchi_version;

void ensure_initialized() {
    std::call_once(g_init_once, []() {
        try {
            RDLog::InitLogs();
            boost::logging::disable_logs("rdApp.*");
        } catch (...) {
        }

        // Warm up RDKit descriptor static SMARTS tables single-threaded before worker threads start.
        try {
            RDKit::v2::SmilesParse::SmilesParserParams p;
            p.parseName = false;
            auto warm = RDKit::v2::SmilesParse::MolFromSmiles("CCO", p);
            if (warm) {
                (void)RDKit::Descriptors::calcAMW(*warm);
                (void)RDKit::Descriptors::calcExactMW(*warm);
                (void)RDKit::Descriptors::calcMolFormula(*warm, false, true);
                (void)RDKit::Descriptors::calcClogP(*warm);
                (void)RDKit::Descriptors::calcTPSA(*warm, false, false);
                (void)RDKit::Descriptors::calcTPSA(*warm, false, true);
                (void)RDKit::Descriptors::calcNumHeavyAtoms(*warm);
                (void)RDKit::Descriptors::calcNumRings(*warm);
                (void)RDKit::Descriptors::calcNumAromaticRings(*warm);
                (void)RDKit::Descriptors::calcFractionCSP3(*warm);
            }
        } catch (...) {
        }

        try {
            std::lock_guard<std::mutex> lock(g_inchi_mutex);
            g_inchi_version = RDKit::getInchiVersion();
        } catch (...) {
            g_inchi_version = "unknown";
        }
    });
}

inline bool is_ascii_space(unsigned char c) {
    return c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == '\f' || c == '\v';
}

std::string trim_ascii(const char* s) {
    if (!s) return {};
    const char* begin = s;
    while (*begin && is_ascii_space(static_cast<unsigned char>(*begin))) {
        ++begin;
    }
    const char* end = begin + std::strlen(begin);
    while (end > begin && is_ascii_space(static_cast<unsigned char>(*(end - 1)))) {
        --end;
    }
    return std::string(begin, end);
}

bool is_all_whitespace(const char* s) {
    if (!s || !*s) return true;
    while (*s) {
        if (!is_ascii_space(static_cast<unsigned char>(*s))) return false;
        ++s;
    }
    return true;
}

inline bool is_transition_or_inner_transition_metal(int z) {
    return (z >= 21 && z <= 30) ||
           (z >= 39 && z <= 48) ||
           (z >= 57 && z <= 80) ||
           (z >= 89 && z <= 112);
}

bool has_any_query_or_dummy_atom(const RDKit::ROMol& mol) {
    for (const auto* atom : mol.atoms()) {
        if (!atom) continue;
        if (atom->getAtomicNum() == 0 || atom->hasQuery()) {
            return true;
        }
    }
    return false;
}

std::unique_ptr<RDKit::RWMol> parse_molecule(const char* input, int32_t format) {
    if (!input || !*input) return nullptr;

    if (format == S2I_FMT_SMILES) {
        auto trimmed = trim_ascii(input);
        if (trimmed.empty()) return nullptr;
        RDKit::v2::SmilesParse::SmilesParserParams params;
        params.sanitize = true;
        params.removeHs = true;
        params.allowCXSMILES = true;
        params.strictCXSMILES = true;
        params.parseName = false;
        auto mol = RDKit::v2::SmilesParse::MolFromSmiles(trimmed, params);
        if (!mol || mol->getNumAtoms() == 0) return nullptr;
        return mol;
    }

    if (format == S2I_FMT_INCHI) {
        auto trimmed = trim_ascii(input);
        if (trimmed.empty()) return nullptr;
        std::lock_guard<std::mutex> lock(g_inchi_mutex);
        RDKit::ExtraInchiReturnValues rv;
        std::unique_ptr<RDKit::RWMol> mol(RDKit::InchiToMol(trimmed, rv, /*sanitize=*/true, /*removeHs=*/true));
        if (!mol || mol->getNumAtoms() == 0) return nullptr;
        return mol;
    }

    if (format == S2I_FMT_MOLBLOCK) {
        if (is_all_whitespace(input)) return nullptr;
        std::string block(input);
        RDKit::v2::FileParsers::MolFileParserParams params;
        params.sanitize = true;
        params.removeHs = true;
        params.strictParsing = false;
        try {
            auto mol = RDKit::v2::FileParsers::MolFromMolBlock(block, params);
            if (mol && mol->getNumAtoms() > 0) return mol;
        } catch (const RDKit::MolSanitizeException&) {
            // Query-rich blocks can still be usable without sanitization.
        }

        // Preserve query/dummy/R-group structures exported from KET -> Molfile so callers see
        // has_query_or_dummy_atoms=1 rather than an invalid structure error.
        params.sanitize = false;
        params.removeHs = false;
        auto unsanitized = RDKit::v2::FileParsers::MolFromMolBlock(block, params);
        if (unsanitized && unsanitized->getNumAtoms() > 0 && has_any_query_or_dummy_atom(*unsanitized)) {
            return unsanitized;
        }
        return nullptr;
    }

    return nullptr;
}

int32_t copy_string(const std::string& src, char* buf, int32_t buf_len, int32_t* out_required_len) {
    const int32_t required = static_cast<int32_t>(src.size() + 1);
    if (out_required_len) {
        *out_required_len = required;
    }
    if (!buf || buf_len < required) {
        return S2I_ERR_BUFFER_TOO_SMALL;
    }
    if (!src.empty()) {
        std::memcpy(buf, src.data(), src.size());
    }
    buf[src.size()] = '\0';
    return S2I_OK;
}

// Bounded thread-safe LRU cache for compiled SMARTS queries.
class SmartsCache {
public:
    static constexpr std::size_t kCapacity = 512;

    std::shared_ptr<const RDKit::ROMol> get_or_parse(const std::string& smarts) {
        {
            std::lock_guard<std::mutex> lock(mutex_);
            auto it = map_.find(smarts);
            if (it != map_.end()) {
                lru_.splice(lru_.begin(), lru_, it->second);
                return it->second->second;
            }
        }

        RDKit::v2::SmilesParse::SmartsParserParams params;
        params.allowCXSMILES = true;
        params.strictCXSMILES = true;
        params.parseName = false;
        std::shared_ptr<const RDKit::ROMol> parsed;
        try {
            auto raw = RDKit::v2::SmilesParse::MolFromSmarts(smarts, params);
            if (raw && raw->getNumAtoms() > 0) {
                parsed = std::shared_ptr<const RDKit::ROMol>(std::move(raw));
            }
        } catch (...) {
            parsed.reset();
        }

        std::lock_guard<std::mutex> lock(mutex_);
        auto it = map_.find(smarts);
        if (it != map_.end()) {
            lru_.splice(lru_.begin(), lru_, it->second);
            return it->second->second;
        }

        if (map_.size() >= kCapacity && !lru_.empty()) {
            map_.erase(lru_.back().first);
            lru_.pop_back();
        }
        lru_.emplace_front(smarts, parsed);
        map_[smarts] = lru_.begin();
        return parsed;
    }

private:
    using Entry = std::pair<std::string, std::shared_ptr<const RDKit::ROMol>>;
    std::mutex mutex_;
    std::list<Entry> lru_;
    std::unordered_map<std::string, std::list<Entry>::iterator> map_;
};

SmartsCache& smarts_cache() {
    // The process reclaims this bounded cache without running RDKit object destructors
    // from the Windows DLL detach path.
    static auto* cache = new SmartsCache();
    return *cache;
}

}  // namespace

extern "C" {

S2I_API const char* S2I_CALL s2i_rdkit_version(void) {
    ensure_initialized();
    return RDKit::rdkitVersion ? RDKit::rdkitVersion : "unknown";
}

S2I_API const char* S2I_CALL s2i_rdkit_inchi_version(void) {
    ensure_initialized();
    return g_inchi_version.c_str();
}

S2I_API int32_t S2I_CALL s2i_rdkit_validate(
    const char* input,
    int32_t input_format) {
    ensure_initialized();
    if (!input || !*input) return S2I_ERR_INVALID_ARG;
    try {
        auto mol = parse_molecule(input, input_format);
        return mol ? S2I_OK : S2I_ERR_PARSE_FAILED;
    } catch (...) {
        return S2I_ERR_PARSE_FAILED;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_analyze(
    const char* input,
    int32_t input_format,
    S2iRdkitAnalysis* out_analysis,
    char* formula_buf,
    int32_t formula_buf_len,
    int32_t* out_formula_len,
    char* smiles_buf,
    int32_t smiles_buf_len,
    int32_t* out_smiles_len) {
    ensure_initialized();
    if (!input || !*input || !out_analysis) {
        return S2I_ERR_INVALID_ARG;
    }

    std::memset(out_analysis, 0, sizeof(S2iRdkitAnalysis));
    if (out_formula_len) *out_formula_len = 0;
    if (out_smiles_len) *out_smiles_len = 0;

    try {
        auto mol = parse_molecule(input, input_format);
        if (!mol) {
            return S2I_ERR_PARSE_FAILED;
        }

        const int32_t atom_count = static_cast<int32_t>(mol->getNumAtoms());
        if (atom_count <= 0) {
            return S2I_ERR_PARSE_FAILED;
        }
        out_analysis->atom_count = atom_count;

        bool has_query_or_dummy = false;
        bool has_tm = false;
        for (const auto* atom : mol->atoms()) {
            if (!atom) continue;
            const int z = atom->getAtomicNum();
            if (z == 0 || atom->hasQuery()) {
                has_query_or_dummy = true;
                break;
            }
            if (!has_tm && is_transition_or_inner_transition_metal(z)) {
                has_tm = true;
            }
        }

        out_analysis->has_query_or_dummy_atoms = has_query_or_dummy ? 1 : 0;
        out_analysis->has_transition_metal = has_tm ? 1 : 0;

        std::string formula;
        std::string canonical_smiles;

        try {
            canonical_smiles = RDKit::MolToSmiles(*mol);
        } catch (...) {
            canonical_smiles.clear();
        }

        if (!has_query_or_dummy) {
            formula = RDKit::Descriptors::calcMolFormula(*mol, false, true);
            out_analysis->molecular_weight = RDKit::Descriptors::calcAMW(*mol);
            out_analysis->exact_mass = RDKit::Descriptors::calcExactMW(*mol);
            out_analysis->heavy_atom_count = static_cast<int32_t>(RDKit::Descriptors::calcNumHeavyAtoms(*mol));
            out_analysis->ring_count = static_cast<int32_t>(RDKit::Descriptors::calcNumRings(*mol));
            out_analysis->aromatic_ring_count = static_cast<int32_t>(RDKit::Descriptors::calcNumAromaticRings(*mol));
            out_analysis->fsp3 = RDKit::Descriptors::calcFractionCSP3(*mol);

            if (!has_tm) {
                try {
                    const double lp = RDKit::Descriptors::calcClogP(*mol);
                    if (std::isfinite(lp)) {
                        out_analysis->logp = lp;
                        out_analysis->has_logp = 1;
                    }
                } catch (...) {
                }

                try {
                    const double t0 = RDKit::Descriptors::calcTPSA(*mol, false, false);
                    if (std::isfinite(t0)) {
                        out_analysis->tpsa = t0;
                        out_analysis->has_tpsa = 1;
                    }
                } catch (...) {
                }

                try {
                    const double t1 = RDKit::Descriptors::calcTPSA(*mol, false, true);
                    if (std::isfinite(t1)) {
                        out_analysis->tpsa_with_sp = t1;
                        out_analysis->has_tpsa_with_sp = 1;
                    }
                } catch (...) {
                }
            }
        }

        const int32_t f_rc = copy_string(formula, formula_buf, formula_buf_len, out_formula_len);
        const int32_t s_rc = copy_string(canonical_smiles, smiles_buf, smiles_buf_len, out_smiles_len);
        if (f_rc != S2I_OK) return f_rc;
        if (s_rc != S2I_OK) return s_rc;
        return S2I_OK;
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_to_smiles(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len) {
    ensure_initialized();
    if (!input || !*input) return S2I_ERR_INVALID_ARG;
    try {
        auto mol = parse_molecule(input, input_format);
        if (!mol) return S2I_ERR_PARSE_FAILED;
        const std::string smi = RDKit::MolToSmiles(*mol);
        if (smi.empty()) return S2I_ERR_PARSE_FAILED;
        return copy_string(smi, out_buf, out_buf_len, out_required_len);
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_to_inchi(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len) {
    ensure_initialized();
    if (!input || !*input) return S2I_ERR_INVALID_ARG;
    try {
        auto mol = parse_molecule(input, input_format);
        if (!mol) return S2I_ERR_PARSE_FAILED;
        if (has_any_query_or_dummy_atom(*mol)) return S2I_ERR_INCHI_FAILED;

        std::string inchi;
        {
            std::lock_guard<std::mutex> lock(g_inchi_mutex);
            RDKit::ExtraInchiReturnValues rv;
            inchi = RDKit::MolToInchi(*mol, rv);
        }

        if (inchi.rfind("InChI=", 0) != 0) {
            return S2I_ERR_INCHI_FAILED;
        }
        return copy_string(inchi, out_buf, out_buf_len, out_required_len);
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_to_inchi_and_key(
    const char* input,
    int32_t input_format,
    char* inchi_buf,
    int32_t inchi_buf_len,
    int32_t* out_inchi_len,
    char* key_buf,
    int32_t key_buf_len,
    int32_t* out_key_len) {
    ensure_initialized();
    if (!input || !*input) return S2I_ERR_INVALID_ARG;
    try {
        auto mol = parse_molecule(input, input_format);
        if (!mol) return S2I_ERR_PARSE_FAILED;
        if (has_any_query_or_dummy_atom(*mol)) return S2I_ERR_INCHI_FAILED;

        std::string inchi, key;
        {
            std::lock_guard<std::mutex> lock(g_inchi_mutex);
            RDKit::ExtraInchiReturnValues rv;
            inchi = RDKit::MolToInchi(*mol, rv);
            if (inchi.rfind("InChI=", 0) != 0) return S2I_ERR_INCHI_FAILED;
            key = RDKit::InchiToInchiKey(inchi);
        }

        if (key.size() != 27) return S2I_ERR_INCHI_FAILED;
        const int32_t inchi_status = copy_string(inchi, inchi_buf, inchi_buf_len, out_inchi_len);
        const int32_t key_status = copy_string(key, key_buf, key_buf_len, out_key_len);
        return inchi_status == S2I_OK ? key_status : inchi_status;
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_inchi_to_inchikey(
    const char* inchi,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len) {
    ensure_initialized();
    if (!inchi || !*inchi) return S2I_ERR_INVALID_ARG;
    try {
        const std::string trimmed = trim_ascii(inchi);
        if (trimmed.rfind("InChI=", 0) != 0) {
            return S2I_ERR_PARSE_FAILED;
        }

        std::string key;
        {
            std::lock_guard<std::mutex> lock(g_inchi_mutex);
            RDKit::ExtraInchiReturnValues rv;
            std::unique_ptr<RDKit::RWMol> mol(RDKit::InchiToMol(trimmed, rv, /*sanitize=*/true, /*removeHs=*/true));
            if (!mol || mol->getNumAtoms() == 0) {
                return S2I_ERR_PARSE_FAILED;
            }
            key = RDKit::InchiToInchiKey(trimmed);
        }

        if (key.size() != 27) {
            return S2I_ERR_INCHI_FAILED;
        }
        return copy_string(key, out_buf, out_buf_len, out_required_len);
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_to_inchikey(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len) {
    ensure_initialized();
    if (!input || !*input) return S2I_ERR_INVALID_ARG;
    try {
        if (input_format == S2I_FMT_INCHI) {
            return s2i_rdkit_inchi_to_inchikey(input, out_buf, out_buf_len, out_required_len);
        }

        auto mol = parse_molecule(input, input_format);
        if (!mol) return S2I_ERR_PARSE_FAILED;
        if (has_any_query_or_dummy_atom(*mol)) return S2I_ERR_INCHI_FAILED;

        std::string key;
        {
            std::lock_guard<std::mutex> lock(g_inchi_mutex);
            RDKit::ExtraInchiReturnValues rv;
            const std::string inchi = RDKit::MolToInchi(*mol, rv);
            if (inchi.rfind("InChI=", 0) != 0) {
                return S2I_ERR_INCHI_FAILED;
            }
            key = RDKit::InchiToInchiKey(inchi);
        }

        if (key.size() != 27) {
            return S2I_ERR_INCHI_FAILED;
        }
        return copy_string(key, out_buf, out_buf_len, out_required_len);
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

S2I_API int32_t S2I_CALL s2i_rdkit_substruct_match(
    const char* target_input,
    int32_t target_format,
    const char* smarts_query,
    int32_t use_chirality,
    int32_t* out_matched) {
    ensure_initialized();
    if (!target_input || !*target_input || !smarts_query || !*smarts_query || !out_matched) {
        return S2I_ERR_INVALID_ARG;
    }
    *out_matched = 0;

    try {
        const std::string trimmed_query = trim_ascii(smarts_query);
        if (trimmed_query.empty()) {
            return S2I_ERR_QUERY_INVALID;
        }

        auto query = smarts_cache().get_or_parse(trimmed_query);
        if (!query) {
            return S2I_ERR_QUERY_INVALID;
        }

        auto target = parse_molecule(target_input, target_format);
        if (!target) {
            return S2I_ERR_PARSE_FAILED;
        }

        RDKit::SubstructMatchParameters params;
        params.useChirality = (use_chirality != 0);
        params.recursionPossible = true;
        params.maxMatches = 1;

        const unsigned int count = RDKit::SubstructMatchCount(*target, *query, params);
        *out_matched = (count > 0) ? 1 : 0;
        return S2I_OK;
    } catch (...) {
        return S2I_ERR_INTERNAL;
    }
}

}  // extern "C"
