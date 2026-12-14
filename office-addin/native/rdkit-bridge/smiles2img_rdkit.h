#ifndef SMILES2IMG_RDKIT_H
#define SMILES2IMG_RDKIT_H

#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

#if defined(_WIN32)
#  if defined(S2I_RDKIT_BUILDING_DLL)
#    define S2I_API __declspec(dllexport)
#  else
#    define S2I_API __declspec(dllimport)
#  endif
#  define S2I_CALL __cdecl
#else
#  define S2I_API __attribute__((visibility("default")))
#  define S2I_CALL
#endif

/* Structure input format codes */
enum S2iRdkitFormat {
    S2I_FMT_SMILES   = 0,
    S2I_FMT_INCHI    = 1,
    S2I_FMT_MOLBLOCK = 2
};

/* Return status codes */
enum S2iRdkitStatus {
    S2I_OK                   =  0,
    S2I_ERR_INVALID_ARG      = -1,
    S2I_ERR_PARSE_FAILED     = -2,
    S2I_ERR_BUFFER_TOO_SMALL = -3,
    S2I_ERR_INTERNAL         = -4,
    S2I_ERR_INCHI_FAILED     = -5,
    S2I_ERR_QUERY_INVALID    = -6
};

/* POD descriptor & property summary returned by s2i_rdkit_analyze */
typedef struct S2iRdkitAnalysis {
    double  molecular_weight;
    double  exact_mass;
    double  logp;
    double  tpsa;
    double  tpsa_with_sp;
    double  fsp3;
    int32_t heavy_atom_count;
    int32_t ring_count;
    int32_t aromatic_ring_count;
    int32_t has_logp;
    int32_t has_tpsa;
    int32_t has_tpsa_with_sp;
    int32_t has_query_or_dummy_atoms;
    int32_t has_transition_metal;
    int32_t atom_count;
    int32_t reserved;
} S2iRdkitAnalysis;

/* Returns static UTF-8 RDKit release string (e.g., "2026.09.3"). */
S2I_API const char* S2I_CALL s2i_rdkit_version(void);

/* Returns static UTF-8 IUPAC InChI library version string. */
S2I_API const char* S2I_CALL s2i_rdkit_inchi_version(void);

/* Validates a structure (SMILES, InChI, or MolBlock). Returns S2I_OK if valid with >= 1 atom. */
S2I_API int32_t S2I_CALL s2i_rdkit_validate(
    const char* input,
    int32_t input_format);

/*
 * Computes RDKit physicochemical descriptors, molecular formula, and canonical isomeric SMILES.
 * On S2I_ERR_BUFFER_TOO_SMALL, out_formula_len and out_smiles_len receive required byte sizes
 * (including NUL terminator) so the caller can resize and retry.
 */
S2I_API int32_t S2I_CALL s2i_rdkit_analyze(
    const char* input,
    int32_t input_format,
    S2iRdkitAnalysis* out_analysis,
    char* formula_buf,
    int32_t formula_buf_len,
    int32_t* out_formula_len,
    char* smiles_buf,
    int32_t smiles_buf_len,
    int32_t* out_smiles_len);

/* Converts SMILES, InChI, or MolBlock to canonical isomeric SMILES. */
S2I_API int32_t S2I_CALL s2i_rdkit_to_smiles(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len);

/* Converts SMILES, InChI, or MolBlock to Standard InChI. */
S2I_API int32_t S2I_CALL s2i_rdkit_to_inchi(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len);

/* Returns Standard InChI and its key after parsing the molecule once.
 * On S2I_ERR_BUFFER_TOO_SMALL both lengths include their NUL terminators. */
S2I_API int32_t S2I_CALL s2i_rdkit_to_inchi_and_key(
    const char* input,
    int32_t input_format,
    char* inchi_buf,
    int32_t inchi_buf_len,
    int32_t* out_inchi_len,
    char* key_buf,
    int32_t key_buf_len,
    int32_t* out_key_len);

/* Computes Standard InChIKey directly from an InChI string (validating the InChI first). */
S2I_API int32_t S2I_CALL s2i_rdkit_inchi_to_inchikey(
    const char* inchi,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len);

/* Converts SMILES, InChI, or MolBlock to Standard InChIKey in one round-trip. */
S2I_API int32_t S2I_CALL s2i_rdkit_to_inchikey(
    const char* input,
    int32_t input_format,
    char* out_buf,
    int32_t out_buf_len,
    int32_t* out_required_len);

/*
 * Performs RDKit SMARTS substructure matching with thread-safe LRU query caching.
 * Sets *out_matched to 1 (match) or 0 (no match) on S2I_OK.
 */
S2I_API int32_t S2I_CALL s2i_rdkit_substruct_match(
    const char* target_input,
    int32_t target_format,
    const char* smarts_query,
    int32_t use_chirality,
    int32_t* out_matched);

#ifdef __cplusplus
}
#endif

#endif /* SMILES2IMG_RDKIT_H */
